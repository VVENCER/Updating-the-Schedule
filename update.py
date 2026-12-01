import hashlib
import io
import json
import os
import re
from datetime import datetime, timedelta, timezone
from urllib.parse import urljoin

import openpyxl
import requests

URL = "https://www.shkola-tv.ru/raspisanie/"
MSK = timezone(timedelta(hours=3))
HEADERS = {"User-Agent": "Mozilla/5.0"}

# Только зелёные факультетские группы (Р, Ж, ЗР, PR и т.д.), без мастерских вроде 2609 Т-у
FACULTY_GROUP_RE = re.compile(r"(?<![А-Яа-яA-Za-z0-9-])(Р|Ж|ЗР|PR)\s*-\s*(\d+)", re.IGNORECASE)
R2_RE = re.compile(r"(?<![А-Яа-яA-Za-z0-9-])Р-2(?![0-9])", re.IGNORECASE)

MONTHS_RU = {
    "января": 1, "февраля": 2, "марта": 3, "апреля": 4,
    "мая": 5, "июня": 6, "июля": 7, "августа": 8,
    "сентября": 9, "октября": 10, "ноября": 11, "декабря": 12,
}

DATE_NUM_RE = re.compile(r"\b(\d{1,2})\.(\d{1,2})(?:\.(\d{2,4}))?\b")
DATE_TEXT_RE = re.compile(
    r"\b(\d{1,2})\s+(января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря)(?:\s+(\d{4}))?\b",
    re.IGNORECASE,
)

EVENT_KEYWORDS = (
    "все", "школа", "кастинг", "мастер-класс", "мастер класс",
    "открыт", "мероприят", "встреча", "практикум", "съёмк", "съемк", "питчинг", "показ"
)


def resolve_year(month, ref_date):
    year = ref_date.year
    if month == 1 and ref_date.month == 12:
        year += 1
    elif month == 12 and ref_date.month == 1:
        year -= 1
    return year


def extract_date(text, ref_date):
    s = str(text).strip()
    m_num = DATE_NUM_RE.search(s)
    if m_num:
        day, month, year_str = int(m_num.group(1)), int(m_num.group(2)), m_num.group(3)
        if year_str:
            year = int(year_str)
            if year < 100:
                year += 2000
        else:
            year = resolve_year(month, ref_date)
        try:
            return datetime(year, month, day)
        except ValueError:
            pass

    m_txt = DATE_TEXT_RE.search(s)
    if m_txt:
        day = int(m_txt.group(1))
        month = MONTHS_RU[m_txt.group(2).lower()]
        year = int(m_txt.group(3)) if m_txt.group(3) else resolve_year(month, ref_date)
        try:
            return datetime(year, month, day)
        except ValueError:
            pass

    return None


def fetch_site_data():
    page_html = requests.get(URL, headers=HEADERS, timeout=20).text

    # Тянем телефон администрации с сайта школы
    admin_phone = "+7 (495) 660-33-16"
    phone_match = re.search(
        r"Администрац[^+8]{0,80}((?:\+7|8)[\s\-\(\)]*\d{3}[\s\-\(\)]*\d{3}[\s\-]*\d{2}[\s\-]*\d{2})",
        page_html,
        re.IGNORECASE | re.DOTALL,
    )
    if phone_match:
        admin_phone = re.sub(r"\s+", " ", phone_match.group(1)).strip()

    pos = page_html.upper().find("ПОДНЕВКИ")
    chunk = page_html[pos:] if pos != -1 else page_html
    match = re.search(r'href=["\']([^"\']+\.xlsx?)["\']', chunk, re.IGNORECASE)
    if not match:
        raise RuntimeError("Не нашёл ссылку на Excel после блока ПОДНЕВКИ")

    file_url = urljoin(URL, match.group(1))
    resp = requests.get(file_url, headers=HEADERS, timeout=20)
    resp.raise_for_status()
    return resp.content, admin_phone


def parse_time(date_obj, time_val):
    raw = str(time_val).strip().replace(":", ".")
    parts = [p.strip() for p in raw.split("-")]
    h1, m1 = map(int, parts[0].split("."))
    start_dt = datetime(date_obj.year, date_obj.month, date_obj.day, h1, m1, tzinfo=MSK)
    if len(parts) > 1 and "." in parts[1]:
        h2, m2 = map(int, parts[1].split("."))
        end_dt = datetime(date_obj.year, date_obj.month, date_obj.day, h2, m2, tzinfo=MSK)
    else:
        end_dt = start_dt + timedelta(hours=1, minutes=30)
    return start_dt, end_dt


def is_green_fill(cell):
    if cell is None or not cell.fill or cell.fill.fill_type != "solid":
        return False
    fg = cell.fill.fgColor
    if not fg:
        return False
    if fg.type == "theme" and fg.theme == 6:
        return True
    if fg.type == "rgb" and isinstance(fg.rgb, str) and len(fg.rgb) >= 6:
        hex_rgb = fg.rgb[-6:]
        try:
            r, g, b = int(hex_rgb[0:2], 16), int(hex_rgb[2:4], 16), int(hex_rgb[4:6], 16)
            if g > r + 15 and g > b + 15:
                return True
        except ValueError:
            pass
    return False


def normalize_prefix(raw_prefix):
    up = raw_prefix.upper().strip()
    if up in ("PR", "ПР"):
        return "PR"
    return up


def extract_faculty_groups(group_text, green):
    clean = str(group_text or "").strip()
    if not clean or re.match(r"^\d{3,4}", clean):
        return []
    matches = FACULTY_GROUP_RE.findall(clean)
    if not matches:
        return []
    if not green and not FACULTY_GROUP_RE.match(clean):
        return []
    result = []
    for pref, num in matches:
        code = f"{normalize_prefix(pref)}-{int(num)}"
        if code not in result:
            result.append(code)
    return result


def parse_workbook(xlsx_data):
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_data), data_only=True)
    now_msk = datetime.now(MSK)
    lessons = []
    general_events = []
    groups_set = set()

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if ws.sheet_state != "visible":
            continue

        current_date = extract_date(sheet_name, now_msk)
        col_map = {"time": 1, "subject": 2, "teacher": 3, "group": 4, "room": 5}

        for row_cells in ws.iter_rows(values_only=False):
            values = [c.value for c in row_cells]
            if not any(v is not None for v in values):
                continue

            row_strs = [str(v).strip() if v is not None else "" for v in values]
            lower_cells = [s.lower() for s in row_strs]

            if "время" in lower_cells and ("предмет" in lower_cells or "группа" in lower_cells):
                for idx, val in enumerate(lower_cells):
                    if "время" in val:
                        col_map["time"] = idx
                    elif "предмет" in val or "дисциплин" in val:
                        col_map["subject"] = idx
                    elif "преп" in val or "фио" in val:
                        col_map["teacher"] = idx
                    elif "групп" in val:
                        col_map["group"] = idx
                    elif "ауд" in val or "каб" in val:
                        col_map["room"] = idx
                continue

            time_idx = col_map["time"]
            time_candidate = row_strs[time_idx] if time_idx < len(row_strs) else ""
            if "-" not in time_candidate and not re.match(r"^\d{1,2}[:.]\d{2}$", time_candidate):
                for cell_text in row_strs[:6]:
                    if cell_text:
                        found_dt = extract_date(cell_text, current_date or now_msk)
                        if found_dt:
                            current_date = found_dt
                            break

            if not current_date:
                continue

            def get_cell(key):
                idx = col_map[key]
                return row_cells[idx] if idx < len(row_cells) else None

            time_cell = get_cell("time")
            subj_cell = get_cell("subject")
            teach_cell = get_cell("teacher")
            grp_cell = get_cell("group")
            room_cell = get_cell("room")

            time_val = time_cell.value if time_cell else None
            subject = subj_cell.value if subj_cell else None
            teacher = teach_cell.value if teach_cell else None
            group = grp_cell.value if grp_cell else None
            room = room_cell.value if room_cell else None

            if not (time_val and subject):
                continue
            if not re.match(r"^\d{1,2}[:.]\d{2}", str(time_val).strip()):
                continue

            start_dt, end_dt = parse_time(current_date, time_val)
            room_str = str(room).strip() if room is not None else "не указана"
            if room_str.endswith(".0"):
                room_str = room_str[:-2]
            subj_str = str(subject).strip()
            teach_str = str(teacher).strip() if teacher else "не указан"
            grp_raw = str(group).strip() if group is not None else ""

            green = is_green_fill(grp_cell)
            matched_groups = extract_faculty_groups(grp_raw, green)

            if matched_groups:
                for g_code in matched_groups:
                    groups_set.add(g_code)
                    lessons.append({
                        "start_dt": start_dt,
                        "end_dt": end_dt,
                        "date": start_dt.strftime("%Y-%m-%d"),
                        "start": start_dt.strftime("%H:%M"),
                        "end": end_dt.strftime("%H:%M"),
                        "subject": subj_str,
                        "teacher": teach_str,
                        "group": g_code,
                        "group_raw": grp_raw,
                        "room": room_str,
                    })
            else:
                # Проверяем, не общее ли это событие / кастинг ("Движуха")
                low_all = f"{subj_str} {grp_raw}".lower()
                is_workshop = bool(re.match(r"^\d{3,4}", grp_raw))
                if not is_workshop and (not grp_raw or any(k in low_all for k in EVENT_KEYWORDS)):
                    general_events.append({
                        "start_dt": start_dt,
                        "date": start_dt.strftime("%Y-%m-%d"),
                        "start": start_dt.strftime("%H:%M"),
                        "end": end_dt.strftime("%H:%M"),
                        "title": subj_str,
                        "host": teach_str,
                        "target": grp_raw or "Для всех",
                        "room": room_str,
                    })

    lessons.sort(key=lambda e: (e["start_dt"], e["group"]))
    general_events.sort(key=lambda e: e["start_dt"])

    pref_order = {"Р": 1, "Ж": 2, "ЗР": 3, "PR": 4}
    sorted_groups = sorted(
        groups_set,
        key=lambda g: (pref_order.get(g.split("-")[0], 99), int(g.split("-")[1])),
    )
    if "Р-2" not in sorted_groups:
        sorted_groups.insert(0, "Р-2")

    return lessons, general_events, sorted_groups


def esc_ics(text):
    return (
        str(text)
        .replace("\\", "\\\\")
        .replace(";", "\\;")
        .replace(",", "\\,")
        .replace("\n", "\\n")
    )


def build_ics_r2(lessons):
    now_utc = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//Ostankino R-2//Schedule//RU",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        "X-WR-CALNAME:Пары Р-2",
        "X-WR-TIMEZONE:Europe/Moscow",
    ]

    for e in lessons:
        if e["group"] != "Р-2" and not R2_RE.search(e["group_raw"]):
            continue
        is_online = e["room"].lower() == "онлайн"
        summary = f"{e['subject']} (Онлайн)" if is_online else f"{e['subject']} (ауд. {e['room']})"
        location = "Онлайн" if is_online else f"Ауд. {e['room']}"
        desc = f"Преподаватель: {e['teacher']}\nГруппа: {e['group_raw']}\nАудитория: {e['room']}"

        uid_seed = f"{e['start_dt'].isoformat()}|{e['subject']}|{e['room']}".encode("utf-8")
        uid = f"{hashlib.md5(uid_seed).hexdigest()}@ostankino-r2"

        lines.extend([
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{now_utc}",
            f"DTSTART:{e['start_dt'].astimezone(timezone.utc).strftime('%Y%m%dT%H%M%SZ')}",
            f"DTEND:{e['end_dt'].astimezone(timezone.utc).strftime('%Y%m%dT%H%M%SZ')}",
            f"SUMMARY:{esc_ics(summary)}",
            f"LOCATION:{esc_ics(location)}",
            f"DESCRIPTION:{esc_ics(desc)}",
            "END:VEVENT",
        ])

    lines.append("END:VCALENDAR")
    return "\r\n".join(lines) + "\r\n"


def build_json(lessons, general_events, sorted_groups, admin_phone, xlsx_hash):
    clean_lessons = [
        {k: v for k, v in e.items() if k not in ("start_dt", "end_dt")}
        for e in lessons
    ]
    clean_events = [
        {k: v for k, v in e.items() if k != "start_dt"}
        for e in general_events
    ]
    payload = {
        "updated_at": datetime.now(MSK).strftime("%d.%m.%Y %H:%M"),
        "xlsx_hash": xlsx_hash,
        "admin_phone": admin_phone,
        "groups": sorted_groups,
        "lessons": clean_lessons,
        "general_events": clean_events,
    }
    return json.dumps(payload, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    xlsx_bytes, admin_phone = fetch_site_data()
    xlsx_hash = hashlib.sha256(xlsx_bytes).hexdigest()

    # Если запуск по расписанию (не ручной), проверяем: вдруг завтрашний день уже скачан и файл не менялся
    event_name = os.environ.get("GITHUB_EVENT_NAME", "")
    if event_name == "schedule" and os.path.exists("schedule.json"):
        try:
            with open("schedule.json", "r", encoding="utf-8") as f:
                old_data = json.load(f)
            tomorrow_str = (datetime.now(MSK) + timedelta(days=1)).strftime("%Y-%m-%d")
            has_tomorrow = any(l.get("date") == tomorrow_str for l in old_data.get("lessons", []))
            if has_tomorrow and old_data.get("xlsx_hash") == xlsx_hash:
                print("Расписание на завтра уже получено, файл не менялся. Пропускаем.")
                raise SystemExit(0)
        except Exception as exc:
            if isinstance(exc, SystemExit):
                raise

    lessons, general_events, sorted_groups = parse_workbook(xlsx_bytes)

    with open("schedule.ics", "w", encoding="utf-8", newline="") as f:
        f.write(build_ics_r2(lessons))

    with open("schedule.json", "w", encoding="utf-8") as f:
        f.write(build_json(lessons, general_events, sorted_groups, admin_phone, xlsx_hash))
