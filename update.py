import hashlib
import io
import json
import os
import re
import sys
from datetime import date, datetime, timedelta, timezone
from urllib.parse import urljoin

import openpyxl
import requests
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

URL = "https://www.shkola-tv.ru/raspisanie/"
MSK = timezone(timedelta(hours=3))
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.8",
}

FACULTY_GROUP_RE = re.compile(r"(?<![А-Яа-яA-Za-z0-9-])(Р|Ж|ЗР|PR|ПР)\s*-\s*(\d+)", re.IGNORECASE)
R2_RE = re.compile(r"(?<![А-Яа-яA-Za-z0-9-])Р-2(?![0-9])", re.IGNORECASE)

MONTHS_RU = {
    "января": 1, "февраля": 2, "марта": 3, "апреля": 4,
    "мая": 5, "июня": 6, "июля": 7, "августа": 8,
    "сентября": 9, "октября": 10, "ноября": 11, "декабря": 12,
}

DATE_ISO_RE = re.compile(r"\b(\d{4})-(\d{2})-(\d{2})\b")
DATE_NUM_RE = re.compile(r"\b(\d{1,2})\.(\d{1,2})(?:\.(\d{2,4}))?\b")
DATE_TEXT_RE = re.compile(
    r"\b(\d{1,2})\s+(января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря)(?:\s+(\d{4}))?\b",
    re.IGNORECASE,
)

EVENT_KEYWORDS = (
    "все", "школа", "кастинг", "мастер-класс", "мастер класс",
    "открыт", "мероприят", "встреча", "практикум", "съёмк", "съемк", "питчинг", "показ"
)

PENDING_NOTIFY_FILE = "pending_notify.json"
TEMPLATE_FILE = "weekly_template.json"


def resolve_year(month, ref_date):
    year = ref_date.year
    if month == 1 and ref_date.month == 12:
        year += 1
    elif month == 12 and ref_date.month == 1:
        year -= 1
    return year


def extract_date(val, ref_date):
    if isinstance(val, datetime):
        return datetime(val.year, val.month, val.day)
    if isinstance(val, date):
        return datetime(val.year, val.month, val.day)

    s = str(val).strip()
    if not s:
        return None

    m_iso = DATE_ISO_RE.search(s)
    if m_iso:
        try:
            return datetime(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))
        except ValueError:
            pass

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
    page_resp = requests.get(URL, headers=HEADERS, timeout=25, verify=False)
    page_resp.raise_for_status()
    page_html = page_resp.text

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
    match = re.search(r'href=["\']([^"\']+\.xlsx?(?:\?[^"\']*)?)["\']', chunk, re.IGNORECASE)
    if not match:
        match = re.search(r'href=["\']([^"\']+\.xlsx?(?:\?[^"\']*)?)["\']', page_html, re.IGNORECASE)
    if not match:
        raise RuntimeError("Не нашёл ссылку на Excel на странице расписания")

    file_url = urljoin(URL, match.group(1))
    print(f"Скачиваю файл: {file_url}")
    resp = requests.get(file_url, headers=HEADERS, timeout=25, verify=False)
    resp.raise_for_status()
    return resp.content, admin_phone


def normalize_dashes(text):
    return str(text).replace("–", "-").replace("—", "-").replace("−", "-")


def parse_time(date_obj, time_val):
    raw = normalize_dashes(time_val).strip().replace(":", ".")
    parts = [p.strip() for p in raw.split("-") if p.strip()]
    h1, m1 = map(int, parts[0].split(".")[:2])
    start_dt = datetime(date_obj.year, date_obj.month, date_obj.day, h1, m1, tzinfo=MSK)
    if len(parts) > 1 and "." in parts[1]:
        h2, m2 = map(int, parts[1].split(".")[:2])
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

            if any("время" in c for c in lower_cells) and any(
                ("предмет" in c or "дисциплин" in c or "групп" in c) for c in lower_cells
            ):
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
            time_candidate = normalize_dashes(row_strs[time_idx]) if time_idx < len(row_strs) else ""
            is_time_row = bool(re.match(r"^\d{1,2}[:.]\d{2}", time_candidate))

            if not is_time_row:
                for raw_val in values[:7]:
                    if raw_val is not None:
                        found_dt = extract_date(raw_val, current_date or now_msk)
                        if found_dt:
                            current_date = found_dt
                            break

            if not current_date or not is_time_row:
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

            try:
                start_dt, end_dt = parse_time(current_date, time_val)
            except Exception:
                continue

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


def load_weekly_template():
    if os.path.exists(TEMPLATE_FILE):
        try:
            with open(TEMPLATE_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
        except Exception:
            pass
    return {}


def update_weekly_template(template, clean_lessons):
    by_group_date = {}
    for l in clean_lessons:
        key = (l["group"], l["date"])
        by_group_date.setdefault(key, []).append({
            "start": l["start"],
            "end": l["end"],
            "subject": l["subject"],
            "teacher": l["teacher"],
            "room": l["room"],
            "group_raw": l.get("group_raw", l["group"]),
        })

    for (grp, date_str) in sorted(by_group_date.keys(), key=lambda x: x[1]):
        dt = datetime.strptime(date_str, "%Y-%m-%d")
        wd = str(dt.weekday())  # 0=Пн .. 6=Вс
        template.setdefault(grp, {})[wd] = by_group_date[(grp, date_str)]

    return template


def fmt_short_date(date_str):
    parts = date_str.split("-")
    if len(parts) == 3:
        return f"{parts[2]}.{parts[1]}"
    return date_str


def compute_changes(old_lessons, new_lessons, today_str):
    def group_map(lst):
        res = {}
        for l in lst:
            if l.get("date", "") < today_str:
                continue
            g = l.get("group")
            d = l.get("date")
            if not g or not d:
                continue
            res.setdefault(g, {}).setdefault(d, []).append(l)
        return res

    old_m = group_map(old_lessons or [])
    new_m = group_map(new_lessons or [])
    changes = {}

    for grp in sorted(set(old_m.keys()) | set(new_m.keys())):
        g_old = old_m.get(grp, {})
        g_new = new_m.get(grp, {})
        lines = []

        for d in sorted(set(g_old.keys()) | set(g_new.keys())):
            o_list = g_old.get(d, [])
            n_list = g_new.get(d, [])
            sd = fmt_short_date(d)

            if not o_list and n_list:
                lines.append(f"🆕 Появилось утверждённое расписание на <b>{sd}</b> (пар: {len(n_list)})")
            elif o_list and not n_list:
                lines.append(f"❌ Убрали пары на <b>{sd}</b>")
            else:
                o_sig = [(x["start"], x["end"], x["subject"], x["room"]) for x in o_list]
                n_sig = [(x["start"], x["end"], x["subject"], x["room"]) for x in n_list]
                if o_sig != n_sig:
                    lines.append(f"🔄 Обновились пары на <b>{sd}</b> (проверь время и аудитории)")

        if lines:
            changes[grp] = lines

    return changes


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


def send_pending_notify():
    if not os.path.exists(PENDING_NOTIFY_FILE):
        print("Нет новых изменений для рассылки.")
        return
    webhook_url = os.environ.get("NOTIFY_WEBHOOK_URL", "").strip()
    secret = os.environ.get("NOTIFY_SECRET", "").strip()
    if not webhook_url or not secret:
        print("NOTIFY_WEBHOOK_URL или NOTIFY_SECRET не заданы — авто-рассылка пропущена.")
        return
    try:
        with open(PENDING_NOTIFY_FILE, "r", encoding="utf-8") as f:
            payload = json.load(f)
        resp = requests.post(
            webhook_url,
            json=payload,
            headers={"X-Notify-Secret": secret, "Content-Type": "application/json"},
            timeout=25,
        )
        print(f"Ответ /notify: {resp.status_code} {resp.text[:200]}")
    except Exception as e:
        print(f"Ошибка отправки /notify: {e}")


def main():
    if "--send-notify" in sys.argv:
        send_pending_notify()
        return

    xlsx_bytes, admin_phone = fetch_site_data()
    xlsx_hash = hashlib.sha256(xlsx_bytes).hexdigest()
    now_msk = datetime.now(MSK)
    today_str = now_msk.strftime("%Y-%m-%d")

    old_data = {}
    if os.path.exists("schedule.json"):
        try:
            with open("schedule.json", "r", encoding="utf-8") as f:
                old_data = json.load(f)
        except Exception:
            old_data = {}

    event_name = os.environ.get("GITHUB_EVENT_NAME", "")
    if (
        event_name == "schedule"
        and old_data.get("xlsx_hash") == xlsx_hash
        and old_data.get("schema_version") == 2
    ):
        print("Файл на сайте не изменился с последней проверки. Завершаем.")
        return

    lessons, general_events, sorted_groups = parse_workbook(xlsx_bytes)
    clean_lessons = [
        {k: v for k, v in e.items() if k not in ("start_dt", "end_dt")}
        for e in lessons
    ]
    clean_events = [
        {k: v for k, v in e.items() if k != "start_dt"}
        for e in general_events
    ]

    template = load_weekly_template()
    template = update_weekly_template(template, clean_lessons)

    confirmed_dates = sorted({l["date"] for l in clean_lessons})
    updated_at = now_msk.strftime("%d.%m.%Y %H:%M")

    changes = compute_changes(old_data.get("lessons", []), clean_lessons, today_str) if old_data else {}

    payload = {
        "schema_version": 2,
        "updated_at": updated_at,
        "xlsx_hash": xlsx_hash,
        "admin_phone": admin_phone,
        "groups": sorted_groups,
        "confirmed_dates": confirmed_dates,
        "lessons": clean_lessons,
        "general_events": clean_events,
        "weekly_template": template,
    }

    with open("schedule.ics", "w", encoding="utf-8", newline="") as f:
        f.write(build_ics_r2(lessons))

    with open(TEMPLATE_FILE, "w", encoding="utf-8") as f:
        json.dump(template, f, ensure_ascii=False, indent=2)

    with open("schedule.json", "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    if changes:
        with open(PENDING_NOTIFY_FILE, "w", encoding="utf-8") as f:
            json.dump({"updated_at": updated_at, "changes": changes}, f, ensure_ascii=False)
        print(f"Обнаружены изменения для групп: {list(changes.keys())}")
    elif os.path.exists(PENDING_NOTIFY_FILE):
        os.remove(PENDING_NOTIFY_FILE)

    print(f"Готово! Пар: {len(clean_lessons)}, событий: {len(clean_events)}, групп: {sorted_groups}")


if __name__ == "__main__":
    main()
