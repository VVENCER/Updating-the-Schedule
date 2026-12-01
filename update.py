import hashlib
import io
import json
import re
from datetime import datetime, timedelta, timezone
from urllib.parse import urljoin

import openpyxl
import requests

URL = "https://www.shkola-tv.ru/raspisanie/"
MSK = timezone(timedelta(hours=3))
GROUP_RE = re.compile(r"(?<![А-Яа-яA-Za-z0-9-])Р-2(?![0-9])", re.IGNORECASE)
HEADERS = {"User-Agent": "Mozilla/5.0"}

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


def get_xlsx_bytes():
    page_html = requests.get(URL, headers=HEADERS, timeout=20).text
    pos = page_html.upper().find("ПОДНЕВКИ")
    chunk = page_html[pos:] if pos != -1 else page_html
    match = re.search(r'href=["\']([^"\']+\.xlsx?)["\']', chunk, re.IGNORECASE)
    if not match:
        raise RuntimeError("Не нашёл ссылку на Excel после блока ПОДНЕВКИ")
    file_url = urljoin(URL, match.group(1))
    resp = requests.get(file_url, headers=HEADERS, timeout=20)
    resp.raise_for_status()
    return resp.content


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


def esc_ics(text):
    return (
        str(text)
        .replace("\\", "\\\\")
        .replace(";", "\\;")
        .replace(",", "\\,")
        .replace("\n", "\\n")
    )


def parse_events(xlsx_data):
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_data), data_only=True)
    now_msk = datetime.now(MSK)
    events = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if ws.sheet_state != "visible":
            continue

        current_date = extract_date(sheet_name, now_msk)
        col_map = {"time": 1, "subject": 2, "teacher": 3, "group": 4, "room": 5}

        for row in ws.iter_rows(values_only=True):
            if not any(cell is not None for cell in row):
                continue

            row_strs = [str(c).strip() if c is not None else "" for c in row]
            lower_cells = [c.lower() for c in row_strs]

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

            def get_col(key):
                idx = col_map[key]
                return row[idx] if idx < len(row) else None

            time_val = get_col("time")
            subject = get_col("subject")
            teacher = get_col("teacher")
            group = get_col("group")
            room = get_col("room")

            if not (time_val and subject and group):
                continue
            if not re.match(r"^\d{1,2}[:.]\d{2}", str(time_val).strip()):
                continue
            if not GROUP_RE.search(str(group)):
                continue

            start_dt, end_dt = parse_time(current_date, time_val)
            room_str = str(room).strip() if room is not None else "не указана"
            if room_str.endswith(".0"):
                room_str = room_str[:-2]

            events.append({
                "start_dt": start_dt,
                "end_dt": end_dt,
                "date": start_dt.strftime("%Y-%m-%d"),
                "start": start_dt.strftime("%H:%M"),
                "end": end_dt.strftime("%H:%M"),
                "subject": str(subject).strip(),
                "teacher": str(teacher).strip() if teacher else "не указан",
                "group": str(group).strip(),
                "room": room_str,
            })

    events.sort(key=lambda e: e["start_dt"])
    return events


def build_ics(events):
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

    for e in events:
        is_online = e["room"].lower() == "онлайн"
        summary = f"{e['subject']} (Онлайн)" if is_online else f"{e['subject']} (ауд. {e['room']})"
        location = "Онлайн" if is_online else f"Ауд. {e['room']}"
        desc = f"Преподаватель: {e['teacher']}\nГруппа: {e['group']}\nАудитория: {e['room']}"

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


def build_json(events):
    clean_events = [
        {k: v for k, v in e.items() if k not in ("start_dt", "end_dt")}
        for e in events
    ]
    payload = {
        "updated_at": datetime.now(MSK).strftime("%d.%m.%Y %H:%M"),
        "events": clean_events,
    }
    return json.dumps(payload, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    events = parse_events(get_xlsx_bytes())
    with open("schedule.ics", "w", encoding="utf-8", newline="") as f:
        f.write(build_ics(events))
    with open("schedule.json", "w", encoding="utf-8") as f:
        f.write(build_json(events))
