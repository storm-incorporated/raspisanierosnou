import json
import re
from datetime import datetime
import requests
import openpyxl

EXCEL_URL = (
    "https://rosnou-my.sharepoint.com/personal/atanasovgv_stud_rosnou_ru/"
    "_layouts/15/download.aspx?UniqueId=98EB85A4-059F-477C-8092-C0933D51B6C7"
)
LOCAL_FILE = "schedule.xlsx"
JSON_FILE = "schedule.json"

MONTHS = {
    "СЕНТЯБР": 9, "ОКТЯБР": 10, "НОЯБР": 11, "ДЕКАБР": 12,
    "ЯНВАР": 1, "ФЕВРАЛ": 2, "МАРТ": 3, "АПРЕЛ": 4, "МАЙ": 5, "ИЮН": 6
}
DAYS = ["ПОНЕДЕЛЬНИК", "ВТОРНИК", "СРЕДА", "ЧЕТВЕРГ", "ПЯТНИЦА", "СУББОТА"]


def download_excel():
    r = requests.get(EXCEL_URL, headers={"User-Agent": "Mozilla/5.0"}, timeout=30)
    r.raise_for_status()
    if b"PK" not in r.content[:4]:
        raise RuntimeError("SharePoint вернул HTML вместо .xlsx")
    with open(LOCAL_FILE, "wb") as f:
        f.write(r.content)


def get_merged_value(ws, r, c):
    val = ws.cell(r, c).value
    if val is not None:
        return str(val).strip()
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= r <= rng.max_row and rng.min_col <= c <= rng.max_col:
            v = ws.cell(rng.min_row, rng.min_col).value
            return str(v).strip() if v is not None else ""
    return ""


def parse_excel():
    wb = openpyxl.load_workbook(LOCAL_FILE, data_only=True)
    ws = wb.active

    # 1. Находим строку с месяцами и строим карту колонка -> месяц
    month_row = None
    col_month = {}
    for r in range(1, 20):
        for c in range(3, ws.max_column + 1):
            val = get_merged_value(ws, r, c).upper()
            for m_key, m_num in MONTHS.items():
                if m_key in val:
                    month_row = r
                    col_month[c] = m_num
        if month_row:
            break

    # 2. Идём по строкам: ловим дни недели, предметы и события в сетке
    current_day = ""
    col_dates = {}
    events = []

    for r in range((month_row or 1) + 1, ws.max_row + 1):
        col_b = get_merged_value(ws, r, 2).upper()

        # Строка с днём недели и числами месяца
        if any(d == col_b for d in DAYS):
            current_day = col_b.capitalize()
            col_dates = {}
            for c in range(3, ws.max_column + 1):
                raw_d = ws.cell(r, c).value
                if raw_d is not None and str(raw_d).strip().isdigit():
                    day_num = int(str(raw_d).strip())
                    m_num = col_month.get(c, 9)
                    if m_num == 9 and day_num > 25 and c <= 4:
                        m_num = 8
                    year = 2026 if m_num >= 8 else 2027
                    col_dates[c] = f"{day_num:02d}.{m_num:02d}.{year}"
            continue

        if not current_day or not col_dates:
            continue

        time_val = get_merged_value(ws, r, 1).replace("\n", " ")
        subj_val = get_merged_value(ws, r, 2).replace("\n", " ")
        if not subj_val:
            continue

        for c, date_str in col_dates.items():
            cell_raw = ws.cell(r, c).value
            if cell_raw is None or not str(cell_raw).strip():
                continue
            text = " ".join(str(cell_raw).split())
            low = text.lower()

            # Определяем группу (417-1, 417-2 или обе)
            if re.search(r"(?:с|пз|зач|экз)\s*1\b", low):
                group = "417-1"
            elif re.search(r"(?:с|пз|зач|экз)\s*2\b", low):
                group = "417-2"
            else:
                group = "all"

            is_zachet = any(k in low for k in ["зач", "экз", "диф"])
            events.append({
                "date": date_str,
                "weekday": current_day,
                "time": time_val,
                "subject": subj_val,
                "type": text,
                "group": group,
                "is_zachet": is_zachet,
            })

    # Сортируем по дате
    def sort_key(ev):
        return datetime.strptime(ev["date"], "%d.%m.%Y")

    events.sort(key=sort_key)
    zachety = [e for e in events if e["is_zachet"]]

    result = {
        "updated_at": datetime.now().strftime("%d.%m.%Y %H:%M"),
        "zachety": zachety,
        "events": events,
    }
    with open(JSON_FILE, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f"Готово! Всего пар: {len(events)}, зачётов: {len(zachety)}")


if __name__ == "__main__":
    download_excel()
    parse_excel()
