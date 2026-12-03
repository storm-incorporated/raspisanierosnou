import json
import os
import re
from datetime import datetime
import openpyxl
from playwright.sync_api import sync_playwright

SHARE_URL = (
    "https://rosnou-my.sharepoint.com/:f:/g/personal/atanasovgv_stud_rosnou_ru/"
    "EsEHNLd9Y6dGkjLagsRHNSoBk30PHcTblgpg2tr7qwROgw?e=35YrTU"
)
DOWNLOAD_URL = (
    "https://rosnou-my.sharepoint.com/personal/atanasovgv_stud_rosnou_ru/"
    "_layouts/15/download.aspx?UniqueId=98EB85A4-059F-477C-8092-C0933D51B6C7"
)
LOCAL_FILE = "schedule.xlsx"
FALLBACK_FILE = "417-1,417-2.xlsx"
JSON_FILE = "schedule.json"

GREEN_LOCATION = "Авиамоторная, д.55, к.31"
WHITE_LOCATION = "ул. Радио"

MONTHS = {
    "СЕНТЯБР": 9, "ОКТЯБР": 10, "НОЯБР": 11, "ДЕКАБР": 12,
    "ЯНВАР": 1, "ФЕВРАЛ": 2, "МАРТ": 3, "АПРЕЛ": 4, "МАЙ": 5, "ИЮН": 6
}
DAYS = ["ПОНЕДЕЛЬНИК", "ВТОРНИК", "СРЕДА", "ЧЕТВЕРГ", "ПЯТНИЦА", "СУББОТА"]


def download_excel():
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            context = browser.new_context()
            page = context.new_page()
            page.goto(SHARE_URL, wait_until="networkidle", timeout=60000)
            page.wait_for_timeout(3000)
            resp = context.request.get(DOWNLOAD_URL, timeout=60000)
            data = resp.body()
            browser.close()

        if data[:2] == b"PK":
            with open(LOCAL_FILE, "wb") as f:
                f.write(data)
            return LOCAL_FILE
    except Exception as e:
        print("Автоскачивание не прошло:", e)

    if os.path.exists(FALLBACK_FILE):
        print("Использую локальный файл:", FALLBACK_FILE)
        return FALLBACK_FILE
    raise RuntimeError("Не удалось ни скачать .xlsx, ни найти локальный файл")


def get_merged_value(ws, r, c):
    val = ws.cell(r, c).value
    if val is not None:
        return str(val).strip()
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= r <= rng.max_row and rng.min_col <= c <= rng.max_col:
            v = ws.cell(rng.min_row, rng.min_col).value
            return str(v).strip() if v is not None else ""
    return ""


def start_minutes(time_str):
    m = re.search(r"(\d{1,2})[.:](\d{2})", time_str or "")
    if m:
        return int(m.group(1)) * 60 + int(m.group(2))
    return 9999


def is_green_cell(cell):
    fill = getattr(cell, "fill", None)
    if not fill or fill.fill_type != "solid":
        return False
    fg = fill.fgColor
    if not fg:
        return False

    if fg.type == "rgb" and fg.rgb:
        rgb = fg.rgb.upper()
        if len(rgb) == 8:
            rgb = rgb[2:]
        if rgb in ("FFFFFF", "000000", ""):
            return False
        r_ch = int(rgb[0:2], 16)
        g_ch = int(rgb[2:4], 16)
        b_ch = int(rgb[4:6], 16)
        return g_ch > r_ch + 20 and g_ch > b_ch + 15

    if fg.type == "theme":
        return fg.theme in (5, 6)

    return False


def parse_excel(excel_path):
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active

    month_row = None
    first_header_month = 9
    for r in range(1, 20):
        found = []
        for c in range(3, ws.max_column + 1):
            val = get_merged_value(ws, r, c).upper()
            for m_key, m_num in MONTHS.items():
                if m_key in val:
                    found.append((c, m_num))
        if found:
            month_row = r
            first_header_month = found[0][1]
            break

    start_year = 2026
    for r in range(1, 12):
        for c in range(1, 6):
            val = str(ws.cell(r, c).value or "")
            ym = re.search(r"(20\d{2})\s*[-/]\s*(20\d{2})", val)
            if ym:
                start_year = int(ym.group(1)) if first_header_month >= 8 else int(ym.group(2))
                break

    current_day = ""
    col_dates = {}
    blocks = []
    cur_block = None

    for r in range((month_row or 1) + 1, ws.max_row + 1):
        col_a = str(ws.cell(r, 1).value or "").strip()
        col_b = str(ws.cell(r, 2).value or "").strip()
        col_b_up = col_b.upper()

        if col_b_up in DAYS:
            current_day = col_b_up.capitalize()
            col_dates = {}
            cur_m = first_header_month
            cur_y = start_year
            prev_day = None
            first_col_seen = False

            for c in range(3, ws.max_column + 1):
                raw_d = ws.cell(r, c).value
                if raw_d is not None and str(raw_d).strip().isdigit():
                    day_num = int(str(raw_d).strip())
                    if not first_col_seen:
                        first_col_seen = True
                        if day_num > 25 and cur_m == 9:
                            cur_m = 8
                    else:
                        if prev_day is not None and day_num < prev_day:
                            cur_m += 1
                            if cur_m > 12:
                                cur_m = 1
                                cur_y += 1
                    prev_day = day_num
                    col_dates[c] = f"{day_num:02d}.{cur_m:02d}.{cur_y}"
            cur_block = None
            continue

        if not current_day or not col_dates:
            continue

        if col_a and re.search(r"\d", col_a) and col_b:
            cur_block = {
                "day": current_day,
                "dates": dict(col_dates),
                "time": col_a.replace("\n", " "),
                "subject": col_b.replace("\n", " "),
                "teacher": "",
                "location": "",
                "rows": [r],
            }
            blocks.append(cur_block)
        elif cur_block is not None:
            if col_a.lower() == "поток":
                continue
            if col_b:
                low_b = col_b.lower()
                is_teacher = any(t in low_b for t in ["доц.", "проф.", "преп.", "ст.преп", "асс."])
                is_loc = (not is_teacher) and any(k in low_b for k in ["авиамоторная", "радио", "ул.", "д.", "корп", "ауд"])
                if is_loc:
                    cur_block["location"] = col_b.replace("\n", " ")
                elif not cur_block["teacher"]:
                    cur_block["teacher"] = col_b.replace("\n", " ")
            cur_block["rows"].append(r)

    events = []
    for blk in blocks:
        for r in blk["rows"]:
            col_b_low = str(ws.cell(r, 2).value or "").strip().lower()
            is_loc_row = any(k in col_b_low for k in ["авиамоторная", "радио", "ул.", "д."])
            for c, date_str in blk["dates"].items():
                cell_obj = ws.cell(r, c)
                cell_raw = cell_obj.value
                if cell_raw is None or not str(cell_raw).strip():
                    continue
                text = " ".join(str(cell_raw).split())
                low = text.lower()
                if is_loc_row and re.fullmatch(r"\d+\s*ч\.?", low):
                    continue

                if re.search(r"(?:с|c|пз|зач|экз|лр)\s*1\b", low):
                    group = "417-1"
                elif re.search(r"(?:с|c|пз|зач|экз|лр)\s*2\b", low):
                    group = "417-2"
                else:
                    group = "all"

                is_zachet = any(k in low for k in ["зач", "экз", "диф"])
                base_loc = blk["location"] if blk["location"] else GREEN_LOCATION
                cell_loc = base_loc if is_green_cell(cell_obj) else WHITE_LOCATION

                subj_full = blk["subject"]
                if blk["teacher"]:
                    subj_full += f" ({blk['teacher']})"
                if cell_loc:
                    subj_full += f" • {cell_loc}"

                cell_time_match = re.search(r"(\d{1,2}\.\d{2})", text)
                sort_t = cell_time_match.group(1) if cell_time_match else blk["time"]

                events.append({
                    "date": date_str,
                    "weekday": blk["day"],
                    "time": blk["time"],
                    "subject": subj_full,
                    "type": text,
                    "group": group,
                    "is_zachet": is_zachet,
                    "_sort_min": start_minutes(sort_t),
                })

    events.sort(key=lambda ev: (datetime.strptime(ev["date"], "%d.%m.%Y"), ev["_sort_min"]))
    for ev in events:
        ev.pop("_sort_min", None)

    zachety = [e for e in events if e["is_zachet"]]
    result = {
        "updated_at": datetime.now().strftime("%d.%m.%Y %H:%M"),
        "zachety": zachety,
        "events": events,
    }
    with open(JSON_FILE, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f"Готово! Пар: {len(events)}, зачётов: {len(zachety)}")


if __name__ == "__main__":
    path = download_excel()
    parse_excel(path)
