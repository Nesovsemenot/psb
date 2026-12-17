#!/usr/bin/env python3
"""
ym_seo_weekly.py — выгрузка SEO-визитов из Яндекс.Метрики по psbank.ru.

Один режим: полный backfill от --start (по умолч. 01.06.2026) до последнего
закрытого воскресенья, с полной перезаписью xlsx и Google Sheet. Метрика —
единственный источник правды; URL каждую неделю берутся заново, проблемы
сверки/сдвига строк не существует.

Запуск:
    python3 ym_seo_weekly.py                       # c дефолтной датой старта
    python3 ym_seo_weekly.py --start 2026-01-01    # с другой датой
    python3 ym_seo_weekly.py --no-gsheet           # только xlsx, без заливки

ВХОД / ВЫХОД:
  xlsx:            ~/Job/PSB/Site/ym_seo_weekly.xlsx
  Google Sheets:   ID в константе GSHEET_ID

15 листов: org/yan/goo/бренд/не-бренд × уровень1/уровень2/страницы входа.
Бренд/не-бренд — только по Яндексу (Google не отдаёт поисковые фразы).
Время прогона: ~8 мин на ~28 недель, линейно растёт со временем.
"""

import argparse
import json
import os
import re
import subprocess
import sys
import time
from datetime import date, timedelta
from pathlib import Path
from urllib.parse import quote

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ================================================================
# КОНФИГ
# ================================================================
# OAuth-токен Яндекс.Метрики. НЕ КОММИТИТСЯ в репозиторий.
# Читается из env METRIKA_TOKEN или из файла ~/.config/psb_seo_weekly/metrika_token.txt.
def _load_token():
    t = os.environ.get("METRIKA_TOKEN", "").strip()
    if t:
        return t
    f = Path.home() / ".config" / "psb_seo_weekly" / "metrika_token.txt"
    if f.exists():
        return f.read_text().strip()
    sys.exit(
        "ERROR: нет токена Метрики.\n"
        "Положи его сюда:  ~/.config/psb_seo_weekly/metrika_token.txt\n"
        "или задай env:   export METRIKA_TOKEN='y0__...'"
    )

COUNTER_ID = 18882175
DOMAIN = "www.psbank.ru"
API = "https://api-metrika.yandex.net/stat/v1/data"
ACCURACY = 1
ATTRIBUTION = "CROSS_DEVICE_LAST_SIGNIFICANT"  # «Последний значимый переход», как в UI
LANG = "ru"

BRAND_TERMS = ["псб", "psb"]  # contains; покрывает псбанк/psbank

# Путь к xlsx-архиву (один файл, перезаписывается при --refresh-weeks)
OUT_DIR = Path.home() / "Job" / "PSB" / "Site"
XLSX_PATH = OUT_DIR / "ym_seo_weekly.xlsx"

# Google Sheets — ID копии шаблона Марии
GSHEET_ID = "17_vYRTEOOHzG0ku8mHAXcGjNm7NJgRhTh1i0K3a6D2U"

# OAuth credentials для gspread (заполняется при первом запуске)
GSHEET_CREDS_DIR = Path.home() / ".config" / "psb_seo_weekly"
GSHEET_CREDS_JSON = GSHEET_CREDS_DIR / "oauth_credentials.json"
GSHEET_TOKEN_JSON = GSHEET_CREDS_DIR / "oauth_token.json"

PAUSE_MS = 150

# ================================================================
# ДАТЫ
# ================================================================
def to_monday(d: date) -> date:
    return d - timedelta(days=d.weekday())

def last_closed_sunday(today: date) -> date:
    off = today.weekday() + 1
    if off > 7:
        off -= 7
    return today - timedelta(days=off)

def weeks_range(start: date, end_sunday: date):
    mon = to_monday(start)
    out = []
    while mon + timedelta(days=6) <= end_sunday:
        out.append((mon, mon + timedelta(days=6)))
        mon += timedelta(days=7)
    return out

def week_label(mon: date) -> str:
    return mon.strftime("%d.%m.%Y")

# ================================================================
# METRIKA API
# ================================================================
SAFE_CHARS = ":,.()=!~'"

def metrika_request(token, params, retries=3):
    qs = "&".join(f"{k}={quote(str(v), safe=SAFE_CHARS)}" for k, v in params.items())
    url = f"{API}?{qs}"
    cmd = ["curl", "-s", "--max-time", "120",
           "-H", f"Authorization: OAuth {token}", url]
    last_err = None
    for attempt in range(1, retries + 1):
        try:
            r = subprocess.run(cmd, capture_output=True, text=True)
            if r.returncode != 0:
                raise RuntimeError(f"curl rc={r.returncode}: {r.stderr.strip()}")
            if not r.stdout.strip():
                raise RuntimeError("empty response")
            try:
                data = json.loads(r.stdout)
            except json.JSONDecodeError:
                raise RuntimeError(f"bad JSON: {r.stdout[:200]!r}")
            if "errors" in data:
                raise RuntimeError(f"API: {json.dumps(data['errors'], ensure_ascii=False)}")
            return data
        except Exception as e:
            last_err = e
            if attempt < retries:
                s = 2 ** attempt
                print(f"    [retry {attempt}/{retries - 1}] {e} → {s}s", file=sys.stderr)
                time.sleep(s)
    raise RuntimeError(f"after {retries}x: {last_err}")

def fetch_all(token, params):
    limit, offset, out = 100000, 1, []
    while True:
        p = {**params, "limit": limit, "offset": offset}
        data = metrika_request(token, p)
        rows = data.get("data", [])
        out.extend(rows)
        total = data.get("total_rows", len(out))
        if offset + len(rows) - 1 >= total or not rows:
            break
        offset += len(rows)
        time.sleep(PAUSE_MS / 1000)
    return out

# ================================================================
# ФИЛЬТРЫ И ИСТОЧНИКИ
# ================================================================
# ВАЖНО: в API Метрики параметр attribution=... НЕ работает на обычных
# дименшнах. Чтобы цифры совпали с UI (который использует «Последний
# значимый переход с кросс-девайсом»), нужно использовать атрибут-
# специфичные dim-ы: cross_device_last_significantTrafficSource вместо
# trafficSource и т.п. Проверено на счётчике 18882175: совпадение 1-в-1.
CD = "cross_device_last_significant"
TS   = f"ym:s:{CD}TrafficSource"      # источник трафика (organic/direct/ad/...)
SER  = f"ym:s:{CD}SearchEngineRoot"   # поисковик (yandex/google/...)
SPH  = f"ym:s:{CD}SearchPhrase"       # поисковая фраза

ORGANIC = f"{TS}=='organic'"
YAN = f"{ORGANIC} AND {SER}=='yandex'"
GOO = f"{ORGANIC} AND {SER}=='google'"

def brand_part():
    return "(" + " OR ".join(f"{SPH}=@'{t}'" for t in BRAND_TERMS) + ")"

def nonbrand_part():
    return "(" + " AND ".join(f"{SPH}!@'{t}'" for t in BRAND_TERMS) + ")"

SOURCES = [
    ("org",      ORGANIC),
    ("yan",      YAN),
    ("goo",      GOO),
    ("бренд",    f"{YAN} AND {brand_part()}"),
    ("не-бренд", f"{YAN} AND {nonbrand_part()}"),
]

LEVELS = [
    ("уровень 1",      "lvl1",  "Директории первого уровня"),
    ("уровень 2",      "lvl12", "Директории второго уровня"),
    ("страницы входа", "full",  "url"),
]

SHEET_ORDER = [f"{src} {lvl}" for src, _ in SOURCES for lvl, _, _ in LEVELS]
SHEET_META = {f"{src} {lvl}": (code, col2)
              for src, _ in SOURCES for lvl, code, col2 in LEVELS}

# ================================================================
# НОРМАЛИЗАЦИЯ URL И ДОМЕНОВ
# ================================================================
# Канонизация доменов из данных Метрики в вид, как в шаблоне Марии /
# в настройках «Адрес сайта».  psbank.ru → www.psbank.ru.  Остальное
# оставляем как есть.
DOMAIN_CANON = {
    'psbank.ru': 'www.psbank.ru',
}
# Порядок доменов в итоговой таблице (меньше = выше). Всё, чего нет
# в списке, уходит в конец.
DOMAIN_ORDER = ['www.psbank.ru', 'psb.ru']

def canon_domain(raw: str) -> str:
    d = (raw or '').strip().lower()
    return DOMAIN_CANON.get(d, d)

_URL_RE = re.compile(r'^https?://[^/]+(/.*)?$', re.IGNORECASE)

def extract_path(raw: str) -> str:
    if not raw:
        return "/"
    s = raw.strip()
    m = _URL_RE.match(s)
    if m:
        s = m.group(1) or "/"
    s = re.split(r'[?#]', s, maxsplit=1)[0]
    if not s.startswith("/"):
        s = "/" + s
    return re.sub(r'/+', '/', s)

def path_segs(p): return [x for x in p.split('/') if x]
def k_lvl1(p):
    s = path_segs(p); return s[0] if s else ""
def k_lvl12(p):
    s = path_segs(p)
    if not s: return ""
    if len(s) == 1: return s[0]
    return f"{s[0]}/{s[1]}"
def k_full(p, domain): return f"https://{domain}{p}"

LEVEL_FN = {"lvl1": k_lvl1, "lvl12": k_lvl12, "full": k_full}

# ================================================================
# ВЫГРУЗКА ОДНОГО ИСТОЧНИКА ЗА НЕДЕЛЮ
# ================================================================
# Ключ строки в aggregate — кортеж (domain, key).
# Domain берётся из данных и канонизируется (psbank.ru -> www.psbank.ru).
def fetch_source_week(token, src_filter, mon: date, sun: date):
    params = {
        "ids": COUNTER_ID,
        "metrics": "ym:s:visits",
        "dimensions": "ym:s:startURLDomain,ym:s:startURLPath",
        "filters": src_filter,
        "date1": mon.isoformat(),
        "date2": sun.isoformat(),
        "accuracy": ACCURACY,
        "attribution": ATTRIBUTION,
        "lang": LANG,
    }
    rows = fetch_all(token, params)
    agg = {"lvl1": {}, "lvl12": {}, "full": {}}
    allowed = set(DOMAIN_ORDER)   # только продовые домены
    for r in rows:
        domain = canon_domain(r["dimensions"][0].get("name") or "")
        if domain not in allowed:
            continue   # стейджи/релизы/прочий мусор — выкидываем
        path = extract_path(r["dimensions"][1].get("name") or "")
        v = int(r["metrics"][0] or 0)
        for code, fn in LEVEL_FN.items():
            if code == "full":
                k = fn(path, domain)
            else:
                k = fn(path)
            key = (domain, k)
            agg[code][key] = agg[code].get(key, 0) + v
    return agg, len(rows)

# ================================================================
# СТРУКТУРА ДАННЫХ
#   sheet_data[sheet_name][row_key][week_label] = visits
# ================================================================
def fetch_weeks(token, weeks):
    data = {name: {} for name in SHEET_ORDER}
    total_q = len(SOURCES) * len(weeks)
    done = 0
    t0 = time.time()
    for src_name, src_filter in SOURCES:
        for mon, sun in weeks:
            label = week_label(mon)
            try:
                agg, n = fetch_source_week(token, src_filter, mon, sun)
            except Exception as e:
                done += 1
                print(f"[{done}/{total_q}] {src_name:10s} {label}  ОШИБКА: {e}", file=sys.stderr)
                continue
            for lvl_name, lvl_code, _ in LEVELS:
                sheet = f"{src_name} {lvl_name}"
                for k, v in agg[lvl_code].items():
                    data[sheet].setdefault(k, {})[label] = v
            done += 1
            eta = (time.time() - t0) / done * (total_q - done)
            print(f"[{done}/{total_q}] {src_name:10s} {label}  url_rows={n:5d}  ETA: {int(eta)}s")
            time.sleep(PAUSE_MS / 1000)
    return data

# ================================================================
# ЗАПИСЬ xlsx
# ================================================================
HEADER_FILL = PatternFill("solid", fgColor="A9D08E")
HEADER_FONT = Font(bold=True, color="FFFFFF")

def sorted_week_labels(data):
    labels = set()
    for sheet_rows in data.values():
        for weeks_map in sheet_rows.values():
            labels.update(weeks_map.keys())
    # сортировка по реальной дате из "дд.мм.гггг"
    def key(lab):
        d, m, y = lab.split(".")
        return (int(y), int(m), int(d))
    return sorted(labels, key=key)

def sort_keys(rows, totals):
    """Сортировка (domain, key): сначала по порядку доменов из DOMAIN_ORDER,
    внутри каждого домена — по убыванию суммы визитов."""
    def dom_rank(dom):
        try: return DOMAIN_ORDER.index(dom)
        except ValueError: return 99
    return sorted(rows.keys(), key=lambda k: (dom_rank(k[0]), -totals.get(k, 0)))

def build_xlsx(data, out_path: Path):
    wb = Workbook()
    wb.remove(wb.active)
    labels = sorted_week_labels(data)
    for name in SHEET_ORDER:
        lvl_code, col2 = SHEET_META[name]
        ws = wb.create_sheet(title=name[:31])
        headers = ["domain", col2] + labels
        for ci, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=ci, value=h)
            c.fill = HEADER_FILL; c.font = HEADER_FONT
            c.alignment = Alignment(horizontal="center")
        rows = data.get(name, {})
        totals = {k: sum(v.values()) for k, v in rows.items()}
        keys = sort_keys(rows, totals)
        for ri, (dom, k) in enumerate(keys, 2):
            ws.cell(row=ri, column=1, value=dom)
            ws.cell(row=ri, column=2, value=k)
            wmap = rows[(dom, k)]
            for ci, lab in enumerate(labels, 3):
                v = wmap.get(lab)
                if v:
                    ws.cell(row=ri, column=ci, value=v)
        ws.column_dimensions["A"].width = 18
        ws.column_dimensions["B"].width = 55 if lvl_code == "full" else 35
        for ci in range(3, 3 + len(labels)):
            ws.column_dimensions[get_column_letter(ci)].width = 12
        ws.freeze_panes = "C2"

    meta = wb.create_sheet(title="Параметры")
    for ri, (k, v) in enumerate([
        ("Счётчик", COUNTER_ID),
        ("Домен", DOMAIN),
        ("Недель", len(labels)),
        ("Период", f"{labels[0]} — {labels[-1]}" if labels else ""),
        ("attribution", ATTRIBUTION),
        ("Бренд-термины", ", ".join(BRAND_TERMS)),
        ("Последнее обновление", date.today().isoformat()),
    ], 1):
        meta.cell(row=ri, column=1, value=k).font = Font(bold=True)
        meta.cell(row=ri, column=2, value=str(v))
    meta.column_dimensions["A"].width = 25
    meta.column_dimensions["B"].width = 50
    wb.save(out_path)

# ================================================================
# GOOGLE SHEETS PUSH (через gspread + OAuth)
# ================================================================
def get_gspread_client():
    """OAuth-клиент gspread. Первый запуск — открывает браузер для авторизации."""
    try:
        import gspread
        from google.oauth2.credentials import Credentials
        from google_auth_oauthlib.flow import InstalledAppFlow
        from google.auth.transport.requests import Request
    except ImportError:
        sys.exit("Установите: pip3 install --break-system-packages gspread google-auth-oauthlib")

    if not GSHEET_CREDS_JSON.exists():
        sys.exit(f"""
Нужен OAuth client_secret.json:
  1. https://console.cloud.google.com/apis/credentials
  2. Create Credentials → OAuth client ID → Desktop app
  3. Скачай JSON и положи сюда: {GSHEET_CREDS_JSON}
  4. Включи Google Sheets API: https://console.cloud.google.com/apis/library/sheets.googleapis.com
""")
    GSHEET_CREDS_DIR.mkdir(parents=True, exist_ok=True)
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    creds = None
    if GSHEET_TOKEN_JSON.exists():
        creds = Credentials.from_authorized_user_file(str(GSHEET_TOKEN_JSON), scopes)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(str(GSHEET_CREDS_JSON), scopes)
            creds = flow.run_local_server(port=0)
        GSHEET_TOKEN_JSON.write_text(creds.to_json())
    return gspread.authorize(creds)

def push_to_gsheet(sheet_id, data):
    """Полная перезапись всех 15 листов в Google Sheets."""
    import gspread
    gc = get_gspread_client()
    ss = gc.open_by_key(sheet_id)
    labels = sorted_week_labels(data)
    print(f"\n→ Google Sheets: {ss.title}  (недель к заливке: {len(labels)})")

    # Метаданные: ID листов + существующие banded ranges (чтобы их удалить).
    meta = ss.fetch_sheet_metadata()
    sheet_info = {}  # name → (sheetId, [bandedRangeId,...])
    for s in meta.get("sheets", []):
        p = s["properties"]
        sheet_info[p["title"]] = (p["sheetId"],
                                   [b["bandedRangeId"] for b in s.get("bandedRanges", [])])

    HEADER_GREEN = {"red": 0.663, "green": 0.816, "blue": 0.557}   # #A9D08E
    LIGHT_GREEN  = {"red": 0.922, "green": 0.969, "blue": 0.902}  # #EBF7E6
    WHITE        = {"red": 1.0, "green": 1.0, "blue": 1.0}

    fmt_requests = []

    for name in SHEET_ORDER:
        lvl_code, col2 = SHEET_META[name]
        try:
            ws = ss.worksheet(name)
            ws.clear()
        except gspread.WorksheetNotFound:
            ws = ss.add_worksheet(title=name, rows=1000, cols=max(10, 2 + len(labels) + 5))
            sheet_info[name] = (ws.id, [])
        sid = sheet_info[name][0]

        rows = data.get(name, {})
        totals = {k: sum(v.values()) for k, v in rows.items()}
        keys = sort_keys(rows, totals)
        matrix = [["domain", col2] + labels]
        for (dom, k) in keys:
            row = [dom, k]
            wmap = rows[(dom, k)]
            for lab in labels:
                v = wmap.get(lab)
                row.append(v if v else "")
            matrix.append(row)
        needed_cols = len(matrix[0])
        if ws.col_count < needed_cols:
            ws.add_cols(needed_cols - ws.col_count)
        if ws.row_count < len(matrix):
            ws.add_rows(len(matrix) - ws.row_count)
        end_cell = gspread.utils.rowcol_to_a1(len(matrix), needed_cols)
        ws.update(values=matrix, range_name=f"A1:{end_cell}", value_input_option="USER_ENTERED")

        n_rows = len(matrix)

        # 1) Удаляем все существующие banded ranges этого листа
        for brid in sheet_info[name][1]:
            fmt_requests.append({"deleteBanding": {"bandedRangeId": brid}})

        # 2) Заморозка: 1 строка + 2 колонки
        fmt_requests.append({
            "updateSheetProperties": {
                "properties": {"sheetId": sid,
                               "gridProperties": {"frozenRowCount": 1, "frozenColumnCount": 2}},
                "fields": "gridProperties.frozenRowCount,gridProperties.frozenColumnCount"
            }
        })

        # 3) Форматирование шапки: зелёный фон, белый жирный, по центру
        fmt_requests.append({
            "repeatCell": {
                "range": {"sheetId": sid, "startRowIndex": 0, "endRowIndex": 1,
                          "startColumnIndex": 0, "endColumnIndex": needed_cols},
                "cell": {"userEnteredFormat": {
                    "backgroundColor": HEADER_GREEN,
                    "textFormat": {"foregroundColor": WHITE, "bold": True},
                    "horizontalAlignment": "CENTER"}},
                "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)"
            }
        })

        # 4) Зебра для данных (чередование белый / светло-зелёный)
        if n_rows > 1:
            fmt_requests.append({
                "addBanding": {
                    "bandedRange": {
                        "range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": n_rows,
                                  "startColumnIndex": 0, "endColumnIndex": needed_cols},
                        "rowProperties": {
                            "firstBandColorStyle":  {"rgbColor": WHITE},
                            "secondBandColorStyle": {"rgbColor": LIGHT_GREEN},
                        }
                    }
                }
            })

        # 5) Числовой формат с разделителями, выравнивание по правому краю
        if n_rows > 1 and needed_cols > 2:
            fmt_requests.append({
                "repeatCell": {
                    "range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": n_rows,
                              "startColumnIndex": 2, "endColumnIndex": needed_cols},
                    "cell": {"userEnteredFormat": {
                        "numberFormat": {"type": "NUMBER", "pattern": "#,##0"},
                        "horizontalAlignment": "RIGHT"}},
                    "fields": "userEnteredFormat(numberFormat,horizontalAlignment)"
                }
            })

        print(f"   ✓ {name:30s} rows={len(keys):5d}")

    if fmt_requests:
        print(f"\n   Применяю форматирование: {len(fmt_requests)} запросов...")
        ss.batch_update({"requests": fmt_requests})


def _unused_push_incremental_to_gsheet(sheet_id, new_data, refreshed_labels):
    """
    Инкрементальное обновление: трогаем ТОЛЬКО колонки refreshed_labels.
    - Если такой колонки нет в шапке — добавляется справа.
    - Для каждого URL из new_data: если он уже есть в листе — обновляется
      значение в refreshed-колонках; если нет — строка дописывается снизу.
    - URL, которых в new_data нет, в refreshed-колонках получают пусто
      (значит, визитов на этой неделе не было).
    - Порядок остальных колонок и всех исторических строк — без изменений.
    """
    import gspread
    gc = get_gspread_client()
    ss = gc.open_by_key(sheet_id)
    print(f"\n→ Google Sheets инкремент: {ss.title}")

    def lab_key(l):
        d, m, y = l.split('.')
        return (int(y), int(m), int(d))

    sorted_refresh = sorted(refreshed_labels, key=lab_key)
    print(f"   недели: {', '.join(sorted_refresh)}")

    meta = ss.fetch_sheet_metadata()
    sheet_info = {}
    for s in meta.get("sheets", []):
        p = s["properties"]
        sheet_info[p["title"]] = (p["sheetId"],
                                   [b["bandedRangeId"] for b in s.get("bandedRanges", [])])

    HEADER_GREEN = {"red": 0.663, "green": 0.816, "blue": 0.557}
    LIGHT_GREEN  = {"red": 0.922, "green": 0.969, "blue": 0.902}
    WHITE        = {"red": 1.0, "green": 1.0, "blue": 1.0}

    fmt_requests = []

    for name in SHEET_ORDER:
        if name not in sheet_info:
            print(f"   ⚠ лист '{name}' отсутствует — пропуск "
                  f"(сделай сначала полный backfill без --refresh-weeks)")
            continue
        sid = sheet_info[name][0]
        ws = ss.worksheet(name)

        all_values = ws.get_all_values()
        if not all_values:
            print(f"   ⚠ {name}: пустой лист — пропуск")
            continue

        header = list(all_values[0])
        existing_rows = [list(r) for r in all_values[1:]]

        # 1) Добавить недостающие колонки в шапку
        new_cols = [lab for lab in sorted_refresh if lab not in header]
        for lab in new_cols:
            header.append(lab)
        # выровнять длину всех строк
        for r in existing_rows:
            while len(r) < len(header):
                r.append("")

        # 2) Очистить refreshed-колонки у всех строк (чтобы URL, пропавшие
        #    с этой недели, не висели со старым числом)
        refresh_idx = {lab: header.index(lab) for lab in refreshed_labels}
        for r in existing_rows:
            for col in refresh_idx.values():
                r[col] = ""

        # 3) URL → индекс строки
        url_to_row = {r[1]: i for i, r in enumerate(existing_rows) if len(r) >= 2}

        # 4) Применить новые значения
        sheet_new = new_data.get(name, {})
        updated, appended = 0, 0
        for url, weeks_map in sheet_new.items():
            if url in url_to_row:
                r = existing_rows[url_to_row[url]]
                updated += 1
            else:
                r = [""] * len(header)
                r[0] = DOMAIN
                r[1] = url
                existing_rows.append(r)
                appended += 1
            for lab in refreshed_labels:
                v = weeks_map.get(lab)
                r[refresh_idx[lab]] = v if v else ""

        # 5) Записать обратно: header + все строки (одна операция на лист)
        matrix = [header] + existing_rows
        n_rows = len(matrix)
        n_cols = len(header)
        if ws.col_count < n_cols:
            ws.add_cols(n_cols - ws.col_count)
        if ws.row_count < n_rows:
            ws.add_rows(n_rows - ws.row_count)
        end_cell = gspread.utils.rowcol_to_a1(n_rows, n_cols)
        ws.update(values=matrix, range_name=f"A1:{end_cell}",
                  value_input_option="USER_ENTERED")

        # 6) Форматирование (на случай если добавились новые колонки/строки)
        for brid in sheet_info[name][1]:
            fmt_requests.append({"deleteBanding": {"bandedRangeId": brid}})
        fmt_requests.append({
            "updateSheetProperties": {
                "properties": {"sheetId": sid,
                               "gridProperties": {"frozenRowCount": 1, "frozenColumnCount": 2}},
                "fields": "gridProperties.frozenRowCount,gridProperties.frozenColumnCount"
            }
        })
        fmt_requests.append({
            "repeatCell": {
                "range": {"sheetId": sid, "startRowIndex": 0, "endRowIndex": 1,
                          "startColumnIndex": 0, "endColumnIndex": n_cols},
                "cell": {"userEnteredFormat": {
                    "backgroundColor": HEADER_GREEN,
                    "textFormat": {"foregroundColor": WHITE, "bold": True},
                    "horizontalAlignment": "CENTER"}},
                "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)"
            }
        })
        if n_rows > 1:
            fmt_requests.append({
                "addBanding": {
                    "bandedRange": {
                        "range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": n_rows,
                                  "startColumnIndex": 0, "endColumnIndex": n_cols},
                        "rowProperties": {
                            "firstBandColorStyle":  {"rgbColor": WHITE},
                            "secondBandColorStyle": {"rgbColor": LIGHT_GREEN},
                        }
                    }
                }
            })
        if n_rows > 1 and n_cols > 2:
            fmt_requests.append({
                "repeatCell": {
                    "range": {"sheetId": sid, "startRowIndex": 1, "endRowIndex": n_rows,
                              "startColumnIndex": 2, "endColumnIndex": n_cols},
                    "cell": {"userEnteredFormat": {
                        "numberFormat": {"type": "NUMBER", "pattern": "#,##0"},
                        "horizontalAlignment": "RIGHT"}},
                    "fields": "userEnteredFormat(numberFormat,horizontalAlignment)"
                }
            })

        print(f"   ✓ {name:30s}  upd={updated:5d}  new_urls={appended:4d}  new_cols={len(new_cols)}")

    if fmt_requests:
        print(f"\n   Применяю форматирование: {len(fmt_requests)} запросов...")
        ss.batch_update({"requests": fmt_requests})

# ================================================================
# MAIN
# ================================================================
def main():
    ap = argparse.ArgumentParser(description="Weekly Yandex Metrika SEO visits — full backfill.")
    ap.add_argument("--start", default="2026-06-01",
                    help="Дата начала (YYYY-MM-DD). По умолч. 2026-06-01.")
    ap.add_argument("--end", default=None,
                    help="Последнее вс (YYYY-MM-DD). По умолч. — последний закрытый вс.")
    ap.add_argument("--xlsx", default=str(XLSX_PATH), help="Путь к xlsx")
    ap.add_argument("--gsheet", default=GSHEET_ID, help="ID Google Sheet")
    ap.add_argument("--no-gsheet", action="store_true", help="Отключить заливку в Google Sheets")
    args = ap.parse_args()

    token = _load_token()
    start = date.fromisoformat(args.start)
    end = date.fromisoformat(args.end) if args.end else last_closed_sunday(date.today())
    weeks_to_fetch = weeks_range(start, end)
    if not weeks_to_fetch:
        sys.exit(f"Нет закрытых недель в диапазоне {start} .. {end}")

    print(f"Метрика: counter {COUNTER_ID}  attribution={ATTRIBUTION}")
    print(f"Тянем недель: {len(weeks_to_fetch)}  "
          f"({weeks_to_fetch[0][0]} — {weeks_to_fetch[-1][1]})")
    print(f"Источников: {len(SOURCES)}  Запросов: ~{len(SOURCES) * len(weeks_to_fetch)}\n")

    t0 = time.time()
    final_data = fetch_weeks(token, weeks_to_fetch)

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    xlsx_path = Path(args.xlsx)
    build_xlsx(final_data, xlsx_path)
    print(f"\nxlsx: {xlsx_path}")

    if args.gsheet and not args.no_gsheet:
        try:
            push_to_gsheet(args.gsheet, final_data)
            print(f"Google Sheet: https://docs.google.com/spreadsheets/d/{args.gsheet}/edit")
        except Exception as e:
            print(f"\nGoogle Sheets push ОШИБКА: {e}", file=sys.stderr)

    print(f"\nВремя: {int(time.time() - t0)} сек.")

if __name__ == "__main__":
    main()
