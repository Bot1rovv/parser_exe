import html
import json
import logging
import random
import re
import subprocess
import time
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from threading import Lock
from tkinter import Tk, filedialog, messagebox

import openpyxl


INPUT_FILE = None
OUTPUT_FILE = None

FNS_BFO_BASE_URL = "https://bo.nalog.gov.ru"

MAX_WORKERS = 3
REQUEST_TIMEOUT = 12
MAX_RETRIES = 3
SAVE_EVERY_ROWS = 100

# Если ФНС начнет временно резать запросы — уменьши до 6-8
MIN_REQUEST_PAUSE = 0.03
MAX_REQUEST_PAUSE = 0.15

DEBUG = False


HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.8",
    "Referer": FNS_BFO_BASE_URL + "/",
    "Connection": "keep-alive",
}


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)


cache_lock = Lock()
FNS_CACHE: dict[str, list[dict]] = {}


QUOTE_TRANSLATION = str.maketrans({
    "«": '"',
    "»": '"',
    "“": '"',
    "”": '"',
    "„": '"',
    "‟": '"',
    "’": "'",
    "‘": "'",
})


NAME_STOP_WORDS = {
    "ООО",
    "АО",
    "ПАО",
    "ОАО",
    "ЗАО",
    "НАО",
    "ИП",
    "НКО",
    "АНО",
    "ТОО",
    "ОБЩЕСТВО",
    "АКЦИОНЕРНОЕ",
    "КОМПАНИЯ",
    "ОБЩЕСТВОС",
    "ОГРАНИЧЕННОЙ",
    "ОТВЕТСТВЕННОСТЬЮ",
}


def select_input_file() -> Path | None:
    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    file_path = filedialog.askopenfilename(
        title="Выберите Excel-файл для обработки",
        filetypes=[
            ("Excel files", "*.xlsx"),
            ("All files", "*.*"),
        ],
    )

    root.destroy()

    if not file_path:
        return None

    return Path(file_path)


def make_output_file(input_path: Path) -> Path:
    return input_path.with_name(input_path.stem + "_with_revenue.xlsx")


def clean_text(value: str) -> str:
    value = re.sub(r"<[^>]+>", " ", str(value or ""))
    value = html.unescape(value)
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def normalize_inn(value) -> str | None:
    if value is None:
        return None

    text = str(value).strip()
    if not text:
        return None

    if text.endswith(".0"):
        text = text[:-2]

    digits = re.sub(r"\D", "", text)
    if len(digits) not in (10, 12):
        return None

    return digits


def normalize_ogrn(value) -> str | None:
    if value is None:
        return None

    text = str(value).strip()
    if not text:
        return None

    if text.endswith(".0"):
        text = text[:-2]

    digits = re.sub(r"\D", "", text)
    if len(digits) not in (13, 15):
        return None

    return digits


def clean_company_query(value: str) -> str:
    value = html.unescape(str(value or "")).translate(QUOTE_TRANSLATION)
    value = value.replace('"', " ")
    value = re.sub(r"\s+", " ", value)
    return value.strip(" ,;")


def company_name_candidates(value) -> list[str]:
    if value is None:
        return []

    raw = str(value).strip()
    if not raw:
        return []

    candidates = []
    parts = re.split(r"\s*[,;]\s*", raw)

    for part in parts:
        cleaned = clean_company_query(part)
        if len(cleaned) >= 4 and cleaned not in candidates:
            candidates.append(cleaned)

    full = clean_company_query(raw)
    if len(full) >= 4 and full not in candidates:
        candidates.append(full)

    return candidates


def normalize_name_for_match(value: str) -> str:
    value = clean_company_query(value).upper().replace("Ё", "Е")
    value = re.sub(r"[^0-9A-ZА-ЯЕ]+", " ", value)
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def name_tokens(value: str) -> set[str]:
    tokens = set(normalize_name_for_match(value).split())
    return {token for token in tokens if token not in NAME_STOP_WORDS and len(token) > 1}


def score_name_match(query: str, item_name: str, is_active: bool = True, has_revenue: bool = False) -> int:
    query_norm = normalize_name_for_match(query)
    item_norm = normalize_name_for_match(item_name)

    if not query_norm or not item_norm:
        return 0

    score = 0

    if query_norm == item_norm:
        score += 1000
    elif query_norm in item_norm or item_norm in query_norm:
        score += 600

    query_tokens = name_tokens(query)
    item_tokens = name_tokens(item_name)

    common = query_tokens & item_tokens
    score += len(common) * 120

    if query_tokens and query_tokens <= item_tokens:
        score += 300

    if is_active:
        score += 30

    if has_revenue:
        score += 50

    return score


def format_thousand_money(value) -> str | None:
    if value in (None, ""):
        return None

    try:
        amount = float(str(value).replace(" ", "").replace(",", "."))
    except ValueError:
        return None

    if amount.is_integer():
        text = str(int(amount))
    else:
        text = f"{amount:.1f}".rstrip("0").rstrip(".")

    return f"{text} тыс. руб."


def fns_item_inn(item: dict) -> str | None:
    return normalize_inn(clean_text(item.get("inn")))


def fns_item_ogrn(item: dict) -> str | None:
    return normalize_ogrn(clean_text(item.get("ogrn")))


def fns_item_name(item: dict) -> str:
    return clean_text(item.get("shortName") or item.get("fullName") or "")


def fns_item_is_active(item: dict) -> bool:
    status = str(item.get("statusCode") or "").upper()
    return status in ("ACTIVE", "ACTUAL", "")


def fns_item_revenue(item: dict) -> str | None:
    bfo = item.get("bfo") or {}
    return format_thousand_money(bfo.get("gainSum"))


def fns_item_profit(item: dict) -> str | None:
    bfo = item.get("bfo") or {}
    return format_thousand_money(bfo.get("profitLossSum") or bfo.get("profitSum"))


def fns_item_year(item: dict) -> str | None:
    bfo = item.get("bfo") or {}
    period = bfo.get("period")
    return str(period) if period not in (None, "") else None


def build_fns_search_url(query: str) -> str:
    params = urllib.parse.urlencode({
        "query": query,
        "page": "0",
    })
    return FNS_BFO_BASE_URL + "/advanced-search/organizations/search?" + params


def http_get_json(url: str) -> dict:
    request = urllib.request.Request(url, headers=HEADERS, method="GET")

    with urllib.request.urlopen(request, timeout=REQUEST_TIMEOUT) as response:
        status = response.status
        body = response.read().decode("utf-8", errors="replace")

    if status != 200:
        raise RuntimeError(f"HTTP {status}")

    try:
        return json.loads(body)
    except json.JSONDecodeError as exc:
        if DEBUG:
            Path("debug_fns_response.txt").write_text(body, encoding="utf-8")
        raise RuntimeError("ФНС вернул не JSON") from exc


def fns_search_items(query: str) -> list[dict]:
    query = str(query or "").strip()
    if not query:
        return []

    cache_key = query.lower()

    with cache_lock:
        if cache_key in FNS_CACHE:
            return FNS_CACHE[cache_key]

    last_error = None

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            time.sleep(random.uniform(MIN_REQUEST_PAUSE, MAX_REQUEST_PAUSE))
            url = build_fns_search_url(query)
            payload = http_get_json(url)

            items = payload.get("content") or []
            if not isinstance(items, list):
                items = []

            with cache_lock:
                FNS_CACHE[cache_key] = items

            return items

        except Exception as exc:
            last_error = str(exc)
            if attempt < MAX_RETRIES:
                time.sleep(0.7 * attempt + random.uniform(0.1, 0.4))

    raise RuntimeError(last_error or "ошибка ФНС")


def choose_fns_item(
    query: str,
    items: list[dict],
    expected_inn: str | None = None,
    expected_ogrn: str | None = None,
) -> dict | None:
    if not items:
        return None

    if expected_inn:
        for item in items:
            if fns_item_inn(item) == expected_inn:
                return item
        return None

    if expected_ogrn:
        for item in items:
            if fns_item_ogrn(item) == expected_ogrn:
                return item
        return None

    ranked = []

    for item in items:
        item_name = fns_item_name(item)
        revenue = fns_item_revenue(item)
        score = score_name_match(
            query=query,
            item_name=item_name,
            is_active=fns_item_is_active(item),
            has_revenue=bool(revenue),
        )
        ranked.append((score, item))

    if not ranked:
        return None

    ranked.sort(key=lambda x: x[0], reverse=True)
    best_score, best_item = ranked[0]

    if best_score < 100:
        return None

    return best_item


def make_fns_result(
    search_by: str,
    query: str,
    item: dict | None,
    error: str | None = None,
) -> dict:
    if not item:
        return {
            "source_site": "fns-bo",
            "revenue": None,
            "profit": None,
            "year": None,
            "url": build_fns_search_url(query),
            "search_by": search_by,
            "search_query": query,
            "matched_name": None,
            "matched_inn": None,
            "matched_ogrn": None,
            "error": error or "не найдено",
        }

    revenue = fns_item_revenue(item)

    return {
        "source_site": "fns-bo",
        "revenue": revenue,
        "profit": fns_item_profit(item),
        "year": fns_item_year(item),
        "url": build_fns_search_url(query),
        "search_by": search_by,
        "search_query": query,
        "matched_name": fns_item_name(item),
        "matched_inn": fns_item_inn(item),
        "matched_ogrn": fns_item_ogrn(item),
        "error": None if revenue else "выручка не найдена в ФНС БФО",
    }


def get_revenue_by_inn(inn: str) -> dict:
    try:
        items = fns_search_items(inn)
        item = choose_fns_item(inn, items, expected_inn=inn)
        return make_fns_result("inn", inn, item, error="ИНН не найден в ФНС БФО")
    except Exception as exc:
        return make_fns_result("inn", inn, None, error=str(exc))


def get_revenue_by_ogrn(ogrn: str) -> dict:
    try:
        items = fns_search_items(ogrn)
        item = choose_fns_item(ogrn, items, expected_ogrn=ogrn)
        return make_fns_result("ogrn", ogrn, item, error="ОГРН не найден в ФНС БФО")
    except Exception as exc:
        return make_fns_result("ogrn", ogrn, None, error=str(exc))


def get_revenue_by_name(names: list[str]) -> dict:
    last_result = None

    for name in names:
        try:
            items = fns_search_items(name)
            item = choose_fns_item(name, items)
            result = make_fns_result("name", name, item, error="название не найдено в ФНС БФО")

            if result.get("revenue"):
                return result

            last_result = result

        except Exception as exc:
            last_result = make_fns_result("name", name, None, error=str(exc))

    return last_result or {
        "source_site": "fns-bo",
        "revenue": None,
        "profit": None,
        "year": None,
        "url": None,
        "search_by": None,
        "search_query": None,
        "matched_name": None,
        "matched_inn": None,
        "matched_ogrn": None,
        "error": "нет названия",
    }


def get_revenue_from_fields(inn: str | None, ogrn: str | None, names: list[str]) -> dict:
    if inn:
        result = get_revenue_by_inn(inn)
        if result.get("revenue") or result.get("matched_inn") == inn:
            return result

    if ogrn:
        result = get_revenue_by_ogrn(ogrn)
        if result.get("revenue") or result.get("matched_ogrn") == ogrn:
            return result

    if names:
        return get_revenue_by_name(names)

    return {
        "source_site": None,
        "revenue": None,
        "profit": None,
        "year": None,
        "url": None,
        "search_by": None,
        "search_query": None,
        "matched_name": None,
        "matched_inn": None,
        "matched_ogrn": None,
        "error": "нет ИНН/ОГРН/названия",
    }


def find_column(headers: list, *names: str) -> int | None:
    normalized_headers = [
        str(header).strip().lower() if header is not None else ""
        for header in headers
    ]

    normalized_names = [name.strip().lower() for name in names]

    for name in normalized_names:
        if name in normalized_headers:
            return normalized_headers.index(name)

    return None


def row_value(row: tuple, idx: int | None):
    if idx is None:
        return None
    if idx >= len(row):
        return None
    return row[idx]


def file_flags(path: Path) -> str:
    try:
        proc = subprocess.run(
            ["stat", "-f", "%Sf", str(path)],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            check=False,
            timeout=3,
        )
    except Exception:
        return ""

    if proc.returncode != 0:
        return ""

    return proc.stdout.strip().lower()


def validate_input_file(path: Path) -> bool:
    if not path.exists():
        log.error("Файл %s не найден.", path)
        return False

    flags = file_flags(path)

    if "dataless" in flags:
        log.error(
            "Файл %s есть в папке, но он не скачан локально из iCloud. "
            "Открой его через Finder/Excel или скачай локально и запусти снова.",
            path,
        )
        return False

    try:
        with path.open("rb") as file:
            signature = file.read(4)
    except OSError as exc:
        log.error("Не удалось прочитать %s: %s", path, exc)
        return False

    if signature != b"PK\x03\x04":
        log.error("Файл %s не похож на настоящий .xlsx.", path)
        return False

    return True


def prepare_task(index: int, row: tuple, inn_col: int | None, ogrn_col: int | None, name_col: int | None) -> dict:
    inn = normalize_inn(row_value(row, inn_col))
    ogrn = normalize_ogrn(row_value(row, ogrn_col))
    names = company_name_candidates(row_value(row, name_col))

    return {
        "index": index,
        "row": row,
        "inn": inn,
        "ogrn": ogrn,
        "names": names,
    }


def process_task(task: dict) -> tuple[int, dict]:
    index = task["index"]
    inn = task["inn"]
    ogrn = task["ogrn"]
    names = task["names"]

    result = get_revenue_from_fields(inn, ogrn, names)
    return index, result


def append_result_row(ws_out, source_row: tuple, info: dict):
    ws_out.append(list(source_row) + [
        info.get("revenue"),
    ])


def main():
    input_path = select_input_file()

    if not input_path:
        log.warning("Файл не выбран. Работа отменена.")
        return

    output_path = make_output_file(input_path)

    if not validate_input_file(input_path):
        try:
            messagebox.showerror(
                "Ошибка",
                f"Файл не удалось открыть:\n{input_path}"
            )
        except Exception:
            pass
        return

    log.info("Загружаю Excel: %s", input_path)

    wb_in = openpyxl.load_workbook(input_path, data_only=True, read_only=True)
    ws_in = wb_in.active

    rows_iter = ws_in.iter_rows(values_only=True)

    try:
        headers = list(next(rows_iter))
    except StopIteration:
        log.error("Файл пустой.")
        try:
            messagebox.showerror("Ошибка", "Файл пустой.")
        except Exception:
            pass
        return

    inn_col = find_column(headers, "inn", "инн")
    ogrn_col = find_column(headers, "ogrn", "огрн")
    name_col = find_column(headers, "company_name", "название", "name", "company", "компания", "наименование")

    if inn_col is None and ogrn_col is None and name_col is None:
        log.error("Не нашел колонки ИНН/ОГРН/Название.")
        log.error("Текущие заголовки: %s", headers)

        try:
            messagebox.showerror(
                "Ошибка",
                "Не нашел колонки ИНН, ОГРН или Название.\n\n"
                "В файле должна быть хотя бы одна колонка:\n"
                "ИНН / ОГРН / Название"
            )
        except Exception:
            pass

        return

    rows = list(rows_iter)
    total = len(rows)

    log.info("Строк к обработке: %d", total)
    log.info("Колонки: ИНН=%s, ОГРН=%s, Название=%s", inn_col, ogrn_col, name_col)
    log.info("Потоков: %d", MAX_WORKERS)

    tasks = [
        prepare_task(i, row, inn_col, ogrn_col, name_col)
        for i, row in enumerate(rows, start=1)
    ]

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "result"

    ws_out.append(headers + [
        "revenue",
    ])

    results_by_index: dict[int, dict] = {}

    completed = 0
    found = 0

    started_at = time.time()

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        future_map = {
            executor.submit(process_task, task): task
            for task in tasks
        }

        for future in as_completed(future_map):
            task = future_map[future]

            try:
                index, info = future.result()
            except Exception as exc:
                index = task["index"]
                info = {
                    "source_site": None,
                    "revenue": None,
                    "profit": None,
                    "year": None,
                    "url": None,
                    "search_by": None,
                    "search_query": None,
                    "matched_name": None,
                    "matched_inn": None,
                    "matched_ogrn": None,
                    "error": str(exc),
                }

            results_by_index[index] = info

            completed += 1

            if info.get("revenue"):
                found += 1

            if completed % 25 == 0 or completed == total:
                elapsed = max(time.time() - started_at, 1)
                speed_per_hour = int(completed / elapsed * 3600)
                log.info(
                    "Готово %d/%d | найдено %d | скорость ~%d строк/час",
                    completed,
                    total,
                    found,
                    speed_per_hour,
                )

    log.info("Записываю результат в Excel...")

    for i, row in enumerate(rows, start=1):
        info = results_by_index.get(i) or {
            "source_site": None,
            "revenue": None,
            "profit": None,
            "year": None,
            "url": None,
            "search_by": None,
            "search_query": None,
            "matched_name": None,
            "matched_inn": None,
            "matched_ogrn": None,
            "error": "не обработано",
        }

        append_result_row(ws_out, row, info)

        if i % SAVE_EVERY_ROWS == 0:
            wb_out.save(output_path)

    wb_out.save(output_path)

    elapsed = max(time.time() - started_at, 1)
    speed_per_hour = int(total / elapsed * 3600)

    log.info("Готово.")
    log.info("Файл: %s", output_path)
    log.info("Всего строк: %d", total)
    log.info("Найдено выручек: %d", found)
    log.info("Скорость: ~%d строк/час", speed_per_hour)

    try:
        messagebox.showinfo(
            "Готово",
            f"Файл обработан.\n\n"
            f"Всего строк: {total}\n"
            f"Найдено выручек: {found}\n\n"
            f"Результат сохранен:\n{output_path}"
        )
    except Exception:
        pass


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        log.warning("Остановлено пользователем.")