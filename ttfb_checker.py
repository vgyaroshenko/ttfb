import argparse
import time
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.utils import get_column_letter


def measure_ttfb(url: str, timeout: float = 30.0):
    """
    Вимірює TTFB (мс) для заданого URL.
    Повертає: (status_code або None, ttfb_ms або None, error_message або None)
    """
    try:
        # stream=True, щоб мати змогу зупинитися після першого байта
        start = time.perf_counter()
        with requests.get(url, stream=True, timeout=timeout) as resp:
            status_code = resp.status_code

            # Пробуємо прочитати перший байт (time to first byte)
            first_chunk = next(resp.iter_content(chunk_size=1), None)

            if first_chunk is None:
                # Сервер нічого не повернув
                return status_code, None, "No data received from server"

            ttfb_ms = (time.perf_counter() - start) * 1000.0
            return status_code, round(ttfb_ms, 2), None

    except requests.exceptions.RequestException as e:
        return None, None, str(e)


def read_urls_from_file(path: Path):
    """
    Читає URL-адреси з файлу (по одному в рядку), ігнорує порожні рядки та коментарі (# ...).
    """
    urls = []
    with path.open("r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            urls.append(line)
    return urls


def autosize_columns(ws):
    """
    Автоматична ширина колонок по максимальній довжині в колонці.
    """
    for col in ws.columns:
        max_length = 0
        column = col[0].column  # номер колонки
        for cell in col:
            try:
                cell_value = str(cell.value) if cell.value is not None else ""
                max_length = max(max_length, len(cell_value))
            except Exception:
                pass
        adjusted_width = max_length + 2
        ws.column_dimensions[get_column_letter(column)].width = adjusted_width


def save_results_to_xlsx(results, output_path: Path):
    """
    Зберігає результати у XLSX.
    results — список словників з ключами: url, status_code, ttfb_ms, error.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "TTFB Results"

    # Заголовки
    headers = ["URL", "HTTP Status", "TTFB (ms)", "Error"]
    ws.append(headers)

    # Рядки з даними
    for row in results:
        ws.append([
            row["url"],
            row.get("status_code"),
            row.get("ttfb_ms"),
            row.get("error"),
        ])

    autosize_columns(ws)
    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(
        description="Вимірювання TTFB для списку сторінок та збереження результатів у XLSX."
    )
    parser.add_argument(
        "input_file",
        type=str,
        help="Шлях до файлу зі списком URL (по одному в рядку).",
    )
    parser.add_argument(
        "output_file",
        type=str,
        nargs="?",
        default="ttfb_results.xlsx",
        help="Шлях до вихідного XLSX файлу (за замовчуванням: ttfb_results.xlsx).",
    )
    parser.add_argument(
        "--timeout",
        type=float,
        default=30.0,
        help="Таймаут запиту в секундах (за замовчуванням: 30.0).",
    )

    args = parser.parse_args()

    input_path = Path(args.input_file)
    output_path = Path(args.output_file)

    if not input_path.exists():
        print(f"Файл зі списком URL не знайдено: {input_path}")
        return

    urls = read_urls_from_file(input_path)
    if not urls:
        print("У файлі немає жодного валідного URL.")
        return

    results = []
    print(f"Знайдено {len(urls)} URL. Починаю вимірювання TTFB...")

    for idx, url in enumerate(urls, start=1):
        print(f"[{idx}/{len(urls)}] {url} ... ", end="", flush=True)
        status_code, ttfb_ms, error = measure_ttfb(url, timeout=args.timeout)

        if error:
            print(f"ERROR: {error}")
        else:
            print(f"OK: {ttfb_ms} ms (status {status_code})")

        results.append(
            {
                "url": url,
                "status_code": status_code,
                "ttfb_ms": ttfb_ms,
                "error": error,
            }
        )

    save_results_to_xlsx(results, output_path)
    print(f"Готово. Результати збережено у: {output_path}")


if __name__ == "__main__":
    main()