import argparse
import datetime
from pathlib import Path
from typing import List, Dict, Any, Optional

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError


def read_urls_from_file(path: Path) -> List[str]:
    """
    Читає URL-адреси з файлу (по одному в рядку), ігнорує порожні рядки та коментарі (# ...).
    """
    urls: List[str] = []
    with path.open("r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            urls.append(line)
    return urls


def autosize_columns(ws) -> None:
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


def generate_summary(res: Dict[str, Any]) -> str:
    """
    Генерує коротке резюме англійською, що саме потребує покращення.
    """
    error = res.get("error")
    if error:
        return f"Check availability or timeouts: {error}"

    ttfb = res.get("ttfb_ms")
    dcl = res.get("dcl_ms")
    load = res.get("load_ms")
    finish = res.get("finish_ms")

    if ttfb is None and dcl is None and load is None and finish is None:
        return "No metrics collected; investigate measurement issues"

    issues: List[str] = []

    # TTFB (backend)
    if ttfb is not None:
        if ttfb > 800:
            issues.append("backend very slow (high TTFB)")
        elif ttfb > 400:
            issues.append("backend somewhat slow (TTFB could be improved)")

    # DOMContentLoaded (DOM + JS)
    if dcl is not None:
        if dcl > 1500:
            issues.append("DOM building and JS execution are heavy")
        elif dcl > 800:
            issues.append("DOM and JS initialization could be optimized")

    # Load (resources)
    if load is not None:
        if load > 2500:
            issues.append("page load is heavy (images / resources)")
        elif load > 1500:
            issues.append("page resources could be optimized")

    # Finish (extra activity after load)
    if load is not None and finish is not None:
        extra = finish - load
        if extra > 800:
            issues.append("too many network requests after load")

    if not issues:
        return "Looks healthy; no major performance issues"

    return "; ".join(issues)


def save_results_to_xlsx(results: List[Dict[str, Any]], output_path: Path) -> None:
    """
    Зберігає результати у XLSX.
    results — список словників з ключами:
    url, status_code, ttfb_ms, dcl_ms, load_ms, finish_ms, error, summary.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "TTFB Results"

    # Заголовки
    headers = [
        "URL",
        "HTTP Status",
        "TTFB (ms)",
        "DOM Content Loaded (ms)",
        "Load Event (ms)",
        "Finish (ms)",
        "Error",
        "Performance Summary",
    ]
    ws.append(headers)

    # Рядки з даними
    for row in results:
        ws.append(
            [
                row.get("url"),
                row.get("status_code"),
                row.get("ttfb_ms"),
                row.get("dcl_ms"),
                row.get("load_ms"),
                row.get("finish_ms"),
                row.get("error"),
                row.get("summary"),
            ]
        )

    autosize_columns(ws)
    wb.save(output_path)


def measure_page_timings(page, url: str, timeout_ms: int) -> Dict[str, Any]:
    """
    Вимірює TTFB, DOMContentLoaded, Load, Finish через Performance API в браузері.
    Повертає словник з результатами.
    """
    from math import isnan

    result: Dict[str, Any] = {
        "url": url,
        "status_code": None,
        "ttfb_ms": None,
        "dcl_ms": None,
        "load_ms": None,
        "finish_ms": None,
        "error": None,
        "summary": None,
    }

    try:
        response = page.goto(url, wait_until="load", timeout=timeout_ms)
    except TimeoutError as te:
        # PlaywrightTimeoutError успадковується від TimeoutError у нових версіях
        result["error"] = f"Timeout after {timeout_ms} ms: {te}"
        response = None
    except PlaywrightTimeoutError:
        result["error"] = f"Timeout after {timeout_ms} ms"
        response = None
    except Exception as e:
        result["error"] = str(e)
        return result

    if response is not None:
        try:
            result["status_code"] = response.status
        except Exception:
            result["status_code"] = None

    try:
        timings = page.evaluate(
            """() => {
                const navEntries = performance.getEntriesByType('navigation');
                let ttfb = null;
                let dcl = null;
                let load = null;
                let finish = null;
                
                if (navEntries && navEntries.length > 0) {
                    const nav = navEntries[0];
                    const startTime = nav.startTime || 0;
                    
                    if (typeof nav.responseStart === 'number') {
                        ttfb = nav.responseStart - startTime;
                    }
                    if (typeof nav.domContentLoadedEventEnd === 'number') {
                        dcl = nav.domContentLoadedEventEnd - startTime;
                    }
                    if (typeof nav.loadEventEnd === 'number') {
                        load = nav.loadEventEnd - startTime;
                    }
                    
                    const resources = performance.getEntriesByType('resource') || [];
                    let maxEnd = load || 0;
                    for (const r of resources) {
                        if (typeof r.responseEnd === 'number' && r.responseEnd > maxEnd) {
                            maxEnd = r.responseEnd;
                        }
                    }
                    finish = maxEnd || null;
                } else if (performance.timing) {
                    const t = performance.timing;
                    const start = t.navigationStart;
                    if (t.responseStart && start) {
                        ttfb = t.responseStart - start;
                    }
                    if (t.domContentLoadedEventEnd && start) {
                        dcl = t.domContentLoadedEventEnd - start;
                    }
                    if (t.loadEventEnd && start) {
                        load = t.loadEventEnd - start;
                    }
                    finish = load;
                }
                
                return {
                    ttfb,
                    dcl,
                    load,
                    finish,
                };
            }"""
        )
    except Exception as e:
        if result["error"] is None:
            result["error"] = f"Failed to read performance timings: {e}"
        return result

    def _clean(value: Optional[float]) -> Optional[float]:
        if value is None:
            return None
        try:
            if isnan(value):
                return None
        except Exception:
            pass
        return round(float(value), 2)

    result["ttfb_ms"] = _clean(timings.get("ttfb"))
    result["dcl_ms"] = _clean(timings.get("dcl"))
    result["load_ms"] = _clean(timings.get("load"))
    result["finish_ms"] = _clean(timings.get("finish"))

    # Після того як маємо всі метрики — генеруємо резюме
    result["summary"] = generate_summary(result)

    return result


def main():
    parser = argparse.ArgumentParser(
        description=(
            "Вимірювання TTFB, DOMContentLoaded, Load, Finish для списку сторінок "
            "та збереження результатів у XLSX (через headless Chromium / Playwright)."
        )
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
        help="Шлях до вихідного XLSX файлу. Якщо не вказано – буде згенеровано автоматично.",
    )

    parser.add_argument(
        "--timeout",
        type=float,
        default=30.0,
        help="Таймаут завантаження сторінки в секундах (за замовчуванням: 30.0).",
    )

    args = parser.parse_args()

    input_path = Path(args.input_file)

    # Автоматичне імʼя файлу, якщо не вказано вручну
    if args.output_file:
        output_path = Path(args.output_file)
    else:
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        output_path = Path(f"ttfb_results_{timestamp}.xlsx")

    timeout_ms = int(args.timeout * 1000)

    if not input_path.exists():
        print(f"Файл зі списком URL не знайдено: {input_path}")
        return

    urls = read_urls_from_file(input_path)
    if not urls:
        print("У файлі немає жодного валідного URL.")
        return

    print(f"Знайдено {len(urls)} URL.")
    print(f"Результати буде збережено у файл: {output_path}")

    results: List[Dict[str, Any]] = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()

        for idx, url in enumerate(urls, start=1):
            print(f"[{idx}/{len(urls)}] {url} ... ", end="", flush=True)
            res = measure_page_timings(page, url, timeout_ms=timeout_ms)

            if res.get("error"):
                print(f"ERROR: {res['error']}")
            else:
                print(
                    f"OK: TTFB={res.get('ttfb_ms')} ms, "
                    f"DCL={res.get('dcl_ms')} ms, "
                    f"Load={res.get('load_ms')} ms, "
                    f"Finish={res.get('finish_ms')} ms "
                    f"-> {res.get('summary')}"
                )

            results.append(res)

        browser.close()

    save_results_to_xlsx(results, output_path)
    print(f"Готово. Результати збережено у: {output_path}")


if __name__ == "__main__":
    main()