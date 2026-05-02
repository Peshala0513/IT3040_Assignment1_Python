from playwright.sync_api import sync_playwright
import time
import os
import argparse
import re
from pathlib import Path
import sys
import openpyxl
from openpyxl.cell.cell import MergedCell

ROOT_DIR = Path(__file__).resolve().parent
TESTS_DIR = ROOT_DIR

DEFAULT_EXCEL_CANDIDATES = [
    str(TESTS_DIR / "Assignment 1 - Test cases.xlsx"),
    str(TESTS_DIR / "IT23864092- Test cases.xlsx"),
]

DEFAULT_SHEET_NAME = " Test cases"
DEFAULT_FRONTEND_URL = os.getenv("FRONTEND_URL", "https://www.swifttranslator.com/")

DEFAULT_INPUT_COLUMN_CANDIDATES = [
    "Input", "Singlish", "Singlish Input", "Test Input", "Source", "Sentence", "Text",
]
DEFAULT_EXPECTED_COLUMN_CANDIDATES = [
    "Expected output", "Expected Output", "Expected_Output", "Expected", "Sinhala", "Expected Sinhala",
]
DEFAULT_ACTUAL_COLUMN_CANDIDATES = [
    "Actual output", "Actual Output", "Actual_Output", "Actual",
]
DEFAULT_STATUS_COLUMN_CANDIDATES = [
    "Status", "Result", "Pass/Fail", "Pass Fail",
]

DEFAULT_WAIT_MS = 5000
DEFAULT_RETRIES = 8
DEFAULT_RETRY_WAIT_MS = 1000
DEFAULT_TYPE_DELAY_MS = 80
DEFAULT_TIMEOUT_MS = 60000
DEFAULT_SLOW_MO_MS = 200


def _configure_stdout():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="backslashreplace")
    except Exception:
        pass


def _pick_existing_path(candidates):
    for p in candidates:
        if p and os.path.exists(p):
            return p
    return candidates[0] if candidates else None


def _normalize_header(value) -> str:
    if value is None:
        return ""
    return re.sub(r"[^a-z0-9]+", "", str(value).strip().lower())


def _header_values(ws, row_index: int) -> list:
    max_col = max(1, int(ws.max_column or 1))
    return [ws.cell(row=row_index, column=c).value for c in range(1, max_col + 1)]


def _find_header_row(ws, max_scan_rows: int) -> int:
    input_tokens = {_normalize_header(v) for v in DEFAULT_INPUT_COLUMN_CANDIDATES}
    expected_tokens = {_normalize_header(v) for v in DEFAULT_EXPECTED_COLUMN_CANDIDATES}
    actual_tokens = {_normalize_header(v) for v in DEFAULT_ACTUAL_COLUMN_CANDIDATES}
    status_tokens = {_normalize_header(v) for v in DEFAULT_STATUS_COLUMN_CANDIDATES}

    best_score = -1
    best_row = 1
    scan_limit = max(1, min(int(max_scan_rows), int(ws.max_row or 1)))
    for r in range(1, scan_limit + 1):
        values = _header_values(ws, r)
        texts = [v for v in values if isinstance(v, str) and v.strip() and len(v.strip()) <= 40]
        if len(texts) < 2:
            continue
        norms = {_normalize_header(v) for v in texts}
        if "tcid" in norms and "input" in norms and "expectedoutput" in norms:
            return r
        if "input" not in norms:
            continue
        if not (norms & expected_tokens):
            continue
        score = 0
        for v in texts:
            n = _normalize_header(v)
            if n in input_tokens:
                score += 3
            if n in expected_tokens:
                score += 2
            if n in actual_tokens:
                score += 1
            if n in status_tokens:
                score += 1
        if score > best_score:
            best_score = score
            best_row = r
    return best_row


def _merged_top_left_cell(ws, row: int, col: int):
    cell = ws.cell(row=row, column=col)
    if not isinstance(cell, MergedCell):
        return cell
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return ws.cell(row=rng.min_row, column=rng.min_col)
    return ws.cell(row=row, column=col)


def _is_top_left_of_merged_cell(ws, row: int, col: int) -> bool:
    cell = ws.cell(row=row, column=col)
    if not isinstance(cell, MergedCell):
        return True
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return rng.min_row == row and rng.min_col == col
    return True


def _set_cell_value(ws, row: int, col: int, value):
    cell = _merged_top_left_cell(ws, row, col)
    cell.value = value


def _find_column_index(header_values: list, requested_name, candidates: list) -> int | None:
    indexed = [(i, str(v)) for i, v in enumerate(header_values, start=1) if v is not None]
    norm_to_index = {}
    for i, v in indexed:
        n = _normalize_header(v)
        if n and n not in norm_to_index:
            norm_to_index[n] = i

    def match(name):
        n = _normalize_header(name)
        if not n:
            return None
        if n in norm_to_index:
            return norm_to_index[n]
        for i, v in indexed:
            if n in _normalize_header(v) or _normalize_header(v) in n:
                return i
        return None

    if requested_name:
        found = match(requested_name)
        if found:
            return found
    for c in candidates:
        found = match(c)
        if found:
            return found
    return None


def _last_header_col(header_values: list) -> int:
    last = 0
    for i, v in enumerate(header_values, start=1):
        if v is None:
            continue
        if isinstance(v, str) and not v.strip():
            continue
        last = i
    return last


def _ensure_column(ws, header_row: int, header_values: list, desired_name: str) -> int:
    found = _find_column_index(header_values, desired_name, [])
    if found:
        return found
    col = _last_header_col(header_values) + 1
    ws.cell(row=header_row, column=col).value = desired_name
    while len(header_values) < col:
        header_values.append(None)
    header_values[col - 1] = desired_name
    return col


def _dismiss_overlays(page):
    candidates = [
        ("button", re.compile(r"^(Accept|I Agree|Agree|OK|Got it|Accept all|Accept All)$", re.IGNORECASE)),
    ]
    for role, name in candidates:
        try:
            btn = page.get_by_role(role, name=name).first
            if btn.is_visible():
                btn.click(timeout=2000)
                page.wait_for_timeout(500)
        except Exception:
            pass


def _clear_textarea(page, locator, attempts: int = 3):
    for _ in range(max(1, int(attempts))):
        try:
            locator.click(timeout=2000)
        except Exception:
            pass
        try:
            page.keyboard.press("Control+A")
            page.keyboard.press("Backspace")
        except Exception:
            pass
        try:
            locator.fill("")
        except Exception:
            pass
        try:
            if locator.input_value() == "":
                return
        except Exception:
            pass
        try:
            locator.evaluate(
                "(el) => { el.value = ''; el.dispatchEvent(new Event('input', { bubbles: true })); }"
            )
            if locator.input_value() == "":
                return
        except Exception:
            pass
        page.wait_for_timeout(200)


def _ensure_input_value(page, input_locator, text: str, type_delay_ms: int):
    _clear_textarea(page, input_locator)
    if type_delay_ms and int(type_delay_ms) > 0:
        input_locator.click(timeout=2000)
        input_locator.type(text, delay=int(type_delay_ms))
    else:
        input_locator.fill(text)
    try:
        current = input_locator.input_value()
        if current is not None and str(current).strip() == text.strip():
            return
    except Exception:
        return
    page.wait_for_timeout(150)
    _clear_textarea(page, input_locator)
    input_locator.fill(text)


def _read_output(output_locator) -> str:
    # Try JS evaluation first — works for both textarea and div
    try:
        v = output_locator.evaluate(
            "(el) => el ? (el.value !== undefined && el.value !== null && el.value !== '' ? el.value : (el.innerText || el.textContent || '')) : ''"
        )
        if v and str(v).strip():
            return str(v).strip()
    except Exception:
        pass
    # Try textarea value
    try:
        v = output_locator.input_value()
        if v and str(v).strip():
            return str(v).strip()
    except Exception:
        pass
    # Try inner_text (for div-based outputs)
    try:
        v = output_locator.inner_text()
        if v and str(v).strip():
            return str(v).strip()
    except Exception:
        pass
    # Try text_content
    try:
        v = output_locator.text_content()
        if v and str(v).strip():
            return str(v).strip()
    except Exception:
        pass
    return ""


def _find_swifttranslator_locators(page, timeout_ms: int):
    """
    Auto-detect input and output elements for swifttranslator.com.
    Strategy:
      1. Look for textareas with Singlish/English placeholder (input) and
         Sinhala/output placeholder (output).
      2. Fall back to first two visible textareas.
      3. Fall back to first visible textarea (input) + first visible
         readonly/disabled textarea or contenteditable div (output).
    """
    deadline = time.time() + (max(1, timeout_ms) / 1000)

    while time.time() < deadline:
        _dismiss_overlays(page)

        # Strategy 1: placeholder-based detection
        try:
            placeholders = page.evaluate("""
                () => Array.from(document.querySelectorAll('textarea')).map((t, i) => ({
                    index: i,
                    placeholder: (t.placeholder || '').toLowerCase(),
                    readonly: t.readOnly,
                    disabled: t.disabled,
                    visible: !!(t.offsetParent),
                    id: t.id || '',
                    name: t.name || '',
                    className: t.className || ''
                }))
            """)

            input_idx = None
            output_idx = None

            singlish_keywords = ['singlish', 'english', 'input', 'type here', 'enter']
            sinhala_keywords = ['sinhala', 'output', 'result', 'translation']

            for t in placeholders:
                if not t['visible']:
                    continue
                ph = t['placeholder']
                id_cls = (t['id'] + ' ' + t['className']).lower()
                combined = ph + ' ' + id_cls

                if input_idx is None:
                    for kw in singlish_keywords:
                        if kw in combined:
                            input_idx = t['index']
                            break

                if output_idx is None:
                    for kw in sinhala_keywords:
                        if kw in combined:
                            output_idx = t['index']
                            break

            if input_idx is not None and output_idx is not None and input_idx != output_idx:
                print(f"Found by placeholder: input[{input_idx}], output[{output_idx}]")
                return (
                    page.locator("textarea").nth(input_idx),
                    page.locator("textarea").nth(output_idx),
                )

            # Strategy 2: readonly/disabled textarea as output
            if input_idx is None:
                visible_textareas = [t for t in placeholders if t['visible']]
                writable = [t for t in visible_textareas if not t['readonly'] and not t['disabled']]
                readonly = [t for t in visible_textareas if t['readonly'] or t['disabled']]
                if writable and readonly:
                    print(f"Found by readonly: input[{writable[0]['index']}], output[{readonly[0]['index']}]")
                    return (
                        page.locator("textarea").nth(writable[0]['index']),
                        page.locator("textarea").nth(readonly[0]['index']),
                    )

        except Exception as e:
            print(f"Debug placeholder scan error: {e}")

        # Strategy 3: two visible textareas — first=input, second=output
        try:
            count = page.locator("textarea").count()
            visible = []
            for i in range(count):
                loc = page.locator("textarea").nth(i)
                if loc.is_visible():
                    visible.append((i, loc))
            if len(visible) >= 2:
                print(f"Fallback: using first two visible textareas as input/output")
                return visible[0][1], visible[1][1]
        except Exception as e:
            print(f"Debug textarea scan error: {e}")

        # Strategy 4: contenteditable div as output
        try:
            textareas = [t for t in page.locator("textarea").all() if t.is_visible()]
            if textareas:
                divs = page.locator("div[contenteditable='true']").all()
                editable_divs = [d for d in divs if d.is_visible()]
                if editable_divs:
                    print("Fallback: textarea input + contenteditable div output")
                    return textareas[0], editable_divs[0]
        except Exception as e:
            print(f"Debug contenteditable scan: {e}")

        page.wait_for_timeout(1000)

    # Last resort debug dump
    try:
        meta = page.evaluate("""
            () => Array.from(document.querySelectorAll('textarea')).map(t => ({
                placeholder: t.getAttribute('placeholder') || '',
                disabled: !!t.disabled,
                readOnly: !!t.readOnly,
                visible: !!(t.offsetParent),
                id: t.id,
                className: t.className
            }))
        """)
        print("Debug textarea meta:", meta)
    except Exception as e:
        print("Debug: failed to read textarea meta:", e)

    raise RuntimeError(
        "Could not find input/output elements on the page. "
        "Please open swifttranslator.com manually and check the page structure."
    )


def _parse_args():
    parser = argparse.ArgumentParser()
    parser.add_argument("--excel", default=_pick_existing_path(DEFAULT_EXCEL_CANDIDATES))
    parser.add_argument("--sheet", default=DEFAULT_SHEET_NAME)
    parser.add_argument("--header-row", type=int, default=0)
    parser.add_argument("--max-header-scan-rows", type=int, default=30)
    parser.add_argument("--input-col", default=None)
    parser.add_argument("--expected-col", default=None)
    parser.add_argument("--actual-col", default=None)
    parser.add_argument("--status-col", default=None)
    parser.add_argument("--url", default=DEFAULT_FRONTEND_URL)
    parser.add_argument("--output", default=None)
    parser.add_argument("--save-every", type=int, default=1)
    parser.add_argument("--headless", action="store_true", default=False)
    parser.add_argument("--wait-ms", type=int, default=DEFAULT_WAIT_MS)
    parser.add_argument("--retries", type=int, default=DEFAULT_RETRIES)
    parser.add_argument("--retry-wait-ms", type=int, default=DEFAULT_RETRY_WAIT_MS)
    parser.add_argument("--type-delay-ms", type=int, default=DEFAULT_TYPE_DELAY_MS)
    parser.add_argument("--timeout-ms", type=int, default=DEFAULT_TIMEOUT_MS)
    parser.add_argument("--slow-mo-ms", type=int, default=DEFAULT_SLOW_MO_MS)
    parser.add_argument("--keep-open", action="store_true", default=False)
    return parser.parse_args()


def run_test():
    _configure_stdout()
    args = _parse_args()

    if args.output is None:
        args.output = args.excel

    if not args.excel or not os.path.exists(args.excel):
        print(f"Error: Excel file '{args.excel}' not found.")
        print("Use --excel to specify the path. Example:")
        print('  python test_automation.py --excel "IT23864092- Test cases.xlsx"')
        return

    try:
        wb = openpyxl.load_workbook(args.excel)
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return

    if args.sheet and args.sheet in wb.sheetnames:
        ws = wb[args.sheet]
    else:
        ws = wb.active
        print(f"Sheet '{args.sheet}' not found. Using active sheet: '{ws.title}'")

    header_row = int(args.header_row or 0)
    if header_row <= 0:
        header_row = _find_header_row(ws, int(args.max_header_scan_rows))
    print(f"Using header row: {header_row}")

    header_values = _header_values(ws, header_row)

    input_col_idx = _find_column_index(header_values, args.input_col, DEFAULT_INPUT_COLUMN_CANDIDATES)
    expected_col_idx = _find_column_index(header_values, args.expected_col, DEFAULT_EXPECTED_COLUMN_CANDIDATES)

    if not input_col_idx:
        printable = [str(v) if v is not None else "" for v in header_values]
        print("Error: Could not find the Input column.")
        print(f"Header row {header_row} columns: {printable}")
        return

    actual_col_name = args.actual_col or "Actual output"
    status_col_name = args.status_col or "Status"

    actual_col_idx = _find_column_index(header_values, args.actual_col, DEFAULT_ACTUAL_COLUMN_CANDIDATES)
    status_col_idx = _find_column_index(header_values, args.status_col, DEFAULT_STATUS_COLUMN_CANDIDATES)

    actual_col_idx = actual_col_idx or _ensure_column(ws, header_row, header_values, actual_col_name)
    status_col_idx = status_col_idx or _ensure_column(ws, header_row, header_values, status_col_name)

    rows_total = max(0, int(ws.max_row or 0) - header_row)
    print(f"Starting test with {rows_total} rows...")
    print(f"URL: {args.url}")
    print(f"Excel: {args.excel}")

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=args.headless,
            slow_mo=max(0, int(args.slow_mo_ms))
        )
        page = browser.new_page()
        page.set_default_timeout(max(1000, int(args.timeout_ms)))

        # Open the page
        try:
            page.goto(args.url, wait_until="domcontentloaded")
            try:
                page.wait_for_load_state("networkidle", timeout=15000)
            except Exception:
                pass
            page.wait_for_selector("textarea", timeout=max(1000, int(args.timeout_ms)))
            print("Page loaded successfully.")
        except Exception as e:
            print(f"Error loading page: {e}")
            browser.close()
            return

        # Locate input and output elements
        try:
            input_locator, output_locator = _find_swifttranslator_locators(page, int(args.timeout_ms))
            print("Input and output elements located successfully.")
        except Exception as e:
            print(f"Error locating page elements: {e}")
            browser.close()
            return

        # Run through each test row
        processed = 0
        for row_index in range(header_row + 1, int(ws.max_row or 0) + 1):
            if not _is_top_left_of_merged_cell(ws, row_index, input_col_idx):
                continue

            input_cell = _merged_top_left_cell(ws, row_index, input_col_idx)
            input_value = input_cell.value
            singlish_input = str(input_value).strip() if input_value is not None else ""
            if not singlish_input:
                continue

            expected_value = (
                _merged_top_left_cell(ws, row_index, expected_col_idx).value
                if expected_col_idx else None
            )
            expected_sinhala = str(expected_value).strip() if expected_value is not None else ""

            print(f"Testing [Row {row_index}]: {singlish_input[:60]}{'...' if len(singlish_input) > 60 else ''}")

            try:
                _dismiss_overlays(page)
                prev_output = _read_output(output_locator)

                _ensure_input_value(page, input_locator, singlish_input, int(args.type_delay_ms))

                # Click Transliterate button if present (e.g. pixelssuite.com)
                try:
                    btn = page.get_by_role("button", name="Transliterate").first
                    if btn.is_visible():
                        btn.click(timeout=3000)
                        print("  [Info] Clicked Transliterate button")
                except Exception:
                    pass

                page.wait_for_timeout(max(0, int(args.wait_ms)))

                actual_output = ""
                tries = max(1, int(args.retries))
                for i in range(tries):
                    current = _read_output(output_locator)
                    if i == 0:
                        try:
                            raw = output_locator.evaluate("(el) => el ? JSON.stringify({tag: el.tagName, value: (el.value||'').substring(0,80), innerText: (el.innerText||'').substring(0,80), placeholder: el.placeholder}) : 'null'")
                            print(f"  [Debug] {raw[:200]}")
                        except Exception as de:
                            print(f"  [Debug] inspect error: {de}")
                    if not current:
                        page.wait_for_timeout(max(0, int(args.retry_wait_ms)))
                        continue
                    if prev_output and current == prev_output:
                        page.wait_for_timeout(max(0, int(args.retry_wait_ms)))
                        continue
                    if current:
                        actual_output = current
                        break
                    page.wait_for_timeout(max(0, int(args.retry_wait_ms)))

                _set_cell_value(ws, row_index, actual_col_idx, actual_output)

                if expected_sinhala:
                    status = "Pass" if actual_output.strip() == expected_sinhala.strip() else "Fail"
                else:
                    status = "Collected"
                _set_cell_value(ws, row_index, status_col_idx, status)

                print(f"  -> {status} | Output: {actual_output[:50]}{'...' if len(actual_output) > 50 else ''}")
                processed += 1

                if args.save_every and int(args.save_every) > 0 and processed % int(args.save_every) == 0:
                    try:
                        wb.save(args.output)
                    except Exception as save_err:
                        print(f"  Warning: Could not save mid-run: {save_err}")

            except Exception as e:
                print(f"  Error in row {row_index}: {e}")
                try:
                    _set_cell_value(ws, row_index, status_col_idx, "Error")
                except Exception:
                    pass
                if args.save_every and int(args.save_every) > 0:
                    try:
                        wb.save(args.output)
                    except Exception:
                        pass

        if args.keep_open and not args.headless:
            try:
                wb.save(args.output)
            except Exception:
                pass
            print("Keeping browser open. Press CTRL+C to stop.")
            try:
                while True:
                    page.wait_for_timeout(1000)
            except KeyboardInterrupt:
                pass

        browser.close()

    try:
        wb.save(args.output)
        print(f"\nDone! Results saved to: {args.output}")
        print(f"Total rows processed: {processed}")
    except Exception as e:
        print(f"Error saving results: {e}")


if __name__ == "__main__":
    run_test()
