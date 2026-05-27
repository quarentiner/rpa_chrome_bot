#!/usr/bin/env python3
"""
Chrome web form automation bot.

Reads records from CSV or Excel, uses a field mapping file to fill a form in Chrome,
and submits each record one by one as a human would.

Supported field types:
- text
- textarea
- select
- checkbox
- radio
- date
- number

Notes:
- Use CSS or XPath selectors in the mapping file.
- For HTML5 date inputs, the script sets the value and dispatches input/change events.
- For checkboxes, truthy values like Yes/True/1/Checked will tick the box.
"""

from __future__ import annotations

import argparse
import csv
import json
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional

from selenium import webdriver
from selenium.common.exceptions import TimeoutException, NoSuchElementException, WebDriverException
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select, WebDriverWait

try:
    import openpyxl
except ImportError:
    openpyxl = None


TRUTHY = {"y", "yes", "true", "1", "checked", "on"}


@dataclass
class MappingRow:
    field_name: str
    source_column: str
    selector: str
    selector_type: str
    field_type: str
    required: bool = False
    options: str = ""
    notes: str = ""


def read_csv(path: Path) -> List[Dict[str, Any]]:
    with path.open("r", newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def read_excel(path: Path) -> Dict[str, List[Dict[str, Any]]]:
    if openpyxl is None:
        raise RuntimeError("openpyxl is required for Excel input. Install with: pip install openpyxl")
    wb = openpyxl.load_workbook(path, data_only=True)
    result: Dict[str, List[Dict[str, Any]]] = {}
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            result[sheet] = []
            continue
        headers = [str(h) if h is not None else "" for h in rows[0]]
        data: List[Dict[str, Any]] = []
        for row in rows[1:]:
            item = {}
            for idx, header in enumerate(headers):
                if header:
                    item[header] = row[idx] if idx < len(row) else None
            data.append(item)
        result[sheet] = data
    return result


def load_records(path: Path, sheet: str = "Records") -> List[Dict[str, Any]]:
    if path.suffix.lower() in {".csv"}:
        return read_csv(path)
    data = read_excel(path)
    if sheet not in data:
        raise KeyError(f"Sheet '{sheet}' not found in {path.name}. Available sheets: {', '.join(data)}")
    return data[sheet]


def load_mapping(path: Path, sheet: str = "Mapping") -> List[MappingRow]:
    rows: List[Dict[str, Any]]
    if path.suffix.lower() in {".csv"}:
        rows = read_csv(path)
    else:
        data = read_excel(path)
        if sheet not in data:
            raise KeyError(f"Sheet '{sheet}' not found in {path.name}. Available sheets: {', '.join(data)}")
        rows = data[sheet]

    mapping: List[MappingRow] = []
    for row in rows:
        mapping.append(
            MappingRow(
                field_name=str(row.get("field_name", "")).strip(),
                source_column=str(row.get("source_column", "")).strip(),
                selector=str(row.get("selector", "")).strip(),
                selector_type=str(row.get("selector_type", "css")).strip().lower(),
                field_type=str(row.get("field_type", "text")).strip().lower(),
                required=str(row.get("required", "")).strip().upper() in {"TRUE", "YES", "1"},
                options=str(row.get("options", "")).strip(),
                notes=str(row.get("notes", "")).strip(),
            )
        )
    return mapping


def is_truthy(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in TRUTHY


def locate(driver, selector: str, selector_type: str):
    by = By.CSS_SELECTOR if selector_type == "css" else By.XPATH
    return driver.find_element(by, selector)


def js_set_value(driver, element, value: str) -> None:
    driver.execute_script(
        """
        const el = arguments[0];
        const value = arguments[1];
        const prototype = Object.getPrototypeOf(el);
        const descriptor = Object.getOwnPropertyDescriptor(prototype, 'value') ||
                           Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
        if (descriptor && descriptor.set) {
            descriptor.set.call(el, value);
        } else {
            el.value = value;
        }
        el.dispatchEvent(new Event('input', { bubbles: true }));
        el.dispatchEvent(new Event('change', { bubbles: true }));
        """,
        element,
        value,
    )


def fill_field(driver, record: Dict[str, Any], mapping: MappingRow, wait: WebDriverWait) -> None:
    if not mapping.selector:
        return

    raw_value = record.get(mapping.source_column, "")
    element = wait.until(lambda d: locate(d, mapping.selector, mapping.selector_type))

    if mapping.field_type in {"text", "textarea", "number"}:
        element.click()
        element.send_keys(Keys.CONTROL, "a")
        element.send_keys(str(raw_value) if raw_value is not None else "")
        return

    if mapping.field_type == "date":
        value = "" if raw_value is None else str(raw_value)
        js_set_value(driver, element, value)
        return

    if mapping.field_type == "select":
        select = Select(element)
        value = "" if raw_value is None else str(raw_value).strip()
        if not value:
            if mapping.required:
                raise ValueError(f"Required select '{mapping.field_name}' has no value.")
            return
        try:
            select.select_by_visible_text(value)
        except NoSuchElementException:
            select.select_by_value(value)
        return

    if mapping.field_type == "checkbox":
        should_check = is_truthy(raw_value)
        if element.is_selected() != should_check:
            element.click()
        return

    if mapping.field_type == "radio":
        if is_truthy(raw_value):
            element.click()
        return

    raise ValueError(f"Unsupported field_type: {mapping.field_type}")


def submit_record(driver, submit_selector: str, submit_selector_type: str, wait: WebDriverWait, confirmation_selector: Optional[str] = None) -> None:
    submit = wait.until(lambda d: locate(d, submit_selector, submit_selector_type))
    submit.click()

    if confirmation_selector:
        wait.until(lambda d: locate(d, confirmation_selector, "css").is_displayed())
    else:
        time.sleep(0.5)


def demo_verify(driver, expected_count: int, timeout_sec: int = 10) -> None:
    wait = WebDriverWait(driver, timeout_sec)
    wait.until(lambda d: d.find_element(By.CSS_SELECTOR, "#submitted_log").find_elements(By.TAG_NAME, "tr"))
    rows = driver.find_elements(By.CSS_SELECTOR, "#submitted_log tr")
    if len(rows) != expected_count:
        raise RuntimeError(f"Demo verification failed: expected {expected_count} rows, found {len(rows)}.")


def build_driver(headless: bool = False) -> webdriver.Chrome:
    options = Options()
    options.add_argument("--start-maximized")
    if headless:
        options.add_argument("--headless=new")
    # Selenium Manager (bundled with Selenium 4.6+) can discover/download a matching driver.
    return webdriver.Chrome(options=options)


def main() -> int:
    parser = argparse.ArgumentParser(description="Chrome web form automation bot")
    parser.add_argument("--input", required=True, help="Input CSV or Excel workbook path")
    parser.add_argument("--mapping", required=True, help="Field mapping CSV or Excel path")
    parser.add_argument("--url", required=True, help="Target application URL or file:/// path")
    parser.add_argument("--submit-selector", default="#submit_btn", help="Submit button selector")
    parser.add_argument("--submit-selector-type", default="css", choices=["css", "xpath"], help="Selector type for the submit button")
    parser.add_argument("--confirmation-selector", default="#status_message", help="Optional confirmation selector")
    parser.add_argument("--input-sheet", default="Records", help="Excel sheet name for input records")
    parser.add_argument("--mapping-sheet", default="Mapping", help="Excel sheet name for field mapping")
    parser.add_argument("--output", default="results.csv", help="Output CSV for pass/fail results")
    parser.add_argument("--headless", action="store_true", help="Run Chrome headless")
    args = parser.parse_args()

    input_path = Path(args.input).expanduser().resolve()
    mapping_path = Path(args.mapping).expanduser().resolve()
    records = load_records(input_path, sheet=args.input_sheet)
    mappings = load_mapping(mapping_path, sheet=args.mapping_sheet)

    if not records:
        print("No input records found.", file=sys.stderr)
        return 2

    driver = build_driver(headless=args.headless)
    wait = WebDriverWait(driver, 15)
    results: List[Dict[str, Any]] = []

    try:
        driver.get(args.url)
        for idx, record in enumerate(records, start=1):
            try:
                for mapping in mappings:
                    fill_field(driver, record, mapping, wait)

                submit_record(
                    driver,
                    submit_selector=args.submit_selector,
                    submit_selector_type=args.submit_selector_type,
                    wait=wait,
                    confirmation_selector=args.confirmation_selector,
                )

                results.append({"row_number": idx, "status": "SUCCESS", "message": ""})
                print(f"[{idx}/{len(records)}] SUCCESS")
            except Exception as exc:
                results.append({"row_number": idx, "status": "FAILED", "message": str(exc)})
                print(f"[{idx}/{len(records)}] FAILED: {exc}", file=sys.stderr)

        out_path = Path(args.output).expanduser().resolve()
        with out_path.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=["row_number", "status", "message"])
            writer.writeheader()
            writer.writerows(results)

        print(f"Results written to {out_path}")
        return 0 if all(r["status"] == "SUCCESS" for r in results) else 1
    finally:
        driver.quit()


if __name__ == "__main__":
    raise SystemExit(main())
