from __future__ import annotations

from pathlib import Path
from typing import Any

import pythoncom
import win32com.client as win32

from .config import normalize_payload


def column_to_index(value: str | int) -> int:
    if isinstance(value, int):
        return value
    text = value.strip().upper()
    if not text.isalpha():
        raise ValueError(f"Invalid Excel column reference: {value!r}")
    result = 0
    for char in text:
        result = result * 26 + (ord(char) - 64)
    return result


def open_excel():
    pythoncom.CoInitialize()
    app = win32.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    return app


def close_excel(app) -> None:
    app.Quit()
    pythoncom.CoUninitialize()


def find_total_row(sheet, locator: dict[str, Any]) -> int:
    column = column_to_index(locator["column"])
    start_row = int(locator.get("start_row", 1))
    end_row = int(locator.get("end_row", 200))
    text = str(locator["text"]).strip()
    for row in range(start_row, end_row + 1):
        cell_text = str(sheet.Cells(row, column).Text).strip()
        if cell_text == text:
            return row
    raise RuntimeError(f"Could not find total row text {text!r}.")


def ensure_table_capacity(sheet, table_spec: dict[str, Any], total_spec: dict[str, Any], item_count: int) -> int:
    total_row = find_total_row(sheet, total_spec["locate"])
    start_row = int(table_spec["start_row"])
    required_total_row = start_row + item_count
    while total_row < required_total_row:
        sheet.Rows(total_row).Insert()
        total_row += 1
    return total_row


def write_field(sheet, spec: dict[str, Any], payload: dict[str, Any]) -> None:
    cell = spec["cell"]
    if "value" in spec:
        value = spec["value"]
    else:
        value = payload.get(spec["payload_key"], "")
    prefix = spec.get("prefix", "")
    suffix = spec.get("suffix", "")
    if isinstance(value, str):
        final_value = f"{prefix}{value}{suffix}"
    else:
        final_value = value
    sheet.Range(cell).Value = final_value


def render_form(template: Path, config: dict[str, Any], payload: dict[str, Any], output: Path) -> Path:
    payload = normalize_payload(payload)
    output.parent.mkdir(parents=True, exist_ok=True)

    app = open_excel()
    workbook = app.Workbooks.Open(str(template.resolve()))

    try:
        sheet = workbook.Worksheets(config["sheet_name"])
        table_spec = config["detail_table"]
        total_spec = config["total"]
        start_row = int(table_spec["start_row"])
        total_row = ensure_table_capacity(sheet, table_spec, total_spec, len(payload["items"]))
        detail_end_row = total_row - 1

        for field in config.get("fields", []):
            write_field(sheet, field, payload)

        columns = {name: column_to_index(col) for name, col in table_spec["columns"].items()}
        first_col = min(columns.values())
        last_col = max(columns.values())

        if table_spec.get("clear_existing_rows", True):
            sheet.Range(
                sheet.Cells(start_row, first_col),
                sheet.Cells(detail_end_row, last_col),
            ).ClearContents()

        for row_index, item in enumerate(payload["items"], start=start_row):
            sheet.Cells(row_index, columns["name"]).Value = item["name"]
            sheet.Cells(row_index, columns["unit"]).Value = item["unit"]
            sheet.Cells(row_index, columns["quantity"]).Value = item["quantity"]
            sheet.Cells(row_index, columns["unit_price"]).Value = item["unit_price"]
            sheet.Cells(row_index, columns["amount"]).Value = item["amount"]
            sheet.Cells(row_index, columns["supplier"]).Value = item["supplier"]

        number_formats = table_spec.get("number_formats", {})
        if "quantity" in number_formats:
            sheet.Range(
                sheet.Cells(start_row, columns["quantity"]),
                sheet.Cells(detail_end_row, columns["quantity"]),
            ).NumberFormat = number_formats["quantity"]
        if "unit_price" in number_formats:
            sheet.Range(
                sheet.Cells(start_row, columns["unit_price"]),
                sheet.Cells(detail_end_row, columns["unit_price"]),
            ).NumberFormat = number_formats["unit_price"]
        if "amount" in number_formats:
            sheet.Range(
                sheet.Cells(start_row, columns["amount"]),
                sheet.Cells(detail_end_row, columns["amount"]),
            ).NumberFormat = number_formats["amount"]

        if table_spec.get("shrink_to_fit", False):
            sheet.Range(
                sheet.Cells(start_row, first_col),
                sheet.Cells(detail_end_row, last_col),
            ).ShrinkToFit = True

        label_column = column_to_index(total_spec["label_column"])
        amount_column = column_to_index(total_spec["amount_column"])
        total_amount = round(sum(float(item["amount"]) for item in payload["items"]), 2)
        sheet.Cells(total_row, label_column).Value = total_spec.get("label_text", "Total")
        sheet.Cells(total_row, amount_column).Value = total_amount
        sheet.Cells(total_row, amount_column).NumberFormat = number_formats.get("amount", "0.00")

        if output.exists():
            output.unlink()
        workbook.SaveAs(str(output.resolve()), FileFormat=workbook.FileFormat)
        return output.resolve()
    finally:
        workbook.Close(SaveChanges=False)
        close_excel(app)


def inspect_template(template: Path, sheet_name: str | None = None, max_rows: int = 25, max_cols: int = 12) -> str:
    app = open_excel()
    workbook = app.Workbooks.Open(str(template.resolve()), ReadOnly=True)
    lines: list[str] = []

    try:
        sheets = [workbook.Worksheets(sheet_name)] if sheet_name else list(workbook.Worksheets)
        for sheet in sheets:
            used = sheet.UsedRange
            lines.append(f"SHEET={sheet.Name}")
            lines.append(f"USED_RANGE={used.Address}")
            row_count = min(int(used.Rows.Count), max_rows)
            col_count = min(int(used.Columns.Count), max_cols)
            for row in range(1, row_count + 1):
                parts: list[str] = []
                for col in range(1, col_count + 1):
                    value = str(sheet.Cells(row, col).Text)
                    if value:
                        parts.append(f"C{col}={value}")
                if parts:
                    lines.append(f"R{row}: " + " | ".join(parts))
    finally:
        workbook.Close(False)
        close_excel(app)

    return "\n".join(lines)
