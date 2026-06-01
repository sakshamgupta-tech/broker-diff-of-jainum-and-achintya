from __future__ import annotations

import csv
import re
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl


DAY_BY_DAY_FILE = "May-26 Day By Day Sheet.xlsx"
UPDATED_FILE_PATTERN = "FY 2026-27 Updated JAINAM DAILY*.xlsx"
OUTPUT_FILE = "gross_match_output.csv"
OUTPUT_EXCEL_FILE = "gross_match_report.xlsx"
TOLERANCE = 1.0


def normalize_text(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def normalize_id(value: Any) -> str:
    return normalize_text(value).upper()


def parse_date(value: Any) -> datetime.date | None:
    if value is None or value == "":
        return None

    if isinstance(value, datetime):
        return value.date()

    text = normalize_text(value)
    for fmt in ("%d.%m.%y", "%d-%m-%y", "%d/%m/%y", "%d.%m.%Y", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass

    return None


def to_number(value: Any) -> float | None:
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)

    text = normalize_text(value).replace(",", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def resolve_updated_file(base_dir: Path) -> Path:
    files = [
        path
        for path in base_dir.glob(UPDATED_FILE_PATTERN)
        if not path.name.startswith("~$")
    ]
    if not files:
        raise FileNotFoundError(f"No file found matching {UPDATED_FILE_PATTERN}")
    return max(files, key=lambda path: path.stat().st_mtime)


def find_header_columns(ws: openpyxl.worksheet.worksheet.Worksheet) -> tuple[int, dict[str, int]] | None:
    wanted = {"ID", "GROSS"}
    for row in range(1, min(ws.max_row, 20) + 1):
        columns: dict[str, int] = {}
        for col in range(1, ws.max_column + 1):
            text = normalize_text(ws.cell(row, col).value).upper()
            if text in {"ID", "IDS"}:
                columns["ID"] = col
            elif text == "GROSS":
                columns["GROSS"] = col
            elif text in {"DATE", "DATES"}:
                columns["DATE"] = col
        if wanted.issubset(columns):
            return row, columns
    return None


def extract_row_wise_records(ws: openpyxl.worksheet.worksheet.Worksheet) -> list[dict[str, Any]]:
    header = find_header_columns(ws)
    if not header:
        return []

    header_row, columns = header
    id_col = columns["ID"]
    gross_col = columns["GROSS"]
    date_col = columns.get("DATE", id_col + 1)
    records: list[dict[str, Any]] = []

    for row in range(header_row + 1, ws.max_row + 1):
        client_id = normalize_id(ws.cell(row, id_col).value)
        date_value = parse_date(ws.cell(row, date_col).value)
        gross = to_number(ws.cell(row, gross_col).value)

        if not client_id and not date_value and gross is None:
            continue
        if not client_id or date_value is None or gross is None:
            continue

        records.append(
            {
                "source_sheet": ws.title,
                "source_code": normalize_text(ws.cell(row, 1).value),
                "id": client_id,
                "date": date_value,
                "day_by_day_gross": gross,
                "source_cell": ws.cell(row, gross_col).coordinate,
            }
        )

    return records


def extract_bracket_id_records(ws: openpyxl.worksheet.worksheet.Worksheet) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []

    for header_row in range(1, ws.max_row + 1):
        for col in range(1, ws.max_column + 1):
            header = normalize_text(ws.cell(header_row, col).value)
            match = re.search(r"\(([^()]+)\)", header)
            if not match:
                continue

            client_id = normalize_id(match.group(1))
            gross_col = None
            gross_header_row = None

            for search_row in range(header_row + 1, min(header_row + 5, ws.max_row) + 1):
                for search_col in range(max(1, col - 3), min(ws.max_column, col + 3) + 1):
                    if normalize_text(ws.cell(search_row, search_col).value).upper() == "GROSS":
                        gross_col = search_col
                        gross_header_row = search_row
                        break
                if gross_col:
                    break

            if not gross_col or not gross_header_row:
                continue

            date_col = max(1, gross_col - 3)
            block_end_row = ws.max_row + 1
            for next_row in range(gross_header_row + 1, ws.max_row + 1):
                row_values = [normalize_text(ws.cell(next_row, c).value) for c in range(1, ws.max_column + 1)]
                if any(re.search(r"\([^()]+\)", value) for value in row_values):
                    block_end_row = next_row
                    break

            for row in range(gross_header_row + 1, ws.max_row + 1):
                if row >= block_end_row:
                    break

                date_value = parse_date(ws.cell(row, date_col).value)
                gross = to_number(ws.cell(row, gross_col).value)

                if date_value is None and gross is None:
                    continue
                if date_value is None or gross is None:
                    continue

                records.append(
                    {
                        "source_sheet": ws.title,
                        "source_code": normalize_text(ws.cell(header_row, col).value).split("(")[0],
                        "id": client_id,
                        "date": date_value,
                        "day_by_day_gross": gross,
                        "source_cell": ws.cell(row, gross_col).coordinate,
                    }
                )

    return records


def extract_day_by_day_records(path: Path) -> list[dict[str, Any]]:
    wb = openpyxl.load_workbook(path, data_only=True)
    records: list[dict[str, Any]] = []

    for ws in wb.worksheets:
        sheet_records = extract_row_wise_records(ws)
        if not sheet_records:
            sheet_records = extract_bracket_id_records(ws)
        records.extend(sheet_records)

    return records


def build_updated_index(path: Path) -> dict[tuple[str, datetime.date], dict[str, Any]]:
    wb = openpyxl.load_workbook(path, data_only=True)
    index: dict[tuple[str, datetime.date], dict[str, Any]] = {}

    for ws in wb.worksheets:
        mtm_row = None
        for row in range(1, min(ws.max_row, 30) + 1):
            if normalize_text(ws.cell(row, 1).value).upper() == "MTM":
                mtm_row = row
                break
        if mtm_row is None:
            continue

        date_columns: dict[int, datetime.date] = {}
        for col in range(1, ws.max_column + 1):
            date_value = parse_date(ws.cell(mtm_row, col).value)
            if date_value:
                date_columns[col] = date_value

        start_row = mtm_row + 2
        for row in range(start_row, ws.max_row + 1):
            marker = normalize_text(ws.cell(row, 1).value).upper()
            if marker in {"CAPITAL DEPLOYED"}:
                break
            if normalize_text(ws.cell(row, 3).value).upper() == "SUM OF AVG CAP DEPLOYED":
                break

            client_id = normalize_id(ws.cell(row, 1).value)
            if not client_id:
                continue

            for col, date_value in date_columns.items():
                gross = to_number(ws.cell(row, col).value)
                index[(client_id, date_value)] = {
                    "updated_gross": gross,
                    "updated_sheet": ws.title,
                    "updated_cell": ws.cell(row, col).coordinate,
                }

    return index


def build_allocation_index(path: Path) -> dict[tuple[str, datetime.date], dict[str, Any]]:
    wb = openpyxl.load_workbook(path, data_only=True)
    index: dict[tuple[str, datetime.date], dict[str, Any]] = {}

    for ws in wb.worksheets:
        mtm_row = None
        for row in range(1, min(ws.max_row, 30) + 1):
            if normalize_text(ws.cell(row, 1).value).upper() == "MTM":
                mtm_row = row
                break
        if mtm_row is None:
            continue

        date_columns: dict[int, datetime.date] = {}
        for col in range(1, ws.max_column + 1):
            date_value = parse_date(ws.cell(mtm_row, col).value)
            if date_value:
                date_columns[col] = date_value

        capital_row = None
        for row in range(mtm_row + 1, ws.max_row + 1):
            if normalize_text(ws.cell(row, 1).value).upper() == "CAPITAL DEPLOYED":
                capital_row = row
                break
        if capital_row is None:
            continue

        for row in range(capital_row + 2, ws.max_row + 1):
            client_id = normalize_id(ws.cell(row, 1).value)
            if not client_id:
                continue

            for col, date_value in date_columns.items():
                allocation = to_number(ws.cell(row, col).value)
                index[(client_id, date_value)] = {
                    "updated_allocation": allocation,
                    "allocation_sheet": ws.title,
                }

    return index


def compare_records(
    day_records: list[dict[str, Any]],
    updated_index: dict[tuple[str, datetime.date], dict[str, Any]],
    allocation_index: dict[tuple[str, datetime.date], dict[str, Any]],
) -> list[dict[str, Any]]:
    output: list[dict[str, Any]] = []

    for record in day_records:
        key = (record["id"], record["date"])
        updated = updated_index.get(key)
        allocation = allocation_index.get(key)
        day_gross = record["day_by_day_gross"]
        updated_gross = updated["updated_gross"] if updated else None

        if updated is None:
            status = "NOT FOUND IN UPDATED"
            difference = None
        elif day_gross is None and updated_gross is None:
            status = "MATCH"
            difference = 0.0
        elif day_gross is None or updated_gross is None:
            status = "NOT MATCH"
            difference = None
        else:
            difference = updated_gross - day_gross
            status = "MATCH" if abs(difference) <= TOLERANCE else "NOT MATCH"

        output.append(
            {
                "source_sheet": record["source_sheet"],
                "id": record["id"],
                "date": record["date"].strftime("%d-%m-%Y"),
                "day_by_day_gross": day_gross,
                "updated_gross": updated_gross,
                "difference_updated_minus_day_by_day": difference,
                "status": status,
                "updated_allocation": allocation["updated_allocation"] if allocation else None,
                "updated_sheet": updated["updated_sheet"] if updated else "",
            }
        )

    return output


def write_csv(rows: list[dict[str, Any]], path: Path) -> None:
    fieldnames = [
        "source_sheet",
        "id",
        "date",
        "day_by_day_gross",
        "updated_gross",
        "difference_updated_minus_day_by_day",
        "status",
        "updated_allocation",
        "updated_sheet",
    ]

    try:
        csv_file = path.open("w", newline="", encoding="utf-8")
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = path.with_name(f"{path.stem}_{timestamp}{path.suffix}")
        csv_file = path.open("w", newline="", encoding="utf-8")

    with csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    write_csv.output_path = path


def safe_sheet_name(name: str, used_names: set[str]) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", "_", name)[:31] or "Sheet"
    candidate = cleaned
    counter = 1
    while candidate in used_names:
        suffix = f"_{counter}"
        candidate = f"{cleaned[:31 - len(suffix)]}{suffix}"
        counter += 1
    used_names.add(candidate)
    return candidate


def numeric_values(rows: list[dict[str, Any]], field: str) -> list[float]:
    values: list[float] = []
    for row in rows:
        value = row.get(field)
        if isinstance(value, (int, float)):
            values.append(float(value))
    return values


def build_user_summary(rows: list[dict[str, Any]]) -> dict[str, Any]:
    differences = numeric_values(rows, "difference_updated_minus_day_by_day")
    allocations = numeric_values(rows, "updated_allocation")
    overall_abs_diff = sum(abs(value) for value in differences)
    avg_allocation = sum(allocations) / len(allocations) if allocations else None
    one_percent = avg_allocation * 0.01 if avg_allocation is not None else None

    if one_percent is None:
        result = "NO ALLOCATION"
    elif overall_abs_diff > one_percent:
        result = "RED"
    else:
        result = "GREEN"

    return {
        "id": rows[0]["id"] if rows else "",
        "overall_abs_diff": overall_abs_diff,
        "avg_allocation": avg_allocation,
        "one_percent_of_avg_allocation": one_percent,
        "result": result,
    }


def apply_result_fill(cell: openpyxl.cell.cell.Cell, result: str) -> None:
    if result == "RED":
        cell.fill = openpyxl.styles.PatternFill("solid", fgColor="FFFF9999")
    elif result == "GREEN":
        cell.fill = openpyxl.styles.PatternFill("solid", fgColor="FFB6D7A8")
    else:
        cell.fill = openpyxl.styles.PatternFill("solid", fgColor="FFD9EAD3")


def append_summary_below_data(ws: openpyxl.worksheet.worksheet.Worksheet, rows: list[dict[str, Any]]) -> None:
    summary = build_user_summary(rows)
    start_row = ws.max_row + 3
    ws.cell(start_row, 1, "Summary").font = openpyxl.styles.Font(bold=True)

    labels = [
        ("Overall Abs Diff", summary["overall_abs_diff"]),
        ("Avg Allocation", summary["avg_allocation"]),
        ("1% of Avg Allocation", summary["one_percent_of_avg_allocation"]),
        ("Result", summary["result"]),
    ]
    for offset, (label, value) in enumerate(labels, start=1):
        ws.cell(start_row + offset, 1, label).font = openpyxl.styles.Font(bold=True)
        value_cell = ws.cell(start_row + offset, 2, value)
        if label == "Result":
            apply_result_fill(value_cell, summary["result"])
            value_cell.font = openpyxl.styles.Font(bold=True)


def write_summary_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    summary_rows: list[dict[str, Any]],
) -> None:
    fieldnames = [
        "id",
        "overall_abs_diff",
        "avg_allocation",
        "one_percent_of_avg_allocation",
        "result",
    ]
    ws.append(fieldnames)
    for summary in summary_rows:
        ws.append([summary.get(field) for field in fieldnames])
        apply_result_fill(ws.cell(ws.max_row, len(fieldnames)), summary["result"])

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = openpyxl.styles.Font(bold=True)
    for column_cells in ws.columns:
        max_length = max(len(normalize_text(cell.value)) for cell in column_cells)
        ws.column_dimensions[column_cells[0].column_letter].width = min(max(max_length + 2, 12), 35)


def write_excel_report(rows: list[dict[str, Any]], path: Path) -> None:
    fieldnames = [
        "source_sheet",
        "id",
        "date",
        "day_by_day_gross",
        "updated_gross",
        "difference_updated_minus_day_by_day",
        "status",
        "updated_allocation",
        "updated_sheet",
    ]
    sorted_rows = sorted(
        rows,
        key=lambda row: (
            row["id"],
            datetime.strptime(row["date"], "%d-%m-%Y"),
            row["source_sheet"],
        ),
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Main"
    write_rows_to_sheet(ws, sorted_rows, fieldnames)

    used_names = {"Main"}
    summary_rows: list[dict[str, Any]] = []
    for client_id in sorted({row["id"] for row in sorted_rows}):
        id_rows = [row for row in sorted_rows if row["id"] == client_id]
        summary_rows.append(build_user_summary(id_rows))
        id_ws = wb.create_sheet(safe_sheet_name(client_id, used_names))
        write_rows_to_sheet(id_ws, id_rows, fieldnames)
        append_summary_below_data(id_ws, id_rows)

    append_main_summary_below_data(ws, summary_rows)
    summary_ws = wb.create_sheet("ID Summary", 1)
    write_summary_sheet(ws=summary_ws, summary_rows=summary_rows)

    try:
        wb.save(path)
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = path.with_name(f"{path.stem}_{timestamp}{path.suffix}")
        wb.save(path)

    write_excel_report.output_path = path


def write_rows_to_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    rows: list[dict[str, Any]],
    fieldnames: list[str],
) -> None:
    ws.append(fieldnames)
    for row in rows:
        ws.append([row.get(field) for field in fieldnames])

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for column_cells in ws.columns:
        max_length = max(len(normalize_text(cell.value)) for cell in column_cells)
        ws.column_dimensions[column_cells[0].column_letter].width = min(max(max_length + 2, 12), 35)

    for cell in ws[1]:
        cell.font = openpyxl.styles.Font(bold=True)


def append_main_summary_below_data(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    summary_rows: list[dict[str, Any]],
) -> None:
    start_row = ws.max_row + 3
    headers = [
        "id",
        "overall_abs_diff",
        "avg_allocation",
        "one_percent_of_avg_allocation",
        "result",
    ]
    ws.cell(start_row, 1, "ID Wise Summary").font = openpyxl.styles.Font(bold=True)
    for col, header in enumerate(headers, start=1):
        ws.cell(start_row + 1, col, header).font = openpyxl.styles.Font(bold=True)

    for summary in summary_rows:
        ws.append([summary.get(header) for header in headers])
        apply_result_fill(ws.cell(ws.max_row, len(headers)), summary["result"])


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    day_by_day_path = base_dir / DAY_BY_DAY_FILE
    updated_path = resolve_updated_file(base_dir)
    output_path = base_dir / OUTPUT_FILE
    excel_output_path = base_dir / OUTPUT_EXCEL_FILE

    day_records = extract_day_by_day_records(day_by_day_path)
    updated_index = build_updated_index(updated_path)
    allocation_index = build_allocation_index(updated_path)
    rows = compare_records(day_records, updated_index, allocation_index)
    write_csv(rows, output_path)
    created_path = getattr(write_csv, "output_path", output_path)
    write_excel_report(rows, excel_output_path)
    created_excel_path = getattr(write_excel_report, "output_path", excel_output_path)

    match_count = sum(1 for row in rows if row["status"] == "MATCH")
    not_match_count = sum(1 for row in rows if row["status"] == "NOT MATCH")
    not_found_count = sum(1 for row in rows if row["status"] == "NOT FOUND IN UPDATED")

    print(f"Updated file used: {updated_path}")
    print(f"Created: {created_path}")
    print(f"Created Excel report: {created_excel_path}")
    print(f"Compared rows: {len(rows)}")
    print(f"MATCH: {match_count}")
    print(f"NOT MATCH: {not_match_count}")
    print(f"NOT FOUND IN UPDATED: {not_found_count}")


if __name__ == "__main__":
    main()
