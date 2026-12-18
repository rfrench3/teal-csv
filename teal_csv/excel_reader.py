import csv
import io

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple


def get_sheet_names(filepath: str) -> list[str]:
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _parse_region(start_cell: str, end_cell: str) -> tuple[int, int, int, int]:
    try:
        start_row, start_col = coordinate_to_tuple(start_cell.strip().upper())
        end_row, end_col = coordinate_to_tuple(end_cell.strip().upper())
    except ValueError as e:
        raise ValueError(
            f"Invalid cell range '{start_cell}:{end_cell}'. Use Excel coordinates like C10 and CT83."
        ) from e

    min_row, max_row = min(start_row, end_row), max(start_row, end_row)
    min_col, max_col = min(start_col, end_col), max(start_col, end_col)
    return min_row, max_row, min_col, max_col


def excel_region_to_csv_stream(
    filepath: str,
    sheet_name: str,
    start_cell: str = "C10",
    end_cell: str = "CT83",
) -> io.StringIO:
    min_row, max_row, min_col, max_col = _parse_region(start_cell, end_cell)
    expected_width = max_col - min_col + 1

    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Sheet '{sheet_name}' not found in '{filepath}'.")

        ws = wb[sheet_name]
        buffer = io.StringIO(newline="")
        writer = csv.writer(buffer)

        rows = ws.iter_rows(
            min_row=min_row,
            max_row=max_row,
            min_col=min_col,
            max_col=max_col,
            values_only=True,
        )

        header_row = next(rows, None)
        missing_headers: list[str] = []
        header_cells: list[str] = []

        for offset in range(expected_width):
            val = header_row[offset] if header_row is not None and offset < len(header_row) else None
            if val is None or (isinstance(val, str) and not val.strip()):
                col_letter = get_column_letter(min_col + offset)
                missing_headers.append(f"{col_letter}{min_row}")
            header_cells.append("" if val is None else str(val))

        if missing_headers:
            raise ValueError(
                f"Missing column header(s) in sheet '{sheet_name}' at: {', '.join(missing_headers)}."
            )

        writer.writerow(header_cells)

        for row in rows:
            cells = ["" if val is None else str(val) for val in row]
            if len(cells) < expected_width:
                cells.extend([""] * (expected_width - len(cells)))
            writer.writerow(cells)

        buffer.seek(0)
        return buffer
    finally:
        wb.close()
