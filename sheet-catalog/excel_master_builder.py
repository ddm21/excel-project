from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import re
import xml.etree.ElementTree as ET
import zipfile
from typing import Iterable


SUPPORTED_ZIP_EXCEL = {".xlsx", ".xlsm", ".xltx", ".xltm"}
SUPPORTED_ALL_EXCEL = SUPPORTED_ZIP_EXCEL | {".xls"}


@dataclass
class BuildResult:
    rows_written: int
    files_scanned: int
    errors: list[str]


CELL_RE = re.compile(r"^([A-Za-z]+)([1-9][0-9]*)$")


def parse_start_cell(cell_ref: str) -> tuple[int, int]:
    m = CELL_RE.match(cell_ref.strip())
    if not m:
        raise ValueError(f"Invalid start cell '{cell_ref}'. Example: C4")
    col_letters, row_str = m.groups()
    return col_to_index(col_letters), int(row_str)


def col_to_index(col: str) -> int:
    value = 0
    for ch in col.upper():
        if not ("A" <= ch <= "Z"):
            raise ValueError(f"Invalid column letters: {col}")
        value = value * 26 + (ord(ch) - ord("A") + 1)
    return value


def collect_excel_files(
    files: Iterable[Path],
    folders: Iterable[Path],
    recursive: bool,
    excluded_paths: Iterable[Path] | None = None,
) -> list[Path]:
    out: list[Path] = []
    seen: set[Path] = set()
    excluded: set[Path] = set()
    if excluded_paths is not None:
        for p in excluded_paths:
            excluded.add(p.resolve())

    for f in files:
        p = f.resolve()
        if p in excluded:
            continue
        if p.is_file() and p.suffix.lower() in SUPPORTED_ALL_EXCEL and p not in seen:
            seen.add(p)
            out.append(p)

    for folder in folders:
        folder = folder.resolve()
        if not folder.is_dir():
            continue
        iterator = folder.rglob("*") if recursive else folder.glob("*")
        for p in iterator:
            p = p.resolve()
            if p in excluded:
                continue
            if p.is_file() and p.suffix.lower() in SUPPORTED_ALL_EXCEL and p not in seen:
                seen.add(p)
                out.append(p)

    out.sort(key=lambda p: str(p).lower())
    return out


def read_sheet_names(path: Path) -> list[str]:
    ext = path.suffix.lower()
    if ext == ".xls":
        raise ValueError("Legacy .xls not supported yet. Convert to .xlsx/.xlsm first.")
    if ext not in SUPPORTED_ZIP_EXCEL:
        raise ValueError(f"Unsupported file extension: {ext}")

    with zipfile.ZipFile(path, "r") as zf:
        try:
            raw = zf.read("xl/workbook.xml")
        except KeyError as exc:
            raise ValueError("Missing xl/workbook.xml") from exc

    root = ET.fromstring(raw)
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    sheet_nodes = root.findall(".//m:sheets/m:sheet", ns)
    names = [node.attrib.get("name", "") for node in sheet_nodes]
    return [n for n in names if n]


def dedupe_rows(rows: list[tuple[str, str, str, str, str]], mode: str) -> list[tuple[str, str, str, str, str]]:
    if mode == "none":
        return rows
    if mode == "exact_pair":
        seen: set[tuple[str, str]] = set()
        out: list[tuple[str, str, str, str, str]] = []
        for row in rows:
            key = (row[0], row[1])
            if key not in seen:
                seen.add(key)
                out.append(row)
        return out
    if mode == "sheet_only":
        seen_sheets: set[str] = set()
        out2: list[tuple[str, str, str, str, str]] = []
        for file_name, sheet_name, file_path, file_size, modified in rows:
            if sheet_name not in seen_sheets:
                seen_sheets.add(sheet_name)
                out2.append((file_name, sheet_name, file_path, file_size, modified))
        return out2
    raise ValueError(f"Unknown dedupe mode: {mode}")


def build_master(
    input_files: list[Path],
    output_path: Path,
    output_sheet: str = "Master",
    start_cell: str = "A1",
    dedupe_mode: str = "none",
    include_header: bool = True,
    append_to_existing: bool = True,
    include_full_path: bool = False,
    include_file_size: bool = False,
    include_modified_date: bool = False,
) -> BuildResult:
    start_col, start_row = parse_start_cell(start_cell)
    rows: list[tuple[str, str, str, str, str]] = []
    errors: list[str] = []

    for file_path in input_files:
        try:
            sheet_names = read_sheet_names(file_path)
            stat = file_path.stat()
            modified = datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
            size_text = _format_file_size(stat.st_size)
            rows.extend(
                (file_path.name, sheet_name, str(file_path), size_text, modified)
                for sheet_name in sheet_names
            )
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{file_path}: {exc}")

    rows = dedupe_rows(rows, dedupe_mode)
    write_master_rows(
        output_path=output_path,
        output_sheet=output_sheet,
        start_col=start_col,
        start_row=start_row,
        rows=rows,
        include_header=include_header,
        append_to_existing=append_to_existing,
        include_full_path=include_full_path,
        include_file_size=include_file_size,
        include_modified_date=include_modified_date,
        upsert_by_exact_pair=(dedupe_mode == "exact_pair"),
    )

    return BuildResult(
        rows_written=len(rows),
        files_scanned=len(input_files),
        errors=errors,
    )


def write_master_rows(
    output_path: Path,
    output_sheet: str,
    start_col: int,
    start_row: int,
    rows: list[tuple[str, str, str, str, str]],
    include_header: bool,
    append_to_existing: bool,
    include_full_path: bool,
    include_file_size: bool,
    include_modified_date: bool,
    upsert_by_exact_pair: bool,
) -> None:
    try:
        from openpyxl import Workbook, load_workbook
        from openpyxl.styles import Font, PatternFill
    except Exception as exc:  # noqa: BLE001
        raise RuntimeError("openpyxl is required. Run setup.bat to install dependencies.") from exc

    output_path.parent.mkdir(parents=True, exist_ok=True)
    exists = output_path.exists()

    wb = None
    if exists:
        keep_vba = output_path.suffix.lower() == ".xlsm"
        wb = load_workbook(output_path, keep_vba=keep_vba)
    else:
        wb = Workbook()

    if output_sheet in wb.sheetnames:
        ws = wb[output_sheet]
    else:
        ws = wb.create_sheet(title=output_sheet)

    # Remove the default empty sheet when creating a new workbook and writing elsewhere.
    if not exists and "Sheet" in wb.sheetnames and output_sheet != "Sheet":
        default_ws = wb["Sheet"]
        if default_ws.max_row == 1 and default_ws.max_column == 1 and default_ws["A1"].value is None:
            wb.remove(default_ws)

    write_row = start_row
    columns: list[tuple[str, int]] = [("File Name", 0), ("Sheet Name", 1)]
    if include_full_path:
        columns.append(("File Path", 2))
    if include_file_size:
        columns.append(("File Size", 3))
    if include_modified_date:
        columns.append(("Last Modified", 4))

    header_fill = PatternFill(fill_type="solid", fgColor="D9E1F2")
    header_font = Font(bold=True)

    header_map = _existing_header_map(ws, start_row)
    selected_header_names = [name.upper() for name, _ in columns]
    col_by_header = _ensure_selected_headers(
        ws=ws,
        start_row=start_row,
        start_col=start_col,
        selected_header_names=selected_header_names,
        include_header=include_header,
        header_map=header_map,
        header_fill=header_fill,
        header_font=header_font,
    )

    selected_cols = [col_by_header[name] for name in selected_header_names]
    min_col = min(selected_cols)
    max_col = max(selected_cols)

    last_used = _find_last_used_row(ws, min_col, max_col, start_row)
    if append_to_existing and last_used >= start_row:
        write_row = last_used + 1

    if upsert_by_exact_pair:
        file_col = col_by_header["FILE NAME"]
        sheet_col = col_by_header["SHEET NAME"]
        key_to_row = _build_existing_key_index(ws, file_col, sheet_col, start_row)
        next_row = max(last_used + 1, start_row + 1)

        for row_data in rows:
            key = (row_data[0], row_data[1])
            if key in key_to_row:
                target_row = key_to_row[key]
            else:
                target_row = next_row
                key_to_row[key] = target_row
                next_row += 1

            for header_name, value_idx in columns:
                col = col_by_header[header_name.upper()]
                ws.cell(row=target_row, column=col, value=row_data[value_idx])
    else:
        for row_data in rows:
            for header_name, value_idx in columns:
                col = col_by_header[header_name.upper()]
                ws.cell(row=write_row, column=col, value=row_data[value_idx])
            write_row += 1

    wb.save(output_path)


def _existing_header_map(ws, start_row: int) -> dict[str, int]:
    out: dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=start_row, column=col).value
        if isinstance(val, str):
            key = val.strip().upper()
            if key:
                out[key] = col
    return out


def _ensure_selected_headers(
    ws,
    start_row: int,
    start_col: int,
    selected_header_names: list[str],
    include_header: bool,
    header_map: dict[str, int],
    header_fill,
    header_font,
) -> dict[str, int]:
    col_by_header: dict[str, int] = {}
    default_positions = {name: start_col + idx for idx, name in enumerate(selected_header_names)}
    next_col = max([start_col - 1, *header_map.values()]) + 1 if header_map else start_col

    for name in selected_header_names:
        existing_col = header_map.get(name)
        if existing_col is not None:
            col_by_header[name] = existing_col
            continue

        if not include_header:
            col_by_header[name] = default_positions[name]
            continue

        col = max(next_col, default_positions[name])
        next_col = col + 1
        cell = ws.cell(row=start_row, column=col, value=name)
        cell.fill = header_fill
        cell.font = header_font
        col_by_header[name] = col

    return col_by_header


def _build_existing_key_index(ws, file_col: int, sheet_col: int, start_row: int) -> dict[tuple[str, str], int]:
    out: dict[tuple[str, str], int] = {}
    for row in range(start_row + 1, ws.max_row + 1):
        file_val = ws.cell(row=row, column=file_col).value
        sheet_val = ws.cell(row=row, column=sheet_col).value
        if not _has_value(file_val) or not _has_value(sheet_val):
            continue
        key = (str(file_val), str(sheet_val))
        if key not in out:
            out[key] = row
    return out


def _find_last_used_row(ws, start_col: int, end_col: int, start_row: int) -> int:
    last = start_row - 1
    max_row = ws.max_row
    for row in range(start_row, max_row + 1):
        if any(_has_value(ws.cell(row=row, column=col).value) for col in range(start_col, end_col + 1)):
            last = row
    return last


def _has_value(value) -> bool:
    if value is None:
        return False
    if isinstance(value, str) and value.strip() == "":
        return False
    return True


def _format_file_size(size_bytes: int) -> str:
    mb = 1024 * 1024
    kb = 1024
    if size_bytes >= mb:
        return f"{_fmt_number(size_bytes / mb)} MB"
    return f"{_fmt_number(size_bytes / kb)} KB"


def _fmt_number(value: float) -> str:
    text = f"{value:.1f}"
    if text.endswith(".0"):
        return text[:-2]
    return text
