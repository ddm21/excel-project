from pathlib import Path
import pandas as pd
from datetime import datetime


def _path_to_levels(full_path: Path) -> list:
    """Convert path to list of individual folder/drive names."""
    parts = full_path.parts
    return list(parts)


def _format_size(size_bytes: int) -> str:
    """Format bytes to MB or GB."""
    mb = size_bytes / (1024 * 1024)
    if mb >= 1024:
        return f"{mb / 1024:.2f}GB"
    else:
        return f"{mb:.0f}MB" if mb >= 1 else "<1MB"


def _get_folder_size(path: Path) -> int:
    """Calculate total size of folder recursively."""
    total = 0
    try:
        for item in path.rglob("*"):
            if item.is_file():
                try:
                    total += item.stat().st_size
                except OSError:
                    pass
    except (PermissionError, OSError):
        pass
    return total


def _get_modified_date(path: Path) -> str:
    """Get last modified date as YYYY-MM-DD."""
    try:
        timestamp = path.stat().st_mtime
        return datetime.fromtimestamp(timestamp).strftime("%Y-%m-%d")
    except OSError:
        return ""


def _matches_filter(filename: str, filters: list) -> bool:
    """Check if filename matches any extension in filter."""
    if not filters:
        return True
    for ext in filters:
        if filename.lower().endswith(ext.lower()):
            return True
    return False


def _recurse(path: Path, root: Path, max_depth: int, current_depth: int,
             include_files: bool, include_size: bool, include_date: bool,
             include_folder_size: bool, file_type_filter: list, rows: list):
    """Recursively traverse directory tree with depth limit."""
    if current_depth > max_depth:
        return
    try:
        for item in sorted(path.iterdir()):
            if item.is_dir():
                row_data = {
                    "levels": _path_to_levels(item),
                    "size": "",
                    "date": "",
                    "folder_size": ""
                }
                if include_folder_size:
                    row_data["folder_size"] = _format_size(_get_folder_size(item))
                rows.append(row_data)
                _recurse(item, root, max_depth, current_depth + 1, include_files,
                         include_size, include_date, include_folder_size,
                         file_type_filter, rows)
            elif include_files and item.is_file():
                if not _matches_filter(item.name, file_type_filter):
                    continue
                row_data = {
                    "levels": _path_to_levels(item.parent) + [item.name],
                    "size": "",
                    "date": "",
                    "folder_size": ""
                }
                if include_size:
                    row_data["size"] = _format_size(item.stat().st_size)
                if include_date:
                    row_data["date"] = _get_modified_date(item)
                rows.append(row_data)
    except PermissionError:
        pass


def scan_directory(root: Path, depth: int, include_files: bool, include_size: bool = False,
                   include_date: bool = False, include_folder_size: bool = False,
                   file_type_filter: str = "") -> tuple:
    """Scan directory and return (DataFrame, summary_dict)."""
    root = root.resolve()
    file_type_filters = [f.strip() for f in file_type_filter.split(",") if f.strip()]

    rows = []
    root_levels = _path_to_levels(root)
    root_folder_size = ""
    if include_folder_size:
        root_folder_size = _format_size(_get_folder_size(root))

    rows.append({
        "levels": root_levels,
        "size": "",
        "date": "",
        "folder_size": root_folder_size
    })

    _recurse(root, root, max_depth=depth, current_depth=1,
             include_files=include_files, include_size=include_size,
             include_date=include_date, include_folder_size=include_folder_size,
             file_type_filter=file_type_filters, rows=rows)

    max_levels = max(len(row["levels"]) for row in rows) if rows else 1

    padded_rows = []
    for row in rows:
        levels = row["levels"] + [""] * (max_levels - len(row["levels"]))
        padded_row = levels
        if include_size:
            padded_row.append(row["size"])
        if include_date:
            padded_row.append(row["date"])
        if include_folder_size:
            padded_row.append(row["folder_size"])
        padded_rows.append(padded_row)

    columns = [f"Level {i+1}" for i in range(max_levels - 1)] + ["File Name"]
    if include_size:
        columns.append("Size")
    if include_date:
        columns.append("Modified Date")
    if include_folder_size:
        columns.append("Folder Size")

    df = pd.DataFrame(padded_rows, columns=columns)

    file_count = sum(1 for row in rows[1:] if row["size"] or row["date"])
    folder_count = len(rows) - 1 - file_count

    summary = {
        "total_files": file_count,
        "total_folders": folder_count,
        "total_entries": len(rows) - 1
    }

    return df, summary
