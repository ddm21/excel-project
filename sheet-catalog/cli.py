from __future__ import annotations

import argparse
from pathlib import Path

from excel_master_builder import build_master, collect_excel_files


def main() -> None:
    parser = argparse.ArgumentParser(description="Build/append master Excel with file/sheet names")
    parser.add_argument("--file", action="append", default=[], help="Input Excel file. Repeat allowed.")
    parser.add_argument("--folder", action="append", default=[], help="Input folder. Repeat allowed.")
    parser.add_argument("--recursive", action="store_true", default=False, help="Recursive folder scan")
    parser.add_argument("--output", required=True, help="Output workbook path (new or existing)")
    parser.add_argument("--output-sheet", default="Master", help="Output sheet name in workbook")
    parser.add_argument("--start-cell", default="A1", help="Start cell (default: A1)")
    parser.add_argument("--dedupe", choices=["none", "exact_pair", "sheet_only"], default="exact_pair")
    parser.add_argument("--no-header", action="store_true", help="Do not write header row")
    parser.add_argument(
        "--overwrite-start",
        action="store_true",
        help="Write from start cell directly instead of appending below existing rows.",
    )
    parser.add_argument(
        "--include-output-in-scan",
        action="store_true",
        help="Include output workbook in input scan (default is excluded).",
    )
    parser.add_argument(
        "--include-full-path",
        action="store_true",
        help="Write a third column with full source file path.",
    )
    parser.add_argument(
        "--include-file-size",
        action="store_true",
        help="Write a column with file size in bytes.",
    )
    parser.add_argument(
        "--include-modified-date",
        action="store_true",
        help="Write a column with source file last modified date/time.",
    )
    args = parser.parse_args()

    files = [Path(x) for x in args.file]
    folders = [Path(x) for x in args.folder]
    output_path = Path(args.output).resolve()
    excludes = [] if args.include_output_in_scan else [output_path]

    targets = collect_excel_files(
        files=files,
        folders=folders,
        recursive=args.recursive,
        excluded_paths=excludes,
    )
    if not targets:
        print("No Excel files found.")
        raise SystemExit(1)

    result = build_master(
        input_files=targets,
        output_path=output_path,
        output_sheet=args.output_sheet,
        start_cell=args.start_cell,
        dedupe_mode=args.dedupe,
        include_header=not args.no_header,
        append_to_existing=not args.overwrite_start,
        include_full_path=args.include_full_path,
        include_file_size=args.include_file_size,
        include_modified_date=args.include_modified_date,
    )

    print(f"Files scanned: {result.files_scanned}")
    print(f"Rows written:  {result.rows_written}")
    print(f"Output:        {Path(args.output).resolve()}")
    print(f"Sheet:         {args.output_sheet}")
    if result.errors:
        print("Errors:")
        for err in result.errors:
            print(f"- {err}")


if __name__ == "__main__":
    main()
