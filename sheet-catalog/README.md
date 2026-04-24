# Sheet Catalog

Desktop Python app + CLI to collect `(file_name, sheet_name)` rows from many Excel files and write/append into a master workbook.

## Windows setup

Run once:

```bat
setup.bat
```

This will:
- detect Python (`py -3.12`, `py`, then `python`)
- show Python install links if missing
- create local `.venv`
- install dependencies from `requirements.txt`

## Run UI (Windows)

```bat
run.bat
```

## Build Portable EXE (Windows)

```bat
build_exe.bat
```

Output:
- `dist\SheetCatalog.exe`

Notes:
- EXE is bundled with dependencies (PyInstaller one-file build).
- Unsigned EXEs may trigger Windows Defender false positives.
- If flagged, use `run.bat` (venv mode) or sign the EXE.

UI supports:
- single **Select File** flow for existing or new output workbook
- choose output sheet name (e.g., `Master`)
- choose start cell (default `A1`)
- append below existing rows (default) so previous data is not overwritten
- exclude output/main file from extraction (default), useful when output file is in same source folder
- optional extra columns: full path, file size, modified date

## Run CLI (Windows)

```bat
.venv\Scripts\python.exe cli.py --folder C:\path\to\input --recursive --output C:\path\to\master.xlsx --output-sheet Master --start-cell A1 --dedupe none
```

By default, CLI excludes `--output` file from scan. Use `--include-output-in-scan` to override.
Add `--include-full-path`, `--include-file-size`, and `--include-modified-date` for optional columns.

Optional overwrite mode from start cell:

```bat
.venv\Scripts\python.exe cli.py --folder C:\path\to\input --output C:\path\to\master.xlsx --output-sheet Master --start-cell C4 --overwrite-start
```

## Dedupe modes

- `none`: keep all rows
- `exact_pair`: upsert by `(file_name, sheet_name)` in output sheet (update existing row, insert new if missing)
- `sheet_only`: keep first occurrence of each sheet name globally

## Notes

- Duplicate sheet names across different files are preserved in separate rows.
- Existing output workbook is edited in place (append mode does not move files).
- Legacy `.xls` is currently reported as unsupported.
