import tkinter as tk
from tkinter import filedialog, ttk
from pathlib import Path
import threading
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def format_excel_sheet(wb, num_hierarchy_cols):
    """Format Excel sheet with folder grouping colors and freeze panes."""
    ws = wb.active

    colors = [
        "D9E8F5",
        "E8F4E8",
        "F5F0D9",
        "F5E8D9",
        "F0E8F5",
        "D9F5F0",
        "F5D9E8",
        "E8D9F5",
    ]

    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    thin_border = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC")
    )

    for col_num, cell in enumerate(ws[1], 1):
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = thin_border

    for col_num, col in enumerate(ws.columns, 1):
        max_len = 0
        for cell in col:
            try:
                if len(str(cell.value or "")) > max_len:
                    max_len = len(str(cell.value or ""))
            except:
                pass
        adjusted_width = min(max_len + 3, 50)
        ws.column_dimensions[get_column_letter(col_num)].width = adjusted_width

    parent_color_map = {}
    color_counter = 0
    previous_values = {}
    muted_gray_font = Font(color="404040", size=10)

    for row_num, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), 2):
        parent_path_parts = []
        for col_num in range(1, num_hierarchy_cols + 1):
            cell = row[col_num - 1]
            if cell.value:
                parent_path_parts.append(str(cell.value))

        parent_path = " > ".join(parent_path_parts[:-1]) if len(parent_path_parts) > 1 else parent_path_parts[0] if parent_path_parts else "root"

        if parent_path not in parent_color_map:
            color_idx = color_counter % len(colors)
            parent_color_map[parent_path] = colors[color_idx]
            color_counter += 1

        fill_color = PatternFill(
            start_color=parent_color_map[parent_path],
            end_color=parent_color_map[parent_path],
            fill_type="solid"
        )

        for col_idx, cell in enumerate(row):
            cell.fill = fill_color
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if cell.value is None:
                cell.value = ""
            else:
                if col_idx < num_hierarchy_cols - 1:
                    current_value = str(cell.value)
                    if col_idx not in previous_values:
                        previous_values[col_idx] = None

                    if previous_values[col_idx] == current_value and current_value:
                        cell.font = muted_gray_font
                    else:
                        previous_values[col_idx] = current_value

    ws.freeze_panes = "A2"

    return wb


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("File Crawler")
        self.geometry("600x330")
        self.minsize(500, 280)
        self.resizable(True, True)

        self.selected_dir = tk.StringVar(value="No folder selected")

        self._build_ui()

    def _build_ui(self):
        # Top button row
        top = ttk.Frame(self, padding=4)
        top.pack(fill="x")

        ttk.Button(top, text="Select Folder", command=self._pick_dir).pack(side="left", padx=4)
        ttk.Label(top, textvariable=self.selected_dir, foreground="gray").pack(side="left", padx=8)

        # Middle content area
        middle = ttk.Frame(self, padding=(4, 0, 4, 4))
        middle.pack(fill="both", expand=True)

        ttk.Label(middle, text="Settings").pack(anchor="w")

        # Settings frame
        settings = ttk.Frame(middle)
        settings.pack(fill="x", pady=(4, 12))
        settings.columnconfigure(1, weight=1)

        ttk.Label(settings, text="Depth:").grid(row=0, column=0, sticky="w", padx=4, pady=4)
        self.depth_entry = ttk.Entry(settings, width=10)
        self.depth_entry.insert(0, "2")
        self.depth_entry.grid(row=0, column=1, sticky="w", padx=4, pady=4)

        ttk.Label(settings, text="Filter:").grid(row=1, column=0, sticky="w", padx=4, pady=4)
        self.file_filter_entry = ttk.Entry(settings, width=50)
        self.file_filter_entry.insert(0, ".md,.pdf,.js (comma-separated)")
        self.file_filter_entry.grid(row=1, column=1, sticky="ew", padx=4, pady=4)

        # Checkboxes frame
        checks = ttk.Frame(middle)
        checks.pack(fill="x", pady=(0, 12))

        self.include_files = tk.BooleanVar(value=True)
        ttk.Checkbutton(checks, text="Include Files", variable=self.include_files).pack(side="left", padx=4)

        self.include_size = tk.BooleanVar(value=False)
        ttk.Checkbutton(checks, text="Include File Size", variable=self.include_size).pack(side="left", padx=4)

        self.include_date = tk.BooleanVar(value=False)
        ttk.Checkbutton(checks, text="Include Modified Date", variable=self.include_date).pack(side="left", padx=4)

        self.include_folder_size = tk.BooleanVar(value=False)
        ttk.Checkbutton(checks, text="Include Folder Size", variable=self.include_folder_size).pack(side="left", padx=4)

        # Bottom bar with status and button
        bottom = ttk.Frame(self, padding=4)
        bottom.pack(fill="x")
        bottom.columnconfigure(0, weight=1)

        self.status = ttk.Label(bottom, text="Ready", anchor="w")
        self.status.grid(row=0, column=0, sticky="w")

        ttk.Button(bottom, text="Export to Excel", command=self._export).grid(row=0, column=1, sticky="e", padx=4)

    def _pick_dir(self):
        d = filedialog.askdirectory()
        if d:
            self.selected_dir.set(d)

    def _export(self):
        threading.Thread(target=self._run_export, daemon=True).start()

    def _run_export(self):
        from crawler import scan_directory

        root = Path(self.selected_dir.get())
        if not root.exists():
            self.status.config(text="Error: select a valid folder first")
            return

        try:
            depth = int(self.depth_entry.get())
            if depth < 1:
                self.status.config(text="Error: depth must be at least 1")
                return
        except ValueError:
            self.status.config(text="Error: depth must be a number")
            return

        self.status.config(text="Scanning...")
        self.update()

        df, summary = scan_directory(
            root, depth, self.include_files.get(),
            include_size=self.include_size.get(),
            include_date=self.include_date.get(),
            include_folder_size=self.include_folder_size.get(),
            file_type_filter=self.file_filter_entry.get()
        )

        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if save_path:
            df.to_excel(save_path, index=False, engine="openpyxl")

            wb = load_workbook(save_path)

            num_hierarchy_cols = len(df.columns) - sum([
                1 if self.include_size.get() else 0,
                1 if self.include_date.get() else 0,
                1 if self.include_folder_size.get() else 0
            ])

            wb = format_excel_sheet(wb, num_hierarchy_cols)
            wb.save(save_path)

            summary_msg = f"Exported {len(df)} rows | Files: {summary['total_files']}, Folders: {summary['total_folders']}"
            self.status.config(text=f"Saved: {Path(save_path).name}")
        else:
            self.status.config(text="")
