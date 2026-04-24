from __future__ import annotations

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path

from excel_master_builder import build_master, collect_excel_files


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Sheet Catalog")
        self.geometry("900x520")
        self.minsize(800, 420)
        self.resizable(True, True)

        self.files: list[Path] = []
        self.folders: list[Path] = []
        self.path_mapping: dict[str, str] = {}

        self.recursive_var = tk.BooleanVar(value=True)
        self.header_var = tk.BooleanVar(value=True)
        self.append_var = tk.BooleanVar(value=True)
        self.include_full_path_var = tk.BooleanVar(value=False)
        self.include_file_size_var = tk.BooleanVar(value=False)
        self.include_modified_date_var = tk.BooleanVar(value=False)
        self.start_cell_var = tk.StringVar(value="A1")
        self.output_var = tk.StringVar(value=str(Path.cwd() / "master_sheet_names.xlsx"))
        self.output_sheet_var = tk.StringVar(value="Master")
        self.dedupe_var = tk.StringVar(value="exact_pair")
        self.main_file_var = tk.StringVar(value="(none)")

        self._build_ui()
        self.output_var.trace_add("write", lambda *_: self.refresh_listbox())

    def _build_ui(self) -> None:
        top = ttk.Frame(self, padding=8)
        top.pack(fill="x")

        ttk.Button(top, text="Add File(s)", command=self.add_files).pack(side="left", padx=4)
        ttk.Button(top, text="Add Folder", command=self.add_folder).pack(side="left", padx=4)
        ttk.Button(top, text="Clear Inputs", command=self.clear_inputs).pack(side="left", padx=4)
        ttk.Checkbutton(
            top,
            text="Recursive folder scan",
            variable=self.recursive_var,
            command=self.refresh_listbox,
        ).pack(side="left", padx=(14, 4))
        ttk.Button(top, text="?", width=2, command=self.show_recursive_help).pack(side="left", padx=(0, 8))

        ttk.Checkbutton(
            top,
            text="Append below existing rows",
            variable=self.append_var,
        ).pack(side="left", padx=(14, 4))

        middle = ttk.Frame(self, padding=(8, 0, 8, 8))
        middle.pack(fill="both", expand=True)

        ttk.Label(middle, text="Selected Inputs").pack(anchor="w")

        # Listbox with border frame
        listbox_frame = ttk.Frame(middle, borderwidth=1, relief="solid")
        listbox_frame.pack(fill="both", expand=True, pady=4)

        self.listbox = tk.Listbox(listbox_frame, height=3, relief="flat", borderwidth=0)
        self.listbox.pack(fill="both", side="left", expand=True)

        # Scrollbar
        scrollbar = ttk.Scrollbar(listbox_frame, command=self.listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.listbox.config(yscrollcommand=scrollbar.set)

        controls = ttk.Frame(self, padding=8)
        controls.pack(fill="x")

        ttk.Label(controls, text="Output File:").grid(row=0, column=0, sticky="w", padx=4, pady=4)
        ttk.Entry(controls, textvariable=self.output_var, width=75).grid(row=0, column=1, sticky="ew", padx=4, pady=4)
        ttk.Button(controls, text="Select File", command=self.pick_output_file).grid(row=0, column=2, padx=4, pady=4)

        # Output Sheet row
        row1 = ttk.Frame(controls)
        row1.grid(row=1, column=0, columnspan=3, sticky="w", padx=4, pady=4)
        ttk.Label(row1, text="Output Sheet:").pack(side="left")
        ttk.Entry(row1, textvariable=self.output_sheet_var, width=18).pack(side="left", padx=4)
        ttk.Button(row1, text="?", width=2, command=self.show_output_sheet_help).pack(side="left")

        # Start Cell row
        row2 = ttk.Frame(controls)
        row2.grid(row=2, column=0, columnspan=3, sticky="w", padx=4, pady=4)
        ttk.Label(row2, text="Start Cell:").pack(side="left")
        ttk.Entry(row2, textvariable=self.start_cell_var, width=18).pack(side="left", padx=4)
        ttk.Button(row2, text="?", width=2, command=self.show_start_cell_help).pack(side="left")

        # Dedupe row
        row3 = ttk.Frame(controls)
        row3.grid(row=3, column=0, columnspan=3, sticky="w", padx=4, pady=4)
        ttk.Label(row3, text="Dedupe:").pack(side="left")
        dedupe_combo = ttk.Combobox(
            row3,
            textvariable=self.dedupe_var,
            state="readonly",
            values=["none", "exact_pair", "sheet_only"],
            width=14,
        )
        dedupe_combo.pack(side="left", padx=4)
        ttk.Button(row3, text="?", width=2, command=self.show_dedupe_help).pack(side="left")

        # Main File row
        main_row = ttk.Frame(controls)
        main_row.grid(row=4, column=0, columnspan=3, sticky="w", padx=4, pady=4)
        ttk.Label(main_row, text="Main File (exclude):").pack(side="left")
        self.main_file_combo = ttk.Combobox(
            main_row,
            textvariable=self.main_file_var,
            state="readonly",
            values=["(none)"],
            width=40,
        )
        self.main_file_combo.pack(side="left", padx=4)
        self.main_file_combo.bind("<<ComboboxSelected>>", self.on_main_file_selected)
        ttk.Button(main_row, text="?", width=2, command=self.show_main_file_help).pack(side="left")

        # Checkboxes row 1
        check_row1 = ttk.Frame(controls)
        check_row1.grid(row=5, column=0, columnspan=3, sticky="w", padx=4, pady=4)
        ttk.Checkbutton(check_row1, text="Write Header (File Name / Sheet Name)", variable=self.header_var).pack(side="left", padx=(0, 24))
        ttk.Checkbutton(
            check_row1,
            text="Include full file path column",
            variable=self.include_full_path_var,
        ).pack(side="left", padx=(0, 24))

        # Checkboxes row 2
        check_row2 = ttk.Frame(controls)
        check_row2.grid(row=6, column=0, columnspan=3, sticky="w", padx=4, pady=4)
        ttk.Checkbutton(
            check_row2,
            text="Include file size column",
            variable=self.include_file_size_var,
        ).pack(side="left", padx=(0, 24))
        ttk.Checkbutton(
            check_row2,
            text="Include modified date column",
            variable=self.include_modified_date_var,
        ).pack(side="left")

        controls.columnconfigure(1, weight=1)

        # Bottom bar with status and button
        bottom = ttk.Frame(self, padding=4)
        bottom.pack(fill="x")
        bottom.columnconfigure(0, weight=1)

        self.status = ttk.Label(bottom, text="Ready", anchor="w")
        self.status.grid(row=0, column=0, sticky="w")

        ttk.Button(bottom, text="Build / Append", command=self.run_build).grid(row=0, column=1, sticky="e", padx=4)

        self.refresh_listbox()

    def add_files(self) -> None:
        picks = filedialog.askopenfilenames(
            title="Select Excel files",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xltx *.xltm *.xls"), ("All files", "*.*")],
        )
        for raw in picks:
            p = Path(raw)
            if p not in self.files:
                self.files.append(p)
        self.refresh_listbox()

    def add_folder(self) -> None:
        pick = filedialog.askdirectory(title="Select folder")
        if pick:
            p = Path(pick)
            if p not in self.folders:
                self.folders.append(p)
        self.refresh_listbox()

    def clear_inputs(self) -> None:
        self.files.clear()
        self.folders.clear()
        self.refresh_listbox()

    def refresh_listbox(self) -> None:
        self.listbox.delete(0, tk.END)

        candidates = self._collect_candidates()
        self._refresh_main_file_options(candidates)
        targets = self._collect_targets(candidates=candidates)

        self.listbox.insert(tk.END, "Selected direct files:")
        for f in self.files:
            self.listbox.insert(tk.END, f"[FILE] {f}")

        self.listbox.insert(tk.END, "")
        self.listbox.insert(tk.END, "Selected folders:")
        for d in self.folders:
            self.listbox.insert(tk.END, f"[DIR ] {d}")

        self.listbox.insert(tk.END, "")
        self.listbox.insert(tk.END, f"Excel files that will be processed: {len(targets)}")
        for p in targets:
            self.listbox.insert(tk.END, f"  - {p}")

    def pick_output_file(self) -> None:
        out = filedialog.asksaveasfilename(
            title="Select or create output workbook",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx"), ("Macro-enabled Workbook", "*.xlsm")],
        )
        if out:
            self.output_var.set(out)
            self.refresh_listbox()

    def run_build(self) -> None:
        try:
            output_path = Path(self.output_var.get()).expanduser().resolve()
            output_sheet = self.output_sheet_var.get().strip()
            if not output_sheet:
                messagebox.showwarning("Missing sheet", "Output sheet name is required.")
                return

            targets = self._collect_targets(output_path=output_path)
            if not targets:
                messagebox.showwarning("No input", "No Excel files found from selected files/folders.")
                return

            self.status.config(text=f"Processing {len(targets)} file(s)...")
            self.update_idletasks()

            result = build_master(
                input_files=targets,
                output_path=output_path,
                output_sheet=output_sheet,
                start_cell=self.start_cell_var.get().strip(),
                dedupe_mode=self.dedupe_var.get().strip(),
                include_header=self.header_var.get(),
                append_to_existing=self.append_var.get(),
                include_full_path=self.include_full_path_var.get(),
                include_file_size=self.include_file_size_var.get(),
                include_modified_date=self.include_modified_date_var.get(),
            )

            msg = (
                f"Done. Files scanned: {result.files_scanned}\n"
                f"Rows written: {result.rows_written}\n"
                f"Output: {output_path}\n"
                f"Sheet: {output_sheet}"
            )
            if result.errors:
                preview = "\n".join(result.errors[:8])
                if len(result.errors) > 8:
                    preview += f"\n... and {len(result.errors)-8} more"
                msg += f"\n\nErrors:\n{preview}"

            self.status.config(text=f"Done. Rows written: {result.rows_written}")
            messagebox.showinfo("Completed", msg)
        except Exception as exc:
            self.status.config(text="Failed")
            messagebox.showerror("Error", str(exc))

    def show_recursive_help(self) -> None:
        messagebox.showinfo(
            "Recursive folder scan",
            "If checked, app also looks inside subfolders.\n"
            "If unchecked, app reads only files directly inside selected folder.",
        )

    def show_output_sheet_help(self) -> None:
        messagebox.showinfo(
            "Output sheet",
            "This is the tab name inside your output Excel file.\n"
            "Example: 'Master' means data goes into a tab named Master.",
        )

    def show_start_cell_help(self) -> None:
        messagebox.showinfo(
            "Start cell",
            "Top-left cell where writing starts in the output sheet.\n"
            "Example: A1 starts from first row/column.",
        )

    def show_dedupe_help(self) -> None:
        messagebox.showinfo(
            "Dedupe",
            "Controls duplicate handling.\n"
            "'exact_pair' matches FILE NAME + SHEET NAME and updates that row if already present.",
        )

    def show_main_file_help(self) -> None:
        messagebox.showinfo(
            "Main File (exclude)",
            "Pick your final/master file here.\n"
            "It will be excluded from extraction and set as Output File.",
        )

    def on_main_file_selected(self, _event=None) -> None:
        selected = self.main_file_var.get().strip()
        if selected and selected != "(none)":
            abs_path = self.path_mapping.get(selected, selected)
            self.output_var.set(abs_path)
        self.refresh_listbox()

    def _collect_candidates(self) -> list[Path]:
        return collect_excel_files(
            files=self.files,
            folders=self.folders,
            recursive=self.recursive_var.get(),
        )

    def _get_relative_path(self, path: Path) -> str:
        parent_folder = path.parent.name
        file_name = path.name
        if parent_folder:
            return f"{parent_folder}/{file_name}"
        return file_name

    def _refresh_main_file_options(self, candidates: list[Path]) -> None:
        previous = self.main_file_var.get().strip()
        self.path_mapping = {"(none)": "(none)"}
        for p in candidates:
            rel_path = self._get_relative_path(p)
            self.path_mapping[rel_path] = str(p)

        options = ["(none)"] + [self._get_relative_path(p) for p in candidates]
        self.main_file_combo["values"] = options

        if previous and previous in self.path_mapping:
            self.main_file_var.set(previous)
        else:
            self.main_file_var.set("(none)")

    def _collect_targets(self, output_path: Path | None = None, candidates: list[Path] | None = None) -> list[Path]:
        if candidates is None:
            candidates = self._collect_candidates()
        excludes: list[Path] = []

        selected_main = self.main_file_var.get().strip()
        if selected_main and selected_main != "(none)":
            try:
                excludes.append(Path(selected_main).resolve())
            except Exception:
                pass
        else:
            target_output = output_path
            if target_output is None:
                raw = self.output_var.get().strip()
                if raw:
                    try:
                        target_output = Path(raw).expanduser().resolve()
                    except Exception:
                        target_output = None
            if target_output is not None:
                excludes.append(target_output)

        exclude_set = {p.resolve() for p in excludes}
        return [p for p in candidates if p.resolve() not in exclude_set]


def main() -> None:
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
