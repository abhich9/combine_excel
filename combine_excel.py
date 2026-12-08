"""
Excel Combine - Ultralightweight Excel & CSV Combiner
Version: 1.0.0
Author: Excel Combiner Team
"""

import os
import sys
import json
import csv
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import List, Tuple, Dict, Any, Optional

try:
    import openpyxl
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None

try:
    import xlrd
except ImportError:
    xlrd = None


CONFIG_FILE = "settings.json"


def load_settings() -> dict:
    defaults = {
        "output_folder": "",
        "output_filename": "Combined_Output.xlsx",
        "combined_sheet_name": "Combined",
        "sheet_selector": "",
        "exclude_top_rows": 0,
        "header_row_no": 1,
        "alignment_strategy": "position",  # "position" or "header"
        "add_source_column": True,
        "trim_whitespace": True,
        "skip_empty_rows": True,
        "deduplicate_rows": False,
        "style_headers": True,
        "auto_open_output": True,
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
                defaults.update(saved)
        except Exception:
            pass
    return defaults


def save_settings(settings: dict):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(settings, f, indent=2)
    except Exception:
        pass


def is_supported_file(filename: str) -> bool:
    ext = os.path.splitext(filename)[1].lower()
    return ext in [".xlsx", ".xlsm", ".xltx", ".xltm", ".xls", ".csv", ".tsv"]


def read_file_rows(filepath: str, sheet_selector: str = "") -> List[List[Any]]:
    ext = os.path.splitext(filepath)[1].lower()

    if ext in [".csv", ".tsv"]:
        delimiter = "\t" if ext == ".tsv" else ","
        rows = []
        # Try utf-8 then latin-1
        for enc in ["utf-8-sig", "utf-8", "cp1252", "latin-1"]:
            try:
                with open(filepath, "r", encoding=enc, newline="") as f:
                    reader = csv.reader(f, delimiter=delimiter)
                    for r in reader:
                        rows.append(r)
                return rows
            except (UnicodeDecodeError, Exception):
                rows = []
                continue
        return rows

    elif ext == ".xls":
        if xlrd is None:
            raise RuntimeError("xlrd module is not installed for reading legacy .xls files.")
        wb = xlrd.open_workbook(filepath, formatting_info=False)
        sheet_names = wb.sheet_names()
        if not sheet_names:
            return []

        target_sheet = sheet_names[0]
        if len(sheet_names) > 1 and sheet_selector.strip():
            sel = sheet_selector.strip()
            if sel.isdigit() and int(sel) < len(sheet_names):
                target_sheet = sheet_names[int(sel)]
            elif sel in sheet_names:
                target_sheet = sel
            else:
                for s in sheet_names:
                    if s.lower() == sel.lower():
                        target_sheet = s
                        break

        sheet = wb.sheet_by_name(target_sheet)
        rows = []
        for r in range(sheet.nrows):
            rows.append(sheet.row_values(r))
        return rows

    else:
        # .xlsx, .xlsm, etc.
        if openpyxl is None:
            raise RuntimeError("openpyxl module is not installed.")
        wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
        sheet_names = wb.sheetnames
        if not sheet_names:
            wb.close()
            return []

        target_sheet = sheet_names[0]
        if len(sheet_names) > 1 and sheet_selector.strip():
            sel = sheet_selector.strip()
            if sel.isdigit() and int(sel) < len(sheet_names):
                target_sheet = sheet_names[int(sel)]
            elif sel in sheet_names:
                target_sheet = sel
            else:
                for s in sheet_names:
                    if s.lower() == sel.lower():
                        target_sheet = s
                        break

        ws = wb[target_sheet]
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append(list(row))
        wb.close()
        return rows


def execute_combine(
    files: List[str],
    settings: dict,
    progress_cb=None,
    log_cb=None,
    completion_cb=None,
):
    if not files:
        if completion_cb:
            completion_cb(False, "No files selected.", 0, "", [])
        return

    out_folder = settings.get("output_folder", "").strip()
    if not out_folder:
        out_folder = os.path.dirname(os.path.abspath(files[0]))

    os.makedirs(out_folder, exist_ok=True)

    out_filename = settings.get("output_filename", "Combined_Output.xlsx").strip()
    if not out_filename:
        out_filename = "Combined_Output.xlsx"
    if not out_filename.lower().endswith(".xlsx"):
        out_filename += ".xlsx"

    out_path = os.path.join(out_folder, out_filename)

    combined_sheet_name = settings.get("combined_sheet_name", "Combined").strip() or "Combined"
    exclude_top_rows = int(settings.get("exclude_top_rows", 0))
    header_row_no = int(settings.get("header_row_no", 1))
    alignment = settings.get("alignment_strategy", "position")
    add_source = bool(settings.get("add_source_column", True))
    trim_ws = bool(settings.get("trim_whitespace", True))
    skip_empty = bool(settings.get("skip_empty_rows", True))
    dedup = bool(settings.get("deduplicate_rows", False))
    style_headers = bool(settings.get("style_headers", True))
    auto_open = bool(settings.get("auto_open_output", True))
    sheet_sel = settings.get("sheet_selector", "")

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = combined_sheet_name

    header_written = False
    canonical_headers = []
    canonical_header_map = {}
    col_max_len = {}

    seen_rows = set()
    failed_files = []
    total_data_rows = 0

    total_files = len(files)

    for idx, filepath in enumerate(files):
        filename = os.path.basename(filepath)
        if progress_cb:
            progress_cb(idx + 1, total_files, filename)

        try:
            raw_rows = read_file_rows(filepath, sheet_selector=sheet_sel)
        except Exception as e:
            failed_files.append((filename, str(e)))
            if log_cb:
                log_cb(f"[ERROR] {filename}: {e}")
            continue

        if not raw_rows:
            if log_cb:
                log_cb(f"[OK] {filename}: 0 rows (empty)")
            continue

        # Exclude top rows
        remaining_rows = raw_rows[exclude_top_rows:] if exclude_top_rows < len(raw_rows) else []
        if not remaining_rows:
            if log_cb:
                log_cb(f"[OK] {filename}: 0 rows after top-row exclusion")
            continue

        # Header identification
        h_idx = max(0, header_row_no - 1)
        if h_idx < len(remaining_rows):
            this_header = remaining_rows[h_idx]
            data_rows = remaining_rows[h_idx + 1:]
        else:
            this_header = None
            data_rows = remaining_rows

        # Write header row once
        if not header_written and this_header is not None:
            out_header_cells = []
            if add_source:
                out_header_cells.append("Source_File")

            for col_i, h in enumerate(this_header):
                val_str = str(h).strip() if (trim_ws and h is not None) else (str(h) if h is not None else "")
                header_name = val_str if val_str else f"Column_{col_i + 1}"
                canonical_headers.append(header_name)
                canonical_header_map[header_name.lower()] = col_i
                out_header_cells.append(header_name)

            ws_out.append(out_header_cells)
            for c_idx, val in enumerate(out_header_cells, start=1):
                col_max_len[c_idx] = max(col_max_len.get(c_idx, 0), len(str(val)))

            header_written = True

        # Mapping for columns
        col_mapping = {}
        if alignment == "header" and this_header is not None:
            for orig_col_idx, h in enumerate(this_header):
                val_str = str(h).strip() if (trim_ws and h is not None) else (str(h) if h is not None else "")
                h_name = val_str if val_str else f"Column_{orig_col_idx + 1}"
                target_idx = canonical_header_map.get(h_name.lower())
                col_mapping[orig_col_idx] = target_idx
        else:
            # Positional
            pass

        file_added_count = 0

        for r in data_rows:
            # Check empty row
            is_blank = True
            cleaned_row = []
            for cell in r:
                if cell is not None and str(cell).strip():
                    is_blank = False
                if trim_ws and isinstance(cell, str):
                    cleaned_row.append(cell.strip())
                else:
                    cleaned_row.append(cell)

            if skip_empty and is_blank:
                continue

            # Deduplication
            if dedup:
                row_tuple = tuple(cleaned_row)
                if row_tuple in seen_rows:
                    continue
                seen_rows.add(row_tuple)

            # Construct row to write
            if alignment == "header" and canonical_headers:
                row_to_write = [None] * len(canonical_headers)
                for orig_col_idx, val in enumerate(cleaned_row):
                    target_idx = col_mapping.get(orig_col_idx)
                    if target_idx is not None and target_idx < len(row_to_write):
                        row_to_write[target_idx] = val
            else:
                row_to_write = list(cleaned_row)

            out_row = []
            if add_source:
                out_row.append(filename)
            out_row.extend(row_to_write)

            ws_out.append(out_row)
            for c_idx, val in enumerate(out_row, start=1):
                if val is not None:
                    col_max_len[c_idx] = max(col_max_len.get(c_idx, 0), len(str(val)))

            file_added_count += 1
            total_data_rows += 1

        if log_cb:
            log_cb(f"[OK] {filename} -> {file_added_count} data rows merged")

    # Apply styling
    if style_headers and header_written:
        bold_font = Font(bold=True)
        for cell in ws_out[1]:
            cell.font = bold_font

        for col_idx, max_len in col_max_len.items():
            col_letter = get_column_letter(col_idx)
            ws_out.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 55)

    try:
        wb_out.save(out_path)
    except Exception as e:
        if completion_cb:
            completion_cb(False, f"Failed to save output Excel file: {e}", 0, out_path, failed_files)
        return

    if auto_open:
        try:
            if sys.platform == "win32":
                os.startfile(out_folder)
        except Exception:
            pass

    if completion_cb:
        completion_cb(True, f"Success! Merged {total_data_rows} data rows into {out_filename}", total_data_rows, out_path, failed_files)


class ExcelCombineAppGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Excel & CSV Combiner v1.0.0")
        self.geometry("760x700")
        self.minsize(620, 560)

        # Style configuration
        self.style = ttk.Style(self)
        try:
            self.style.theme_use("clam")
        except Exception:
            pass

        self.settings = load_settings()
        self.file_list: List[str] = []

        self._build_ui()
        self._load_ui_values()

    def _build_ui(self):
        main_frame = ttk.Frame(self, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Header Title
        header_lbl = ttk.Label(main_frame, text="📊 Excel & CSV Combiner v1.0.0", font=("Segoe UI", 14, "bold"))
        header_lbl.pack(anchor=tk.W, pady=(0, 2))
        sub_lbl = ttk.Label(main_frame, text="Ultralightweight, ultra-fast application for combining multiple Excel and CSV files.", font=("Segoe UI", 9))
        sub_lbl.pack(anchor=tk.W, pady=(0, 8))

        # --- Section 1: Input Files ---
        input_group = ttk.LabelFrame(main_frame, text=" 📂 Input Files ", padding="8")
        input_group.pack(fill=tk.BOTH, expand=True, pady=(0, 6))

        btn_row = ttk.Frame(input_group)
        btn_row.pack(fill=tk.X, pady=(0, 4))

        ttk.Button(btn_row, text="➕ Add Files", command=self.add_files).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_row, text="📁 Add Folder", command=self.add_folder).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_row, text="🗑 Clear List", command=self.clear_files).pack(side=tk.LEFT, padx=(0, 5))
        self.lbl_file_count = ttk.Label(btn_row, text="(0 files selected)", font=("Segoe UI", 9, "italic"))
        self.lbl_file_count.pack(side=tk.LEFT, padx=10)

        list_frame = ttk.Frame(input_group)
        list_frame.pack(fill=tk.BOTH, expand=True)

        self.listbox = tk.Listbox(list_frame, height=5, selectmode=tk.EXTENDED)
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scroll = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.listbox.yview)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox.config(yscrollcommand=scroll.set)

        # --- Section 2: Output & Sheet Settings ---
        out_group = ttk.LabelFrame(main_frame, text=" ⚙ Output & Sheet Configuration ", padding="8")
        out_group.pack(fill=tk.X, pady=(0, 6))

        # Output folder row
        f_row1 = ttk.Frame(out_group)
        f_row1.pack(fill=tk.X, pady=2)
        ttk.Label(f_row1, text="Output Folder:", width=20).pack(side=tk.LEFT)
        self.ent_out_folder = ttk.Entry(f_row1)
        self.ent_out_folder.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(f_row1, text="📂 Browse", command=self.browse_output_folder).pack(side=tk.LEFT)

        # Output filename & sheet name row
        f_row2 = ttk.Frame(out_group)
        f_row2.pack(fill=tk.X, pady=2)
        ttk.Label(f_row2, text="Output File Name:", width=20).pack(side=tk.LEFT)
        self.ent_out_filename = ttk.Entry(f_row2, width=24)
        self.ent_out_filename.pack(side=tk.LEFT, padx=(0, 15))

        ttk.Label(f_row2, text="Combined Sheet Name:").pack(side=tk.LEFT)
        self.ent_sheet_name = ttk.Entry(f_row2, width=18)
        self.ent_sheet_name.pack(side=tk.LEFT, padx=(5, 0))

        # Multi-sheet selector row
        f_row3 = ttk.Frame(out_group)
        f_row3.pack(fill=tk.X, pady=2)
        ttk.Label(f_row3, text="Sheet Selector:", width=20).pack(side=tk.LEFT)
        self.ent_sheet_sel = ttk.Entry(f_row3, width=24)
        self.ent_sheet_sel.pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(f_row3, text="(Leave empty for auto-detect / 1st sheet. Or specify name / 0-based index)", font=("Segoe UI", 8)).pack(side=tk.LEFT)

        # Top rows exclude & Header row no
        f_row4 = ttk.Frame(out_group)
        f_row4.pack(fill=tk.X, pady=2)
        ttk.Label(f_row4, text="Top Rows Excluded:", width=20).pack(side=tk.LEFT)
        self.spin_exclude = ttk.Spinbox(f_row4, from_=0, to=999, width=6)
        self.spin_exclude.pack(side=tk.LEFT, padx=(0, 20))

        ttk.Label(f_row4, text="Header Row No (1-based, included once):").pack(side=tk.LEFT)
        self.spin_header = ttk.Spinbox(f_row4, from_=1, to=999, width=6)
        self.spin_header.pack(side=tk.LEFT, padx=(5, 0))

        # --- Section 3: Alignment & Data Options ---
        opt_group = ttk.LabelFrame(main_frame, text=" 🔧 Rules & Options ", padding="8")
        opt_group.pack(fill=tk.X, pady=(0, 6))

        # Alignment
        align_row = ttk.Frame(opt_group)
        align_row.pack(fill=tk.X, pady=2)
        ttk.Label(align_row, text="Column Alignment:").pack(side=tk.LEFT, padx=(0, 10))
        self.align_var = tk.StringVar(value="position")
        ttk.Radiobutton(align_row, text="By Position / Column Index", variable=self.align_var, value="position").pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(align_row, text="By Header Name Matching", variable=self.align_var, value="header").pack(side=tk.LEFT, padx=5)

        # Checkboxes
        chk_row1 = ttk.Frame(opt_group)
        chk_row1.pack(fill=tk.X, pady=2)
        self.var_source_col = tk.BooleanVar(value=True)
        self.var_trim_ws = tk.BooleanVar(value=True)
        self.var_skip_empty = tk.BooleanVar(value=True)

        ttk.Checkbutton(chk_row1, text="Add 'Source_File' column", variable=self.var_source_col).pack(side=tk.LEFT, padx=(0, 15))
        ttk.Checkbutton(chk_row1, text="Trim Whitespace", variable=self.var_trim_ws).pack(side=tk.LEFT, padx=(0, 15))
        ttk.Checkbutton(chk_row1, text="Skip Empty Rows", variable=self.var_skip_empty).pack(side=tk.LEFT)

        chk_row2 = ttk.Frame(opt_group)
        chk_row2.pack(fill=tk.X, pady=2)
        self.var_dedup = tk.BooleanVar(value=False)
        self.var_style = tk.BooleanVar(value=True)
        self.var_auto_open = tk.BooleanVar(value=True)

        ttk.Checkbutton(chk_row2, text="Deduplicate Rows", variable=self.var_dedup).pack(side=tk.LEFT, padx=(0, 15))
        ttk.Checkbutton(chk_row2, text="Bold Headers & Auto-fit Columns", variable=self.var_style).pack(side=tk.LEFT, padx=(0, 15))
        ttk.Checkbutton(chk_row2, text="Auto-open Output Folder", variable=self.var_auto_open).pack(side=tk.LEFT)

        # --- Section 4: Progress & Action ---
        action_frame = ttk.Frame(main_frame)
        action_frame.pack(fill=tk.X, pady=6)

        self.btn_combine = ttk.Button(action_frame, text="🚀 Combine Files", command=self.start_combine, width=20)
        self.btn_combine.pack(side=tk.LEFT, padx=(0, 10))

        self.prog_bar = ttk.Progressbar(action_frame, orient=tk.HORIZONTAL, mode="determinate")
        self.prog_bar.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        self.status_lbl = ttk.Label(main_frame, text="Ready. Add files to combine.", font=("Segoe UI", 9, "bold"))
        self.status_lbl.pack(anchor=tk.W, pady=(0, 4))

        # Log box
        log_frame = ttk.LabelFrame(main_frame, text=" Activity Log ", padding="4")
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.txt_log = tk.Text(log_frame, height=5, font=("Consolas", 8), bg="#f5f5f5")
        self.txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        log_scroll = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.txt_log.yview)
        log_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.txt_log.config(yscrollcommand=log_scroll.set)

    def _load_ui_values(self):
        s = self.settings
        self.ent_out_folder.insert(0, s.get("output_folder", ""))
        self.ent_out_filename.insert(0, s.get("output_filename", "Combined_Output.xlsx"))
        self.ent_sheet_name.insert(0, s.get("combined_sheet_name", "Combined"))
        self.ent_sheet_sel.insert(0, s.get("sheet_selector", ""))
        self.spin_exclude.delete(0, tk.END)
        self.spin_exclude.insert(0, str(s.get("exclude_top_rows", 0)))
        self.spin_header.delete(0, tk.END)
        self.spin_header.insert(0, str(s.get("header_row_no", 1)))
        self.align_var.set(s.get("alignment_strategy", "position"))
        self.var_source_col.set(s.get("add_source_column", True))
        self.var_trim_ws.set(s.get("trim_whitespace", True))
        self.var_skip_empty.set(s.get("skip_empty_rows", True))
        self.var_dedup.set(s.get("deduplicate_rows", False))
        self.var_style.set(s.get("style_headers", True))
        self.var_auto_open.set(s.get("auto_open_output", True))

    def _gather_settings(self) -> dict:
        try:
            ex_val = int(self.spin_exclude.get())
        except ValueError:
            ex_val = 0
        try:
            hd_val = int(self.spin_header.get())
        except ValueError:
            hd_val = 1

        return {
            "output_folder": self.ent_out_folder.get().strip(),
            "output_filename": self.ent_out_filename.get().strip(),
            "combined_sheet_name": self.ent_sheet_name.get().strip(),
            "sheet_selector": self.ent_sheet_sel.get().strip(),
            "exclude_top_rows": ex_val,
            "header_row_no": hd_val,
            "alignment_strategy": self.align_var.get(),
            "add_source_column": self.var_source_col.get(),
            "trim_whitespace": self.var_trim_ws.get(),
            "skip_empty_rows": self.var_skip_empty.get(),
            "deduplicate_rows": self.var_dedup.get(),
            "style_headers": self.var_style.get(),
            "auto_open_output": self.var_auto_open.get(),
        }

    def add_files(self):
        picked = filedialog.askopenfilenames(
            title="Select Excel or CSV files",
            filetypes=[
                ("All Supported Files", "*.xlsx;*.xls;*.xlsm;*.csv;*.tsv"),
                ("Excel Files", "*.xlsx;*.xls;*.xlsm"),
                ("CSV/TSV Files", "*.csv;*.tsv"),
                ("All Files", "*.*"),
            ],
        )
        if picked:
            for p in picked:
                if is_supported_file(p) and p not in self.file_list:
                    self.file_list.append(p)
                    self.listbox.insert(tk.END, os.path.basename(p))
            self.lbl_file_count.config(text=f"({len(self.file_list)} files selected)")

    def add_folder(self):
        folder = filedialog.askdirectory(title="Select Folder containing Excel/CSV files")
        if folder:
            count = 0
            for root, _, files in os.walk(folder):
                for f in files:
                    full = os.path.join(root, f)
                    if is_supported_file(full) and full not in self.file_list:
                        self.file_list.append(full)
                        self.listbox.insert(tk.END, os.path.basename(full))
                        count += 1
            self.lbl_file_count.config(text=f"({len(self.file_list)} files selected)")
            self.log(f"Added {count} files from folder: {folder}")

    def clear_files(self):
        self.file_list.clear()
        self.listbox.delete(0, tk.END)
        self.lbl_file_count.config(text="(0 files selected)")

    def browse_output_folder(self):
        folder = filedialog.askdirectory(title="Select Output Folder")
        if folder:
            self.ent_out_folder.delete(0, tk.END)
            self.ent_out_folder.insert(0, folder)

    def log(self, text: str):
        self.txt_log.insert(tk.END, text + "\n")
        self.txt_log.see(tk.END)

    def start_combine(self):
        if not self.file_list:
            messagebox.showwarning("No Files", "Please add one or more files to combine.")
            return

        settings = self._gather_settings()
        save_settings(settings)

        self.btn_combine.config(state=tk.DISABLED)
        self.prog_bar["value"] = 0
        self.txt_log.delete("1.0", tk.END)
        self.status_lbl.config(text=f"Combining {len(self.file_list)} files...")

        def progress_cb(idx, total, filename):
            pct = (idx / total) * 100
            self.after(0, lambda: self._update_progress(pct, f"Processing ({idx}/{total}): {filename}"))

        def log_cb(msg):
            self.after(0, lambda: self.log(msg))

        def completion_cb(success, msg, total_rows, out_path, failed):
            self.after(0, lambda: self._on_complete(success, msg, total_rows, out_path, failed))

        threading.Thread(
            target=execute_combine,
            args=(self.file_list, settings, progress_cb, log_cb, completion_cb),
            daemon=True,
        ).start()

    def _update_progress(self, pct: float, status: str):
        self.prog_bar["value"] = pct
        self.status_lbl.config(text=status)

    def _on_complete(self, success: bool, msg: str, total_rows: int, out_path: str, failed: list):
        self.btn_combine.config(state=tk.NORMAL)
        self.prog_bar["value"] = 100 if success else 0
        self.status_lbl.config(text=msg)

        if success:
            if failed:
                warning_msg = f"Done with {len(failed)} warnings.\nMerged {total_rows} rows into:\n{out_path}\n\nFailed files:\n"
                warning_msg += "\n".join([f"- {f}: {err}" for f, err in failed[:5]])
                messagebox.showwarning("Completed with Warnings", warning_msg)
            else:
                messagebox.showinfo("Success", f"Successfully combined {len(self.file_list)} files into:\n{out_path}\n\nTotal rows: {total_rows}")
        else:
            messagebox.showerror("Error", msg)


def main():
    app = ExcelCombineAppGUI()
    app.mainloop()


if __name__ == "__main__":
    main()
