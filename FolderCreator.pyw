"""
Folder Creator - A small Windows desktop tool.

Creates many folders (and unlimited nested subfolders) automatically using
folder names listed in an Excel file. Provides a simple clickable GUI (Tkinter)
- no command prompt needed.

Two ways to describe a folder hierarchy - use whichever suits your sheet:

  1. Single column with separators
     Put a whole path in one cell using \\, / or > between levels, e.g.
         Clients\\Acme Corp\\2026\\Invoices
     ...and the tool creates that entire chain, however deep it goes.

  2. Multiple columns as levels
     Tick several columns (e.g. Level_1, Level_2, Level_3, ...). Each row
     nests them left-to-right. Add as many level columns as you need.

Either way there is no limit on how deep the subfolders can go - missing
parent folders are created automatically.

Author: Built for Saksham Agarwal
"""

import os
import re
import datetime
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

# openpyxl is used to read and write Excel files.
try:
    import openpyxl
    from openpyxl import Workbook
except ImportError:
    openpyxl = None


# Characters that are illegal in Windows folder names.
INVALID_CHARS_PATTERN = re.compile(r'[<>:"/\\|?*]')

# Characters that separate one folder level from the next inside a single cell.
# A backslash, forward slash, or ">" all act as "go one level deeper".
SEPARATOR_PATTERN = re.compile(r'[\\/>]+')

# Windows reserved device names (cannot be used as folder names).
RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def clean_folder_name(name: str) -> str:
    """Remove invalid Windows characters and tidy up a single folder name."""
    if name is None:
        return ""
    cleaned = INVALID_CHARS_PATTERN.sub("", str(name))
    # Strip leading/trailing spaces and dots (Windows dislikes trailing dots).
    cleaned = cleaned.strip().strip(".").strip()
    # Avoid reserved device names.
    if cleaned.upper() in RESERVED_NAMES:
        cleaned = f"{cleaned}_folder"
    return cleaned


def split_into_segments(raw) -> list:
    """Turn one raw cell value into an ordered list of cleaned folder segments.

    A cell may describe several nested folders at once by using \\, / or > as
    separators, for example 'Clients\\Acme\\2026'. We split first (so the
    separators survive), then clean each piece and drop any empties. This is
    what makes subfolders of any depth possible.
    """
    if raw is None:
        return []
    segments = []
    for piece in SEPARATOR_PATTERN.split(str(raw)):
        cleaned = clean_folder_name(piece)
        if cleaned:
            segments.append(cleaned)
    return segments


class FolderCreatorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Folder Creator")
        self.root.geometry("700x660")
        self.root.minsize(640, 600)

        self.excel_path = tk.StringVar()
        self.dest_path = tk.StringVar()
        self.selected_column = tk.StringVar()
        self.hierarchy_mode = tk.StringVar(value="single")  # "single" or "multi"

        # Column names discovered in the selected Excel sheet.
        self.header_names = []

        self._build_ui()
        self._update_mode_widgets()

        # Warn early if openpyxl is missing.
        if openpyxl is None:
            self.log("WARNING: The 'openpyxl' library is not installed.")
            self.log("Excel features will not work until you install it.")
            self.log("Open Command Prompt once and run:  pip install openpyxl")

    # ------------------------------------------------------------------ UI

    def _build_ui(self):
        pad = {"padx": 10, "pady": 6}

        title = ttk.Label(
            self.root, text="Folder Creator",
            font=("Segoe UI", 16, "bold"),
        )
        title.pack(anchor="w", padx=12, pady=(12, 0))

        subtitle = ttk.Label(
            self.root,
            text="Create many folders - and unlimited nested subfolders - from an Excel file.",
            font=("Segoe UI", 9),
            foreground="#555555",
        )
        subtitle.pack(anchor="w", padx=12, pady=(0, 8))

        # --- Step 1: template ---
        frame_tpl = ttk.LabelFrame(self.root, text="Step 1  -  Get a template (optional)")
        frame_tpl.pack(fill="x", **pad)
        ttk.Button(
            frame_tpl, text="Export Excel Template",
            command=self.export_template,
        ).pack(side="left", padx=8, pady=8)
        ttk.Label(
            frame_tpl,
            text="Creates an Excel file showing both folder-structure styles.",
            foreground="#555555",
        ).pack(side="left", padx=4)

        # --- Step 2: select excel ---
        frame_xl = ttk.LabelFrame(self.root, text="Step 2  -  Select your Excel file")
        frame_xl.pack(fill="x", **pad)
        ttk.Entry(frame_xl, textvariable=self.excel_path).pack(
            side="left", fill="x", expand=True, padx=8, pady=8)
        ttk.Button(frame_xl, text="Browse...", command=self.browse_excel).pack(
            side="left", padx=8)

        # --- Step 3: choose folder structure ---
        frame_col = ttk.LabelFrame(self.root, text="Step 3  -  Choose your folder structure")
        frame_col.pack(fill="x", **pad)

        # Mode selection (radio buttons).
        mode_row = ttk.Frame(frame_col)
        mode_row.pack(fill="x", padx=8, pady=(8, 0))
        ttk.Radiobutton(
            mode_row,
            text="Single column  -  use  \\  /  >  inside a cell to make subfolders",
            variable=self.hierarchy_mode, value="single",
            command=self._update_mode_widgets,
        ).pack(anchor="w")
        ttk.Radiobutton(
            mode_row,
            text="Multiple columns  -  each ticked column is one level (Level 1, Level 2, ...)",
            variable=self.hierarchy_mode, value="multi",
            command=self._update_mode_widgets,
        ).pack(anchor="w")

        # Container that swaps between the single- and multi-column widgets.
        self.mode_container = ttk.Frame(frame_col)
        self.mode_container.pack(fill="x", padx=8, pady=4)

        # Single-column widgets.
        self.single_frame = ttk.Frame(self.mode_container)
        ttk.Label(self.single_frame, text="Folder column:").pack(side="left")
        self.column_combo = ttk.Combobox(
            self.single_frame, textvariable=self.selected_column,
            state="readonly", width=38,
        )
        self.column_combo.pack(side="left", padx=6)

        # Multi-column widgets.
        self.multi_frame = ttk.Frame(self.mode_container)
        ttk.Label(
            self.multi_frame,
            text="Tick the columns to use as levels. They nest in the order shown "
                 "(top = outermost):",
            foreground="#555555",
        ).pack(anchor="w")
        self.columns_listbox = tk.Listbox(
            self.multi_frame, selectmode="extended", height=5,
            exportselection=False, activestyle="none",
        )
        self.columns_listbox.pack(fill="x", pady=4)

        ttk.Button(frame_col, text="Reload Columns", command=self.load_columns).pack(
            anchor="w", padx=8, pady=(0, 8))

        # --- Step 4: destination ---
        frame_dest = ttk.LabelFrame(self.root, text="Step 4  -  Select destination folder")
        frame_dest.pack(fill="x", **pad)
        ttk.Entry(frame_dest, textvariable=self.dest_path).pack(
            side="left", fill="x", expand=True, padx=8, pady=8)
        ttk.Button(frame_dest, text="Browse...", command=self.browse_dest).pack(
            side="left", padx=8)

        # --- Action buttons ---
        frame_actions = ttk.Frame(self.root)
        frame_actions.pack(fill="x", **pad)
        self.create_btn = ttk.Button(
            frame_actions, text="Create Folders",
            command=self.create_folders_threaded,
        )
        self.create_btn.pack(side="left", padx=8)
        ttk.Button(frame_actions, text="Clear / Reset", command=self.reset).pack(
            side="left", padx=8)

        # --- Activity log ---
        frame_log = ttk.LabelFrame(self.root, text="Activity Log")
        frame_log.pack(fill="both", expand=True, **pad)
        self.log_area = scrolledtext.ScrolledText(
            frame_log, height=10, state="disabled", wrap="word",
            font=("Consolas", 9),
        )
        self.log_area.pack(fill="both", expand=True, padx=8, pady=8)

    def _update_mode_widgets(self):
        """Show the widgets that belong to the currently selected mode."""
        self.single_frame.pack_forget()
        self.multi_frame.pack_forget()
        if self.hierarchy_mode.get() == "multi":
            self.multi_frame.pack(fill="x")
        else:
            self.single_frame.pack(fill="x")

    # --------------------------------------------------------------- helpers

    def log(self, message: str):
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        self.log_area.configure(state="normal")
        self.log_area.insert("end", f"[{timestamp}] {message}\n")
        self.log_area.see("end")
        self.log_area.configure(state="disabled")
        self.root.update_idletasks()

    def _check_openpyxl(self) -> bool:
        if openpyxl is None:
            messagebox.showerror(
                "Missing library",
                "The 'openpyxl' library is required for Excel features.\n\n"
                "Open Command Prompt once and run:\n    pip install openpyxl",
            )
            return False
        return True

    # --------------------------------------------------------------- actions

    def export_template(self):
        if not self._check_openpyxl():
            return
        path = filedialog.asksaveasfilename(
            title="Save Excel template",
            defaultextension=".xlsx",
            initialfile="Folder_Template.xlsx",
            filetypes=[("Excel files", "*.xlsx")],
        )
        if not path:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Folders"

            # Header row: one path-style column plus three level columns.
            headers = ["Folder_Path", "Level_1", "Level_2", "Level_3"]
            for col, header in enumerate(headers, start=1):
                ws.cell(row=1, column=col, value=header)

            # Sample rows showing BOTH styles side by side.
            samples = [
                (r"Clients\Acme Corp\2026\Invoices", "Finance", "Reports", "Q1"),
                (r"Clients\Globex\2026\Contracts", "Finance", "Reports", "Q2"),
                (r"Projects\Website Redesign", "HR", "Onboarding", ""),
            ]
            for r, (path_style, l1, l2, l3) in enumerate(samples, start=2):
                ws.cell(row=r, column=1, value=path_style)
                ws.cell(row=r, column=2, value=l1)
                ws.cell(row=r, column=3, value=l2)
                ws.cell(row=r, column=4, value=l3)

            # Make the columns a bit wider for readability.
            ws.column_dimensions["A"].width = 40
            for letter in ("B", "C", "D"):
                ws.column_dimensions[letter].width = 18

            wb.save(path)
            self.log(f"Template saved: {path}")
            messagebox.showinfo(
                "Template created",
                f"Excel template saved:\n{path}\n\n"
                "It shows two ways to describe folders:\n\n"
                "  • 'Folder_Path' - one full path per cell using \\ / or > "
                "for subfolders (any depth).\n\n"
                "  • 'Level_1', 'Level_2', 'Level_3', ... - one level per "
                "column. Add more level columns for deeper folders.\n\n"
                "Fill in whichever style you prefer, then load it in Step 2 and "
                "pick your columns in Step 3.",
            )
        except Exception as e:
            self.log(f"ERROR creating template: {e}")
            messagebox.showerror("Error", f"Could not create template:\n{e}")

    def browse_excel(self):
        path = filedialog.askopenfilename(
            title="Select Excel file",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.excel_path.set(path)
            self.log(f"Excel file selected: {path}")
            self.load_columns()

    def browse_dest(self):
        path = filedialog.askdirectory(title="Select destination folder")
        if path:
            self.dest_path.set(path)
            self.log(f"Destination folder selected: {path}")

    def load_columns(self):
        if not self._check_openpyxl():
            return
        path = self.excel_path.get().strip()
        if not path:
            return
        if not os.path.isfile(path):
            self.log("ERROR: Excel file not found.")
            return
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.active
            headers = []
            first_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
            if first_row:
                for value in first_row:
                    if value is not None and str(value).strip():
                        headers.append(str(value).strip())
            wb.close()

            self.header_names = headers

            # Refresh the single-column dropdown.
            self.column_combo["values"] = headers
            # Refresh the multi-column checklist.
            self.columns_listbox.delete(0, "end")
            for name in headers:
                self.columns_listbox.insert("end", name)

            if not headers:
                self.log("WARNING: No column headers found in the first row.")
                self.selected_column.set("")
                return

            # Prefer a path-style column, then "Folder_Name", else the first column.
            if "Folder_Path" in headers:
                self.selected_column.set("Folder_Path")
            elif "Folder_Name" in headers:
                self.selected_column.set("Folder_Name")
            else:
                self.selected_column.set(headers[0])

            # Pre-tick any "Level..." columns as a convenience for multi-column mode.
            for i, name in enumerate(headers):
                if name.lower().startswith("level"):
                    self.columns_listbox.selection_set(i)

            self.log(f"Columns loaded: {', '.join(headers)}")
        except Exception as e:
            self.log(f"ERROR reading Excel columns: {e}")
            messagebox.showerror("Error", f"Could not read the Excel file:\n{e}")

    def reset(self):
        self.excel_path.set("")
        self.dest_path.set("")
        self.selected_column.set("")
        self.hierarchy_mode.set("single")
        self.header_names = []
        self.column_combo["values"] = []
        self.columns_listbox.delete(0, "end")
        self._update_mode_widgets()
        self.log_area.configure(state="normal")
        self.log_area.delete("1.0", "end")
        self.log_area.configure(state="disabled")
        self.log("Reset complete. Ready for a new task.")

    def create_folders_threaded(self):
        # Read every input on the main thread first, then hand the work to a
        # background thread so the GUI stays responsive.
        params = self._collect_params()
        if params is None:
            return
        self.create_btn.configure(state="disabled")
        thread = threading.Thread(
            target=self._create_folders, args=(params,), daemon=True)
        thread.start()

    def _collect_params(self):
        """Validate inputs and snapshot them into a plain dict (main thread)."""
        if not self._check_openpyxl():
            return None

        excel_path = self.excel_path.get().strip()
        dest_path = self.dest_path.get().strip()
        mode = self.hierarchy_mode.get()

        if not excel_path or not os.path.isfile(excel_path):
            messagebox.showwarning("Missing input", "Please select a valid Excel file.")
            return None
        if not dest_path or not os.path.isdir(dest_path):
            messagebox.showwarning("Missing input", "Please select a valid destination folder.")
            return None

        if mode == "single":
            column = self.selected_column.get().strip()
            if not column:
                messagebox.showwarning("Missing input", "Please choose the folder-name column.")
                return None
            columns = [column]
        else:
            # curselection() returns positions in ascending (top-to-bottom) order,
            # which is exactly the outer-to-inner nesting order we want.
            columns = [self.columns_listbox.get(i)
                       for i in self.columns_listbox.curselection()]
            if not columns:
                messagebox.showwarning(
                    "Missing input",
                    "Please tick at least one column to use as a level.")
                return None

        return {
            "excel_path": excel_path,
            "dest_path": dest_path,
            "mode": mode,
            "columns": columns,
        }

    def _create_folders(self, params):
        try:
            self._do_create(params)
        finally:
            self.root.after(0, lambda: self.create_btn.configure(state="normal"))

    def _do_create(self, params):
        excel_path = params["excel_path"]
        dest_path = params["dest_path"]
        mode = params["mode"]
        chosen = params["columns"]

        self.log("=" * 50)
        self.log("Starting folder creation...")
        if mode == "single":
            self.log(f"Mode: single column  |  Column: {chosen[0]}")
        else:
            self.log(f"Mode: multiple columns  |  Levels: {' > '.join(chosen)}")

        # --- Read the chosen columns ---
        try:
            wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
            ws = wb.active
            header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
            # Keep blanks so positions line up with the data rows below.
            headers = [str(v).strip() if v is not None else "" for v in (header_row or [])]

            # Resolve each chosen column name to its position in the sheet.
            col_indices = []
            for name in chosen:
                if name not in headers:
                    wb.close()
                    self.log(f"ERROR: Column '{name}' not found. Try Reload Columns.")
                    messagebox.showerror("Error", f"Column '{name}' not found in the file.")
                    return
                col_indices.append(headers.index(name))

            rows_data = []
            for excel_row_num, row in enumerate(
                ws.iter_rows(min_row=2, values_only=True), start=2
            ):
                cells = [row[i] if i < len(row) else None for i in col_indices]
                rows_data.append((excel_row_num, cells))
            wb.close()
        except Exception as e:
            self.log(f"ERROR reading Excel file: {e}")
            messagebox.showerror("Error", f"Could not read the Excel file:\n{e}")
            return

        # --- Process each row ---
        created = existed = skipped = failed = 0
        log_entries = []  # (row, original, final_path, status)

        for excel_row_num, cells in rows_data:
            # A human-readable view of what was in the row, for the log.
            original = " > ".join(
                str(c) for c in cells if c is not None and str(c).strip() != "")

            # Build the ordered list of subfolder levels for this row. Each cell
            # can itself contain separators, so this handles any depth.
            segments = []
            for cell in cells:
                segments.extend(split_into_segments(cell))

            if not segments:
                skipped += 1
                log_entries.append((excel_row_num, original, "", "Skipped (blank)"))
                self.log(f"Row {excel_row_num}: blank -> skipped")
                continue

            rel_path = os.path.join(*segments)
            target = os.path.join(dest_path, *segments)
            try:
                if os.path.isdir(target):
                    existed += 1
                    log_entries.append((excel_row_num, original, rel_path, "Already Existed"))
                    self.log(f"Row {excel_row_num}: '{rel_path}' already existed")
                else:
                    # makedirs builds every missing parent folder, giving us
                    # unlimited-depth subfolders for free.
                    os.makedirs(target, exist_ok=True)
                    created += 1
                    log_entries.append((excel_row_num, original, rel_path, "Created"))
                    self.log(f"Row {excel_row_num}: '{rel_path}' created")
            except Exception as e:
                failed += 1
                log_entries.append((excel_row_num, original, rel_path, f"Failed ({e})"))
                self.log(f"Row {excel_row_num}: '{rel_path}' FAILED - {e}")

        # --- Write a log file in the destination folder ---
        log_file_path = self._write_log_file(dest_path, log_entries,
                                              created, existed, skipped, failed)

        # --- Summary ---
        self.log("-" * 50)
        self.log(f"Done.  Created: {created} | Already existed: {existed} "
                 f"| Skipped: {skipped} | Failed: {failed}")
        if log_file_path:
            self.log(f"Log file saved: {log_file_path}")
        self.log("=" * 50)

        summary = (
            f"Folders created:    {created}\n"
            f"Already existed:    {existed}\n"
            f"Rows skipped:       {skipped}\n"
            f"Failed:             {failed}\n\n"
        )
        if log_file_path:
            summary += f"Log file:\n{log_file_path}"
        messagebox.showinfo("Finished", summary)

    def _write_log_file(self, dest_path, log_entries, created, existed, skipped, failed):
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        log_file_path = os.path.join(dest_path, f"FolderCreator_Log_{timestamp}.txt")
        try:
            with open(log_file_path, "w", encoding="utf-8") as f:
                f.write("Folder Creator - Activity Log\n")
                f.write(f"Generated: {datetime.datetime.now():%Y-%m-%d %H:%M:%S}\n")
                f.write(f"Destination: {dest_path}\n")
                f.write("=" * 80 + "\n")
                f.write(f"{'Row':<6}{'Status':<28}{'Source -> Folder path'}\n")
                f.write("-" * 80 + "\n")
                for row, original, final, status in log_entries:
                    shown = final if final else "(none)"
                    f.write(f"{row:<6}{status:<28}{original!r} -> {shown!r}\n")
                f.write("-" * 80 + "\n")
                f.write(f"Created: {created} | Already existed: {existed} "
                        f"| Skipped: {skipped} | Failed: {failed}\n")
            return log_file_path
        except Exception as e:
            self.log(f"WARNING: Could not write log file: {e}")
            return None


def main():
    root = tk.Tk()
    # Use a modern-looking theme if available.
    try:
        ttk.Style().theme_use("vista")
    except Exception:
        pass
    FolderCreatorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
