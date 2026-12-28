import os
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from teal_csv import csv_merger, excel_reader


class ToolTip:
    def __init__(
        self,
        widget: tk.Widget,
        text: str,
        delay_ms: int = 400,
        hide_delay_ms: int = 120,
    ):
        self.widget = widget
        self.text = text
        self.delay_ms = delay_ms
        self.hide_delay_ms = hide_delay_ms
        self._show_after_id: str | None = None
        self._hide_after_id: str | None = None
        self._tip_window: tk.Toplevel | None = None
        self._hovering_widget = False
        self._hovering_tip = False

        widget.bind("<Enter>", self._on_widget_enter, add="+")
        widget.bind("<Leave>", self._on_widget_leave, add="+")
        widget.bind("<ButtonPress>", self._force_hide, add="+")

    def _on_widget_enter(self, _event=None):
        self._hovering_widget = True
        self._cancel_hide()
        self._cancel_show()
        self._show_after_id = self.widget.after(self.delay_ms, self._show)

    def _on_widget_leave(self, _event=None):
        self._hovering_widget = False
        self._schedule_hide()

    def _on_tip_enter(self, _event=None):
        self._hovering_tip = True
        self._cancel_hide()

    def _on_tip_leave(self, _event=None):
        self._hovering_tip = False
        self._schedule_hide()

    def _schedule_hide(self):
        self._cancel_hide()
        self._hide_after_id = self.widget.after(
            self.hide_delay_ms, self._hide_if_unhovered
        )

    def _hide_if_unhovered(self):
        self._hide_after_id = None
        if not self._hovering_widget and not self._hovering_tip:
            self._force_hide()

    def _force_hide(self, _event=None):
        self._cancel_show()
        self._cancel_hide()
        self._hovering_widget = False
        self._hovering_tip = False
        if self._tip_window is not None:
            self._tip_window.destroy()
            self._tip_window = None

    def _cancel_show(self):
        if self._show_after_id is not None:
            self.widget.after_cancel(self._show_after_id)
            self._show_after_id = None

    def _cancel_hide(self):
        if self._hide_after_id is not None:
            self.widget.after_cancel(self._hide_after_id)
            self._hide_after_id = None

    def _show(self):
        self._show_after_id = None
        if (
            self._tip_window is not None
            or not self._hovering_widget
            or not self.widget.winfo_exists()
        ):
            return

        x = self.widget.winfo_rootx() + 16
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4

        win = tk.Toplevel(self.widget)
        win.wm_overrideredirect(True)
        win.wm_geometry(f"+{x}+{y}")
        win.bind("<Enter>", self._on_tip_enter, add="+")
        win.bind("<Leave>", self._on_tip_leave, add="+")

        label = tk.Label(
            win,
            text=self.text,
            justify="left",
            relief="solid",
            borderwidth=1,
            padx=6,
            pady=4,
            wraplength=340,
        )
        label.pack()
        self._tip_window = win


class CsvMergerApp(tk.Tk):
    def __init__(self, version_str: str):
        super().__init__()

        self.title(f"Teal CSV {version_str}")
        self.geometry("1000x800")
        self.minsize(800, 800)

        self.version_str = version_str

        # CSV tab state
        self.files: list[str] = []
        self.output_path = tk.StringVar(value="merged.csv")
        self.overwrite = tk.BooleanVar(value=False)
        self.pad_headers = tk.BooleanVar(value=False)

        # Excel tab state
        self.excel_entries: list[
            dict
        ] = []  # [{"path": str, "sheet": str, "sheets": list[str]}]
        self.selected_sheet = tk.StringVar()
        self.start_cell = tk.StringVar(value="C10")
        self.end_cell = tk.StringVar(value="CT83")
        self.excel_output_path = tk.StringVar(value="merged.csv")
        self.excel_overwrite = tk.BooleanVar(value=False)
        self.excel_pad_headers = tk.BooleanVar(value=False)

        self._build_ui()

    def _build_ui(self):
        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=10, pady=10)

        csv_tab = ttk.Frame(notebook)
        excel_tab = ttk.Frame(notebook)

        notebook.add(csv_tab, text="CSV Merger")
        notebook.add(excel_tab, text="Excel Merger")

        self._build_csv_tab(csv_tab)
        self._build_excel_tab(excel_tab)

    # ------------------------------------------------------------------
    # Tab 1: CSV Merger
    # ------------------------------------------------------------------
    def _build_csv_tab(self, parent: ttk.Frame):
        input_frame = ttk.LabelFrame(parent, text="Input CSV Files")
        input_frame.pack(fill="both", expand=True, padx=10, pady=5)

        self.file_listbox = tk.Listbox(input_frame, selectmode=tk.EXTENDED)
        self.file_listbox.pack(
            side="left", fill="both", expand=True, padx=(8, 0), pady=8
        )

        scrollbar = ttk.Scrollbar(
            input_frame, orient="vertical", command=self.file_listbox.yview
        )
        scrollbar.pack(side="left", fill="y", pady=8)
        self.file_listbox.config(yscrollcommand=scrollbar.set)

        btn_frame = ttk.Frame(input_frame)
        btn_frame.pack(side="right", fill="y", padx=8, pady=8)

        ttk.Button(btn_frame, text="Add Files...", command=self.add_files).pack(
            fill="x", pady=(0, 5)
        )
        ttk.Button(btn_frame, text="Remove", command=self.remove_selected).pack(
            fill="x", pady=(0, 5)
        )
        ttk.Button(btn_frame, text="Clear All", command=self.clear_files).pack(
            fill="x", pady=(0, 5)
        )
        ttk.Button(btn_frame, text="Usage", command=self.show_usage).pack(
            fill="x", pady=(0, 5)
        )
        ttk.Button(btn_frame, text="About", command=self.show_about).pack(fill="x")

        self._build_output_section(
            parent,
            self.output_path,
            self.overwrite,
            lambda: self._choose_output(self.output_path, self.files),
            self.pad_headers,
        )

        ttk.Button(parent, text="Merge CSVs", command=self.run_merge).pack(pady=(5, 12))

    # ------------------------------------------------------------------
    # Tab 2: Excel Merger
    # ------------------------------------------------------------------
    def _build_excel_tab(self, parent: ttk.Frame):
        input_frame = ttk.LabelFrame(parent, text="Input Excel Files")
        input_frame.pack(fill="both", expand=True, padx=10, pady=5)

        tree_container = ttk.Frame(input_frame)
        tree_container.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)

        self.excel_tree = ttk.Treeview(
            tree_container,
            columns=("file", "sheet"),
            show="headings",
            selectmode="extended",
        )
        self.excel_tree.heading("file", text="Excel File")
        self.excel_tree.heading("sheet", text="Selected Sheet")
        self.excel_tree.column("file", width=550, anchor="w")
        self.excel_tree.column("sheet", width=180, anchor="w")
        self.excel_tree.pack(side="left", fill="both", expand=True)
        self.excel_tree.bind("<<TreeviewSelect>>", self._on_excel_select)

        scrollbar = ttk.Scrollbar(
            tree_container, orient="vertical", command=self.excel_tree.yview
        )
        scrollbar.pack(side="left", fill="y")
        self.excel_tree.config(yscrollcommand=scrollbar.set)

        btn_frame = ttk.Frame(input_frame)
        btn_frame.pack(side="right", fill="y", padx=8, pady=8)

        ttk.Button(
            btn_frame, text="Add Excel Files...", command=self.add_excel_files
        ).pack(fill="x", pady=(0, 5))
        ttk.Button(btn_frame, text="Remove", command=self.remove_selected_excel).pack(
            fill="x", pady=(0, 5)
        )
        ttk.Button(btn_frame, text="Clear All", command=self.clear_excel_files).pack(
            fill="x", pady=(0, 5)
        )
        ttk.Button(btn_frame, text="Usage", command=self.show_usage).pack(
            fill="x", pady=(0, 5)
        )
        ttk.Button(btn_frame, text="About", command=self.show_about).pack(fill="x")

        # --- Sheet & Region Section ---
        options_frame = ttk.LabelFrame(parent, text="Sheet & Cell Region")
        options_frame.pack(fill="x", padx=10, pady=5)

        sheet_row = ttk.Frame(options_frame)
        sheet_row.pack(fill="x", padx=8, pady=(8, 4))

        ttk.Label(sheet_row, text="Sheet:").pack(side="left", padx=(0, 6))
        self.sheet_combo = ttk.Combobox(
            sheet_row,
            textvariable=self.selected_sheet,
            state="readonly",
            width=30,
        )
        self.sheet_combo.pack(side="left", padx=(0, 8))
        self.sheet_combo.bind("<<ComboboxSelected>>", self._on_sheet_changed)

        ttk.Button(
            sheet_row,
            text="Apply Sheet to All",
            command=self.apply_sheet_to_all,
        ).pack(side="left")

        region_row = ttk.Frame(options_frame)
        region_row.pack(fill="x", padx=8, pady=(4, 8))

        ttk.Label(region_row, text="Top-Left Cell:").pack(side="left", padx=(0, 6))
        ttk.Entry(region_row, textvariable=self.start_cell, width=10).pack(
            side="left", padx=(0, 16)
        )

        ttk.Label(region_row, text="Bottom-Right Cell:").pack(side="left", padx=(0, 6))
        ttk.Entry(region_row, textvariable=self.end_cell, width=10).pack(side="left")

        self._build_output_section(
            parent,
            self.excel_output_path,
            self.excel_overwrite,
            lambda: self._choose_output(
                self.excel_output_path,
                [entry["path"] for entry in self.excel_entries],
            ),
            self.excel_pad_headers,
        )

        ttk.Button(
            parent,
            text="Extract & Merge Excel Files",
            command=self.run_excel_merge,
        ).pack(pady=(5, 12))

    # ------------------------------------------------------------------
    # Shared UI helper
    # ------------------------------------------------------------------
    def _build_output_section(
        self,
        parent: ttk.Frame,
        path_var: tk.StringVar,
        overwrite_var: tk.BooleanVar,
        browse_cmd,
        pad_headers_var,
    ):
        output_frame = ttk.LabelFrame(parent, text="Output CSV File")
        output_frame.pack(fill="x", padx=10, pady=5)

        path_row = ttk.Frame(output_frame)
        path_row.pack(fill="x", padx=8, pady=(8, 4))

        ttk.Entry(path_row, textvariable=path_var).pack(
            side="left", fill="x", expand=True, padx=(0, 5)
        )
        ttk.Button(path_row, text="Browse...", command=browse_cmd).pack(side="right")

        options_row = ttk.Frame(output_frame)
        options_row.pack(anchor="w", padx=8, pady=(0, 8))

        overwrite_cb = ttk.Checkbutton(
            options_row,
            text="Overwrite existing file",
            variable=overwrite_var,
        )
        overwrite_cb.pack(side="left", padx=(0, 16))
        ToolTip(
            overwrite_cb,
            "Replace the output CSV if it already exists instead of failing.",
        )

        pad_cb = ttk.Checkbutton(
            options_row,
            text="Pad header sets",
            variable=pad_headers_var,
        )
        pad_cb.pack(side="left")
        ToolTip(
            pad_cb,
            "If needed, repeat header names with blank data to ensure every set of headers has the same number of columns.",
        )

    def _choose_output(self, target_var: tk.StringVar, input_paths: list[str]):
        current = Path(target_var.get().strip() or "merged.csv")
        initial_dir = last_input_dir(input_paths)
        if current.parent != Path(".") and Path(current.parent).is_absolute():
            initial_dir = str(current.parent)

        dialog_kwargs = {
            "title": "Save Merged CSV As",
            "defaultextension": ".csv",
            "initialfile": current.name or "merged.csv",
            "filetypes": [("CSV files", "*.csv"), ("All files", "*.*")],
        }
        if initial_dir:
            dialog_kwargs["initialdir"] = initial_dir

        path = filedialog.asksaveasfilename(**dialog_kwargs)
        if path:
            target_var.set(path)

    # ------------------------------------------------------------------
    # CSV tab actions
    # ------------------------------------------------------------------
    def add_files(self):
        selected = filedialog.askopenfilenames(
            title="Select CSV Files",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
        )
        for path in selected:
            if path not in self.files:
                self.files.append(path)
                self.file_listbox.insert(tk.END, path)

    def remove_selected(self):
        for index in reversed(self.file_listbox.curselection()):
            self.file_listbox.delete(index)
            del self.files[index]

    def clear_files(self):
        self.file_listbox.delete(0, tk.END)
        self.files.clear()

    def run_merge(self):
        if not self.files:
            messagebox.showwarning(
                "No Files", "Please add at least one input CSV file."
            )
            return

        raw_output = self.output_path.get().strip()
        if not raw_output:
            messagebox.showwarning("No Output", "Please specify an output file path.")
            return

        output = resolve_output_path(raw_output, self.files)

        try:
            csv_merger.merge_csv(
                self.files,
                output,
                force=self.overwrite.get(),
                pad_headers=self.pad_headers.get(),
            )
            messagebox.showinfo(
                "Success", f"Merged {len(self.files)} file(s) into:\n{output}"
            )
        except FileExistsError:
            messagebox.showerror(
                "File Exists",
                f"'{output}' already exists.\nCheck 'Overwrite existing file' to replace it.",
            )
        except FileNotFoundError as e:
            messagebox.showerror(
                "File Not Found", f"Could not find file:\n{e.filename}"
            )
        except ValueError:
            messagebox.showerror(
                "Merge Failed",
                "The CSV data is formatted incorrectly. Review all of the input CSV files, and click Usage for more info.",
            )

    # ------------------------------------------------------------------
    # Excel tab actions
    # ------------------------------------------------------------------
    def add_excel_files(self):
        selected = filedialog.askopenfilenames(
            title="Select Excel Files",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        existing_paths = {entry["path"] for entry in self.excel_entries}

        for path in selected:
            if path in existing_paths:
                continue
            try:
                sheets = excel_reader.get_sheet_names(path)
            except Exception as e:
                messagebox.showerror("Read Error", f"Could not read '{path}':\n{e}")
                continue

            if not sheets:
                messagebox.showwarning(
                    "Empty Workbook", f"'{path}' contains no sheets."
                )
                continue

            entry = {"path": path, "sheet": sheets[0], "sheets": sheets}
            self.excel_entries.append(entry)
            item_id = self.excel_tree.insert("", tk.END, values=(path, entry["sheet"]))
            self.excel_tree.selection_set(item_id)

        self._on_excel_select()

    def remove_selected_excel(self):
        selected_ids = self.excel_tree.selection()
        if not selected_ids:
            return

        all_ids = list(self.excel_tree.get_children())
        indices = sorted((all_ids.index(i) for i in selected_ids), reverse=True)
        for idx in indices:
            self.excel_tree.delete(all_ids[idx])
            del self.excel_entries[idx]

        self._on_excel_select()

    def clear_excel_files(self):
        for item_id in self.excel_tree.get_children():
            self.excel_tree.delete(item_id)
        self.excel_entries.clear()
        self.sheet_combo["values"] = ()
        self.selected_sheet.set("")

    def _on_excel_select(self, _event=None):
        selected_ids = self.excel_tree.selection()
        if not selected_ids:
            self.sheet_combo["values"] = ()
            self.selected_sheet.set("")
            return

        all_ids = list(self.excel_tree.get_children())
        first_idx = all_ids.index(selected_ids[0])
        entry = self.excel_entries[first_idx]
        self.sheet_combo["values"] = entry["sheets"]
        self.selected_sheet.set(entry["sheet"])

    def _on_sheet_changed(self, _event=None):
        new_sheet = self.selected_sheet.get()
        selected_ids = self.excel_tree.selection()
        all_ids = list(self.excel_tree.get_children())

        for item_id in selected_ids:
            idx = all_ids.index(item_id)
            entry = self.excel_entries[idx]
            if new_sheet in entry["sheets"]:
                entry["sheet"] = new_sheet
                self.excel_tree.item(item_id, values=(entry["path"], new_sheet))

    def apply_sheet_to_all(self):
        target_sheet = self.selected_sheet.get()
        if not target_sheet:
            return

        missing = []
        for item_id, entry in zip(self.excel_tree.get_children(), self.excel_entries):
            if target_sheet in entry["sheets"]:
                entry["sheet"] = target_sheet
                self.excel_tree.item(item_id, values=(entry["path"], target_sheet))
            else:
                missing.append(entry["path"])

        if missing:
            messagebox.showwarning(
                "Sheet Missing",
                f"Sheet '{target_sheet}' was not found in:\n" + "\n".join(missing),
            )

    def run_excel_merge(self):
        if not self.excel_entries:
            messagebox.showwarning("No Files", "Please add at least one Excel file.")
            return

        raw_output = self.excel_output_path.get().strip()
        if not raw_output:
            messagebox.showwarning("No Output", "Please specify an output file path.")
            return

        start = self.start_cell.get().strip()
        end = self.end_cell.get().strip()
        if not start or not end:
            messagebox.showwarning(
                "No Region", "Please specify both start and end cells."
            )
            return

        excel_paths = [entry["path"] for entry in self.excel_entries]
        output = resolve_output_path(raw_output, excel_paths)

        try:
            streams = [
                excel_reader.excel_region_to_csv_stream(
                    entry["path"],
                    entry["sheet"],
                    start_cell=start,
                    end_cell=end,
                )
                for entry in self.excel_entries
            ]
            csv_merger.merge_csv_streams(
                streams,
                output=output,
                force=self.excel_overwrite.get(),
                pad_headers=self.excel_pad_headers.get(),
            )
            messagebox.showinfo(
                "Success",
                f"Extracted and merged {len(self.excel_entries)} Excel file(s) into:\n{output}",
            )
        except FileExistsError:
            messagebox.showerror(
                "File Exists",
                f"'{output}' already exists.\nCheck 'Overwrite existing file' to replace it.",
            )
        except FileNotFoundError as e:
            messagebox.showerror(
                "File Not Found", f"Could not find file:\n{e.filename}"
            )
        except ValueError as e:
            messagebox.showerror("Merge Failed", str(e))
        except Exception as e:
            messagebox.showerror("Excel Error", f"Failed to process Excel file:\n{e}")

    def show_usage(self):
        messagebox.showinfo(
            "Usage",
            'A header set to "delete" will cause its column to be omitted from the output CSV.\n\n'
            "In the Excel Merger tab, select a file to choose its sheet, set the top-left and "
            "bottom-right cells (default C10 to CT83), and click Extract & Merge.",
        )

    def show_about(self):
        messagebox.showinfo(
            f"Teal CSV {self.version_str}",
            "This app uses the MIT License.\n\nFind the source code and latest version here: https://github.com/rfrench3/teal-csv\n\nCreated by Robert French.",
        )

def last_input_dir(input_paths: list[str]) -> str | None:
    if not input_paths:
        return None
    return str(Path(input_paths[-1]).parent)


def resolve_output_path(output: str, input_paths: list[str]) -> str:
    if not output or not input_paths:
        return output

    out_path = Path(output)
    drive, _ = os.path.splitdrive(output)
    is_anchored = out_path.is_absolute() or bool(drive)
    if is_anchored:
        return output

    last_dir = Path(input_paths[-1]).parent
    return str(last_dir / out_path)
