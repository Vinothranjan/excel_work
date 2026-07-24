"""
main.py
Tkinter GUI for Excel Student Mark Converter Application.
"""

import sys
import os
import threading
import logging
from pathlib import Path

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

# Import conversion engine
try:
    from converter import convert_excel_data
except ImportError:
    from excel_converter.converter import convert_excel_data


class ExcelConverterApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Excel Student Mark Converter")
        self.root.geometry("780x640")
        self.root.minsize(700, 550)

        # Style configuration
        self.style = ttk.Style()
        self.style.theme_use("clam")
        
        # Color definitions
        self.bg_color = "#f4f6f9"
        self.header_bg = "#1e293b"
        self.header_fg = "#ffffff"
        self.accent_color = "#2563eb"
        
        self.root.configure(bg=self.bg_color)
        
        # Configure styles
        self.style.configure(".", font=("Segoe UI", 10), background=self.bg_color)
        self.style.configure("Header.TFrame", background=self.header_bg)
        self.style.configure("Header.TLabel", font=("Segoe UI", 16, "bold"), foreground=self.header_fg, background=self.header_bg)
        self.style.configure("SubHeader.TLabel", font=("Segoe UI", 10), foreground="#94a3b8", background=self.header_bg)
        self.style.configure("Primary.TButton", font=("Segoe UI", 11, "bold"), background=self.accent_color, foreground="#ffffff")
        self.style.map("Primary.TButton", background=[("active", "#1d4ed8")])
        self.style.configure("TProgressbar", thickness=18, troughcolor="#e2e8f0", background="#2563eb")

        # Variables
        self.source_path = tk.StringVar()
        self.template_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.status_msg = tk.StringVar(value="Ready to convert.")

        # Default output file path suggestion
        default_out_dir = Path.cwd() / "output"
        default_out_dir.mkdir(parents=True, exist_ok=True)
        self.output_path.set(str(default_out_dir / "converted_student_marks.xlsx"))

        self._build_ui()

    def _build_ui(self):
        # 1. Header Banner
        header_frame = ttk.Frame(self.root, style="Header.TFrame", padding=(20, 15))
        header_frame.pack(fill="x")

        title_label = ttk.Label(header_frame, text="🎓 Excel Student Mark Converter", style="Header.TLabel")
        title_label.pack(anchor="w")

        subtitle_label = ttk.Label(
            header_frame,
            text="Convert row-wise mark entries into standard horizontal template format",
            style="SubHeader.TLabel"
        )
        subtitle_label.pack(anchor="w", pady=(3, 0))

        # Main Scrollable / Frame Container
        container = ttk.Frame(self.root, padding=20)
        container.pack(fill="both", expand=True)

        # 2. File Selection Group
        files_lf = ttk.LabelFrame(container, text=" File Configuration ", padding=15)
        files_lf.pack(fill="x", pady=(0, 15))

        # Row 1: Source File
        r1_frame = ttk.Frame(files_lf)
        r1_frame.pack(fill="x", pady=5)
        ttk.Label(r1_frame, text="Source Excel File:", width=18, anchor="w").pack(side="left")
        ttk.Entry(r1_frame, textvariable=self.source_path).pack(side="left", fill="x", expand=True, padx=(5, 5))
        ttk.Button(r1_frame, text="Browse...", command=self.browse_source).pack(side="right")

        # Row 2: Template File
        r2_frame = ttk.Frame(files_lf)
        r2_frame.pack(fill="x", pady=5)
        ttk.Label(r2_frame, text="Template Excel File:", width=18, anchor="w").pack(side="left")
        ttk.Entry(r2_frame, textvariable=self.template_path).pack(side="left", fill="x", expand=True, padx=(5, 5))
        ttk.Button(r2_frame, text="Browse...", command=self.browse_template).pack(side="right")

        # Row 3: Output Location
        r3_frame = ttk.Frame(files_lf)
        r3_frame.pack(fill="x", pady=5)
        ttk.Label(r3_frame, text="Save Output As:", width=18, anchor="w").pack(side="left")
        ttk.Entry(r3_frame, textvariable=self.output_path).pack(side="left", fill="x", expand=True, padx=(5, 5))
        ttk.Button(r3_frame, text="Save As...", command=self.browse_output).pack(side="right")

        # 3. Action Button Frame
        action_frame = ttk.Frame(container)
        action_frame.pack(fill="x", pady=(5, 15))

        self.btn_convert = ttk.Button(
            action_frame,
            text="⚡ Convert Excel",
            style="Primary.TButton",
            command=self.start_conversion
        )
        self.btn_convert.pack(side="left", fill="x", expand=True, ipady=6, padx=(0, 5))

        self.btn_preview = ttk.Button(
            action_frame,
            text="👁️ Preview Data",
            command=self.show_preview
        )
        self.btn_preview.pack(side="left", ipady=6, padx=5)

        self.btn_open_file = ttk.Button(
            action_frame,
            text="📊 Open Excel File",
            command=self.open_converted_file,
            state="disabled"
        )
        self.btn_open_file.pack(side="left", ipady=6, padx=5)

        self.btn_open_folder = ttk.Button(
            action_frame,
            text="📁 Open Folder",
            command=self.open_output_folder,
            state="disabled"
        )
        self.btn_open_folder.pack(side="left", ipady=6, padx=(5, 0))

        # 4. Progress and Status Frame
        status_lf = ttk.LabelFrame(container, text=" Conversion Progress ", padding=15)
        status_lf.pack(fill="x", pady=(0, 15))

        self.progress_bar = ttk.Progressbar(status_lf, mode="determinate", maximum=100)
        self.progress_bar.pack(fill="x", pady=(0, 8))

        self.lbl_status = ttk.Label(status_lf, textvariable=self.status_msg, font=("Segoe UI", 9, "italic"))
        self.lbl_status.pack(anchor="w")

        # 5. Output Summary / Log Box Frame
        log_lf = ttk.LabelFrame(container, text=" Conversion Results & Warnings ", padding=10)
        log_lf.pack(fill="both", expand=True)

        self.log_text = ScrolledText(log_lf, wrap="word", height=8, font=("Consolas", 9), state="disabled", bg="#ffffff")
        self.log_text.pack(fill="both", expand=True)

    def browse_source(self):
        filename = filedialog.askopenfilename(
            title="Select Source Student Mark Details Excel File",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if filename:
            self.source_path.set(filename)

    def browse_template(self):
        filename = filedialog.askopenfilename(
            title="Select Destination Template Excel File",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if filename:
            self.template_path.set(filename)

    def browse_output(self):
        filename = filedialog.asksaveasfilename(
            title="Select Output Excel Location",
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if filename:
            self.output_path.set(filename)

    def open_converted_file(self):
        """Open the generated output Excel file with the default viewer (Excel)."""
        out = self.output_path.get().strip()
        if os.path.exists(out):
            try:
                os.startfile(out)
            except Exception as e:
                messagebox.showerror("Error Opening File", f"Could not open file:\n{str(e)}")
        else:
            messagebox.showerror("File Not Found", f"Output Excel file does not exist:\n{out}")

    def open_output_folder(self):
        """Open the folder containing the output Excel file in File Explorer."""
        out = self.output_path.get().strip()
        folder = os.path.dirname(out)
        if os.path.exists(folder):
            try:
                os.startfile(folder)
            except Exception as e:
                messagebox.showerror("Error Opening Folder", f"Could not open folder:\n{str(e)}")
        else:
            messagebox.showerror("Folder Not Found", f"Output directory does not exist:\n{folder}")

    def log_message(self, msg: str, clear_first: bool = False):
        """Append message to GUI log text widget."""
        self.log_text.config(state="normal")
        if clear_first:
            self.log_text.delete("1.0", tk.END)
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state="disabled")

    def update_progress(self, current: int, total: int, status_text: str):
        """Thread-safe update for progress bar and status message."""
        def _update():
            pct = int((current / total) * 100)
            self.progress_bar["value"] = pct
            self.status_msg.set(f"[{pct}%] {status_text}")
        self.root.after(0, _update)

    def start_conversion(self):
        src = self.source_path.get().strip()
        tpl = self.template_path.get().strip()
        out = self.output_path.get().strip()

        if not src:
            messagebox.showerror("Validation Error", "Please select a Source Excel File.")
            return
        if not os.path.exists(src):
            messagebox.showerror("File Error", f"Source Excel File does not exist:\n{src}")
            return

        if not tpl:
            messagebox.showerror("Validation Error", "Please select a Template Excel File.")
            return
        if not os.path.exists(tpl):
            messagebox.showerror("File Error", f"Template Excel File does not exist:\n{tpl}")
            return

        if not out:
            messagebox.showerror("Validation Error", "Please select an Output Location.")
            return

        # Disable buttons during conversion
        self.btn_convert.config(state="disabled")
        self.btn_open_file.config(state="disabled")
        self.btn_open_folder.config(state="disabled")
        self.progress_bar["value"] = 0
        self.status_msg.set("Starting conversion process...")
        self.log_message("=== Starting Excel Conversion ===", clear_first=True)
        self.log_message(f"Source: {src}")
        self.log_message(f"Template: {tpl}")
        self.log_message(f"Output: {out}\n")

        # Run conversion in background thread
        thread = threading.Thread(target=self._run_conversion, args=(src, tpl, out), daemon=True)
        thread.start()

    def _run_conversion(self, src: str, tpl: str, out: str):
        try:
            res = convert_excel_data(
                source_path=src,
                template_path=tpl,
                output_path=out,
                progress_callback=self.update_progress
            )
            self.root.after(0, lambda: self._on_conversion_success(res))
        except Exception as e:
            err_msg = str(e)
            self.root.after(0, lambda: self._on_conversion_error(err_msg))

    def _on_conversion_success(self, res: dict):
        self.btn_convert.config(state="normal")
        self.btn_open_file.config(state="normal")
        self.btn_open_folder.config(state="normal")
        self.progress_bar["value"] = 100
        self.status_msg.set("Conversion Complete!")

        # Log statistics
        self.log_message("=== CONVERSION SUMMARY ===")
        self.log_message(f"• Students Processed: {res['students_processed']}")
        self.log_message(f"• Output Rows Created: {res['output_rows']}")
        self.log_message(f"• Total Papers Processed: {res['papers_processed']}")
        self.log_message(f"• Saved To: {res['output_path']}\n")

        if res["overflow_count"] > 0:
            self.log_message(f"⚠️ OVERFLOW WARNING: {res['overflow_count']} extra papers (>9 papers/semester) were saved to sheet 'Overflow_Papers'.")

        if res["warnings"]:
            self.log_message("=== WARNINGS LOG ===")
            for warn in res["warnings"]:
                self.log_message(f"• {warn}")

        summary_popup = (
            f"Excel conversion completed successfully!\n\n"
            f"• Students Processed: {res['students_processed']}\n"
            f"• Output Rows Created: {res['output_rows']}\n"
            f"• Total Papers Processed: {res['papers_processed']}\n"
            f"• Output Saved To: {res['output_path']}\n"
        )
        if res["overflow_count"] > 0:
            summary_popup += f"\n⚠️ Warning: {res['overflow_count']} extra paper records exceeded limit 9 and were saved to 'Overflow_Papers' sheet."

        messagebox.showinfo("Conversion Success", summary_popup)

    def show_preview(self):
        """Perform preview of converted Excel data and display in an interactive Treeview window."""
        src = self.source_path.get().strip()
        tpl = self.template_path.get().strip()
        out = self.output_path.get().strip()

        if not src or not os.path.exists(src):
            messagebox.showerror("Preview Error", "Please select a valid Source Excel File first.")
            return

        if not tpl or not os.path.exists(tpl):
            messagebox.showerror("Preview Error", "Please select a valid Template Excel File first.")
            return

        # If converted file exists, read from it directly; otherwise perform a dry-run conversion
        try:
            if os.path.exists(out):
                import pandas as pd
                df_preview = pd.read_excel(out, sheet_name="Student_Marks", dtype=str)
            else:
                # Perform temporary dry-run conversion to temp file
                temp_out = Path.cwd() / "output" / "_temp_preview.xlsx"
                convert_excel_data(src, tpl, str(temp_out))
                import pandas as pd
                df_preview = pd.read_excel(temp_out, sheet_name="Student_Marks", dtype=str)
                if temp_out.exists():
                    temp_out.unlink()

            if df_preview.empty:
                messagebox.showwarning("Preview Empty", "The converted data is empty.")
                return

            DataPreviewDialog(self.root, df_preview, title="Converted Excel Data Preview")

        except Exception as e:
            messagebox.showerror("Preview Error", f"Failed to generate data preview:\n\n{str(e)}")

    def _on_conversion_error(self, err_msg: str):
        self.btn_convert.config(state="normal")
        self.progress_bar["value"] = 0
        self.status_msg.set("Conversion failed!")
        self.log_message(f"\n❌ ERROR: {err_msg}")
        messagebox.showerror("Conversion Error", f"An error occurred during conversion:\n\n{err_msg}")


class DataPreviewDialog(tk.Toplevel):
    """Interactive Preview Dialog window displaying converted DataFrame in a scrollable Treeview."""

    def __init__(self, parent: tk.Tk, df: 'pd.DataFrame', title: str = "Data Preview"):
        super().__init__(parent)
        self.title(title)
        self.geometry("1050x650")
        self.minsize(800, 500)
        self.transient(parent)
        self.grab_set()

        self.df_original = df.fillna("")
        self.df_current = self.df_original.copy()

        self._build_ui()

    def _build_ui(self):
        # 1. Header Frame
        top_frame = ttk.Frame(self, padding=(15, 10))
        top_frame.pack(fill="x")

        ttk.Label(top_frame, text="🔍 Search / Filter:", font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0, 5))
        
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *args: self._filter_data())
        
        search_entry = ttk.Entry(top_frame, textvariable=self.search_var, width=30)
        search_entry.pack(side="left", padx=(0, 10))

        ttk.Button(top_frame, text="Clear Search", command=lambda: self.search_var.set("")).pack(side="left")

        self.status_label = ttk.Label(top_frame, text="", font=("Segoe UI", 9, "italic"))
        self.status_label.pack(side="right")

        # 2. Treeview Data Table Frame
        table_frame = ttk.Frame(self, padding=(15, 0))
        table_frame.pack(fill="both", expand=True)

        cols = list(self.df_original.columns)
        
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", selectmode="browse")
        
        # Scrollbars
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(column=0, row=0, sticky="nsew")
        vsb.grid(column=1, row=0, sticky="ns")
        hsb.grid(column=0, row=1, sticky="ew")

        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        # Configure Column Headers & Widths
        for col in cols:
            self.tree.heading(col, text=col, anchor="center")
            # Calculate column width based on header length
            col_w = max(100, len(str(col)) * 11)
            self.tree.column(col, width=col_w, minwidth=70, anchor="center")

        # 3. Bottom Action Bar
        bottom_frame = ttk.Frame(self, padding=(15, 10))
        bottom_frame.pack(fill="x")

        ttk.Button(bottom_frame, text="Close Preview", command=self.destroy).pack(side="right")

        self._populate_tree(self.df_original)

    def _populate_tree(self, df):
        # Clear existing items
        for item in self.tree.get_children():
            self.tree.delete(item)

        # Populate rows
        for _, row in df.iterrows():
            vals = [str(val) for val in row.values]
            self.tree.insert("", "end", values=vals)

        self.status_label.config(text=f"Showing {len(df)} of {len(self.df_original)} converted rows ({len(df.columns)} columns)")

    def _filter_data(self):
        query = self.search_var.get().strip().lower()
        if not query:
            self._populate_tree(self.df_original)
            return

        # Search across all string representation of columns
        mask = self.df_original.apply(
            lambda row: any(query in str(val).lower() for val in row.values),
            axis=1
        )
        df_filtered = self.df_original[mask]
        self._populate_tree(df_filtered)


def main():
    root = tk.Tk()
    app = ExcelConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
