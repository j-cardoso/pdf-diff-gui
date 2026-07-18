#!/usr/bin/env python3
"""
pdf_diff_gui.py

Graphical interface (Tkinter) version of the PDF comparator.
Designed for a regular user: pick the two files with buttons,
click "Compare" and see the color-coded result on screen, without
using the command line.

Requirements:
    pip install pdfplumber

To build a .exe on Windows (no Python installation needed on the
end user's machine):
    pip install pyinstaller
    pyinstaller --onefile --windowed --name PDFComparator pdf_diff_gui.py

The executable will be at dist/PDFComparator.exe
"""

import difflib
import html
import re
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    Workbook = None


# ---------------------------------------------------------------------------
# Color palette (light theme, neutral, easy to read)
# ---------------------------------------------------------------------------
COLOR_BACKGROUND = "#f5f5f7"
COLOR_PANEL_BACKGROUND = "#ffffff"
COLOR_TEXT = "#1d1d1f"
COLOR_TEXT_SECONDARY = "#6e6e73"
COLOR_PRIMARY = "#0071e3"
COLOR_PRIMARY_HOVER = "#0077ed"
COLOR_BORDER = "#d2d2d7"

COLOR_LINE_EQUAL = "#8a8a8e"
COLOR_LINE_REMOVED = "#c62828"
COLOR_LINE_ADDED = "#2e7d32"
COLOR_PAGE_TITLE = "#0071e3"

FONT_DEFAULT = ("Segoe UI", 10)
FONT_TITLE = ("Segoe UI", 15, "bold")
FONT_MONO = ("Consolas", 10)


# ---------------------------------------------------------------------------
# Extraction and comparison logic (same logic as the command-line script)
# ---------------------------------------------------------------------------
def extract_pages(pdf_path, layout=False):
    pages = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text(layout=layout) or ""
            pages.append(text)
    return pages


def split_into_lines(text):
    return [line.rstrip() for line in text.splitlines()]


def compare_lines(lines_a, lines_b):
    sm = difflib.SequenceMatcher(None, lines_a, lines_b, autojunk=False)
    return sm.get_opcodes()


def diff_words(line_a, line_b):
    words_a = line_a.split(" ")
    words_b = line_b.split(" ")
    sm = difflib.SequenceMatcher(None, words_a, words_b, autojunk=False)

    output_a, output_b = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            output_a.append(" ".join(words_a[i1:i2]))
            output_b.append(" ".join(words_b[j1:j2]))
        elif tag == "delete":
            output_a.append(f"[-{' '.join(words_a[i1:i2])}-]")
        elif tag == "insert":
            output_b.append(f"{{+{' '.join(words_b[j1:j2])}+}}")
        elif tag == "replace":
            output_a.append(f"[-{' '.join(words_a[i1:i2])}-]")
            output_b.append(f"{{+{' '.join(words_b[j1:j2])}+}}")

    return " ".join(output_a), " ".join(output_b)


def markup_to_html(text):
    parts = re.split(r"(\[-.*?-\]|\{\+.*?\+\})", text)
    output = []
    for part in parts:
        m_del = re.match(r"\[-(.*)-\]$", part, re.DOTALL)
        m_ins = re.match(r"\{\+(.*)\+\}$", part, re.DOTALL)
        if m_del:
            output.append(f"<del>{html.escape(m_del.group(1))}</del>")
        elif m_ins:
            output.append(f"<ins>{html.escape(m_ins.group(1))}</ins>")
        else:
            output.append(html.escape(part))
    return "".join(output)


def split_field_value(line):
    """
    Tries to split a line in the format 'Field: Value'.
    Returns (field, value) or (None, line) if that pattern isn't found.
    Avoids splitting on a ':' that appears inside a time (e.g. 14:30) by
    requiring the field to have at least one letter and not be only digits.
    """
    m = re.match(r"^([^:]{1,60}):\s*(.*)$", line)
    if m:
        field = m.group(1).strip()
        value = m.group(2).strip()
        if field and any(c.isalpha() for c in field):
            return field, value
    return None, line.strip()


def generate_structured_data(pages_a, pages_b):
    """
    Builds a list of dictionaries, one per difference found, in the format:
    {"page": int, "status": str, "field": str, "old_value": str, "new_value": str}
    Meant to later be exported to Excel and used with VLOOKUP/PROCV,
    with the 'field' column as the lookup key.
    """
    result_rows = []
    n_a, n_b = len(pages_a), len(pages_b)
    max_pages = max(n_a, n_b)

    for i in range(max_pages):
        page_num = i + 1

        if i >= n_a:
            for line in split_into_lines(pages_b[i]):
                if not line.strip():
                    continue
                field, value = split_field_value(line)
                result_rows.append({
                    "page": page_num,
                    "status": "New page",
                    "field": field or "(full line)",
                    "old_value": "",
                    "new_value": value,
                })
            continue
        if i >= n_b:
            for line in split_into_lines(pages_a[i]):
                if not line.strip():
                    continue
                field, value = split_field_value(line)
                result_rows.append({
                    "page": page_num,
                    "status": "Removed page",
                    "field": field or "(full line)",
                    "old_value": value,
                    "new_value": "",
                })
            continue

        lines_a = split_into_lines(pages_a[i])
        lines_b = split_into_lines(pages_b[i])
        opcodes = compare_lines(lines_a, lines_b)

        for tag, i1, i2, j1, j2 in opcodes:
            if tag == "equal":
                continue
            elif tag == "delete":
                for line in lines_a[i1:i2]:
                    if not line.strip():
                        continue
                    field, value = split_field_value(line)
                    result_rows.append({
                        "page": page_num,
                        "status": "Removed",
                        "field": field or "(full line)",
                        "old_value": value,
                        "new_value": "",
                    })
            elif tag == "insert":
                for line in lines_b[j1:j2]:
                    if not line.strip():
                        continue
                    field, value = split_field_value(line)
                    result_rows.append({
                        "page": page_num,
                        "status": "Added",
                        "field": field or "(full line)",
                        "old_value": "",
                        "new_value": value,
                    })
            elif tag == "replace":
                block_a = lines_a[i1:i2]
                block_b = lines_b[j1:j2]
                paired = min(len(block_a), len(block_b))
                for k in range(paired):
                    field_a, value_a = split_field_value(block_a[k])
                    field_b, value_b = split_field_value(block_b[k])
                    if field_a and field_b and field_a.lower() == field_b.lower():
                        final_field = field_a
                    else:
                        final_field = "(full line)"
                        value_a, value_b = block_a[k].strip(), block_b[k].strip()
                    result_rows.append({
                        "page": page_num,
                        "status": "Changed",
                        "field": final_field,
                        "old_value": value_a,
                        "new_value": value_b,
                    })
                for line in block_a[paired:]:
                    if not line.strip():
                        continue
                    field, value = split_field_value(line)
                    result_rows.append({
                        "page": page_num,
                        "status": "Removed",
                        "field": field or "(full line)",
                        "old_value": value,
                        "new_value": "",
                    })
                for line in block_b[paired:]:
                    if not line.strip():
                        continue
                    field, value = split_field_value(line)
                    result_rows.append({
                        "page": page_num,
                        "status": "Added",
                        "field": field or "(full line)",
                        "old_value": "",
                        "new_value": value,
                    })

    return result_rows


def generate_excel_report(path_a, path_b, destination, layout=False):
    """Generates an .xlsx file with one row per difference, ready for use
    with VLOOKUP/PROCV using the 'Field' column as the lookup key."""
    if Workbook is None:
        raise RuntimeError("The 'openpyxl' library is not installed. Run: pip install openpyxl")

    pages_a = extract_pages(path_a, layout=layout)
    pages_b = extract_pages(path_b, layout=layout)
    data = generate_structured_data(pages_a, pages_b)

    wb = Workbook()
    ws = wb.active
    ws.title = "Differences"

    default_font = Font(name="Arial", size=10)
    header_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="0071E3", end_color="0071E3", fill_type="solid")

    headers = ["Page", "Status", "Field", "Old Value", "New Value"]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center")

    for item in data:
        ws.append([
            item["page"],
            item["status"],
            item["field"],
            item["old_value"],
            item["new_value"],
        ])

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(headers)):
        for cell in row:
            cell.font = default_font
            cell.alignment = Alignment(vertical="top", wrap_text=(cell.column in (4, 5)))

    widths = {1: 10, 2: 16, 3: 30, 4: 40, 5: 40}
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(ws.max_row, 1)}"

    if not data:
        ws.append(["-", "No differences", "-", "-", "-"])

    wb.save(destination)
    return len(data)


def generate_html_report(path_a, path_b, layout=False):
    """Generates the HTML content (string) with the difference report between the two PDFs."""
    pages_a = extract_pages(path_a, layout=layout)
    pages_b = extract_pages(path_b, layout=layout)
    n_a, n_b = len(pages_a), len(pages_b)
    max_pages = max(n_a, n_b)

    body = []
    for i in range(max_pages):
        text_a = pages_a[i] if i < n_a else ""
        text_b = pages_b[i] if i < n_b else ""
        lines_a = split_into_lines(text_a)
        lines_b = split_into_lines(text_b)
        opcodes = compare_lines(lines_a, lines_b)

        if all(tag == "equal" for tag, *_ in opcodes):
            continue

        body.append(f"<h2>Page {i+1}</h2>")
        body.append("<pre>")
        for tag, i1, i2, j1, j2 in opcodes:
            if tag == "equal":
                for line in lines_a[i1:i2]:
                    body.append(f'<span class="equal">{html.escape(line)}</span>')
            elif tag == "delete":
                for line in lines_a[i1:i2]:
                    body.append(f'<span class="removed">- {html.escape(line)}</span>')
            elif tag == "insert":
                for line in lines_b[j1:j2]:
                    body.append(f'<span class="added">+ {html.escape(line)}</span>')
            elif tag == "replace":
                block_a = lines_a[i1:i2]
                block_b = lines_b[j1:j2]
                paired = min(len(block_a), len(block_b))
                for k in range(paired):
                    old, new = diff_words(block_a[k], block_b[k])
                    body.append(f'<span class="changed-remove">- {markup_to_html(old)}</span>')
                    body.append(f'<span class="changed-add">+ {markup_to_html(new)}</span>')
                for line in block_a[paired:]:
                    body.append(f'<span class="removed">- {html.escape(line)}</span>')
                for line in block_b[paired:]:
                    body.append(f'<span class="added">+ {html.escape(line)}</span>')
        body.append("</pre>")

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>PDF Differences</title>
<style>
  body {{ font-family: -apple-system, Arial, sans-serif; max-width: 900px; margin: 40px auto; background:#1e1e2e; color:#cdd6f4; }}
  h1 {{ color: #89b4fa; }}
  h2 {{ color: #89b4fa; border-bottom: 1px solid #45475a; padding-bottom: 4px; margin-top: 40px; }}
  pre {{ white-space: pre-wrap; word-wrap: break-word; background:#181825; padding: 12px; border-radius: 8px; line-height: 1.5; }}
  .equal {{ color: #6c7086; display:block; }}
  .removed {{ color: #f38ba8; display:block; }}
  .added {{ color: #a6e3a1; display:block; }}
  .changed-remove {{ color: #f38ba8; display:block; }}
  .changed-add {{ color: #a6e3a1; display:block; }}
  del {{ background: rgba(243,139,168,0.25); text-decoration: line-through; }}
  ins {{ background: rgba(166,227,161,0.25); text-decoration: none; }}
  .info {{ color: #9399b2; font-size: 0.9em; }}
</style>
</head>
<body>
<h1>PDF Differences</h1>
<p class="info">File A (old): {html.escape(str(path_a))} ({n_a} pages)<br>
File B (new): {html.escape(str(path_b))} ({n_b} pages)</p>
{''.join(body) if body else '<p>Both PDFs have the same text content.</p>'}
</body>
</html>"""


# ---------------------------------------------------------------------------
# Graphical interface
# ---------------------------------------------------------------------------
class PDFComparatorApp(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("PDF Comparator")
        self.geometry("880x640")
        self.minsize(700, 500)
        self.configure(bg=COLOR_BACKGROUND)

        self.path_a = None
        self.path_b = None
        self.layout_var = tk.BooleanVar(value=False)
        self.last_html_report = None

        self._build_styles()
        self._build_layout()

        if pdfplumber is None:
            self.after(300, self._warn_missing_dependency)

    # ------------------------------------------------------------------
    def _build_styles(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure("TFrame", background=COLOR_BACKGROUND)
        style.configure("Panel.TFrame", background=COLOR_PANEL_BACKGROUND)
        style.configure(
            "TLabel", background=COLOR_BACKGROUND, foreground=COLOR_TEXT, font=FONT_DEFAULT
        )
        style.configure(
            "Title.TLabel", background=COLOR_BACKGROUND, foreground=COLOR_TEXT, font=FONT_TITLE
        )
        style.configure(
            "Secondary.TLabel",
            background=COLOR_BACKGROUND,
            foreground=COLOR_TEXT_SECONDARY,
            font=FONT_DEFAULT,
        )
        style.configure(
            "Panel.TLabel", background=COLOR_PANEL_BACKGROUND, foreground=COLOR_TEXT, font=FONT_DEFAULT
        )
        style.configure(
            "File.TLabel",
            background=COLOR_PANEL_BACKGROUND,
            foreground=COLOR_TEXT_SECONDARY,
            font=FONT_DEFAULT,
        )
        style.configure(
            "Primary.TButton",
            background=COLOR_PRIMARY,
            foreground="white",
            font=("Segoe UI", 11, "bold"),
            padding=(16, 10),
            borderwidth=0,
        )
        style.map("Primary.TButton", background=[("active", COLOR_PRIMARY_HOVER)])
        style.configure(
            "Secondary.TButton",
            background=COLOR_PANEL_BACKGROUND,
            foreground=COLOR_TEXT,
            font=FONT_DEFAULT,
            padding=(12, 8),
            borderwidth=1,
        )
        style.configure("TCheckbutton", background=COLOR_PANEL_BACKGROUND, font=FONT_DEFAULT)

    # ------------------------------------------------------------------
    def _build_layout(self):
        container = ttk.Frame(self, padding=24)
        container.pack(fill="both", expand=True)

        # Header
        ttk.Label(container, text="PDF Comparator", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            container,
            text="Choose two PDF files to see the text differences between them.",
            style="Secondary.TLabel",
        ).pack(anchor="w", pady=(2, 16))

        # File selection panel
        files_panel = tk.Frame(container, bg=COLOR_PANEL_BACKGROUND, highlightbackground=COLOR_BORDER,
                                highlightthickness=1)
        files_panel.pack(fill="x", pady=(0, 16))
        inner_panel = ttk.Frame(files_panel, style="Panel.TFrame", padding=16)
        inner_panel.pack(fill="x")

        self.file_label_a = self._file_row(
            inner_panel, "File A (old version)", self._choose_file_a, 0
        )
        self.file_label_b = self._file_row(
            inner_panel, "File B (new version)", self._choose_file_b, 1
        )

        checkbox = ttk.Checkbutton(
            inner_panel,
            text="Preserve original layout (recommended for tables)",
            variable=self.layout_var,
        )
        checkbox.grid(row=2, column=0, columnspan=3, sticky="w", pady=(10, 0))

        # Compare button
        action_row = ttk.Frame(container)
        action_row.pack(fill="x", pady=(0, 12))
        self.compare_button = ttk.Button(
            action_row, text="Compare PDFs", style="Primary.TButton", command=self._start_comparison
        )
        self.compare_button.pack(side="left")

        self.status_label = ttk.Label(action_row, text="", style="Secondary.TLabel")
        self.status_label.pack(side="left", padx=12)

        self.progress_bar = ttk.Progressbar(action_row, mode="indeterminate", length=140)

        # Result area
        result_panel = tk.Frame(container, bg=COLOR_PANEL_BACKGROUND, highlightbackground=COLOR_BORDER,
                                 highlightthickness=1)
        result_panel.pack(fill="both", expand=True)

        toolbar = ttk.Frame(result_panel, style="Panel.TFrame", padding=(12, 8))
        toolbar.pack(fill="x")
        ttk.Label(toolbar, text="Result", style="Panel.TLabel",
                  font=("Segoe UI", 11, "bold")).pack(side="left")

        self.save_excel_button = ttk.Button(
            toolbar, text="Save as Excel (.xlsx)", style="Secondary.TButton",
            command=self._save_excel, state="disabled"
        )
        self.save_excel_button.pack(side="right", padx=(0, 8))

        self.save_html_button = ttk.Button(
            toolbar, text="Save report (HTML)", style="Secondary.TButton",
            command=self._save_html, state="disabled"
        )
        self.save_html_button.pack(side="right")

        self.result_text = tk.Text(
            result_panel,
            wrap="word",
            font=FONT_MONO,
            bg=COLOR_PANEL_BACKGROUND,
            fg=COLOR_TEXT,
            relief="flat",
            padx=16,
            pady=8,
            state="disabled",
        )
        scrollbar = ttk.Scrollbar(result_panel, command=self.result_text.yview)
        self.result_text.configure(yscrollcommand=scrollbar.set)
        self.result_text.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self.result_text.tag_configure("page_title", foreground=COLOR_PAGE_TITLE,
                                        font=("Segoe UI", 11, "bold"))
        self.result_text.tag_configure("equal", foreground=COLOR_LINE_EQUAL)
        self.result_text.tag_configure("removed", foreground=COLOR_LINE_REMOVED)
        self.result_text.tag_configure("added", foreground=COLOR_LINE_ADDED)
        self.result_text.tag_configure("summary", foreground=COLOR_TEXT,
                                        font=("Segoe UI", 10, "bold"))
        self.result_text.tag_configure("marked_removed", foreground="white",
                                        background=COLOR_LINE_REMOVED)
        self.result_text.tag_configure("marked_added", foreground="white",
                                        background=COLOR_LINE_ADDED)

    def _file_row(self, parent, label, command, row):
        ttk.Label(parent, text=label, style="Panel.TLabel").grid(
            row=row, column=0, sticky="w", pady=6
        )
        path_label = ttk.Label(parent, text="No file selected", style="File.TLabel")
        path_label.grid(row=row, column=1, sticky="w", padx=12)
        button = ttk.Button(parent, text="Choose...", style="Secondary.TButton", command=command)
        button.grid(row=row, column=2, sticky="e")
        parent.grid_columnconfigure(1, weight=1)
        return path_label

    # ------------------------------------------------------------------
    def _warn_missing_dependency(self):
        messagebox.showerror(
            "Missing dependency",
            "The 'pdfplumber' library is not installed.\n\n"
            "Open a terminal/command prompt and run:\n\npip install pdfplumber",
        )

    def _choose_file_a(self):
        path = filedialog.askopenfilename(
            title="Choose file A (old version)", filetypes=[("PDF files", "*.pdf")]
        )
        if path:
            self.path_a = path
            self.file_label_a.configure(text=Path(path).name)

    def _choose_file_b(self):
        path = filedialog.askopenfilename(
            title="Choose file B (new version)", filetypes=[("PDF files", "*.pdf")]
        )
        if path:
            self.path_b = path
            self.file_label_b.configure(text=Path(path).name)

    # ------------------------------------------------------------------
    def _start_comparison(self):
        if pdfplumber is None:
            self._warn_missing_dependency()
            return
        if not self.path_a or not self.path_b:
            messagebox.showwarning("Missing files", "Select both PDF files before comparing.")
            return

        self.compare_button.configure(state="disabled")
        self.save_html_button.configure(state="disabled")
        self.save_excel_button.configure(state="disabled")
        self.status_label.configure(text="Comparing, please wait...")
        self.progress_bar.pack(side="left", padx=(0, 8))
        self.progress_bar.start(12)
        self._clear_result()

        thread = threading.Thread(target=self._run_comparison, daemon=True)
        thread.start()

    def _run_comparison(self):
        try:
            layout = self.layout_var.get()
            pages_a = extract_pages(self.path_a, layout=layout)
            pages_b = extract_pages(self.path_b, layout=layout)
            self.after(0, self._show_result, pages_a, pages_b)
        except Exception as e:
            self.after(0, self._show_error, str(e))

    def _show_error(self, message):
        self._finish_processing()
        messagebox.showerror("Error processing PDFs", message)
        self.status_label.configure(text="An error occurred.")

    def _finish_processing(self):
        self.progress_bar.stop()
        self.progress_bar.pack_forget()
        self.compare_button.configure(state="normal")

    # ------------------------------------------------------------------
    def _clear_result(self):
        self.result_text.configure(state="normal")
        self.result_text.delete("1.0", "end")
        self.result_text.configure(state="disabled")

    def _insert(self, text, tag=None):
        self.result_text.configure(state="normal")
        if tag:
            self.result_text.insert("end", text, tag)
        else:
            self.result_text.insert("end", text)
        self.result_text.configure(state="disabled")

    def _insert_line_with_markup(self, prefix, text, base_tag, marked_tag):
        """Inserts a line like '- Value: $ [-1,000.00-]' coloring only the marked part."""
        self.result_text.configure(state="normal")
        self.result_text.insert("end", prefix, base_tag)
        parts = re.split(r"(\[-.*?-\]|\{\+.*?\+\})", text)
        for part in parts:
            m_del = re.match(r"\[-(.*)-\]$", part, re.DOTALL)
            m_ins = re.match(r"\{\+(.*)\+\}$", part, re.DOTALL)
            if m_del:
                self.result_text.insert("end", m_del.group(1), marked_tag)
            elif m_ins:
                self.result_text.insert("end", m_ins.group(1), marked_tag)
            else:
                self.result_text.insert("end", part, base_tag)
        self.result_text.insert("end", "\n")
        self.result_text.configure(state="disabled")

    def _show_result(self, pages_a, pages_b):
        self._finish_processing()

        n_a, n_b = len(pages_a), len(pages_b)
        max_pages = max(n_a, n_b)

        self._insert(f"File A: {Path(self.path_a).name} ({n_a} pages)\n")
        self._insert(f"File B: {Path(self.path_b).name} ({n_b} pages)\n\n")

        if n_a != n_b:
            self._insert(
                f"Warning: the files have a different number of pages.\n\n", "removed"
            )

        identical_pages = 0
        different_pages = 0

        for i in range(max_pages):
            if i >= n_a:
                self._insert(f"=== Page {i+1} ===\n", "page_title")
                self._insert("Page exists only in file B (new)\n\n", "added")
                different_pages += 1
                continue
            if i >= n_b:
                self._insert(f"=== Page {i+1} ===\n", "page_title")
                self._insert("Page only existed in file A (removed)\n\n", "removed")
                different_pages += 1
                continue

            lines_a = split_into_lines(pages_a[i])
            lines_b = split_into_lines(pages_b[i])
            opcodes = compare_lines(lines_a, lines_b)

            if all(tag == "equal" for tag, *_ in opcodes):
                identical_pages += 1
                continue

            different_pages += 1
            self._insert(f"=== Page {i+1} ===\n", "page_title")

            for tag, i1, i2, j1, j2 in opcodes:
                if tag == "equal":
                    block = lines_a[i1:i2]
                    context = 2
                    if len(block) <= 2 * context:
                        show = block
                        hidden = 0
                    else:
                        show = None
                        hidden = len(block) - 2 * context

                    if show is not None:
                        for line in show:
                            self._insert(f"  {line}\n", "equal")
                    else:
                        for line in block[:context]:
                            self._insert(f"  {line}\n", "equal")
                        self._insert(f"  ... ({hidden} identical lines omitted) ...\n", "equal")
                        for line in block[-context:]:
                            self._insert(f"  {line}\n", "equal")

                elif tag == "delete":
                    for line in lines_a[i1:i2]:
                        self._insert(f"- {line}\n", "removed")
                elif tag == "insert":
                    for line in lines_b[j1:j2]:
                        self._insert(f"+ {line}\n", "added")
                elif tag == "replace":
                    block_a = lines_a[i1:i2]
                    block_b = lines_b[j1:j2]
                    paired = min(len(block_a), len(block_b))
                    for k in range(paired):
                        old, new = diff_words(block_a[k], block_b[k])
                        self._insert_line_with_markup("- ", old, "removed", "marked_removed")
                        self._insert_line_with_markup("+ ", new, "added", "marked_added")
                    for line in block_a[paired:]:
                        self._insert(f"- {line}\n", "removed")
                    for line in block_b[paired:]:
                        self._insert(f"+ {line}\n", "added")

            self._insert("\n")

        self._insert("--- Summary ---\n", "summary")
        self._insert(f"Identical pages: {identical_pages}\n")
        self._insert(f"Pages with differences: {different_pages}\n")

        if different_pages == 0:
            self._insert("\nBoth PDFs have the same text content.\n", "added")

        self.status_label.configure(
            text=f"Done: {different_pages} page(s) with differences."
        )
        self.save_html_button.configure(state="normal")
        self.save_excel_button.configure(state="normal")

    # ------------------------------------------------------------------
    def _save_html(self):
        destination = filedialog.asksaveasfilename(
            title="Save report as",
            defaultextension=".html",
            filetypes=[("HTML file", "*.html")],
            initialfile="differences_report.html",
        )
        if not destination:
            return
        try:
            content = generate_html_report(self.path_a, self.path_b, layout=self.layout_var.get())
            Path(destination).write_text(content, encoding="utf-8")
            messagebox.showinfo("Report saved", f"Report saved to:\n{destination}")
        except Exception as e:
            messagebox.showerror("Error saving", str(e))

    def _save_excel(self):
        if Workbook is None:
            messagebox.showerror(
                "Missing dependency",
                "The 'openpyxl' library is not installed.\n\n"
                "Open a terminal/command prompt and run:\n\npip install openpyxl",
            )
            return
        destination = filedialog.asksaveasfilename(
            title="Save report as",
            defaultextension=".xlsx",
            filetypes=[("Excel spreadsheet", "*.xlsx")],
            initialfile="differences_report.xlsx",
        )
        if not destination:
            return
        try:
            total = generate_excel_report(
                self.path_a, self.path_b, destination, layout=self.layout_var.get()
            )
            messagebox.showinfo(
                "Report saved",
                f"Report saved to:\n{destination}\n\n"
                f"{total} difference row(s) exported.\n\n"
                "Columns: Page | Status | Field | Old Value | New Value.\n"
                "Use the 'Field' column as the key for VLOOKUP/PROCV.",
            )
        except Exception as e:
            messagebox.showerror("Error saving", str(e))


def main():
    app = PDFComparatorApp()
    app.mainloop()


if __name__ == "__main__":
    main()
