# PDF Diff GUI

A desktop application (Tkinter) that compares the text content of two PDF files and highlights what was added, removed, or changed — page by page. Built for non-technical users: pick two PDF files with buttons, click "Comparar", and see a color-coded diff on screen, no command line required.

## Features

- Side-by-side text comparison of two PDFs, page by page
- Word-level highlighting of changes within modified lines
- Export the diff as an HTML report
- Export the diff as an Excel (`.xlsx`) report, one row per difference, ready to use with `VLOOKUP`/`PROCV`
- Optional "preserve original layout" mode, useful for tables

## Requirements

- Python 3.8+
- [`pdfplumber`](https://pypi.org/project/pdfplumber/) (required, for reading PDF text)
- [`openpyxl`](https://pypi.org/project/openpyxl/) (optional, only needed for the Excel export)

Install dependencies:

```bash
pip install pdfplumber openpyxl
```

## Running

```bash
python3 pdf_diff_gui.py
```

This opens the GUI. Select "Arquivo A" (old version) and "Arquivo B" (new version), optionally check "Preservar layout original" for table-heavy PDFs, then click "Comparar PDFs". Once the comparison finishes, use "Salvar relatório (HTML)" or "Salvar como Excel (.xlsx)" to export the results.

## Building a standalone Windows executable

To distribute the tool to users without Python installed:

```bash
pip install pyinstaller
pyinstaller --onefile --windowed --name PDFComparator pdf_diff_gui.py
```

The executable will be generated at `dist/PDFComparator.exe`.
