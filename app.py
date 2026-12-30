import os
import tkinter as tk
from xml.sax.saxutils import escape
from tkinter import filedialog, messagebox, ttk

import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle


class ExcelConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel to PDF & Word Converter")
        self.root.geometry("620x390")
        self.root.minsize(560, 350)
        self.file_path = tk.StringVar()
        self.output_dir = tk.StringVar()
        self.status = tk.StringVar(value="Choose an Excel workbook to get started.")
        self._build_ui()

    def _build_ui(self):
        frame = ttk.Frame(self.root, padding=22)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="Excel to PDF & Word Converter",
                  font=("Segoe UI", 17, "bold")).pack(anchor="w", pady=(0, 6))
        ttk.Label(frame, text="Convert Excel worksheets into a PDF document or Word file.",
                  wraplength=540).pack(anchor="w", pady=(0, 18))

        ttk.Label(frame, text="Excel workbook").pack(anchor="w")
        row = ttk.Frame(frame)
        row.pack(fill="x", pady=(5, 14))
        ttk.Entry(row, textvariable=self.file_path).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text="Browse…", command=self.choose_file).pack(side="left", padx=(8, 0))

        ttk.Label(frame, text="Output folder (optional)").pack(anchor="w")
        row2 = ttk.Frame(frame)
        row2.pack(fill="x", pady=(5, 18))
        ttk.Entry(row2, textvariable=self.output_dir).pack(side="left", fill="x", expand=True)
        ttk.Button(row2, text="Choose…", command=self.choose_folder).pack(side="left", padx=(8, 0))

        buttons = ttk.Frame(frame)
        buttons.pack(anchor="w")
        ttk.Button(buttons, text="Convert to PDF", command=lambda: self.convert("pdf")).pack(side="left")
        ttk.Button(buttons, text="Convert to Word", command=lambda: self.convert("docx")).pack(side="left", padx=10)
        ttk.Label(frame, textvariable=self.status, wraplength=540).pack(anchor="w", pady=(22, 0))

    def choose_file(self):
        path = filedialog.askopenfilename(
            title="Select Excel workbook",
            filetypes=[("Excel workbooks", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if path:
            self.file_path.set(path)
            if not self.output_dir.get():
                self.output_dir.set(os.path.dirname(path))

    def choose_folder(self):
        folder = filedialog.askdirectory(title="Choose output folder")
        if folder:
            self.output_dir.set(folder)

    def convert(self, kind):
        source = self.file_path.get().strip()
        if not source or not os.path.isfile(source):
            messagebox.showwarning("Select a workbook", "Please choose a valid Excel workbook first.")
            return
        output_dir = self.output_dir.get().strip() or os.path.dirname(source)
        try:
            os.makedirs(output_dir, exist_ok=True)
            sheets = pd.read_excel(source, sheet_name=None, dtype=object)
            if not sheets:
                raise ValueError("The workbook does not contain any worksheets.")
            base = os.path.splitext(os.path.basename(source))[0]
            destination = os.path.join(output_dir, f"{base}_converted.{kind}")
            if kind == "pdf":
                self._to_pdf(sheets, destination)
            else:
                self._to_docx(sheets, destination)
            self.status.set(f"Saved: {destination}")
            messagebox.showinfo("Conversion complete", f"Your file was saved to:\n{destination}")
        except Exception as exc:
            messagebox.showerror("Conversion failed", str(exc))
            self.status.set("Conversion failed. Please check the workbook and try again.")

    @staticmethod
    def _cell_text(value):
        if pd.isna(value):
            return ""
        return str(value)

    def _to_pdf(self, sheets, destination):
        styles = getSampleStyleSheet()
        story = []
        for name, df in sheets.items():
            story.append(Paragraph(escape(str(name)), styles["Heading2"]))
            story.append(Spacer(1, 8))
            if df.empty and len(df.columns) == 0:
                story.append(Paragraph("This worksheet is empty.", styles["BodyText"]))
            else:
                data = [[Paragraph(escape(self._cell_text(c)), styles["BodyText"]) for c in df.columns]]
                for row in df.itertuples(index=False, name=None):
                    data.append([Paragraph(escape(self._cell_text(v)), styles["BodyText"]) for v in row])
                available_width = landscape(A4)[0] - 48
                column_width = available_width / max(1, len(df.columns))
                table = Table(data, colWidths=[column_width] * max(1, len(df.columns)), repeatRows=1, hAlign="LEFT")
                table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#24476B")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("GRID", (0, 0), (-1, -1), 0.35, colors.grey),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("FONTSIZE", (0, 0), (-1, -1), 7),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ]))
                story.append(table)
            story.append(Spacer(1, 18))
        doc = SimpleDocTemplate(destination, pagesize=landscape(A4),
                                rightMargin=24, leftMargin=24, topMargin=28, bottomMargin=28)
        doc.build(story)

    def _to_docx(self, sheets, destination):
        doc = Document()
        for index, (name, df) in enumerate(sheets.items()):
            if index:
                doc.add_page_break()
            doc.add_heading(str(name), level=1)
            if df.empty and len(df.columns) == 0:
                doc.add_paragraph("This worksheet is empty.")
                continue
            table = doc.add_table(rows=1, cols=max(1, len(df.columns)))
            table.style = "Table Grid"
            for i, heading in enumerate(df.columns):
                table.rows[0].cells[i].text = self._cell_text(heading)
            for row in df.itertuples(index=False, name=None):
                cells = table.add_row().cells
                for i, value in enumerate(row):
                    cells[i].text = self._cell_text(value)
        doc.save(destination)


if __name__ == "__main__":
    root = tk.Tk()
    ExcelConverter(root)
    root.mainloop()
