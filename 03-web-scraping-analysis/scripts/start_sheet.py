"""Shared 'Start Here' cover sheet: plain-English guide placed first in every workbook."""
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

AUTHOR = "Giannis Malliaris"
EMAIL = "giannismalliaris1@gmail.com"
FONT = "Arial"
NAVY, GREY, WHITE = "1F2A44", "6B7280", "FFFFFF"


def _f(size=10, bold=False, color="1B1F29", italic=False, underline=None):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic, underline=underline)


def _fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


def build_start_sheet(wb, *, title, subtitle, question, findings, how_to, sheets, data_note, accent="2F6FDE"):
    """findings: list of (big_value_or_formula, number_format, sentence_or_formula)
    how_to: list of short steps. sheets: list of (sheet_name, what_it_is)."""
    ws = wb.create_sheet("Start Here", 0)
    ws.sheet_properties.tabColor = NAVY
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 100
    for r in range(1, 60):
        for c in range(1, 5):
            ws.cell(r, c).fill = _fill(WHITE)

    # banner
    for r in (1, 2, 3, 4):
        for c in range(1, 5):
            ws.cell(r, c).fill = _fill(NAVY)
    ws.row_dimensions[2].height = 34
    ws["B2"] = title
    ws["B2"].font = _f(22, True, WHITE)
    ws["B2"].alignment = Alignment(vertical="center")
    ws["B3"] = subtitle
    ws["B3"].font = _f(11, color="C9D2E3")
    ws.row_dimensions[4].height = 8

    r = 6
    ws.cell(r, 2, f"Prepared by {AUTHOR}  ·  Data Analyst").font = _f(10, True, NAVY)
    e = ws.cell(r + 1, 2, EMAIL)
    e.hyperlink = f"mailto:{EMAIL}"
    e.font = _f(10, color=accent, underline="single")

    def section(row, label):
        c = ws.cell(row, 2, label)
        c.font = _f(10, True, accent)
        for col in (2, 3):
            ws.cell(row, col).border = Border(bottom=Side(style="medium", color=accent))
        ws.row_dimensions[row].height = 20

    r = 9
    section(r, "THE QUESTION")
    ws.cell(r + 1, 2, question).font = _f(12, color=NAVY)
    ws.merge_cells(start_row=r + 1, start_column=2, end_row=r + 1, end_column=3)
    ws.row_dimensions[r + 1].height = 22

    r = 12
    section(r, "WHAT I FOUND")
    for k, (val, fmt, text) in enumerate(findings):
        row = r + 1 + k
        b = ws.cell(row, 2, val)
        b.font = _f(18, True, accent)
        b.number_format = fmt
        b.alignment = Alignment(horizontal="left", vertical="center")
        t = ws.cell(row, 3, text)
        t.font = _f(11)
        t.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[row].height = 36
        for col in (2, 3):
            ws.cell(row, col).border = Border(bottom=Side(style="thin", color="E5E7EB"))

    r = r + 2 + len(findings)
    section(r, "HOW TO USE IT")
    for k, step in enumerate(how_to):
        st = ws.cell(r + 1 + k, 2, f"Step {k + 1}")
        st.font = _f(10, True, GREY)
        st.alignment = Alignment(vertical="center")
        c = ws.cell(r + 1 + k, 3, step)
        c.font = _f(11)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r + 1 + k].height = 32 if len(step) > 95 else 18

    r = r + 2 + len(how_to)
    section(r, "WHAT'S INSIDE (click a name to jump there)")
    for k, (name, desc) in enumerate(sheets):
        row = r + 1 + k
        c = ws.cell(row, 2, name)
        c.hyperlink = f"#'{name}'!A1"
        c.font = _f(10, True, accent, underline="single")
        d = ws.cell(row, 3, desc)
        d.font = _f(10)
        d.alignment = Alignment(wrap_text=True, vertical="top")

    r = r + 2 + len(sheets)
    n = ws.cell(r, 2, data_note)
    n.font = _f(9, italic=True, color=GREY)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    n.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 28
    wb.active = 0
    return ws
