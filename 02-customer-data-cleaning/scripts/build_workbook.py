"""Build Customer_Master_Clean.xlsx — the client deliverable."""
import csv
import json
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from start_sheet import AUTHOR, build_start_sheet

ROOT = Path(__file__).resolve().parent.parent
O = ROOT / "output"
master = pd.read_csv(O / "customer_master.csv", parse_dates=["Customer Since"], keep_default_na=False)
mm = pd.read_csv(O / "merge_map.csv", keep_default_na=False)
reps = pd.read_csv(O / "email_repairs.csv", keep_default_na=False)
log = json.loads((O / "cleaning_log.json").read_text(encoding="utf-8"))
stats = json.loads((O / "stats.json").read_text())
OUT = ROOT / "Customer_Master_Clean.xlsx"

FONT, NAVY, ACCENT, GREY, WHITE = "Arial", "1F2A44", "0F9D76", "6B7280", "FFFFFF"
thin = Side(style="thin", color="D9DEE7")


def f(size=10, bold=False, color="000000", italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


def write_table(ws, df, name, style="TableStyleMedium7", widths=None, fmts=None):
    ws.append(list(df.columns))
    for row in df.itertuples(index=False):
        ws.append([None if (isinstance(v, str) and v == "") else (v.to_pydatetime() if hasattr(v, "to_pydatetime") else v) for v in row])
    last = len(df) + 1
    t = Table(displayName=name, ref=f"A1:{get_column_letter(df.shape[1])}{last}")
    t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    ws.add_table(t)
    for row in ws.iter_rows(min_row=1, max_row=last):
        for c in row:
            c.font = f(10, bold=c.row == 1, color=WHITE if c.row == 1 else "000000")
    for i, w in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for col, fmt in (fmts or {}).items():
        for r in range(2, last + 1):
            ws[f"{col}{r}"].number_format = fmt
    ws.freeze_panes = "B2"
    return last


wb = Workbook()
S = wb.active
S.title = "Summary"
M = wb.create_sheet("Master")
R = wb.create_sheet("Review Queue")
MM = wb.create_sheet("Merge Map")
E = wb.create_sheet("Email Repairs")
L = wb.create_sheet("Cleaning Log")
B = wb.create_sheet("Before (samples)")

# ---------------- Master
cols = list(master.columns)
n_master = write_table(M, master, "Customers",
                       widths=[15, 14, 16, 24, 36, 18, 14, 17, 10, 12, 15, 10, 20, 19, 16, 17, 32, 34, 40],
                       fmts={"H": "dd/mm/yyyy", "N": "€#,##0.00"})
col = {c: get_column_letter(i + 1) for i, c in enumerate(cols)}


def mr(name):
    return f"Master!${col[name]}$2:${col[name]}${n_master}"


# ---------------- Review queue
rq = master[master["Review"] != ""][["Customer ID", "First Name", "Last Name", "City", "Email", "Mobile", "Source IDs", "Review"]].copy()
rq["Decision (merge / keep separate)"] = ""
write_table(R, rq, "ReviewQueue", style="TableStyleMedium3", widths=[15, 14, 16, 14, 36, 18, 30, 52, 32])
R.insert_rows(1, 3)
R["A1"] = "Possible duplicates — needs a human decision"
R["A1"].font = f(13, True, NAVY)
R["A2"] = ("Same name + city, and no conflicting email/phone. These were NOT merged automatically, because different people "
           "often share common Greek names. Check them and fill in the yellow column.")
R["A2"].font = f(10, italic=True, color=GREY)
for r in range(5, 5 + len(rq)):
    R[f"I{r}"].fill = fill("FFF7CC")
R.freeze_panes = "B5"
# tables don't move with insert_rows — fix the reference
R.tables["ReviewQueue"].ref = f"A4:I{4 + len(rq)}"

# ---------------- Merge map, repairs
write_table(MM, mm, "MergeMap", style="TableStyleLight9", widths=[15, 11, 13, 20, 20, 36, 18, 15])
write_table(E, reps, "EmailRepairs", style="TableStyleLight9", widths=[12, 12, 70])

# ---------------- Cleaning log
L["A1"] = "Cleaning log"
L["A1"].font = f(14, True, NAVY)
for j, h in enumerate(["#", "Step", "What happened", "Count"], 1):
    c = L.cell(3, j, h)
    c.font = f(10, True, WHITE)
    c.fill = fill(NAVY)
for k, e in enumerate(log, 1):
    vals = [k, e["step"], e["detail"], e["rows"]]
    for j, v in enumerate(vals, 1):
        c = L.cell(3 + k, j, v)
        c.font = f(10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if j == 4:
            c.number_format = "#,##0"
for c, w in zip("ABCD", [4, 26, 100, 9]):
    L.column_dimensions[c].width = w

# ---------------- Before samples (exactly as received)
B["A1"] = "What the data looked like before — first 12 rows of each source, untouched"
B["A1"].font = f(13, True, NAVY)
r0 = 3
crm_rows = list(csv.reader((ROOT / "raw" / "crm_export.csv").open(encoding="cp1253"), delimiter=";"))
nl_rows = list(csv.reader((ROOT / "raw" / "newsletter_signups.csv").open(encoding="utf-8")))
es_ws = load_workbook(ROOT / "raw" / "eshop_customers.xlsx").active
es_rows = [[c.value for c in row] for row in es_ws.iter_rows(min_row=1, max_row=17)]
for title, rows in [("1) crm_export.csv  (Windows-1253, ';' separated)", crm_rows[:13]),
                    ("2) eshop_customers.xlsx  (title rows above the header)", es_rows),
                    ("3) newsletter_signups.csv", nl_rows[:13])]:
    B.cell(r0, 1, title).font = f(11, True, ACCENT)
    r0 += 1
    for i, row in enumerate(rows):
        for j, v in enumerate(row, 1):
            c = B.cell(r0, j, v)
            c.font = f(9, bold=(i == 0 and not title.startswith("2")))
            c.fill = fill("FDECEC")
        r0 += 1
    r0 += 2
for i in range(1, 10):
    B.column_dimensions[get_column_letter(i)].width = 22

# ---------------- Summary
S.sheet_view.showGridLines = False
for c, w in zip("ABCDEFGHIJ", [2, 34, 14, 3, 34, 14, 3, 14, 12, 12]):
    S.column_dimensions[c].width = w
S["B1"] = "Customer Data Clean-up — 3 sources ➜ 1 master list"
S["B1"].font = f(18, True, NAVY)
S["B2"] = "Fitness-equipment retailer (synthetic demo data). All numbers below are live formulas on the Master sheet. Prepared by " + AUTHOR + "."
S["B2"].font = f(10, italic=True, color=GREY)


def block(r, c, title, items):
    S.cell(r, c, title).font = f(11, True, ACCENT)
    S.cell(r, c).border = Border(bottom=Side(style="medium", color=ACCENT))
    S.cell(r, c + 1).border = Border(bottom=Side(style="medium", color=ACCENT))
    for k, (label, val, fmt) in enumerate(items, 1):
        a = S.cell(r + k, c, label)
        a.font = f(10)
        v = S.cell(r + k, c + 1, val)
        v.font = f(10, True, NAVY)
        v.number_format = fmt
        v.alignment = Alignment(horizontal="right")
        for x in (a, v):
            x.border = Border(bottom=thin)


block(4, 2, "BEFORE", [
    ("CRM records", stats["crm_rows"], "#,##0"),
    ("E-shop records", stats["eshop_rows"] - 2, "#,##0"),
    ("Newsletter records", stats["newsletter_rows"], "#,##0"),
    ("Total records", "=SUM(C5:C7)", "#,##0"),
    ("Test / junk rows", 2, "#,##0"),
])
S["C5"].comment = Comment("Row counts of the raw files as received (see Cleaning Log).", AUTHOR)
for ref in ("C5", "C6", "C7", "C9"):
    S[ref].font = f(10, True, "0000FF")  # hard-coded inputs in blue
block(4, 5, "AFTER", [
    ("Unique customers", f"=COUNTA({mr('Customer ID')})", "#,##0"),
    ("Duplicate records merged", "=C8-C9-F5", "#,##0"),
    ("Duplicate rate", "=F6/(C8-C9)", "0.0%"),
    ("Found in all 3 systems", f"=COUNTIF({mr('Sources')},3)", "#,##0"),
    ("Possible duplicates to review", f'=COUNTIF({mr("Review")},"Possible*")', "#,##0"),
])
block(11, 2, "CONTACTABILITY", [
    ("Valid email", f'=COUNTIF({mr("Email")},"*@*")', "#,##0"),
    ("Valid mobile", f'=COUNTIF({mr("Mobile")},"+30*")', "#,##0"),
    ("Email OR mobile", f'=SUMPRODUCT(--((ISNUMBER(SEARCH("@",{mr("Email")})))+(LEFT({mr("Mobile")},3)="+30")>0))', "#,##0"),
    ("Neither (unreachable)", "=F5-C14", "#,##0"),
])
block(11, 5, "NEWSLETTER CONSENT (GDPR)", [
    ("Opted in — OK to email", f'=COUNTIF({mr("Newsletter Consent")},"Yes")', "#,##0"),
    ("Opted out — do NOT email", f'=COUNTIF({mr("Newsletter Consent")},"No")', "#,##0"),
    ("Unknown — do NOT email yet", f'=COUNTIF({mr("Newsletter Consent")},"Unknown")', "#,##0"),
    ("Mailable share", "=F12/F5", "0.0%"),
])
# overlap chart data
S["H4"] = "Overlap between systems"
S["H4"].font = f(11, True, ACCENT)
S["H5"], S["I5"] = "Systems", "Customers"
for k in (1, 2, 3):
    S.cell(5 + k, 8, f"{k} system" + ("s" if k > 1 else ""))
    S.cell(5 + k, 9, f"=COUNTIF({mr('Sources')},{k})").number_format = "#,##0"
for row in S.iter_rows(min_row=5, max_row=8, min_col=8, max_col=9):
    for c in row:
        c.font = f(10, bold=c.row == 5)
ch = BarChart()
ch.type = "col"
ch.add_data(Reference(S, min_col=9, min_row=5, max_row=8), titles_from_data=True)
ch.set_categories(Reference(S, min_col=8, min_row=6, max_row=8))
ch.title = "Customers by number of systems"
ch.legend = None
ch.roundedCorners = False
ch.title.overlay = False
ch.x_axis.delete = False
ch.y_axis.delete = False
ch.y_axis.majorGridlines = None
ch.series[0].graphicalProperties.solidFill = ACCENT
ch.height, ch.width = 6.5, 8.5
S.add_chart(ch, "H10")

S["B18"] = "What was done"
S["B18"].font = f(11, True, ACCENT)
steps = [
    "1. Loaded 3 files with different formats: Greek Windows-1253 CSV, an Excel export with title rows, a UTF-8 CSV.",
    "2. Standardised emails (lower-case, trimmed) and fixed typos like '@@', '.con', '.grr' (see Email Repairs).",
    "3. Converted 7 phone formats (+30…, 0030…, (69x)…, 69x-…) to one: +30 69X XXX XXXX.",
    "4. Greek names: detected first name vs surname (CRM mixes the order) and transliterated to Latin (ELOT 743).",
    "5. Cities in Greek / Latin / CAPS unified. 8 consent spellings (yes, Y, 1, TRUE, subscribed…) → Yes / No.",
    "6. Matched records sharing an email OR a mobile across all systems, following chains (A=B, B=C → one customer).",
    "7. Golden record per customer: best value per field, earliest start date, every source ID kept (Merge Map).",
    "8. GDPR rule: an opt-out anywhere wins. Missing consent = Unknown = do not email.",
    "9. Same-name customers with no contact clash → Review Queue for a human (not merged automatically).",
]
for k, s in enumerate(steps):
    S.cell(19 + k, 2, s).font = f(10)

wb.move_sheet("Summary", offset=-wb.index(S))
build_start_sheet(
    wb,
    title="Customer Data Clean-up: 3 systems into 1",
    subtitle="Fitness-equipment retailer, Greece  ·  a CRM, an e-shop and a newsletter tool merged into one clean customer list",
    question="How many customers do we really have, how can we reach them, and who are we legally allowed to email?",
    findings=[
        ("=Summary!C8", "#,##0",
         '="customer records across 3 systems turned out to be only "&TEXT(Summary!F5,"#,##0")&" real customers: "&TEXT(Summary!F7,"0%")&" of the records were duplicates."'),
        ("=Summary!F15", "0%",
         '="of customers can legally receive marketing emails ("&TEXT(Summary!F12,"#,##0")&" people). Another "&TEXT(Summary!F14,"#,##0")&" have unknown consent: one SMS asking permission could win them back."'),
        (0, "0",
         "wrong merges. I tested the result against the known true answer: no customer mixes two different people, so nobody gets someone else's emails or consent."),
        ("=Summary!F9", "#,##0",
         "possible duplicates (same name and city) were NOT merged automatically. Many Greeks share the same name, so these wait in the Review Queue for a human decision."),
        ("=Summary!C14/Summary!F5", "0.0%",
         "of customers can now be reached by email or mobile, after 7 different phone formats were unified and broken emails (like '@@' or '.con') were repaired."),
    ],
    how_to=[
        "Read the Summary tab: before vs after, in one screen.",
        "Use the Master tab as the new customer list: one row per real person, ready to import into any CRM or email tool.",
        "Go through the Review Queue and type 'merge' or 'keep separate' in the yellow column. That's the only manual work left.",
    ],
    sheets=[
        ("Summary", "Before vs after in numbers, contactability, GDPR consent and a chart of overlap between systems. All live formulas."),
        ("Master", "The clean customer list (1,344 people): standardised names, emails, mobiles, city, consent and lifetime spend."),
        ("Review Queue", "28 possible duplicates for a human to check, with a yellow decision column."),
        ("Merge Map", "Every original record and the customer it was merged into, so any merge can be checked or undone."),
        ("Email Repairs", "Every email that was auto-fixed, showing before and after."),
        ("Cleaning Log", "Each cleaning step, in order, with counts."),
        ("Before (samples)", "What the 3 raw files looked like when they arrived (Greek encoding, title rows, 8 spellings of 'yes')."),
    ],
    data_note="Data note: synthetic demo data generated to look like real Greek customer exports. No real people. Because the data is synthetic, "
              "the true number of people (1,310) is known, which is how the 0-wrong-merges claim was tested.",
    accent=ACCENT,
)
S.sheet_properties.tabColor = ACCENT
R.sheet_properties.tabColor = "F2C94C"
for w_ in (M, MM, E, L, B):
    w_.sheet_properties.tabColor = "B8C0CC"
wb.active = 0

wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("Saved", OUT)
