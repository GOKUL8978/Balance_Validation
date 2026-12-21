"""Creates TestData.xlsx (headers, legend, example rows). Balance column headers come from config.yaml (attribute_map)."""
import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

cfg = yaml.safe_load(open("config.yaml", encoding="utf-8"))
bal = [m["sheet_column"] for m in cfg["attribute_map"]]
inputs = ["Test case No.", "Processing_Window", "Account No"] + [f"BAI_{i}" for i in range(1, 21)] + ["Verify_S3", "Verify_Transaction", "Verify_Balance"]
heads = inputs + bal + ["Result"]
wb = Workbook(); ws = wb.active; ws.title = "TestData"
ws.append(heads)
for tc, win, acct, codes in (("TC001", "W1", "1234567890", ["165", "475", "455"]), ("TC002", "W1", "2234567890", ["142", "495"]),
                             ("TC003", "W1", "3234567890", ["108", "451", "175", "475"])):
    ws.append([tc, win, acct] + codes + [None] * (len(heads) - 3 - len(codes)))
for c in ws[1]:
    c.font = Font(name="Arial", bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F3864")
    c.alignment = Alignment(wrap_text=True, vertical="center")
for row in ws.iter_rows(min_row=2, max_row=4, max_col=len(inputs)):
    for c in row:
        c.font = Font(name="Arial", color="0000FF"); c.fill = PatternFill("solid", fgColor="FFFF00")
for i in range(1, len(heads) + 1):
    ws.column_dimensions[ws.cell(1, i).column_letter].width = 16
ws.freeze_panes = "D2"
lg = wb.create_sheet("Legend")
for line in [
    "HOW TO USE",
    f"Yellow cells (A:{ws.cell(1, len(inputs)).column_letter}) are inputs: Test case No., Processing_Window, Account No, BAI_1..BAI_20, optional Verify_* columns.",
    "BAI_n = one transaction. Just enter the BAI code (e.g. 165): the tool generates an amount automatically (range in config.yaml).",
    "Optional: 165:832.98 = fixed amount, 165:RANDOM(10,500) = amount within a range.",
    "Execution order: BAI_1 of ALL accounts is sent together; BAI_2 only starts after BAI_1 is complete and validated; and so on. Fill BAI_n without gaps.",
    "The amount used is written back to the results workbook: BAI_n becomes CODE:AMOUNT and Amount_n holds the number.",
    "Verify_S3 / Verify_Transaction / Verify_Balance (optional, Y or N): turn a validation point on or off for this test case. Blank = use config.yaml 'validations'.",
    "Balance columns and Result are filled by the tool (baseline = Balance Control row before the first transaction).",
    "Header names of the balance columns must match 'sheet_column' in config.yaml.",
    "Optional per-row formula override: add a column named Formula_<key> (e.g. Formula_currentLedgerBalance).",
]:
    lg.append([line])
lg["A1"].font = Font(name="Arial", bold=True); lg.column_dimensions["A"].width = 150
wb.save("TestData.xlsx")
