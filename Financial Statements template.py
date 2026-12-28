from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule

NUM = '#,##0;(#,##0);"-"'
ACCT = '_(* #,##0_);_(* (#,##0);_(* "-"??_);_(@_)'
EPS = '0.00;(0.00);"-"'
YEARS = ["Year 1", "Year 2", "Year 3", "Year 4", "Year 5"]  # غيرها براحتك

BOLD_KEYS = ("Total", "Gross profit", "Results from", "Net profit", "Net cash flows",
             "Subtotal", "Operating profit before working capital",
             "Change in cash and cash equivalents",
             "Cash and cash equivalents at 1 January",
             "Cash and cash equivalents at 31 December")
SUB = ("Assets:", "Non-Current assets", "Current assets", "Equity:",
       "Non-current liabilities:", "Current liabilities:")

# ===== حط أرقامك هنا مكان None، بالترتيب: سنة1، سنة2، سنة3، سنة4، سنة5 =====
IS = [
 ("Net sales (Revenue)", None, None, None, None, None),
 ("Cost of sales", None, None, None, None, None),
 ("Gross profit", None, None, None, None, None),
 ("Other operating income", None, None, None, None, None),
 ("Selling and marketing expenses", None, None, None, None, None),
 ("General and administrative expenses", None, None, None, None, None),
 ("Impairment loss of trade and other receivables / (reversal)", None, None, None, None, None),
 ("Other expenses", None, None, None, None, None),
 ("Results from operating activities", None, None, None, None, None),
 ("Share of (loss)/profit of equity accounted investees", None, None, None, None, None),
 ("Net finance (cost) / expense", None, None, None, None, None),
 ("Loss on investment at fair value through profit or loss", None, None, None, None, None),
 ("Net profit before income tax", None, None, None, None, None),
 ("Previous years tax differences", None, None, None, None, None),
 ("Current income tax", None, None, None, None, None),
 ("Dividends tax on investments", None, None, None, None, None),
 ("Deferred tax", None, None, None, None, None),
 ("Income tax expense (single-line presentation)", None, None, None, None, None),
 ("Net profit for the year after tax", None, None, None, None, None),
 ("  Attributable to owners of the company", None, None, None, None, None),
 ("  Attributable to non-controlling interests", None, None, None, None, None),
 ("Other comprehensive income", None, None, None, None, None),
 ("Tax impact on OCI", None, None, None, None, None),
 ("Total comprehensive income", None, None, None, None, None),
 ("Earnings per share", None, None, None, None, None),
]

BS = [
 ("Assets:", None, None, None, None, None),
 ("Non-Current assets", None, None, None, None, None),
 ("Property, plant and equipment", None, None, None, None, None),
 ("Projects under construction", None, None, None, None, None),
 ("Biological assets - non-current", None, None, None, None, None),
 ("Investments under joint control / Equity accounted investees", None, None, None, None, None),
 ("Investment measured at amortized cost - non-current", None, None, None, None, None),
 ("Right-of-use assets", None, None, None, None, None),
 ("Goodwill", None, None, None, None, None),
 ("Other long-term asset", None, None, None, None, None),
 ("Total Non-current assets", None, None, None, None, None),
 ("Current assets", None, None, None, None, None),
 ("Biological assets - current", None, None, None, None, None),
 ("PPE held for sale", None, None, None, None, None),
 ("Inventories", None, None, None, None, None),
 ("Trade and other receivables", None, None, None, None, None),
 ("Due from related party", None, None, None, None, None),
 ("Investment measured at amortized cost - current", None, None, None, None, None),
 ("Cash and cash equivalents", None, None, None, None, None),
 ("Total Current assets", None, None, None, None, None),
 ("Total assets", None, None, None, None, None),
 ("Equity:", None, None, None, None, None),
 ("Issued and paid-up capital", None, None, None, None, None),
 ("Legal reserve", None, None, None, None, None),
 ("General reserve - issuance premium", None, None, None, None, None),
 ("Other reserve", None, None, None, None, None),
 ("Retained earnings", None, None, None, None, None),
 ("Total Equity attributable to owners of the company", None, None, None, None, None),
 ("Non controlling interest", None, None, None, None, None),
 ("Total Equity", None, None, None, None, None),
 ("Non-current liabilities:", None, None, None, None, None),
 ("Loans - non-current", None, None, None, None, None),
 ("Lease contract liabilities - non-current", None, None, None, None, None),
 ("Deferred tax liabilities", None, None, None, None, None),
 ("Other non-current liabilities", None, None, None, None, None),
 ("Deferred income - non-current", None, None, None, None, None),
 ("Total Non-current liabilities", None, None, None, None, None),
 ("Current liabilities:", None, None, None, None, None),
 ("Provisions", None, None, None, None, None),
 ("Bank credit facilities", None, None, None, None, None),
 ("Creditors and other credit balances", None, None, None, None, None),
 ("Due to related parties", None, None, None, None, None),
 ("Income tax liabilities", None, None, None, None, None),
 ("Lease contract liabilities - current", None, None, None, None, None),
 ("Loans - current portion", None, None, None, None, None),
 ("Deferred income - current", None, None, None, None, None),
 ("Total Current liabilities", None, None, None, None, None),
 ("Total liabilities", None, None, None, None, None),
 ("Total equity and total liabilities", None, None, None, None, None),
]

CF = [
 ("Net profit for the year before income tax", None, None, None, None, None),
 ("PPE depreciation", None, None, None, None, None),
 ("Capital (gain) / loss", None, None, None, None, None),
 ("Amortization of biological wealth", None, None, None, None, None),
 ("Share of (profit)/loss of equity accounted investees", None, None, None, None, None),
 ("Impairment / (reversal) of fixed assets and projects under construction", None, None, None, None, None),
 ("Amortization of right-of-use asset", None, None, None, None, None),
 ("Right-of-use / lease liabilities interest", None, None, None, None, None),
 ("Provision for claims formed", None, None, None, None, None),
 ("Investment loss at fair value", None, None, None, None, None),
 ("Foreign currency exchange differences", None, None, None, None, None),
 ("Credit interest / interest income", None, None, None, None, None),
 ("Finance interest and expenses", None, None, None, None, None),
 ("Operating profit before working capital changes", None, None, None, None, None),
 ("Change in inventories", None, None, None, None, None),
 ("Change in biological assets - current", None, None, None, None, None),
 ("Changes in held for sale", None, None, None, None, None),
 ("Change in trade and other receivables", None, None, None, None, None),
 ("Due from related parties", None, None, None, None, None),
 ("Due to related parties", None, None, None, None, None),
 ("Change in creditors and other credit balances", None, None, None, None, None),
 ("Change in provisions", None, None, None, None, None),
 ("Net cash flows from operating activities before tax and employee dividends", None, None, None, None, None),
 ("Dividends paid to employees", None, None, None, None, None),
 ("Income tax paid", None, None, None, None, None),
 ("Provisions claims used", None, None, None, None, None),
 ("Net cash flows from operating activities", None, None, None, None, None),
 ("Acquisition of PPE and projects under construction", None, None, None, None, None),
 ("Proceeds from sale of PPE", None, None, None, None, None),
 ("Payments to invest in biological assets", None, None, None, None, None),
 ("Proceeds from sale of biological wealth", None, None, None, None, None),
 ("Proceeds from credit interests", None, None, None, None, None),
 ("Paid for investment at FV through P/L", None, None, None, None, None),
 ("Proceeds from investment at FV through P/L", None, None, None, None, None),
 ("Proceeds / (payments) of lease liability", None, None, None, None, None),
 ("Investment measured at amortized cost (long term)", None, None, None, None, None),
 ("Investment measured at amortized cost (short term)", None, None, None, None, None),
 ("Net cash flows (used in) investing activities", None, None, None, None, None),
 ("Proceeds from credit facilities", None, None, None, None, None),
 ("Proceeds from bank loans", None, None, None, None, None),
 ("(Payments for) bank loans", None, None, None, None, None),
 ("(Payments for) financial lease contract liabilities", None, None, None, None, None),
 ("Collected credit interests", None, None, None, None, None),
 ("Finance interest and expenses paid", None, None, None, None, None),
 ("Dividends paid to shareholders", None, None, None, None, None),
 ("Net cash flows from financing activities", None, None, None, None, None),
 ("Change in cash and cash equivalents during the year", None, None, None, None, None),
 ("Effect of foreign exchange difference", None, None, None, None, None),
 ("Cash and cash equivalents at 1 January", None, None, None, None, None),
 ("Cash and cash equivalents at 31 December", None, None, None, None, None),
]

FORMULAS = {
 "Gross profit": ["Net sales (Revenue)", "Cost of sales"],
 "Results from operating activities": ["Gross profit", "Other operating income",
   "Selling and marketing expenses", "General and administrative expenses",
   "Impairment loss of trade and other receivables / (reversal)", "Other expenses"],
 "Net profit before income tax": ["Results from operating activities",
   "Share of (loss)/profit of equity accounted investees",
   "Net finance (cost) / expense",
   "Loss on investment at fair value through profit or loss"],
 "Net profit for the year after tax": ["Net profit before income tax",
   "Previous years tax differences", "Current income tax",
   "Dividends tax on investments", "Deferred tax",
   "Income tax expense (single-line presentation)"],
 "Total comprehensive income": ["Net profit for the year after tax",
   "Other comprehensive income", "Tax impact on OCI"],
 "Total Non-current assets": ("RANGE", "Property, plant and equipment", "Other long-term asset"),
 "Total Current assets": ("RANGE", "Biological assets - current", "Cash and cash equivalents"),
 "Total assets": ["Total Non-current assets", "Total Current assets"],
 "Total Equity attributable to owners of the company": ("RANGE", "Issued and paid-up capital", "Retained earnings"),
 "Total Equity": ["Total Equity attributable to owners of the company", "Non controlling interest"],
 "Total Non-current liabilities": ("RANGE", "Loans - non-current", "Deferred income - non-current"),
 "Total Current liabilities": ("RANGE", "Provisions", "Deferred income - current"),
 "Total liabilities": ["Total Non-current liabilities", "Total Current liabilities"],
 "Total equity and total liabilities": ["Total Equity", "Total liabilities"],
 "Operating profit before working capital changes": ("RANGE", "Net profit for the year before income tax", "Finance interest and expenses"),
 "Net cash flows from operating activities before tax and employee dividends":
   ["Operating profit before working capital changes",
    ("RANGE", "Change in inventories", "Change in provisions")],
 "Net cash flows from operating activities":
   ["Net cash flows from operating activities before tax and employee dividends",
    "Dividends paid to employees", "Income tax paid", "Provisions claims used"],
 "Net cash flows (used in) investing activities":
   [("RANGE", "Acquisition of PPE and projects under construction",
     "Investment measured at amortized cost (short term)")],
 "Net cash flows from financing activities":
   [("RANGE", "Proceeds from credit facilities", "Dividends paid to shareholders")],
 "Change in cash and cash equivalents during the year":
   ["Net cash flows from operating activities",
    "Net cash flows (used in) investing activities",
    "Net cash flows from financing activities"],
 "Cash and cash equivalents at 31 December":
   ["Change in cash and cash equivalents during the year",
    "Effect of foreign exchange difference",
    "Cash and cash equivalents at 1 January"],
}
row_of = {}

wb = Workbook()
ws = wb.active
ws.title = "Raw Financial Data"

ws.merge_cells("A1:F1")
ws["A1"] = "[Company Name] - Reported Financial Data"
ws["A1"].font = Font(name="Calibri", bold=True, italic=True, color="1F3864", size=12)
ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 24

ws["A2"] = "Balance Sheet Check"
ws["A2"].font = Font(name="Calibri", size=10, italic=True)
ws["A2"].alignment = Alignment(horizontal="center", vertical="center")

headers = ["Item"] + YEARS
for col, h in enumerate(headers, start=1):
    c = ws.cell(row=3, column=col, value=h)
    c.font = Font(name="Calibri", bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="1F3864")
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[3].height = 20

bold_fill = PatternFill("solid", fgColor="DCE6F1")
thin = Side(style="thin")
double = Side(style="double")
FINAL = ("Net profit for the year after tax", "Total Equity",
         "Total equity and total liabilities",
         "Cash and cash equivalents at 31 December")

row = 4
check_row = None
for section, data in [("Income Statement", IS), ("Balance Sheet", BS),
                      ("Cash Flow Statement", CF)]:
    sc = ws.cell(row=row, column=1, value=section)
    sc.font = Font(name="Calibri", bold=True, italic=True, color="FFFFFF", size=13)
    sc.fill = PatternFill("solid", fgColor="5B9BD5")
    sc.alignment = Alignment(horizontal="center", vertical="center")
    row += 1
    for item in data:
        label, values = item[0], item[1:6]
        is_bold = any(k in label for k in BOLD_KEYS)
        row_of[label] = row
        lc = ws.cell(row=row, column=1, value=label)
        lc.font = Font(name="Calibri", bold=(label in SUB), italic=(label in SUB), size=11)
        lc.alignment = Alignment(wrap_text=True, vertical="center")
        for i, v in enumerate(values):
            col_letter = chr(ord("B") + i)
            if label in FORMULAS:
                comps = FORMULAS[label]
                if isinstance(comps, tuple):
                    comps = [comps]
                parts, rows = [], []
                for comp in comps:
                    if isinstance(comp, tuple):
                        parts.append(f"SUM({col_letter}{row_of[comp[1]]}:{col_letter}{row_of[comp[2]]})")
                        rows += list(range(row_of[comp[1]], row_of[comp[2]] + 1))
                    else:
                        parts.append(f"{col_letter}{row_of[comp]}")
                        rows.append(row_of[comp])
                if rows == list(range(min(rows), max(rows) + 1)):
                    v = f"=SUM({col_letter}{min(rows)}:{col_letter}{max(rows)})"
                else:
                    v = "=" + "+".join(parts)
            c = ws.cell(row=row, column=2 + i,
                        value=None if label in SUB else (0 if v is None else v))
            c.font = Font(name="Calibri", size=11)
            c.number_format = EPS if "per share" in label else (ACCT if is_bold else NUM)
            c.alignment = Alignment(horizontal="right")
        if is_bold:
            for col in range(1, 7):
                cell = ws.cell(row=row, column=col)
                cell.font = Font(name="Calibri", bold=True, size=11)
                cell.fill = bold_fill
                cell.border = Border(top=thin,
                    bottom=double if label in FINAL else None)
        row += 1
    if section == "Balance Sheet":
        check_row = row
        ws.cell(row=row, column=1, value="Check").font = Font(name="Calibri", bold=True)
        for i in range(5):
            col_letter = chr(ord("B") + i)
            c = ws.cell(row=row, column=2 + i,
                value=f"={col_letter}{row_of['Total assets']}"
                      f"-{col_letter}{row_of['Total equity and total liabilities']}")
            c.number_format = "0.0000"
        row += 1
    row += 2

for i in range(5):
    col_letter = chr(ord("B") + i)
    c = ws.cell(row=2, column=2 + i,
        value=f'=IFERROR(IF(ABS({col_letter}{check_row})>0,"ERROR","OK"),"OK")')
    c.font = Font(name="Calibri", bold=True)
    c.alignment = Alignment(horizontal="center")

ws.conditional_formatting.add("B2:F2", FormulaRule(
    formula=['NOT(ISERROR(SEARCH("OK",B2)))'],
    font=Font(bold=True, color="40B212")))
ws.conditional_formatting.add("B2:F2", FormulaRule(
    formula=['NOT(ISERROR(SEARCH("ERROR",B2)))'],
    font=Font(bold=True, color="FF0000"),
    fill=PatternFill("solid", fgColor="FFC7CE")))

ws.column_dimensions["A"].width = 61.43
for col in "BCDEF":
    ws.column_dimensions[col].width = 20
ws.freeze_panes = "B4"
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.print_title_rows = "1:3"

wb.save("financial_statements_template.xlsx")
print("Saved financial_statements_template.xlsx | check row:", check_row)
