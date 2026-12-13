#!/usr/bin/env python3
"""Build rs-prj-backlog/templates/template.xlsx (dev tool, not shipped to users).

The template holds a `Backlog` tab (fixed columns + a formula `Check` column +
red-cell rules), a small `Info` tab (code prefix + issue counter) and an empty
`Lists` tab.

Layout of Backlog (the plan skill and the script rely on it):
  row 1  headers (found by NAME, never by position, within columns A:AZ)
  row 2+ data (checks cover rows 2..501)
Layout of Info (settings; do not move the cells):
  A1 "Setting" / B1 "Value"
  A2 "Code prefix"     B2 = prefix
  A3 "Backlog issues"  B3 = number of Backlog rows with a problem
  A4 "Code digits"     B4 = digits of the auto-assigned number (default 2)
  A5 "Code separator"  B5 = text between prefix and number (default "-", may be empty)
"""
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

HEADER_ROW = 1
FIRST_ROW = 2
LAST_ROW = 501          # checks, formats and validation cover up to here
LAST_COL = "AZ"         # headers are searched in A:AZ
FIXED = ["Code", "Title", "Description", "Priority", "Estimate (pd)", "Depends On", "Check"]
WIDTHS = {"Code": 11, "Title": 34, "Description": 52, "Priority": 10,
          "Estimate (pd)": 14, "Depends On": 16, "Check": 42}

HDR = f"$A${HEADER_ROW}:${LAST_COL}${HEADER_ROW}"


def col(name, sheet=""):
    """Whole data column of header `name` (a range), found by header name."""
    return (f'INDEX({sheet}$A${FIRST_ROW}:${LAST_COL}${LAST_ROW},0,'
            f'MATCH("{name}",{sheet}{HDR},0))')


def val(name, r):
    """Value of header `name` in row r."""
    return f'INDEX($A{r}:${LAST_COL}{r},MATCH("{name}",{HDR},0))'


def check_formula(r):
    code, title = val("Code", r), val("Title", r)
    pri, est, dep = val("Priority", r), val("Estimate (pd)", r), val("Depends On", r)
    codes, pris = col("Code"), col("Priority")
    d = f'SUBSTITUTE({dep}," ","")'
    hit = f'ISNUMBER(SEARCH(","&{codes}&",",","&{d}&","))'
    unknown = (f'LEN({d})-LEN(SUBSTITUTE({d},",",""))+1'
               f'<>SUMPRODUCT(({codes}<>"")*{hit})')
    later = (f'SUMPRODUCT(({codes}<>"")*ISNUMBER({pris})*({pris}>={pri})*{hit})>0')
    body = (
        f'IF({code}="","Missing code. ",'
        f'IF(COUNTIF({codes},{code})>1,"Duplicate code. ","")'
        f'&IF(ISNUMBER(SEARCH(",",{code})),"Comma not allowed in code. ",""))'
        f'&IF(ISNUMBER({pri}),'
        f'IF(OR({pri}<1,{pri}<>INT({pri})),"Priority must be a whole number. ",'
        f'IF(AND({pri}>1,COUNTIF({pris},{pri}-1)=0),"Priority gap. ","")),'
        f'"Priority must be a whole number. ")'
        f'&IF(ISNUMBER({est}),IF({est}<0,"Negative estimate. ",""),"Missing estimate. ")'
        f'&IF({dep}="","",'
        f'IF({unknown},"Unknown dependency. ","")'
        f'&IF(ISNUMBER({pri}),IF({later},"Dependency is not an earlier priority. ",""),""))'
    )
    return f'=IF(AND({code}="",{title}=""),"",TRIM({body}))'


def build(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Backlog"

    dark = PatternFill("solid", fgColor="1F2A44")
    thin = Side(style="thin", color="C9CED8")

    for i, name in enumerate(FIXED, start=1):
        c = ws.cell(row=HEADER_ROW, column=i, value=name)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = dark
        c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = WIDTHS[name]

    chk_idx = FIXED.index("Check") + 1
    for r in range(FIRST_ROW, LAST_ROW + 1):
        c = ws.cell(row=r, column=chk_idx, value=check_formula(r))
        c.font = Font(color="C00000")
        for ci in range(1, len(FIXED) + 1):
            ws.cell(row=r, column=ci).border = Border(bottom=thin)
        ws.cell(row=r, column=3).alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = ws.cell(row=FIRST_ROW, column=2)  # header row and Code column

    # red-cell rules (relative to the first data row)
    red = PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE")
    redfont = Font(color="9C0006")
    chk = f'INDEX($A{FIRST_ROW}:${LAST_COL}{FIRST_ROW},MATCH("Check",{HDR},0))'
    rules = {"Code": 'code.', "Priority": 'Priority', "Estimate (pd)": 'estimate',
             "Depends On": 'ependency'}
    for name, word in rules.items():
        letter = ws.cell(row=HEADER_ROW, column=FIXED.index(name) + 1).column_letter
        ws.conditional_formatting.add(
            f"{letter}{FIRST_ROW}:{letter}{LAST_ROW}",
            FormulaRule(formula=[f'ISNUMBER(SEARCH("{word}",{chk}))'], fill=red, font=redfont))
    ws.conditional_formatting.add(
        f"G{FIRST_ROW}:G{LAST_ROW}",
        FormulaRule(formula=[f'{chk}<>""'], fill=red, font=redfont))

    # soft number validation (warning: the user may still override)
    dv_p = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="1",
                          allow_blank=True, errorStyle="warning",
                          errorTitle="Priority", error="Priority is a whole number, 1 = first.")
    dv_e = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                          allow_blank=True, errorStyle="warning",
                          errorTitle="Estimate", error="Estimate is a number of person-days.")
    ws.add_data_validation(dv_p)
    ws.add_data_validation(dv_e)
    dv_p.add(f"D{FIRST_ROW}:D{LAST_ROW}")
    dv_e.add(f"E{FIRST_ROW}:E{LAST_ROW}")

    info = wb.create_sheet("Info")
    for i, h in enumerate(("Setting", "Value"), start=1):
        c = info.cell(row=1, column=i, value=h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = dark
    info["A2"] = "Code prefix"
    info["B2"] = "ITEM"
    info["A3"] = "Backlog issues"
    info["B3"] = f'=COUNTIF({col("Check", "Backlog!")},"?*")'
    info["B3"].font = Font(bold=True, color="C00000")
    info["C3"] = "(rows with a problem; see the Check column of Backlog)"
    info["C3"].font = Font(italic=True, color="6B7280")
    info["A4"] = "Code digits"
    info["B4"] = 2
    info["C4"] = "(digits of the auto-assigned number: 2 gives PREFIX-01)"
    info["A5"] = "Code separator"
    info["B5"] = "-"
    info["C5"] = "(text between prefix and number; may be empty)"
    for a_ in ("C4", "C5"):
        info[a_].font = Font(italic=True, color="6B7280")
    info["A7"] = "Scripts read these cells: do not move or delete them."
    info["A7"].font = Font(italic=True, color="6B7280")
    for a_ in ("A2", "A3", "A4", "A5"):
        info[a_].font = Font(bold=True)
    info["B2"].alignment = Alignment(horizontal="left")
    for b_ in ("B2", "B3", "B4", "B5"):
        info[b_].alignment = Alignment(horizontal="left")
    info.column_dimensions["A"].width = 18
    info.column_dimensions["B"].width = 14
    info.conditional_formatting.add(
        "B3", FormulaRule(formula=['$B$3=0'], font=Font(bold=True, color="1E7B34")))
    info.sheet_properties.tabColor = "8A94A6"

    lists = wb.create_sheet("Lists")
    lists["A1"].value = None
    lists.sheet_properties.tabColor = "8A94A6"
    ws.sheet_properties.tabColor = "1F2A44"

    wb.save(path)


if __name__ == "__main__":
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else (
        Path(__file__).resolve().parents[1] / "rs-skills" / "rs-prj-backlog"
        / "templates" / "template.xlsx")
    build(out)
    print("wrote", out)
