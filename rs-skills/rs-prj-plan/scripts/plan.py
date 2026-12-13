#!/usr/bin/env python3
"""plan.py - add a formula-only sprint `Plan` tab to a backlog workbook (Python 3 + openpyxl only).

Commands:

  add-plan   --file F [--teams N] [--people N] [--days-per-week N] [--weeks N]
             [--focus 0.8] [--sprint0 yes|no] [--sprint0-pct 0.5]
             [--per-release N] [--fast-track 0.75] [--max-overload 0]
             [--start YYYY-MM-DD] [--regenerate]
  recompute  --file F [--sheet NAME] [--json]
                                    recompute the plan in Python (same rules as the formulas,
                                    including the filter cells of that Plan tab)
  backup     --file F

The workbook must already have a `Backlog` tab (header row 1, data from row 2,
headers found by NAME: Code, Title, Priority, Estimate (pd), Depends On), as made
by rs-prj-backlog. This script never touches the `Backlog` or `Lists` tabs.

Plan rules
  * Priority = wave. Waves are served in Priority order, sprint by sprint.
  * Fast tracking (0-100%, yellow cell, default 75%): in a sprint the waves are served in
    order; a wave may take capacity only if the wave just before it has reached at least
    that share of its person-days by the END of the same sprint, and then it takes ALL the
    capacity still free. 100% = the previous wave must be complete; 0% = no waiting
    (sprints filled continuously). Example, sprint 40 pd, 75%, waves 10/20/20: wave 1
    finishes (10), wave 2 takes the 30 left (20), wave 3 takes the last 10 and ends in
    the next sprint. It is a risk dial: the plan does not read Depends On.
  * Max overload (0-10%, yellow cell, default 0%): on top of fast tracking, a wave may
    exceed the sprint by up to `max overload` x the FULL sprint capacity when that lets
    its remaining work fit in the sprint instead of spilling a little to the next one
    (e.g. 10 pd to do, 9 pd free, 10% of 40 pd = 4 pd allowed: it all stays). The load
    row of the grid turns orange for a sprint planned above its capacity.
  * A wave with 0 pd takes a tiny amount (0.0001 pd) so it still gets a sprint.
  * Items of one wave share the capacity (approximation: no order inside a wave).
  * Capacity per sprint = teams x people x working days x focus factor; sprint 0
    (first sprint of every release, optional) is multiplied by its percentage.
  * Planned items are listed by Priority, then backlog row. Blank estimate = 0 pd.
  * Limits: 40 sprints (a wave not finished in the grid ends "beyond grid"),
    40 waves, 100 planned items, backlog rows 2-501.
  * The wave table and the item list repeat the sprint label and start date above the coloured
    columns (no freeze panes); the label is also repeated under the Total row.
  * Optional filter (yellow cells B16 column name, B17 value): the plan only considers Backlog rows
    whose column equals the value (compared as text). Empty = whole backlog. To plan several
    phases, duplicate the Plan tab by hand and change the two cells: each copy keeps its own
    parameters. Priority restarts at 1 inside each group; limits apply per tab.
  * Saving drops cached formula results; Excel recalculates on opening.
"""
import argparse
import json
import shutil
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

BACKLOG = "Backlog"
PLAN = "Plan"
B_HEADER_ROW, B_FIRST, B_LAST = 1, 2, 501
INFO_ISSUES = "Info!$B$3"          # issue counter of the Backlog (see rs-prj-backlog)
SPRINTS = 40
WAVES = 40
ITEMS = 100
GRID_FIRST = 12                       # column L
GRID_LAST = GRID_FIRST + SPRINTS - 1  # column AY
KEY_COL = 53                          # column BA (helper)
R_SPRINT, R_DATE, R_CAP, R_CUM, R_LABEL = 15, 16, 17, 18, 19
R_LOAD, R_PCT = 20, 21                # planned pd per sprint and load %
W_HEAD, W_FIRST = 23, 24
W_LAST = W_FIRST + WAVES - 1          # 63
W_TOTAL = W_LAST + 1                  # 64
I_HEAD = 67
I_FIRST = 68
I_LAST = I_FIRST + ITEMS - 1          # 167
M_HEAD = I_LAST + 3                   # helper matrix: pd still to do per wave and sprint
M_FIRST = M_HEAD + 1
M_LAST = M_FIRST + WAVES - 1
EPS = 0.0001                          # a wave of 0 pd still takes this much (so it gets a sprint)
TOL = 0.0000005
KEY_FIRST = W_FIRST
KEY_LAST = KEY_FIRST + (B_LAST - B_FIRST)  # 521

# parameter cells (column B)
P = {"teams": "B3", "people": "B4", "dpw": "B5", "weeks": "B6", "focus": "B7",
     "s0": "B8", "s0pct": "B9", "per_release": "B10", "start": "B11",
     "fasttrack": "B14", "maxover": "B15"}
DAYS_CELL, CAP_CELL = "B12", "B13"
FILTER_COL, FILTER_VAL = "B16", "B17"   # yellow cells: Backlog column name and the value to keep
FCOL_CELL, FON_CELL = "E8", "E9"        # helpers: header position of the filter column, filter active (1/0)
DIST_COL = KEY_COL + 1                  # helper columns BB (value as text), BC (distinct #), BD (distinct list)
HELPERS = {"Priority": "E3", "Estimate (pd)": "E4", "Code": "E5", "Title": "E6", "Depends On": "E7"}


class Fail(Exception):
    pass


def L(c):
    return get_column_letter(c)


G1, G2 = L(GRID_FIRST), L(GRID_LAST)


def grid_row(r):
    return f"${G1}${r}:${G2}${r}"


def backup(path):
    p = Path(path)
    stamp = f"{datetime.now():%Y%m%d-%H%M%S}"
    dst = p.with_name(f"{p.stem}.backup-{stamp}{p.suffix}")
    n = 1
    while dst.exists():
        n += 1
        dst = p.with_name(f"{p.stem}.backup-{stamp}-{n}{p.suffix}")
    shutil.copy2(p, dst)
    return dst


def open_wb(path):
    p = Path(path)
    if not p.exists():
        raise Fail(f"file not found: {p}")
    wb = load_workbook(p)
    if BACKLOG not in wb.sheetnames:
        raise Fail(f"no '{BACKLOG}' tab in {p}: make the backlog first (rs-prj-backlog)")
    return wb


def check_backlog_headers(wb):
    ws = wb[BACKLOG]
    have = {str(c.value).strip().lower() for c in ws[B_HEADER_ROW][:52] if c.value not in (None, "")}
    missing = [h for h in HELPERS if h.lower() not in have]
    if missing:
        raise Fail(f"Backlog row {B_HEADER_ROW} is missing the header(s): {', '.join(missing)}")


# ---------------------------------------------------------------- build

def build_plan(wb, v):
    ws = wb.create_sheet(PLAN)
    bold = Font(bold=True)
    white = Font(bold=True, color="FFFFFF")
    head = PatternFill("solid", fgColor="1F3A5F")
    yellow = PatternFill("solid", fgColor="FFF2CC")
    grey = PatternFill("solid", fgColor="E7E9EE")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    bl = f"{BACKLOG}!$A$1:$AZ${B_LAST}"

    ws["A1"] = "Sprint plan"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = ("Formulas only: change the yellow cells or the Backlog tab and everything recalculates. "
                "Priorities (waves) are served in order; fast tracking lets the next one start before the previous is finished.")
    ws["A2"].font = Font(italic=True, color="555555")

    # parameters
    rows = [
        (P["teams"], "Number of teams", v["teams"], "0"),
        (P["people"], "People per team", v["people"], "0"),
        (P["dpw"], "Working days per week", v["dpw"], "0"),
        (P["weeks"], "Sprint length (weeks)", v["weeks"], "0"),
        (P["focus"], "Focus factor (share of time on the backlog)", v["focus"], "0%"),
        (P["s0"], "Include sprint 0 (Yes/No)", "Yes" if v["s0"] else "No", "@"),
        (P["s0pct"], "Sprint 0 capacity (% of a normal sprint)", v["s0pct"], "0%"),
        (P["per_release"], "Sprints per release", v["per_release"], "0"),
        (P["start"], "Next release start date", v["start"], "dd-mmm-yyyy"),
        (P["fasttrack"], "Fast tracking (previous priority must be at least this % done to start the next)", v["fasttrack"], "0%"),
        (P["maxover"], "Max overload (extra % of a full sprint a wave may use to fit, 0-10%)", v["maxover"], "0%"),
    ]
    for addr, label, val, fmt in rows:
        r = ws[addr].row
        ws.cell(row=r, column=1, value=label)
        c = ws[addr]
        c.value = val
        c.fill = yellow
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right")
    ws["A16"] = "Filter: Backlog column (optional, e.g. Phase)"
    ws["A17"] = "Filter: keep only this value (empty = whole backlog)"
    for a in (FILTER_COL, FILTER_VAL):
        ws[a].fill = yellow
        ws[a].number_format = "@"
        ws[a].alignment = Alignment(horizontal="right")
    ws["A12"] = "Working days per sprint (formula)"
    ws[DAYS_CELL] = f"={P['dpw']}*{P['weeks']}"
    ws["A13"] = "Capacity per full sprint, person-days (formula)"
    ws[CAP_CELL] = f"={P['teams']}*{P['people']}*{DAYS_CELL}*{P['focus']}"
    for a in (DAYS_CELL, CAP_CELL):
        ws[a].fill = grey
        ws[a].number_format = "0.0"
    dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(P["s0"])
    for key, lo in (("teams", 1), ("people", 1), ("dpw", 1), ("weeks", 1), ("per_release", 1)):
        d = DataValidation(type="whole", operator="greaterThanOrEqual", formula1=str(lo), allow_blank=False)
        ws.add_data_validation(d)
        d.add(P[key])
    for key, hi in (("focus", "1"), ("s0pct", "1"), ("fasttrack", "1"), ("maxover", "0.1")):
        d = DataValidation(type="decimal", operator="between", formula1="0", formula2=hi, allow_blank=False)
        ws.add_data_validation(d)
        d.add(P[key])

    # backlog column lookup (by header name)
    for i, (name, addr) in enumerate(HELPERS.items()):
        r = 3 + i
        ws.cell(row=r, column=4, value="Backlog col: " + name).fill = grey
        c = ws[addr]
        c.value = f'=MATCH("{name}",{BACKLOG}!$A${B_HEADER_ROW}:$AZ${B_HEADER_ROW},0)'
        c.fill = grey

    ws.cell(row=8, column=4, value="Backlog col: filter").fill = grey
    ws[FCOL_CELL] = f'=IF(${FILTER_COL[0]}${FILTER_COL[1:]}="",0,IFERROR(MATCH(${FILTER_COL[0]}${FILTER_COL[1:]},{BACKLOG}!$A${B_HEADER_ROW}:$AZ${B_HEADER_ROW},0),0))'
    ws.cell(row=9, column=4, value="Filter active (1 = yes)").fill = grey
    ws[FON_CELL] = (f'=IF(AND(${FILTER_COL[0]}${FILTER_COL[1:]}<>"",${FILTER_VAL[0]}${FILTER_VAL[1:]}<>"",'
                    f'${FCOL_CELL[0]}${FCOL_CELL[1:]}>0),1,0)')
    for a in (FCOL_CELL, FON_CELL):
        ws[a].fill = grey

    # warnings (G3:G9)
    ws["G2"] = "Warnings"
    ws["G2"].font = Font(bold=True, color="C00000")
    ws["G3"] = f'=IF(COUNT($E$3:$E$7)<5,"A fixed Backlog header was not found (Priority, Estimate (pd), Code, Title, Depends On).","")'
    ws["G4"] = (f'=IF(COUNTIF($H${I_FIRST}:$H${I_LAST},"No estimate*")>0,'
                f'COUNTIF($H${I_FIRST}:$H${I_LAST},"No estimate*")&" planned item(s) have no estimate: counted as 0 person-days.","")')
    ws["G5"] = (f'=IF(COUNT(${L(KEY_COL)}${KEY_FIRST}:${L(KEY_COL)}${KEY_LAST})>{ITEMS},'
                f'"More than {ITEMS} planned items: only the first {ITEMS} are listed and counted.","")')
    ws["G6"] = (f'=IF(AND(COUNT($F${W_FIRST}:$F${W_LAST})>0,MAX($F${W_FIRST}:$F${W_LAST})>{SPRINTS}),'
                f'"The plan needs more than {SPRINTS} sprints: the grid stops at {SPRINTS}.","")')
    ws["G7"] = (f'=IF(AND($A${W_LAST}<>"",COUNTIF($B${I_FIRST}:$B${I_LAST},">"&$A${W_LAST})>0),'
                f'"More than {WAVES} waves: the last ones are not shown.","")')
    ws["G8"] = (f'=IF(N({INFO_ISSUES})>0,{INFO_ISSUES}&" Backlog row(s) have problems (see its Check column). '
                f'Rows without a valid whole-number Priority are not planned; priority gaps are skipped.","")')
    fc, fv, fe, fo = FILTER_COL, FILTER_VAL, FCOL_CELL, FON_CELL
    ws["G9"] = (f'=IF(AND(${fc[0]}${fc[1:]}<>"",${fe[0]}${fe[1:]}=0),"Filter column not found in the Backlog headers: whole backlog planned.",'
                f'IF(AND(${fc[0]}${fc[1:]}<>"",${fv[0]}${fv[1:]}=""),"Filter value is empty: whole backlog planned.",'
                f'IF(AND(${fo[0]}${fo[1:]}=1,COUNT(${L(KEY_COL)}${KEY_FIRST}:${L(KEY_COL)}${KEY_LAST})=0),'
                f'"No Backlog row matches the filter.","")))')
    for r in range(3, 10):
        ws.cell(row=r, column=7).font = Font(color="C00000")
    dvh = DataValidation(type="list", formula1=f"{BACKLOG}!$A${B_HEADER_ROW}:$AZ${B_HEADER_ROW}", allow_blank=True)
    ws.add_data_validation(dvh)
    dvh.add(FILTER_COL)
    d1, d2 = L(DIST_COL + 2), L(DIST_COL + 1)
    dvv = DataValidation(type="list", allow_blank=True, showErrorMessage=False,
                         formula1=f"OFFSET(${d1}${KEY_FIRST},0,0,MAX(1,COUNT(${d2}${KEY_FIRST}:${d2}${KEY_LAST})),1)")
    ws.add_data_validation(dvv)
    dvv.add(FILTER_VAL)

    # sprint grid
    ws["K14"] = "Sprint grid (from column L)"
    ws["K14"].font = bold
    for r, label in ((R_SPRINT, "Sprint #"), (R_DATE, "Sprint start"), (R_CAP, "Capacity (pd)"),
                     (R_CUM, "Cumulative (pd)"), (R_LABEL, "Sprint"),
                     (R_LOAD, "Planned (pd)"), (R_PCT, "Load")):
        c = ws.cell(row=r, column=11, value=label)
        c.font = white
        c.fill = head
    for n in range(SPRINTS):
        col = GRID_FIRST + n
        cl = L(col)
        prev = L(col - 1)
        ws.cell(row=R_SPRINT, column=col, value=1 if n == 0 else f"={prev}{R_SPRINT}+1")
        ws.cell(row=R_DATE, column=col,
                value=f"=${P['start'][0]}${P['start'][1:]}+({cl}${R_SPRINT}-1)*7*${P['weeks'][0]}${P['weeks'][1:]}"
                ).number_format = "dd-mmm-yy"
        ws.cell(row=R_CAP, column=col,
                value=(f'=IF(AND($B$8="Yes",MOD({cl}${R_SPRINT}-1,$B$10)=0),$B$13*$B$9,$B$13)')
                ).number_format = "0.0"
        ws.cell(row=R_CUM, column=col, value=f"=ROUND(SUM(${G1}{R_CAP}:{cl}{R_CAP}),6)").number_format = "0.0"
        ws.cell(row=R_LABEL, column=col,
                value=(f'="R"&(INT(({cl}${R_SPRINT}-1)/$B$10)+1)&"-S"&(MOD({cl}${R_SPRINT}-1,$B$10)+IF($B$8="Yes",0,1))'))
        mp = L(col - 1)                       # previous column of the helper matrix
        ws.cell(row=R_LOAD, column=col,
                value=f"=ROUND(SUM({mp}${M_FIRST}:{mp}${M_LAST})-SUM({cl}${M_FIRST}:{cl}${M_LAST}),2)"
                ).number_format = "0.0"
        ws.cell(row=R_PCT, column=col,
                value=f'=IF({cl}${R_CAP}=0,"",{cl}${R_LOAD}/{cl}${R_CAP})').number_format = "0%"
        for r in (R_SPRINT, R_DATE, R_CAP, R_CUM, R_LABEL, R_LOAD, R_PCT):
            ws.cell(row=r, column=col).alignment = center
        ws.column_dimensions[cl].width = 9
    ws.cell(row=R_LABEL, column=GRID_FIRST).font = bold

    # wave table
    ws.cell(row=W_HEAD - 1, column=1, value="Waves (one row per Priority value)").font = bold
    for i, h in enumerate(["Wave (Priority)", "Person-days", "Items", "Sprints", "Start #", "End #",
                           "Start sprint", "End sprint", "Start date", "End date"]):
        c = ws.cell(row=W_HEAD, column=1 + i, value=h)
        c.font = white
        c.fill = head if i not in (4, 5) else PatternFill("solid", fgColor="6B7280")
        c.alignment = center
    pri = f"$B${I_FIRST}:$B${I_LAST}"
    est = f"$D${I_FIRST}:$D${I_LAST}"
    cum = grid_row(R_CUM)
    for r in range(W_FIRST, W_LAST + 1):
        mr = M_FIRST + (r - W_FIRST)
        mrow = f"${G1}{mr}:${G2}{mr}"
        if r == W_FIRST:
            ws.cell(row=r, column=1, value=f'=IF(COUNT({pri})=0,"",MIN({pri}))')
        else:
            ws.cell(row=r, column=1,
                    value=f'=IF(A{r-1}="","",IFERROR(SMALL({pri},COUNTIF({pri},"<="&A{r-1})+1),""))')
        ws.cell(row=r, column=2, value=f'=IF($A{r}="","",SUMIF({pri},$A{r},{est}))').number_format = "0.0"
        ws.cell(row=r, column=3, value=f'=IF($A{r}="","",COUNTIF({pri},$A{r}))')
        ws.cell(row=r, column=4, value=f'=IF($A{r}="","",$F{r}-$E{r}+1)')
        # first sprint where the wave got capacity / first sprint where nothing is left to do
        ws.cell(row=r, column=5, value=f'=IF($A{r}="","",COUNTIF({mrow},">="&($K{mr}-{TOL}))+1)')
        ws.cell(row=r, column=6, value=f'=IF($A{r}="","",COUNTIF({mrow},">{TOL}")+1)')
        ws.cell(row=r, column=7,
                value=f'=IF($A{r}="","",IF($E{r}>{SPRINTS},"beyond grid",INDEX({grid_row(R_LABEL)},$E{r})))')
        ws.cell(row=r, column=8,
                value=f'=IF($A{r}="","",IF($F{r}>{SPRINTS},"beyond grid",INDEX({grid_row(R_LABEL)},$F{r})))')
        ws.cell(row=r, column=9,
                value=f'=IF($A{r}="","",IF($E{r}>{SPRINTS},"",INDEX({grid_row(R_DATE)},$E{r})))').number_format = "dd-mmm-yy"
        ws.cell(row=r, column=10,
                value=(f'=IF($A{r}="","",IF($F{r}>{SPRINTS},"",INDEX({grid_row(R_DATE)},$F{r})+7*$B$6-1))')
                ).number_format = "dd-mmm-yy"
        for col in (5, 6):
            ws.cell(row=r, column=col).fill = grey
        for col in range(GRID_FIRST, GRID_LAST + 1):
            c = ws.cell(row=r, column=col,
                        value=f'=IF($A{r}="","",IF(AND({L(col)}${R_SPRINT}>=$E{r},{L(col)}${R_SPRINT}<=$F{r}),1,""))')
            c.number_format = ";;;"
    r = W_TOTAL
    ws.cell(row=r, column=1, value="Total").font = bold
    ws.cell(row=r, column=2, value=f"=SUM(B{W_FIRST}:B{W_LAST})").number_format = "0.0"
    ws.cell(row=r, column=3, value=f"=SUM(C{W_FIRST}:C{W_LAST})")
    ws.cell(row=r, column=4, value=f'=IF(COUNT(F{W_FIRST}:F{W_LAST})=0,"",MAX(F{W_FIRST}:F{W_LAST}))')
    ws.cell(row=r, column=7, value=f'="Releases: "&IF(D{r}="","",ROUNDUP(D{r}/$B$10,0))')
    ws.cell(row=r, column=9, value="Plan end")
    ws.cell(row=r, column=10, value=f'=IF(COUNT(J{W_FIRST}:J{W_LAST})=0,"",MAX(J{W_FIRST}:J{W_LAST}))'
            ).number_format = "dd-mmm-yy"
    for col in range(1, 11):
        ws.cell(row=r, column=col).font = bold

    # item list
    ws.cell(row=I_HEAD - 1, column=1, value="Planned items (Priority, then Backlog row)").font = bold
    for i, h in enumerate(["Title", "Priority", "Code", "Estimate (pd)", "Depends On", "Start sprint",
                           "End sprint", "Flag", "Backlog row", "Wave row"]):
        c = ws.cell(row=I_HEAD, column=1 + i, value=h)
        c.font = white
        c.fill = head if i < 8 else PatternFill("solid", fgColor="6B7280")
        c.alignment = center
    keycol = L(KEY_COL)
    ws.cell(row=W_HEAD, column=KEY_COL, value="Helper: sort key (Priority x 1000 + Backlog row)").font = Font(italic=True, color="555555")
    for i_, t_ in enumerate(("Helper: filter column value", "Helper: distinct #", "Helper: distinct values (value dropdown)")):
        ws.cell(row=W_HEAD, column=DIST_COL + i_, value=t_).font = Font(italic=True, color="555555")
    for k in range(B_LAST - B_FIRST + 1):
        br = B_FIRST + k
        row = f"{BACKLOG}!$A{br}:$AZ{br}"
        pv = f"INDEX({row},$E$3)"
        c = ws.cell(row=KEY_FIRST + k, column=KEY_COL,
                    value=(f'=IF(ISNUMBER({pv}),IF(AND({pv}>=1,{pv}=INT({pv}),'
                           f'IF(${FON_CELL[0]}${FON_CELL[1:]}=0,TRUE,INDEX({row},${FCOL_CELL[0]}${FCOL_CELL[1:]})&""'
                           f'=${FILTER_VAL[0]}${FILTER_VAL[1:]}&"")),{pv}*1000+ROW({BACKLOG}!$A{br}),""),"")'))
        c.fill = grey
        # distinct values of the filter column, for the value dropdown
        r_ = KEY_FIRST + k
        cv, cn, cl_ = L(DIST_COL), L(DIST_COL + 1), L(DIST_COL + 2)
        ws.cell(row=r_, column=DIST_COL,
                value=f'=IF(${FCOL_CELL[0]}${FCOL_CELL[1:]}=0,"",INDEX({row},${FCOL_CELL[0]}${FCOL_CELL[1:]})&"")').fill = grey
        ws.cell(row=r_, column=DIST_COL + 1,
                value=(f'=IF({cv}{r_}="","",IF(COUNTIF({cv}${KEY_FIRST}:{cv}{r_},{cv}{r_})=1,'
                       f'COUNT({cn}${W_HEAD}:{cn}{r_-1})+1,""))')).fill = grey
        ws.cell(row=r_, column=DIST_COL + 2,
                value=(f'=IFERROR(INDEX({cv}${KEY_FIRST}:{cv}${KEY_LAST},'
                       f'MATCH(ROWS({cl_}${KEY_FIRST}:{cl_}{r_}),{cn}${KEY_FIRST}:{cn}${KEY_LAST},0)),"")')).fill = grey
    keyrng = f"${keycol}${KEY_FIRST}:${keycol}${KEY_LAST}"
    for r in range(I_FIRST, I_LAST + 1):
        ws.cell(row=r, column=9, value=f'=IFERROR(MOD(SMALL({keyrng},ROWS($I${I_FIRST}:$I{r})),1000),"")')
        ws.cell(row=r, column=10, value=f'=IF($I{r}="","",IFERROR(MATCH($B{r},$A${W_FIRST}:$A${W_LAST},0),""))')
        for col, key in ((1, "Title"), (3, "Code"), (5, "Depends On")):
            ws.cell(row=r, column=col, value=f'=IF($I{r}="","",INDEX({bl},$I{r},{HELPERS[key]})&"")')
        ws.cell(row=r, column=2, value=f'=IF($I{r}="","",INDEX({bl},$I{r},$E$3))')
        ws.cell(row=r, column=4, value=f'=IF($I{r}="","",N(INDEX({bl},$I{r},$E$4)))').number_format = "0.0"
        for col, base in ((6, "$E"), (7, "$F")):
            lab = grid_row(R_LABEL)
            ws.cell(row=r, column=col,
                    value=(f'=IF($J{r}="","",IF(INDEX({base}${W_FIRST}:{base}${W_LAST},$J{r})>{SPRINTS},"beyond grid",'
                           f'INDEX({lab},INDEX({base}${W_FIRST}:{base}${W_LAST},$J{r}))))'))
        ws.cell(row=r, column=8,
                value=f'=IF($I{r}="","",IF(ISNUMBER(INDEX({bl},$I{r},$E$4)),"","No estimate (counted as 0)"))')
        for col in (9, 10):
            ws.cell(row=r, column=col).fill = grey
        for col in range(GRID_FIRST, GRID_LAST + 1):
            cl = L(col)
            c = ws.cell(row=r, column=col,
                        value=(f'=IF($J{r}="","",IF(AND({cl}${R_SPRINT}>=INDEX($E${W_FIRST}:$E${W_LAST},$J{r}),'
                               f'{cl}${R_SPRINT}<=INDEX($F${W_FIRST}:$F${W_LAST},$J{r})),1,""))'))
            c.number_format = ";;;"

    # helper matrix: person-days still to do per wave (rows) at the end of each sprint (columns).
    # Column K = need of the wave. Per sprint: the first unfinished wave takes all the capacity it
    # needs; each later wave only once the wave before it is `fast tracking` done (end of the sprint), then it takes all that is free.
    ws.cell(row=M_HEAD - 1, column=1,
            value="Helper: person-days still to do per wave at the end of each sprint (fast tracking)"
            ).font = Font(italic=True, color="555555")
    ws.cell(row=M_HEAD, column=11, value="Need (pd)").font = white
    ws.cell(row=M_HEAD, column=11).fill = head
    ft = f"${P['fasttrack'][0]}${P['fasttrack'][1:]}"
    mo = f"${P['maxover'][0]}${P['maxover'][1:]}"
    extra = f"{mo}*$B$13"
    for r in range(M_FIRST, M_LAST + 1):
        wr = W_FIRST + (r - M_FIRST)
        ws.cell(row=r, column=11, value=f'=IF($A{wr}="",0,MAX($B{wr},{EPS}))').fill = grey
        for col in range(GRID_FIRST, GRID_LAST + 1):
            cl, pc = L(col), L(col - 1)
            cap = f"{cl}${R_CAP}"
            if r == M_FIRST:
                offered, gate = cap, "TRUE"
            else:
                above_p = f"SUM({pc}${M_FIRST}:{pc}{r-1})"
                above_c = f"SUM({cl}${M_FIRST}:{cl}{r-1})"
                offered = f"MAX(0,{cap}-({above_p}-{above_c}))"
                # the previous wave must be at least `ft` done at the end of this sprint
                gate = f"{cl}{r-1}<=(1-{ft})*$K{r-1}+{TOL}"
            take = f"IF({pc}{r}-{offered}<={extra}+{TOL},{pc}{r},{offered})"
            f = f"=ROUND({pc}{r}-IF({gate},{take},0),6)"
            c = ws.cell(row=r, column=col, value=f)
            c.fill = grey
            c.number_format = "0.0"

    # sprint label and start date on the header of the wave table and of the item list
    # (date on the row above the header, label on the header row), label again under the Total row
    for hr in (W_HEAD, I_HEAD):
        for col in range(GRID_FIRST, GRID_LAST + 1):
            cl = L(col)
            d = ws.cell(row=hr - 1, column=col, value=f"={cl}${R_DATE}")
            d.number_format = "dd-mmm-yy"
            d.font = white
            d.fill = head
            d.alignment = center
            h = ws.cell(row=hr, column=col, value=f"={cl}${R_LABEL}")
            h.font = white
            h.fill = head
            h.alignment = center
    for col in range(GRID_FIRST, GRID_LAST + 1):
        f = ws.cell(row=W_TOTAL, column=col, value=f"={L(col)}${R_LABEL}")
        f.font = white
        f.fill = head
        f.alignment = center

    # conditional formats
    dark = PatternFill("solid", bgColor="1F3A5F", fgColor="1F3A5F")
    light = PatternFill("solid", bgColor="9DC3E6", fgColor="9DC3E6")
    orange = PatternFill("solid", bgColor="F4B183", fgColor="F4B183")
    ws.conditional_formatting.add(f"{G1}{W_FIRST}:{G2}{W_LAST}", FormulaRule(formula=[f"{G1}{W_FIRST}=1"], fill=dark))
    ws.conditional_formatting.add(f"{G1}{I_FIRST}:{G2}{I_LAST}", FormulaRule(formula=[f"{G1}{I_FIRST}=1"], fill=light))
    ws.conditional_formatting.add(f"{G1}{R_LABEL}:{G2}{R_LABEL}",
                                  FormulaRule(formula=[f'RIGHT({G1}{R_LABEL},2)="S0"'], fill=orange))
    over = PatternFill("solid", bgColor="F8CBAD", fgColor="F8CBAD")
    ws.conditional_formatting.add(f"{G1}{R_LOAD}:{G2}{R_PCT}",
                                  FormulaRule(formula=[f"{G1}${R_LOAD}>{G1}${R_CAP}+{TOL}"], fill=over, font=Font(bold=True, color="C00000")))
    ws.conditional_formatting.add(f"G{W_FIRST}:H{W_LAST}",
                                  FormulaRule(formula=[f'G{W_FIRST}="beyond grid"'], fill=PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE")))
    ws.conditional_formatting.add(f"H{I_FIRST}:H{I_LAST}",
                                  FormulaRule(formula=[f'LEFT(H{I_FIRST},2)="No"'], fill=PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE")))

    for r in list(range(W_FIRST, W_TOTAL + 1)) + list(range(I_FIRST, I_LAST + 1)):
        for col in range(1, 11):
            if not (r >= I_FIRST and col in (1, 3, 5)):
                ws.cell(row=r, column=col).alignment = Alignment(horizontal="center")

    # sizes
    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["D"].width = 22
    for col in "BCDEFGHIJ":
        ws.column_dimensions[col].width = 14
    ws.column_dimensions["K"].width = 17
    ws.column_dimensions[keycol].width = 18
    for i_ in range(3):
        ws.column_dimensions[L(DIST_COL + i_)].width = 22
    ws.sheet_properties.tabColor = "1F3A5F"
    return ws


# ---------------------------------------------------------------- commands

def parse_params(a):
    v = {"teams": a.teams, "people": a.people, "dpw": a.days_per_week, "weeks": a.weeks,
         "focus": a.focus, "s0": a.sprint0.lower() == "yes", "s0pct": a.sprint0_pct,
         "per_release": a.per_release, "fasttrack": a.fast_track, "maxover": a.max_overload}
    if a.start:
        try:
            v["start"] = datetime.strptime(a.start, "%Y-%m-%d")
        except ValueError:
            raise Fail("--start must look like 2026-11-16")
    else:  # next Monday
        t = date.today()
        v["start"] = datetime.combine(t + timedelta(days=(7 - t.weekday()) % 7 or 7), datetime.min.time())
    for k in ("teams", "people", "dpw", "weeks", "per_release"):
        if v[k] < 1:
            raise Fail(f"{k} must be at least 1")
    for k in ("focus", "s0pct", "fasttrack"):
        if not 0 <= v[k] <= 1:
            raise Fail("focus, sprint0-pct and fast-track are fractions between 0 and 1 (0.8 = 80%)")
    if not 0 <= v["maxover"] <= 0.1:
        raise Fail("max-overload is a fraction between 0 and 0.1 (0.1 = 10%)")
    if a.sprint0.lower() not in ("yes", "no"):
        raise Fail("--sprint0 must be yes or no")
    return v


def cmd_add_plan(a):
    v = parse_params(a)
    wb = open_wb(a.file)
    check_backlog_headers(wb)
    bk = None
    if PLAN in wb.sheetnames:
        if not a.regenerate:
            raise Fail("a 'Plan' tab already exists; refusing to replace it. "
                       "Ask the user, then re-run with --regenerate (a backup is saved first).")
        bk = backup(a.file)
        del wb[PLAN]
    build_plan(wb, v)
    wb.save(a.file)
    print(f"created '{PLAN}' tab in {a.file}" + (f" (backup: {bk.name})" if bk else ""))


def norm_text(x):
    """Same text Excel makes with `value&""`, compared case-insensitively."""
    if x is None:
        return ""
    if isinstance(x, float) and x == int(x):
        x = int(x)
    return str(x).lower()


def read_params(ws):
    g = lambda k: ws[P[k]].value
    s0 = str(g("s0") or "").strip().lower() == "yes"
    start = g("start")
    if isinstance(start, datetime):
        start = start.date()
    return {"teams": g("teams"), "people": g("people"), "dpw": g("dpw"), "weeks": g("weeks"),
            "focus": g("focus"), "s0": s0, "s0pct": g("s0pct"), "per_release": g("per_release"),
            "fasttrack": g("fasttrack") if is_num(g("fasttrack")) else 1.0,
            "maxover": g("maxover") if is_num(g("maxover")) else 0.0,
            "start": start}


def is_num(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def run_plan(path, sheet=PLAN):
    """Recompute a Plan tab in Python. Returns dict with sprints, waves, items."""
    wb = load_workbook(path)
    if sheet not in wb.sheetnames:
        raise Fail(f"no '{sheet}' tab: run add-plan first")
    prm = read_params(wb[sheet])
    fcol, fval = wb[sheet][FILTER_COL].value, wb[sheet][FILTER_VAL].value
    bws = wb[BACKLOG]
    h = {str(c.value).strip().lower(): c.column for c in bws[B_HEADER_ROW][:52] if c.value not in (None, "")}
    col = lambda n: h[n.lower()]
    full = prm["teams"] * prm["people"] * prm["dpw"] * prm["weeks"] * prm["focus"]
    # note: formula uses days per sprint = dpw * weeks
    pr = prm["per_release"]
    sprints, cum = [], 0.0
    for n in range(1, SPRINTS + 1):
        p = (n - 1) % pr
        cap = full * prm["s0pct"] if (prm["s0"] and p == 0) else full
        cum = round(cum + cap, 6)
        sprints.append({"n": n, "start": prm["start"] + timedelta(days=(n - 1) * 7 * prm["weeks"]),
                        "capacity": cap, "cum": cum,
                        "label": f"R{(n - 1) // pr + 1}-S{p + (0 if prm['s0'] else 1)}"})
    fc = h.get(str(fcol).strip().lower()) if fcol not in (None, "") else None
    filt = fc is not None and fval not in (None, "")
    items = []
    for r in range(B_FIRST, B_LAST + 1):
        pv = bws.cell(row=r, column=col("Priority")).value
        if filt and norm_text(bws.cell(row=r, column=fc).value) != norm_text(fval):
            continue
        if is_num(pv) and pv >= 1 and pv == int(pv):
            ev = bws.cell(row=r, column=col("Estimate (pd)")).value
            items.append({"key": int(pv) * 1000 + r, "row": r, "priority": int(pv),
                          "code": str(bws.cell(row=r, column=col("Code")).value or ""),
                          "title": str(bws.cell(row=r, column=col("Title")).value or ""),
                          "pd": float(ev) if is_num(ev) else 0.0, "no_estimate": not is_num(ev)})
    items.sort(key=lambda i: i["key"])
    planned_total = len(items)
    items = items[:ITEMS]
    # Fast tracking (same as the helper matrix of the Plan tab): per sprint the waves are served in
    # order; a wave takes capacity only if the wave before it is `fasttrack` done at the end of the sprint.
    wave_ids = sorted({i["priority"] for i in items})[:WAVES]
    pds = [sum(i["pd"] for i in items if i["priority"] == wv) for wv in wave_ids]
    need = [max(pd, EPS) for pd in pds]
    rem = [list(need)]                       # rem[s] = still to do at the end of sprint s (rem[0] = need)
    ft = prm["fasttrack"]
    extra = prm["maxover"] * full            # overload allowed: a share of the FULL sprint capacity
    for sp in sprints:
        prev, cur = rem[-1], []
        for k in range(len(need)):
            if k and not cur[k - 1] <= (1 - ft) * need[k - 1] + TOL:
                cur.append(prev[k])          # the previous wave is not far enough: wait
                continue
            offered = max(0.0, sp["capacity"] - (sum(prev[:k]) - sum(cur[:k])))
            take = prev[k] if prev[k] - offered <= extra + TOL else offered
            cur.append(round(prev[k] - take, 6))
        rem.append(cur)
        sp["planned"] = round(sum(prev) - sum(cur), 2)
        sp["overloaded"] = sp["planned"] > sp["capacity"] + 0.005
    waves = []
    for k, wv in enumerate(wave_ids):
        col_ = [rem[n][k] for n in range(1, SPRINTS + 1)]
        start = sum(1 for x in col_ if x >= need[k] - TOL) + 1
        end = sum(1 for x in col_ if x > TOL) + 1
        shared = sprints[end - 1] if end <= SPRINTS else None
        w = {"wave": wv, "pd": pds[k], "items": sum(1 for i in items if i["priority"] == wv),
             "start_n": start, "end_n": end, "sprints": end - start + 1,
             "start_label": sprints[start - 1]["label"] if start <= SPRINTS else "beyond grid",
             "end_label": sprints[end - 1]["label"] if end <= SPRINTS else "beyond grid",
             "start_date": sprints[start - 1]["start"] if start <= SPRINTS else None,
             "end_date": (sprints[end - 1]["start"] + timedelta(days=7 * prm["weeks"] - 1)) if end <= SPRINTS else None,
             "end_sprint_load": shared["planned"] if shared else None,
             "end_sprint_capacity": shared["capacity"] if shared else None}
        waves.append(w)
    return {"params": prm, "sprints": sprints, "waves": waves, "items": items,
            "planned_total": planned_total}


def cmd_recompute(a):
    res = run_plan(a.file, a.sheet)
    ser = lambda d: d.isoformat() if d else None
    out = [{k: (ser(v) if k.endswith("date") else v) for k, v in w.items()} for w in res["waves"]]
    if a.json:
        print(json.dumps({"waves": out, "planned_items": res["planned_total"]}, indent=2))
        return
    for w in out:
        load = (f", end sprint load {w['end_sprint_load']:g}/{w['end_sprint_capacity']:g} pd"
                if w["end_sprint_load"] is not None else "")
        print(f"wave {w['wave']}: {w['pd']:g} pd, {w['items']} item(s), {w['sprints']} sprint(s) "
              f"{w['start_label']} -> {w['end_label']} ({w['start_date']} .. {w['end_date']}){load}")
    if res["waves"]:
        last = res["waves"][-1]
        print(f"Total: {sum(w['pd'] for w in res['waves']):g} pd, {last['end_n']} sprint(s), "
              f"ends {ser(last['end_date'])}")
    else:
        print("No planned items (give the Backlog items a whole-number Priority).")
    noest = [i["code"] for i in res["items"] if i["no_estimate"]]
    if noest:
        print(f"Warning: no estimate (counted as 0 pd): {', '.join(noest)}")


def cmd_backup(a):
    open_wb(a.file)
    print(backup(a.file))


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("add-plan"); p.add_argument("--file", required=True)
    p.add_argument("--teams", type=int, default=1)
    p.add_argument("--people", type=int, default=5, help="people per team")
    p.add_argument("--days-per-week", type=int, default=5)
    p.add_argument("--weeks", type=int, default=2, help="sprint length in weeks")
    p.add_argument("--focus", type=float, default=0.8, help="0.8 = 80%%")
    p.add_argument("--sprint0", default="yes", help="yes|no")
    p.add_argument("--sprint0-pct", type=float, default=0.5)
    p.add_argument("--per-release", type=int, default=4, help="sprints per release")
    p.add_argument("--fast-track", type=float, default=0.75,
                   help="the next priority may start once the previous one is this share done: 0 to 1 (0.75 = 75%%)")
    p.add_argument("--max-overload", type=float, default=0.0,
                   help="extra share of a full sprint a wave may use to fit its work: 0 to 0.1 (0.1 = 10%%), default 0")
    p.add_argument("--start", help="YYYY-MM-DD, default: next Monday")
    p.add_argument("--regenerate", action="store_true", help="replace an existing Plan tab (backup first)")
    p.set_defaults(fn=cmd_add_plan)

    p = sub.add_parser("recompute"); p.add_argument("--file", required=True)
    p.add_argument("--sheet", default=PLAN, help="name of the Plan tab to read (default: Plan)")
    p.add_argument("--json", action="store_true")
    p.set_defaults(fn=cmd_recompute)

    p = sub.add_parser("backup"); p.add_argument("--file", required=True)
    p.set_defaults(fn=cmd_backup)

    a = ap.parse_args(argv)
    try:
        a.fn(a)
    except Fail as e:
        print(f"error: {e}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
