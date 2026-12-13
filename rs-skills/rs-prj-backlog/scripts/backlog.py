#!/usr/bin/env python3
"""backlog.py - create and extend the Backlog workbook (Python 3 + openpyxl only).

Commands (all print plain text; add --json where noted for machine output):

  init            --file F --prefix P [--digits N] [--separator S] [--column NAME]... [--list NAME=a,b,c]...
  add-rows        --file F (--json-file J | --json TEXT)       rows = list of {header: value}
  add-column      --file F --name N [--list a,b,c]
  add-list-value  --file F --list NAME --value V
  check           --file F [--json]
  backup          --file F

Safety rules (the user edits the workbook by hand, so we never fight them):
  * Only APPEND. Existing typed cells are never overwritten, moved or deleted.
  * add-rows writes into the first completely empty rows and refuses otherwise.
  * Before any structural change (add-column, add-list-value) a backup copy is
    saved next to the file: <name>.backup-YYYYMMDD-HHMMSS.xlsx
  * Saving with openpyxl drops cached formula results; Excel recalculates when
    the file is opened.

Layout (see templates/template.xlsx): `Backlog` has the headers in row 1 and
data from row 2, headers are found by NAME in columns A:AZ, checks cover rows
2..501. The `Info` tab holds the code prefix (B2), the issue counter (B3), the digits of
the auto-assigned number (B4, default 2) and the separator (B5, default "-").

Codes: any text is accepted when typed by hand (only a comma is refused, because
it separates `Depends On`). Only the auto-assigned code follows prefix, separator
and digits, e.g. WP-01, BBB-001, FEAT.007.
"""
import argparse
import json
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

HEADER_ROW = 1
FIRST_ROW = 2
LAST_ROW = 501
MAX_COL = 52  # AZ
LIST_FIRST = 2
LIST_LAST = 101  # up to 100 values per list
SHEET = "Backlog"
LISTS = "Lists"
INFO = "Info"
CHECK = "Check"
PREFIX_CELL = "B2"      # on the Info tab
DIGITS_CELL = "B4"
SEP_CELL = "B5"
TEMPLATE = Path(__file__).resolve().parent.parent / "templates" / "template.xlsx"


class Fail(Exception):
    pass


# ---------------------------------------------------------------- helpers

def headers(ws):
    """{header name: column index} read from the header row (case kept)."""
    return {str(c.value).strip(): c.column
            for c in ws[HEADER_ROW][:MAX_COL] if c.value not in (None, "")}


def find_header(h, name):
    for k, v in h.items():
        if k.lower() == name.strip().lower():
            return k, v
    return None, None


def open_wb(path):
    p = Path(path)
    if not p.exists():
        raise Fail(f"file not found: {p}")
    wb = load_workbook(p)
    if SHEET not in wb.sheetnames:
        raise Fail(f"no '{SHEET}' tab in {p}")
    return wb


def backup(path):
    p = Path(path)
    stamp = f"{datetime.now():%Y%m%d-%H%M%S}"
    dst = p.with_name(f"{p.stem}.backup-{stamp}{p.suffix}")
    n = 1
    while dst.exists():  # never overwrite an older backup
        n += 1
        dst = p.with_name(f"{p.stem}.backup-{stamp}-{n}{p.suffix}")
    shutil.copy2(p, dst)
    return dst


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def list_validation(list_col_letter):
    rng = f"${list_col_letter}${LIST_FIRST}:${list_col_letter}${LIST_LAST}"
    f = f"OFFSET({LISTS}!${list_col_letter}${LIST_FIRST},0,0,MAX(1,COUNTA({LISTS}!{rng})),1)"
    dv = DataValidation(type="list", formula1=f, allow_blank=True, showDropDown=False)
    return dv


# ---------------------------------------------------------------- lists

def lists_headers(wl):
    return {str(c.value).strip(): c.column
            for c in wl[1][:MAX_COL] if c.value not in (None, "")}


def ensure_list(wb, name, values=()):
    """Create/extend a column on Lists; return its column letter."""
    wl = wb[LISTS]
    lh = lists_headers(wl)
    k, ci = find_header(lh, name)
    if ci is None:
        ci = (max(lh.values()) + 1) if lh else 1
        if ci > MAX_COL:
            raise Fail("Lists tab is full")
        c = wl.cell(row=1, column=ci, value=name.strip())
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4B5568")
        wl.column_dimensions[get_column_letter(ci)].width = 22
    existing = [wl.cell(row=r, column=ci).value for r in range(LIST_FIRST, LIST_LAST + 1)]
    have = {str(v).strip().lower() for v in existing if v not in (None, "")}
    free = [r for r in range(LIST_FIRST, LIST_LAST + 1)
            if wl.cell(row=r, column=ci).value in (None, "")]
    for v in values:
        v = str(v).strip()
        if not v or v.lower() in have:
            continue
        if not free:
            raise Fail(f"list '{name}' is full ({LIST_LAST - LIST_FIRST + 1} values)")
        wl.cell(row=free.pop(0), column=ci, value=v)
        have.add(v.lower())
    return get_column_letter(ci)


def attach_dropdown(ws, col_idx, list_letter):
    dv = list_validation(list_letter)
    ws.add_data_validation(dv)
    L = get_column_letter(col_idx)
    dv.add(f"{L}{FIRST_ROW}:{L}{LAST_ROW}")


# ---------------------------------------------------------------- commands

def cmd_init(a):
    dst = Path(a.file)
    if dst.exists():
        raise Fail(f"{dst} already exists; refusing to overwrite (pick another name)")
    if not TEMPLATE.exists():
        raise Fail(f"template missing: {TEMPLATE}")
    dst.parent.mkdir(parents=True, exist_ok=True)
    wb = load_workbook(TEMPLATE)
    ws = wb[SHEET]
    if a.digits < 1:
        raise Fail("--digits must be at least 1")
    if "," in a.separator or a.separator != a.separator.strip():
        raise Fail("--separator must not contain a comma or leading/trailing spaces")
    prefix = re.sub(r"[^A-Za-z0-9]", "", a.prefix)  # an empty prefix is allowed only when asked for
    info = wb[INFO]
    info[PREFIX_CELL] = prefix.upper()
    info[DIGITS_CELL] = a.digits
    info[SEP_CELL] = a.separator
    lists = {}
    for spec in a.list or []:
        name, _, vals = spec.partition("=")
        lists[name.strip()] = [v for v in vals.split(",") if v.strip()]
    for name in a.column or []:
        add_column(wb, name)
    for name, vals in lists.items():
        letter = ensure_list(wb, name, vals)
        _, ci = find_header(headers(ws), name)
        if ci:  # a list that matches a column becomes its dropdown
            attach_dropdown(ws, ci, letter)
    wb.save(dst)
    print(f"created {dst} (prefix '{prefix.upper()}', {a.digits} digits, "
          f"separator '{a.separator}')")


def add_column(wb, name, list_values=None):
    ws = wb[SHEET]
    name = name.strip()
    h = headers(ws)
    if find_header(h, name)[1]:
        raise Fail(f"column '{name}' already exists")
    ci = max(h.values()) + 1
    if ci > MAX_COL:
        raise Fail("no room for more columns (limit AZ)")
    src = ws.cell(row=HEADER_ROW, column=max(h.values()))
    c = ws.cell(row=HEADER_ROW, column=ci, value=name)
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="4B5568")  # extra columns: lighter than fixed ones
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.column_dimensions[get_column_letter(ci)].width = 18
    thin = Side(style="thin", color="C9CED8")
    for r in range(FIRST_ROW, LAST_ROW + 1):
        ws.cell(row=r, column=ci).border = Border(bottom=thin)
    if list_values is not None:
        letter = ensure_list(wb, name, list_values)
        attach_dropdown(ws, ci, letter)
    return ci


def cmd_add_column(a):
    wb = open_wb(a.file)
    bk = backup(a.file)
    vals = [v for v in a.list.split(",") if v.strip()] if a.list is not None else None
    add_column(wb, a.name, vals)
    wb.save(a.file)
    print(f"added column '{a.name.strip()}' (backup: {bk.name})")


def cmd_add_list_value(a):
    wb = open_wb(a.file)
    bk = backup(a.file)
    wl = wb[LISTS]
    existed = find_header(lists_headers(wl), a.list)[1] is not None
    letter = ensure_list(wb, a.list, [a.value])
    ws = wb[SHEET]
    _, ci = find_header(headers(ws), a.list)
    if not existed and ci:
        attach_dropdown(ws, ci, letter)
    wb.save(a.file)
    print(f"list '{a.list}': added '{a.value}' (backup: {bk.name})")


def code_settings(wb):
    """(prefix, digits, separator) from the Info tab, with defaults for older workbooks."""
    if INFO not in wb.sheetnames:
        return "ITEM", 2, "-"
    info = wb[INFO]
    prefix = info[PREFIX_CELL].value
    prefix = "ITEM" if prefix is None and info[DIGITS_CELL].value is None else str(prefix or "")
    d = info[DIGITS_CELL].value
    digits = int(d) if is_num(d) and d >= 1 else 2
    sep = info[SEP_CELL].value
    if sep is None:  # an empty separator is not stored by Excel/openpyxl
        sep = "" if is_num(d) else "-"
    return prefix, digits, str(sep)


def code_pattern(prefix, sep="-"):
    """Codes shaped <prefix><sep><digits> (any width) count towards the counter."""
    return re.compile(rf"^{re.escape(prefix + sep)}(\d+)$" if prefix else r"^(\d+)$", re.I)


def next_code(ws, hc, prefix, sep="-"):
    pat = code_pattern(prefix, sep)
    top = 0
    for r in range(FIRST_ROW, LAST_ROW + 1):
        m = pat.match(str(ws.cell(row=r, column=hc).value or ""))
        if m:
            top = max(top, int(m.group(1)))
    return top


def cmd_add_rows(a):
    wb = open_wb(a.file)
    ws = wb[SHEET]
    h = headers(ws)
    data = json.loads(Path(a.json_file).read_text(encoding="utf-8")) if a.json_file else json.loads(a.json)
    if isinstance(data, dict):
        data = [data]
    kc = find_header(h, "Code")[1]
    prefix, digits, sep = code_settings(wb)
    counter = next_code(ws, kc, prefix, sep)
    pat = code_pattern(prefix, sep)
    data_cols = [ci for name, ci in h.items() if name != CHECK]

    def row_empty(r):
        return all(ws.cell(row=r, column=ci).value in (None, "") for ci in data_cols)

    r = FIRST_ROW
    written = []
    for item in data:
        while r <= LAST_ROW and not row_empty(r):
            r += 1
        if r > LAST_ROW:
            raise Fail(f"no empty row left (checks cover rows {FIRST_ROW}-{LAST_ROW})")
        cells = {}
        for key, v in item.items():
            name, ci = find_header(h, key)
            if ci is None:
                raise Fail(f"unknown column '{key}' (known: {', '.join(h)})")
            if name == CHECK:
                raise Fail("the Check column is a formula; do not write to it")
            cells[ci] = v
        if kc not in cells or cells[kc] in (None, ""):
            counter += 1
            cells[kc] = (f"{prefix}{sep}" if prefix else "") + f"{counter:0{digits}d}"
        else:  # typed code: kept as is; it only moves the counter when it has the auto shape
            m = pat.match(str(cells[kc]).strip())
            if m:
                counter = max(counter, int(m.group(1)))
        for ci, v in cells.items():
            ws.cell(row=r, column=ci, value=v)
        written.append((r, cells[kc]))
        r += 1
    wb.save(a.file)
    print(f"added {len(written)} row(s): " + ", ".join(f"row {r} = {c}" for r, c in written))


# ---------------------------------------------------------------- check

def run_check(path):
    """Recompute the workbook's Check column in Python (same rules as the formulas)."""
    wb = load_workbook(path)
    ws = wb[SHEET]
    h = headers(ws)
    need = ["Code", "Title", "Priority", "Estimate (pd)", "Depends On"]
    idx = {}
    for n in need:
        k, ci = find_header(h, n)
        if ci is None:
            raise Fail(f"fixed column '{n}' is missing from row {HEADER_ROW}")
        idx[n] = ci
    rows = []
    for r in range(FIRST_ROW, LAST_ROW + 1):
        g = lambda n: ws.cell(row=r, column=idx[n]).value
        rows.append((r, g("Code"), g("Title"), g("Priority"), g("Estimate (pd)"), g("Depends On")))
    blank = lambda v: v is None or v == ""
    codes = [str(c).strip().lower() if not blank(c) else "" for _, c, *_ in rows]
    pris = [p for *_, p, _, _ in rows]
    issues = {}
    for (r, code, title, pri, est, dep), lc in zip(rows, codes):
        if blank(code) and blank(title):
            continue
        msg = []
        if blank(code):
            msg.append("Missing code.")
        else:
            if codes.count(lc) > 1:
                msg.append("Duplicate code.")
            if "," in str(code):
                msg.append("Comma not allowed in code.")
        if is_num(pri):
            if pri < 1 or pri != int(pri):
                msg.append("Priority must be a whole number.")
            elif pri > 1 and not any(is_num(p) and p == pri - 1 for p in pris):
                msg.append("Priority gap.")
        else:
            msg.append("Priority must be a whole number.")
        if is_num(est):
            if est < 0:
                msg.append("Negative estimate.")
        else:
            msg.append("Missing estimate.")
        if not blank(dep):
            d = str(dep).replace(" ", "").lower()
            wrapped = "," + d + ","
            hit = [bool(c) and ("," + c + ",") in wrapped for c in codes]
            if d.count(",") + 1 != sum(hit):
                msg.append("Unknown dependency.")
            if is_num(pri) and any(
                    ht and is_num(p) and p >= pri for ht, p in zip(hit, pris)):
                msg.append("Dependency is not an earlier priority.")
        if msg:
            issues[r] = (str(code or ""), " ".join(msg))
    return issues


def cmd_check(a):
    issues = run_check(a.file)
    if a.json:
        print(json.dumps({"issues": len(issues),
                          "rows": {str(r): {"code": c, "message": m} for r, (c, m) in issues.items()}},
                         indent=2))
    else:
        for r, (c, m) in issues.items():
            print(f"row {r} [{c or '-'}]: {m}")
        print(f"Issues: {len(issues)}")


def cmd_backup(a):
    open_wb(a.file)
    print(backup(a.file))


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("init"); p.add_argument("--file", required=True)
    p.add_argument("--prefix", default="ITEM", help='letters/digits; "" = no prefix')
    p.add_argument("--digits", type=int, default=2, help="digits of the auto number (2 -> 01, 3 -> 001)")
    p.add_argument("--separator", default="-", help='between prefix and number (default "-", may be empty)')
    p.add_argument("--column", action="append", help="extra column name (repeatable)")
    p.add_argument("--list", action="append", help="NAME=a,b,c dropdown list (repeatable)")
    p.set_defaults(fn=cmd_init)

    p = sub.add_parser("add-rows"); p.add_argument("--file", required=True)
    g = p.add_mutually_exclusive_group(required=True)
    g.add_argument("--json-file"); g.add_argument("--json")
    p.set_defaults(fn=cmd_add_rows)

    p = sub.add_parser("add-column"); p.add_argument("--file", required=True)
    p.add_argument("--name", required=True)
    p.add_argument("--list", help="comma separated values: makes a dropdown")
    p.set_defaults(fn=cmd_add_column)

    p = sub.add_parser("add-list-value"); p.add_argument("--file", required=True)
    p.add_argument("--list", required=True); p.add_argument("--value", required=True)
    p.set_defaults(fn=cmd_add_list_value)

    p = sub.add_parser("check"); p.add_argument("--file", required=True)
    p.add_argument("--json", action="store_true")
    p.set_defaults(fn=cmd_check)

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
