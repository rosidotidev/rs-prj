#!/usr/bin/env python3
"""Dev-only generator of the README images (not shipped): writes dev/assets/*.svg.
Run: python tools/build_assets.py [--png]   (--png renders PNG copies with headless Edge/Chrome)

Style "light cards" of the rs-tasks article (pale background, gradient title band with two
translucent circles, white rounded cards with a soft shadow, pill tags), with a spreadsheet
look: the title band is green and the workbook is drawn as an Excel-like window (title bar,
formula bar, column letters, row numbers, gridlines, sheet tabs). Each image carries its own opaque
background, so it reads the same on light and dark GitHub themes.
"""
import re
import shutil
import subprocess
import sys
from pathlib import Path
from xml.sax.saxutils import escape

OUT = Path(__file__).resolve().parents[1] / "assets"
SANS = "'Segoe UI','Inter','Helvetica Neue',Arial,sans-serif"
MONO = "'Cascadia Mono',Consolas,'DejaVu Sans Mono',monospace"
BG = "#F4F5FB"
NAVY, MUTE, LINE = "#1F2A55", "#5B6485", "#DDE1F0"
INDIGO, TEAL, ORANGE = "#4F35C8", "#0E9F86", "#D97706"
INDIGO_BG, TEAL_BG, ORANGE_BG, BLUE_BG = "#E9E4FC", "#DDF3EE", "#FDF0DC", "#E8ECFB"
GREEN_BG, GREEN = "#E4F4D8", "#5E8F1F"
RED, RED_BG = "#C0306B", "#FBE3EE"


def t(x, y, s, size=16, fill=NAVY, weight=400, anchor="start", mono=False, ls=None):
    a = f' letter-spacing="{ls}"' if ls else ""
    fam = MONO if mono else SANS
    return (f'<text x="{x}" y="{y}" font-family="{fam}" font-size="{size}" font-weight="{weight}" '
            f'fill="{fill}" text-anchor="{anchor}"{a}>{escape(s)}</text>')


def defs(W, H, band):
    return f'''<defs>
<linearGradient id="band" x1="0" y1="0" x2="1" y2="0.35"><stop offset="0" stop-color="#14502F"/><stop offset=".55" stop-color="#1B7A47"/><stop offset="1" stop-color="#26A869"/></linearGradient>
<linearGradient id="tealG" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#19B8A0"/><stop offset="1" stop-color="#0A7566"/></linearGradient>
<linearGradient id="indigoG" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#6B4DF0"/><stop offset="1" stop-color="#3E2AAE"/></linearGradient>
<linearGradient id="orangeG" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#F2A431"/><stop offset="1" stop-color="#D97706"/></linearGradient>
<linearGradient id="navyG" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#3A4A7C"/><stop offset="1" stop-color="#232C57"/></linearGradient>
<linearGradient id="heroBg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#103F26"/><stop offset=".6" stop-color="#1B7A47"/><stop offset="1" stop-color="#2DB574"/></linearGradient>
<filter id="shadow" x="-10%" y="-10%" width="120%" height="130%"><feDropShadow dx="0" dy="6" stdDeviation="8" flood-color="#1F2A55" flood-opacity=".14"/></filter>
<clipPath id="panel"><rect width="{W}" height="{H}" rx="22"/></clipPath>
</defs>'''


def svg(W, H, title, body):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {W} {H}" width="{W}" height="{H}" '
            f'role="img" aria-label="{escape(title)}"><title>{escape(title)}</title>{defs(W, H, 0)}'
            f'<g clip-path="url(#panel)"><rect width="{W}" height="{H}" fill="{BG}"/>{body}</g></svg>')


def band(W, title, sub, h=104):
    return (f'<rect width="{W}" height="{h}" fill="url(#band)"/>'
            f'<circle cx="{W-60}" cy="-8" r="150" fill="#fff" fill-opacity=".07"/>'
            f'<circle cx="{W-250}" cy="{h-4}" r="62" fill="#fff" fill-opacity=".07"/>'
            + t(40, 49, title, 31, "#fff", 700) + t(40, 79, sub, 16, "#D6F0E2", 400))


def card(x, y, w, h, r=20, fill="#fff", stroke=None, dash=None, sw=2):
    s = f' stroke="{stroke}" stroke-width="{sw}"' if stroke else ""
    s += f' stroke-dasharray="{dash}"' if dash else ""
    return f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{r}" fill="{fill}"{s} filter="url(#shadow)"/>'


def pill(x, y, w, label, fg, bg, h=24, size=12, mono=False, weight=700, ls=0.6):
    return (f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{h/2}" fill="{bg}"/>'
            + t(x + w / 2, y + h / 2 + size * 0.36, label, size, fg, weight, "middle", mono, None if mono else ls))


def circle_icon(cx, cy, r, bg):
    return f'<circle cx="{cx}" cy="{cy}" r="{r}" fill="{bg}"/>'


def link(x1, y, x2, color="#A3ADCB"):
    return (f'<path d="M{x1} {y} H{x2-4}" stroke="{color}" stroke-width="3" stroke-linecap="round" stroke-dasharray="1 7"/>'
            f'<polyline points="{x2-12},{y-7} {x2-3},{y} {x2-12},{y+7}" fill="none" stroke="{color}" stroke-width="3" '
            f'stroke-linecap="round" stroke-linejoin="round"/>')



XL = "#217346"      # spreadsheet green (title bar, active tab)
GRID, HDR = "#D4D7DD", "#EDEEF1"


def col_letter(i):
    return chr(ord("A") + i)


def xl_window(x, y, w, h, fname, formula, tabs, active, colw, rowh, nrows, bar=True):
    """Draw an Excel-like window. Returns (svg, ox, oy): top-left of cell A1, to draw cells on top."""
    tb, fb, ch, rw, tabh = 26, (26 if bar else 0), 22, 34, 26
    o = [f'<g filter="url(#shadow)"><rect x="{x}" y="{y}" width="{w}" height="{h}" rx="12" fill="#fff"/></g>',
         f'<clipPath id="c{x}_{y}"><rect x="{x}" y="{y}" width="{w}" height="{h}" rx="12"/></clipPath>',
         f'<g clip-path="url(#c{x}_{y})">',
         f'<rect x="{x}" y="{y}" width="{w}" height="{tb}" fill="{XL}"/>']
    for i, c in enumerate(("#fff", "#fff", "#fff")):
        o.append(f'<circle cx="{x+16+i*14}" cy="{y+tb/2}" r="4" fill="{c}" fill-opacity="{.85 - i*.25}"/>')
    o.append(t(x + w / 2, y + 17, fname, 12.5, "#fff", 600, "middle"))
    if bar:
        o.append(f'<rect x="{x}" y="{y+tb}" width="{w}" height="{fb}" fill="#F7F8FA"/>')
        o.append(f'<rect x="{x+8}" y="{y+tb+4}" width="34" height="18" rx="3" fill="#fff" stroke="{GRID}"/>')
        o.append(t(x + 25, y + tb + 17, "fx", 11.5, MUTE, 600, "middle", True))
        o.append(t(x + 52, y + tb + 17, formula, 11.5, NAVY, 400, mono=True))
    oy0 = y + tb + fb
    o.append(f'<rect x="{x}" y="{oy0}" width="{w}" height="{ch}" fill="{HDR}"/>')
    o.append(f'<rect x="{x}" y="{oy0}" width="{rw}" height="{ch}" fill="#E1E3E8"/>')
    cx = x + rw
    for i, cwid in enumerate(colw):
        o.append(f'<path d="M{cx+cwid} {oy0} V{oy0+ch+nrows*rowh}" stroke="{GRID}"/>')
        o.append(t(cx + cwid / 2, oy0 + 15, col_letter(i), 11.5, MUTE, 500, "middle"))
        cx += cwid
    oy = oy0 + ch
    o.append(f'<path d="M{x} {oy} H{x+w}" stroke="{GRID}"/>')
    o.append(f'<rect x="{x}" y="{oy}" width="{rw}" height="{nrows*rowh}" fill="{HDR}"/>')
    for r in range(nrows):
        yy = oy + r * rowh
        o.append(f'<path d="M{x} {yy+rowh} H{x+w}" stroke="{GRID}"/>')
        o.append(t(x + rw / 2, yy + rowh / 2 + 4, str(r + 1), 11.5, MUTE, 500, "middle"))
    ty = y + h - tabh
    o.append(f'<rect x="{x}" y="{ty}" width="{w}" height="{tabh}" fill="{HDR}"/>')
    tx = x + 10
    for name in tabs:
        tw = 14 + len(name) * 7.4
        on = name == active
        o.append(f'<rect x="{tx}" y="{ty}" width="{tw}" height="{tabh-2}" fill="{"#fff" if on else HDR}"/>')
        if on:
            o.append(f'<rect x="{tx}" y="{ty+tabh-4}" width="{tw}" height="3" fill="{XL}"/>')
        o.append(t(tx + tw / 2, ty + 17, name, 12, XL if on else MUTE, 700 if on else 400, "middle"))
        tx += tw + 4
    o.append("</g>")
    return "".join(o), x + rw, oy


def cell(ox, oy, colw, rowh, c, r, span=1, fill=None, stroke=None, dash=None):
    """Rectangle of the cell (c, r) spanning `span` columns."""
    x = ox + sum(colw[:c])
    w = sum(colw[c:c + span])
    y = oy + r * rowh
    st = f' stroke="{stroke}" stroke-width="1.6"' if stroke else ""
    st += f' stroke-dasharray="{dash}"' if dash else ""
    return f'<rect x="{x+1}" y="{y+1}" width="{w-2}" height="{rowh-2}" rx="2" fill="{fill or "none"}"{st}/>', x, y, w


# ------------------------------------------------------------------ 1. hero
def hero():
    W, H = 1280, 400
    b = [f'<rect width="{W}" height="{H}" fill="url(#heroBg)"/>',
         f'<circle cx="{W-70}" cy="-20" r="210" fill="#fff" fill-opacity=".07"/>',
         f'<circle cx="{W-330}" cy="{H-10}" r="90" fill="#fff" fill-opacity=".06"/>']
    b.append(t(72, 104, "AGENT SKILLS  ·  EXCEL", 14, "#BDF0D4", 700, mono=True, ls=3))
    b.append(t(70, 205, "rs-prj", 104, "#fff", 800))
    b.append(t(72, 258, "Backlog + sprint plan", 34, "#D6F0E2", 300))
    b.append(t(72, 304, "One Excel workbook. Two skills set it up.", 19, "#CDEBDB"))
    b.append(t(72, 330, "After that, formulas keep it alive: edit it by hand.", 19, "#CDEBDB"))
    for x, w, label, col in ((72, 206, "rs-prj-backlog", "#7BE0B0"), (296, 174, "rs-prj-plan", "#F2C46B")):
        b.append(f'<rect x="{x}" y="352" width="{w}" height="36" rx="18" fill="#fff" fill-opacity=".14" stroke="#fff" stroke-opacity=".3"/>')
        b.append(f'<circle cx="{x+20}" cy="370" r="5" fill="{col}"/>')
        b.append(t(x + 36, 375, label, 15, "#fff", 600, mono=True))
    colw = [112] + [56] * 8
    rowh, nrows = 30, 7
    wx, wy, ww, wh = 640, 44, 34 + sum(colw) + 4, 26 + 26 + 22 + 7 * 30 + 26
    win, ox, oy = xl_window(wx, wy, ww, wh, "backlog.xlsx", '=IF(AND(L$15>=$E24,L$15<=$F24),1,"")', ["Backlog", "Lists", "Plan"], "Plan", colw, rowh, nrows)
    b.append(win)
    labels = ["R1-S0", "R1-S1", "R1-S2", "R1-S3", "R2-S0", "R2-S1", "R2-S2", "R2-S3"]
    for i, lab in enumerate(labels):
        r, x, y, w = cell(ox, oy, colw, rowh, 1 + i, 0, fill=GREEN_BG if i % 4 == 0 else HDR)
        b.append(r + t(x + w / 2, y + 20, lab, 10.5, GREEN if i % 4 == 0 else NAVY, 700, "middle", True))
    b.append(t(ox + 8, oy + 20, "Sprint", 11.5, NAVY, 700))
    for i in range(8):
        if i % 4 == 0:
            for rr in range(1, nrows):
                r, *_ = cell(ox, oy, colw, rowh, 1 + i, rr, fill=GREEN_BG)
                b.append(r)
    for k, (s0, n, g, lab) in enumerate(((0, 2, "tealG", "W1"), (1, 1, "indigoG", "W2"), (2, 2, "orangeG", "W3"))):
        rr = 2 + k * 2
        b.append(t(ox + 8, oy + rr * rowh + 20, f"Wave {k+1}", 11.5, NAVY, 600))
        r, x, y, w = cell(ox, oy, colw, rowh, 1 + s0, rr, span=n, fill=f"url(#{g})")
        b.append(r + t(x + w / 2, y + 20, lab, 12, "#fff", 700, "middle"))
    return svg(W, H, "rs-prj: backlog and sprint plan skills", "".join(b))

# ------------------------------------------------------------------ 2. flow
def icon(kind, cx, cy):
    s = f'stroke="{TEAL}" stroke-width="2.8" fill="none" stroke-linecap="round" stroke-linejoin="round"'
    if kind == "chat":
        return (f'<path d="M{cx-20} {cy-15} h40 a8 8 0 0 1 8 8 v14 a8 8 0 0 1 -8 8 h-22 l-11 9 v-9 h-7 a8 8 0 0 1 -8 -8 v-14 a8 8 0 0 1 8 -8z" {s}/>'
                f'<circle cx="{cx-11}" cy="{cy}" r="2.4" fill="{TEAL}"/><circle cx="{cx}" cy="{cy}" r="2.4" fill="{TEAL}"/><circle cx="{cx+11}" cy="{cy}" r="2.4" fill="{TEAL}"/>')
    if kind == "table":
        return (f'<rect x="{cx-25}" y="{cy-18}" width="50" height="36" rx="6" {s}/><path d="M{cx-25} {cy-6} H{cx+25} M{cx-25} {cy+6} H{cx+25} M{cx-5} {cy-18} V{cy+18}" {s}/>')
    if kind == "sliders":
        g = ""
        for i, k in enumerate((-12, 0, 12)):
            g += f'<path d="M{cx-24} {cy+k} H{cx+24}" stroke="{TEAL}" stroke-width="2.8" fill="none" stroke-linecap="round"/><circle cx="{cx-12+i*12}" cy="{cy+k}" r="5" fill="#fff" stroke="{TEAL}" stroke-width="2.8"/>'
        return g
    if kind == "gantt":
        return (f'<rect x="{cx-25}" y="{cy-16}" width="28" height="9" rx="4.5" fill="{TEAL}"/><rect x="{cx-8}" y="{cy-4}" width="22" height="9" rx="4.5" fill="{INDIGO}"/>'
                f'<rect x="{cx+2}" y="{cy+8}" width="25" height="9" rx="4.5" fill="{ORANGE}"/>')
    return f'<path d="M{cx-20} {cy+20} l4 -13 l24 -24 a5 5 0 0 1 7 0 l3 3 a5 5 0 0 1 0 7 l-24 24z M{cx+2} {cy-14} l9 9" {s}/>'


def flow():
    W, H = 1200, 440
    b = [band(W, "From interview to a plan that edits itself", "Two skills set the workbook up, then Excel does the rest")]
    nodes = [("1", "Interview", "Prefix, extra columns,", "dropdown lists", "chat"),
             ("2", "Backlog tab", "Code, Title, Priority,", "Estimate (pd), checks", "table"),
             ("3", "Capacity", "Teams, people, sprint", "length, focus, sprint 0", "sliders"),
             ("4", "Plan tab", "Waves to sprints to", "dates, formulas only", "gantt"),
             ("5", "Edit by hand", "Change a cell in Excel,", "everything recalculates", "pencil")]
    nw, nh, ny = 184, 196, 190
    xs = [36 + i * 236 for i in range(5)]
    for a, c, label, fg, bg in ((0, 1, "RS-PRJ-BACKLOG", TEAL, TEAL_BG), (2, 3, "RS-PRJ-PLAN", INDIGO, INDIGO_BG),
                                (4, 4, "YOU, IN EXCEL", ORANGE, ORANGE_BG)):
        x1, x2 = xs[a], xs[c] + nw
        w = 170
        b.append(pill((x1 + x2) / 2 - w / 2, 128, w, label, fg, bg, 28, 12.5))
        b.append(f'<path d="M{x1} 176 V166 H{x2} V176" fill="none" stroke="{fg}" stroke-opacity=".55" stroke-width="2"/>')
    for i, (n, ttl, l1, l2, ic) in enumerate(nodes):
        x = xs[i]
        feat = i == 3
        b.append(card(x, ny, nw, nh, 24, "url(#tealG)" if feat else "#fff"))
        b.append(circle_icon(x + nw / 2, ny + 58, 36, "#ffffff2e" if feat else TEAL_BG))
        b.append(icon(ic, x + nw / 2, ny + 58).replace(TEAL, "#fff") if feat else icon(ic, x + nw / 2, ny + 58))
        b.append(f'<circle cx="{x+24}" cy="{ny+26}" r="13" fill="{NAVY if not feat else "#fff"}"/>')
        b.append(t(x + 24, ny + 31, n, 13, "#fff" if not feat else TEAL, 700, "middle", True))
        b.append(t(x + nw / 2, ny + 128, ttl, 20, "#fff" if feat else NAVY, 700, "middle"))
        b.append(t(x + nw / 2, ny + 154, l1, 13.5, "#D7F2EC" if feat else MUTE, 400, "middle"))
        b.append(t(x + nw / 2, ny + 173, l2, 13.5, "#D7F2EC" if feat else MUTE, 400, "middle"))
    for i in range(4):
        b.append(link(xs[i] + nw + 6, ny + 98, xs[i + 1] - 4))
    sx, ex, yb = xs[4] + nw / 2, xs[1] + nw / 2, ny + nh
    b.append(f'<path d="M{sx} {yb+4} V{yb+26} H{ex} V{yb+10}" fill="none" stroke="#A3ADCB" stroke-width="3" stroke-linecap="round" stroke-dasharray="1 7"/>')
    b.append(f'<polyline points="{ex-7},{yb+19} {ex},{yb+9} {ex+7},{yb+19}" fill="none" stroke="#A3ADCB" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/>')
    b.append(f'<rect x="380" y="{yb+14}" width="440" height="34" rx="17" fill="#fff" stroke="{LINE}" stroke-width="1.5"/>')
    b.append(t(600, yb + 37, "Routine edits stay in Excel. No skill needed.", 16, NAVY, 600, "middle"))
    return svg(W, H, "Flow: interview, Backlog tab, capacity, Plan tab, hand editing", "".join(b))


# ------------------------------------------------------------------ 3. anatomy
def anatomy():
    W, H = 1200, 700
    b = [band(W, "One workbook, three tabs", "Backlog and Lists hold the data, Plan is formulas only")]
    colw = [62, 96, 120, 70, 104, 96, 96, 70]
    rowh, nrows = 30, 7
    bx, by = 40, 136
    bw, bh = 34 + sum(colw) + 4, 26 + 26 + 22 + nrows * rowh + 26
    win, ox, oy = xl_window(bx, by, bw, bh, "backlog.xlsx", '=IF(AND(INDEX($A2:$AZ2,MATCH("Code",$A$1:$AZ$1,0))="",...', ["Backlog", "Info", "Lists", "Plan"], "Backlog", colw, rowh, nrows)
    b.append(win)
    heads = ["Code", "Title", "Description", "Priority", "Estimate (pd)", "Depends On", "Check", "Owner"]
    for c, name in enumerate(heads):
        extra = c == 7
        r, x, y, w = cell(ox, oy, colw, rowh, c, 0, fill=INDIGO_BG if extra else TEAL_BG, stroke=INDIGO if extra else None, dash="4 3" if extra else None)
        b.append(r + t(x + w / 2, y + 20, name, 11.5, INDIGO if extra else "#0A6F5E", 700, "middle"))
    rows = [["WP-01", "Login", "Sign in page", "1", "30", "", "", "Ann"],
            ["WP-02", "Search", "Find items", "1", "20", "", "", "Bob"],
            ["WP-03", "Export", "CSV and PDF", "2", "10", "WP-01", "", "Ann"],
            ["WP-04", "Reports", "Monthly view", "4", "70", "WP-03", "Priority gap.", ""]]
    for ri, row in enumerate(rows):
        for c, v in enumerate(row):
            bad = ri == 3 and c in (3, 6)
            if bad:
                r, *_ = cell(ox, oy, colw, rowh, c, 1 + ri, fill=RED_BG, stroke=RED)
                b.append(r)
            if v:
                x = ox + sum(colw[:c]) + 7
                b.append(t(x, oy + (1 + ri) * rowh + 20, v, 11.5, RED if bad else NAVY, 600 if bad else 400))
    b.append(f'<path d="M{ox+sum(colw[:7])+54} {oy+rowh+12} l5 6 l5 -6" stroke="{INDIGO}" stroke-width="2" fill="none" stroke-linecap="round" stroke-linejoin="round"/>')
    ly = by + bh + 22
    lx = bx + 6
    for label, fill, stroke, dash, w in (("Fixed columns, found by header name", TEAL_BG, TEAL, None, 262),
                                         ("Extra columns, yours", INDIGO_BG, INDIGO, "5 4", 150),
                                         ("Check: red cell + message", RED_BG, RED, None, 186)):
        b.append(f'<rect x="{lx}" y="{ly}" width="26" height="18" rx="4" fill="{fill}" stroke="{stroke}" stroke-width="1.4"' + (f' stroke-dasharray="{dash}"' if dash else "") + "/>")
        b.append(t(lx + 36, ly + 14, label, 13.5, MUTE))
        lx += 36 + w + 14
    b.append(t(bx + 6, ly + 44, "Headers in row 1, items from row 2, up to 500. The Info tab counts the rows with problems.", 13, MUTE))
    b.append(t(bx + 6, ly + 64, "Priority = wave: 1 first, the same number runs in parallel.", 13, MUTE))
    # Lists window
    lw = 340
    lcol = [120, 120]
    lwin, lx0, ly0 = xl_window(820, 136, lw, 24 + 20 + 3 * 22 + 24 + 4, "backlog.xlsx", "", ["Backlog", "Lists"], "Lists", lcol, 22, 3, bar=False)
    b.append(lwin)
    for c, (h, vals) in enumerate((("Owner", ["Ann", "Bob"]), ("Area", ["North", "South"]))):
        r, x, y, w = cell(lx0, ly0, lcol, 22, c, 0, fill=INDIGO_BG)
        b.append(r + t(x + w / 2, y + 15, h, 11.5, INDIGO, 700, "middle"))
        for vi, v in enumerate(vals):
            b.append(t(x + 7, ly0 + (1 + vi) * 22 + 15, v, 11.5, NAVY))
    b.append(t(820 + lw / 2, 136 + 24 + 20 + 3 * 22 + 24 + 22, "Lists feed the dropdowns", 12.5, MUTE, 400, "middle"))
    # Plan window
    py = 136 + 24 + 20 + 3 * 22 + 24 + 4 + 36
    pcol = [90, 56] + [22] * 6
    pwin, px0, py0 = xl_window(820, py, lw, 24 + 20 + 5 * 22 + 24 + 4, "backlog.xlsx", "", ["Backlog", "Plan"], "Plan", pcol, 22, 5, bar=False)
    b.append(pwin)
    for i, (k, v) in enumerate((("Teams", "1"), ("People", "5"), ("Filter column", "Phase"), ("Filter value", "Phase 1"))):
        b.append(t(px0 + 6, py0 + i * 22 + 15, k, 11.5, NAVY))
        r, x, y, w = cell(px0, py0, pcol, 22, 1, i, fill="#FFF6D6", stroke="#E7C44A")
        b.append(r + t(x + w / 2, y + 15, v, 11, "#8A6A00", 700, "middle", True))
    for i, (s0, n, g) in enumerate(((0, 3, "tealG"), (2, 2, "indigoG"), (3, 3, "orangeG"))):
        r, *_ = cell(px0, py0, pcol, 22, 2 + s0, i, span=n, fill=f"url(#{g})")
        b.append(r)
    b.append(t(820 + lw / 2, py + 24 + 20 + 5 * 22 + 24 + 22, "Plan: yellow cells = you edit. One tab per phase.", 12.5, MUTE, 400, "middle"))
    fy = 568
    b.append(card(40, fy, 1120, 100, 26))
    for i, (h, s2, fg) in enumerate((("Edit anything by hand", "Priority, estimate, titles, parameters", TEAL),
                                     ("Checks recalculate", "gaps, missing estimates, bad dependencies", INDIGO),
                                     ("The plan follows", "no skill needed for routine changes", ORANGE))):
        xx = 66 + i * 366
        b.append(f'<rect x="{xx-4}" y="{fy+22}" width="6" height="56" rx="3" fill="{fg}"/>')
        b.append(t(xx + 18, fy + 46, h, 17, NAVY, 700))
        b.append(t(xx + 18, fy + 72, s2, 13.5, MUTE))
    return svg(W, H, "Workbook anatomy: Backlog, Lists and Plan tabs", "".join(b))

# ------------------------------------------------------------------ 4. plan preview
def preview():
    W, H = 1200, 640
    b = [band(W, "What the plan computes", "Defaults: 1 team, 5 people, 10 working days per 2-week sprint, 80% focus, 4 sprints per release")]
    colw = [210] + [104] * 8
    rowh, nrows = 30, 8
    wx, wy = 40, 136
    ww, wh = 34 + sum(colw) + 4, 26 + 26 + 22 + nrows * rowh + 26
    win, ox, oy = xl_window(wx, wy, ww, wh, "backlog.xlsx", '=IF(AND(M$15>=$E24,M$15<=$F24),1,"")', ["Backlog", "Info", "Lists", "Plan"], "Plan", colw, rowh, nrows)
    b.append(win)
    labels = ["R1-S0", "R1-S1", "R1-S2", "R1-S3", "R2-S0", "R2-S1", "R2-S2", "R2-S3"]
    dates = ["16 Nov", "30 Nov", "14 Dec", "28 Dec", "11 Jan", "25 Jan", "8 Feb", "22 Feb"]
    caps = [20, 40, 40, 40, 20, 40, 40, 40]
    for rr in range(nrows):
        for i in range(8):
            if i % 4 == 0 and rr != 3:
                r, *_ = cell(ox, oy, colw, rowh, 1 + i, rr, fill=GREEN_BG)
                b.append(r)
    for i in range(8):
        cx = ox + sum(colw[:1 + i]) + colw[1 + i] / 2
        b.append(t(cx, oy + 20, labels[i], 12, NAVY, 700, "middle", True))
        b.append(t(cx, oy + rowh + 20, dates[i], 11.5, MUTE, 400, "middle"))
        b.append(t(cx, oy + 2 * rowh + 20, f"{caps[i]} pd", 11.5, NAVY, 600, "middle", True))
    b.append(t(ox + 8, oy + 20, "Sprint", 12, NAVY, 700))
    b.append(t(ox + 8, oy + rowh + 20, "Sprint start", 12, NAVY, 700))
    b.append(t(ox + 8, oy + 2 * rowh + 20, "Capacity (1 x 5 x 10 x 80%)", 12, NAVY, 700))
    b.append(t(ox + 8, oy + 3 * rowh + 20, "Waves", 12, MUTE, 700))
    waves = [("Priority 1", 0, 2, "tealG", "Wave 1 · 50 pd · 2 sprints"),
             ("Priority 2", 1, 1, "indigoG", "Wave 2 · 10 pd"),
             ("Priority 3", 2, 2, "orangeG", "Wave 3 · 70 pd · 2 sprints")]
    for k, (lab, s0, n, g, txt) in enumerate(waves):
        rr = 4 + k
        b.append(t(ox + 8, oy + rr * rowh + 20, lab, 12, NAVY, 600))
        r, x, y, w = cell(ox, oy, colw, rowh, 1 + s0, rr, span=n, fill=f"url(#{g})")
        b.append(r + t(x + w / 2, y + 20, txt, 11.5 if n == 1 else 12.5, "#fff", 700, "middle"))
    notes = [("Waves fill sprints in order", "The next wave takes the capacity the previous leaves.", TEAL),
             ("Sprint 0 runs at 50% capacity", "First sprint of every release, optional.", GREEN),
             ("Same-wave items share capacity", "An approximation: no order inside a wave.", ORANGE)]
    for i, (h, s2, c) in enumerate(notes):
        xx = 40 + i * 380
        b.append(card(xx, 512, 360, 92, 22))
        b.append(f'<rect x="{xx+18}" y="{512+22}" width="6" height="48" rx="3" fill="{c}"/>')
        b.append(t(xx + 38, 512 + 42, h, 15.5, NAVY, 700))
        b.append(t(xx + 38, 512 + 66, s2, 12.5, MUTE))
    return svg(W, H, "Plan preview: waves over sprints with sprint 0", "".join(b))

FILES = {"hero": hero, "flow": flow, "workbook-anatomy": anatomy, "plan-preview": preview}


def browser():
    for p in (r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
              r"C:\Program Files\Google\Chrome\Application\chrome.exe",
              shutil.which("chromium") or "", shutil.which("google-chrome") or ""):
        if p and Path(p).exists():
            return p
    return None


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    for name, fn in FILES.items():
        s = fn()
        (OUT / f"{name}.svg").write_text(s, encoding="utf-8")
        print(f"{name}.svg  {len(s)/1024:.0f} KB")
    if "--png" in sys.argv:
        br = browser()
        if not br:
            sys.exit("no Edge/Chrome found for --png")
        for name in FILES:
            svg_path = OUT / f"{name}.svg"
            head = svg_path.read_text(encoding="utf-8")
            w, h = re.search(r'width="(\d+)" height="(\d+)"', head).groups()
            tmp = OUT / f"_{name}.html"
            tmp.write_text(f'<html><body style="margin:0;background:transparent">{head}</body></html>', encoding="utf-8")
            png = OUT / f"{name}.png"
            subprocess.run([br, "--headless", "--disable-gpu", "--hide-scrollbars", "--default-background-color=00000000",
                            f"--window-size={w},{h}", "--force-device-scale-factor=1",
                            f"--screenshot={png}", tmp.as_uri()], check=True, capture_output=True, timeout=120)
            tmp.unlink()
            print(f"{name}.png  {png.stat().st_size/1024:.0f} KB")


if __name__ == "__main__":
    main()
