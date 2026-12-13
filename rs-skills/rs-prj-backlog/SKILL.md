---
name: rs-prj-backlog
description: Create a backlog of activities in an Excel workbook (Backlog and Lists tabs, with dropdowns and built-in checks) by interviewing the user, then add rows or columns safely. Use when asked to start or extend a project backlog, list the activities of a project, or create the backlog workbook that rs-prj-plan turns into a sprint plan, also in Italian (e.g. "crea il backlog", "aggiungi attività al backlog", "nuova colonna nel backlog").
---

# Project backlog in Excel

Help the user create a backlog of activities in one Excel workbook. The skill
is for the **start** and for **big changes**. After that the workbook stands
alone: the user edits it by hand and every check recalculates through
formulas, so never ask the user to call this skill for a routine edit
(changing a priority, an estimate or a title).

Talk to the user in their language. Everything written to files (workbook
headers, list values the user did not type, notes) stays in English unless the
user gives other text. Keep it simple: do not add steps, columns or concepts
the user did not ask for.

## What the workbook contains

`Backlog` tab, headers in row 1 (nothing above them), data from row 2:

| Column | Meaning |
|---|---|
| Code | auto-assigned as `<prefix><separator><number>` (e.g. `WP-01`, `BBB-001`); any code can also be typed by hand (e.g. `FEAT.7`, `A1`), only a comma is refused |
| Title | short |
| Description | one or two sentences |
| Priority | whole number, `1` = first; the same number = can run in parallel; no gaps |
| Estimate (pd) | effort in person-days, **typed by the user** |
| Depends On | optional; Codes of items that must come in an earlier priority, comma separated |
| Check | formula: shows what is wrong with the row (do not type here) |

Then any **extra columns** the user chose (Notes, Owner, Area, ...). They are
informational only: no formula uses them. A column with a fixed set of values
gets a dropdown fed by the `Lists` tab (one column per list, header = list
name). The small `Info` tab holds the code prefix (B2), the number of rows with a
problem (B3), the digits of the auto number (B4) and the separator (B5); the offending cells turn red. Never move the `Info` cells.

The checks flag: Priority not a whole number or with a gap, missing or negative
estimate, `Depends On` pointing to an unknown code or to an item of the same or
a later priority, duplicate or missing Code. Headers are found by name, so
the user may reorder or add columns freely; the fixed headers must keep their
names.

## The script

`scripts/backlog.py` in this skill's folder (installed copies:
`.claude/skills/rs-prj-backlog/` or `.github/skills/rs-prj-backlog/`). Needs
Python 3 and `openpyxl` (`pip install openpyxl`). Use `python` or `python3`,
whichever works. Run `python scripts/backlog.py <command> --help` if unsure.

| Command | Use |
|---|---|
| `init --file F --prefix P [--digits N] [--separator S] [--column NAME]... [--list NAME=a,b,c]...` | create a new workbook (refuses to overwrite) |
| `add-rows --file F --json '[{"Title": "...", "Priority": 1}]'` (or `--json-file J`) | append rows; Code is assigned if omitted |
| `add-column --file F --name N [--list a,b,c]` | add an extra column, optionally with a dropdown |
| `add-list-value --file F --list NAME --value V` | add a value to a dropdown list |
| `check --file F` | recompute the checks and print the problems |
| `backup --file F` | save a backup copy next to the file |

Safety, always:

- The script only **appends**. It never overwrites, moves or deletes what the
  user typed. `add-rows` writes only into completely empty rows.
- `add-column` and `add-list-value` save a backup copy first
  (`<name>.backup-<date>-<time>.xlsx`); tell the user it exists.
- If the user may have the workbook open in Excel, ask them to close it before
  any command that writes; the file is locked otherwise.
- Saving drops the stored formula results; Excel recalculates on opening.
  Mention it if the user asks why numbers appear only after opening.
- Never edit the `Check` column or the formulas. Never rename a fixed header.

## Create a backlog

1. Ask where the workbook should live and its name (suggest `backlog.xlsx` in
   the project root). If the file exists, do not overwrite it: ask whether to
   extend it (see below) or choose another name.
2. Interview the user, one question at a time, in plain words:
   - A **code prefix** for the items (e.g. `WP`, `FEAT`) and how many **digits** the
     number has (default 2: `WP-01`; 3: `WP-001`). Say that any code can also be
     typed by hand (`FEAT.7`, `A1`); only a comma is not allowed. Ask for a
     different separator or no prefix only if the user wants it.
   - Which **extra columns** they want, if any, e.g. Notes, Owner, Area,
     Category. Suggest none if they have no idea; they can be added later.
   - For each extra column: does it have a **fixed set of values**? If yes,
     get the values (this becomes a dropdown).
3. Run `init` with the answers. Run `check` once and confirm the workbook opens
   with 0 issues.
4. Tell the user in two or three lines what they got and that from now on they
   can edit everything by hand in Excel.
5. **Offer** help to enter the activities: "Do you want to dictate the
   activities and I add them, or will you type them in Excel yourself?" Never
   force it. If they dictate: collect title, description and (if they know it)
   priority, depends on and extra values; use `add-rows`. Do not invent
   estimates. If they give none, leave it blank: the Check column will flag it
   and they fill it in by hand. Do not make up priorities either; ask.
6. After adding rows run `check` and report the problems in plain words
   (which row, what is wrong); offer to fix only what the user asks.

## Later changes

- "Add a column / a dropdown value / more rows": use the matching command (the
  backup is automatic for structure changes).
- "Change a priority or an estimate": tell the user to change the cell in
  Excel; nothing else is needed. If they insist on you doing it, edit just
  that cell with `openpyxl` after a `backup`, leaving everything else as is.
- "Are there problems?": run `check`.
- The sprint plan is a separate skill, `rs-prj-plan`, that reads this
  workbook. Mention it when the backlog is ready.

## Limits

Checks, formats and `add-rows` cover rows 2 to 501 (500 items), the headers
must be in columns A to AZ, and a list holds up to 100 values.

## Typical requests

- `/rs-prj-backlog create the backlog`
- `/rs-prj-backlog add three activities`
- `/rs-prj-backlog add a column Owner with Ann, Bob`
- `/rs-prj-backlog check the backlog`
