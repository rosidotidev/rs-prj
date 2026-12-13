<p align="center">
  <img src="assets/hero.svg" alt="rs-prj: backlog and sprint plan skills" width="100%">
</p>

# rs-prj skills

Two agent skills that build a **backlog of activities** and a **sprint plan** inside one Excel workbook, for Claude Code and GitHub Copilot.

| Skill | What it does |
|---|---|
| `rs-prj-backlog` | Interviews you and creates the `Backlog`, `Info` and `Lists` tabs, with dropdowns and built-in checks. Can add rows, columns and list values safely. |
| `rs-prj-plan` | Reads the backlog, interviews you for the team capacity and adds a `Plan` tab made only of formulas. |

## The problem

Planning tools either live in a server or in someone's head. Here the plan lives in a plain `.xlsx` file. The skills help you at the **start** and for **big changes**. After that the workbook stands alone: you change a priority, an estimate or the number of teams by hand and everything recalculates through formulas. No skill call is needed for routine edits.

<p align="center">
  <img src="assets/flow.svg" alt="Flow: interview, Backlog tab, capacity, Plan tab, hand editing" width="100%">
</p>

## The workbook

<p align="center">
  <img src="assets/workbook-anatomy.svg" alt="Workbook anatomy: Backlog, Lists and Plan tabs" width="100%">
</p>

### Backlog tab

Headers in row 1, items from row 2 (up to 500); a small `Info` tab holds the code prefix and the issue counter. Columns are found by **header name**, so you may reorder or add columns freely; the fixed headers must keep their names.

| Column | Meaning |
|---|---|
| Code | `<prefix>-<nn>`, prefix chosen by you (e.g. `WP-01`) |
| Title | short |
| Description | one or two sentences |
| Priority | whole number, `1` = first; the same number runs in parallel; no gaps |
| Estimate (pd) | effort in person-days, **typed by you** (the skills never estimate) |
| Depends On | optional, codes separated by commas |
| Check | formula that says what is wrong with the row |

Extra columns (Notes, Owner, Area, ...) are chosen in the interview and are informational only. A column with a fixed set of values gets a dropdown fed by the `Lists` tab (one column per list).

**Checks** (formulas, no script needed): Priority not a whole number or with a gap, missing or negative estimate, `Depends On` pointing to an unknown code or to an item of the same or a later priority, duplicate or missing Code. Bad cells turn red and cell `B3` of the `Info` tab counts the rows with problems.

### Plan tab

Formulas only. Change the yellow cells, or the Backlog, and the plan recalculates.

| Parameter | Default |
|---|---|
| Number of teams | 1 |
| People per team | 5 |
| Working days per week | 5 |
| Sprint length (weeks) | 2 |
| Focus factor | 80% |
| Include sprint 0 / its capacity | Yes / 50% |
| Sprints per release | 4 |
| Fast tracking | 75% |
| Max overload | 0% (max 10%) |
| Next release start date | next Monday |

Capacity per sprint = teams x people x working days x focus factor (sprint 0 is multiplied by its percentage). **Priority is the wave.** Waves are served in order, sprint by sprint (see below). Sprints are labelled `R<release>-S<n>`; sprint 0 is the first sprint of each release.

#### Fast tracking

The next priority may start in a sprint once the previous one is at least this share done (default **75%**), and then it takes all the capacity still free in that sprint. **100%** = the previous one must be complete. Example, 40 pd sprint, waves of 10 / 20 / 20 pd: wave 1 finishes (10), wave 2 takes 20, wave 3 takes the last 10 and finishes in the next sprint. Waves therefore fill the sprints without gaps, which is optimistic about dependencies: it is a **risk dial, not a guarantee**, because the plan does not read `Depends On`. With a single shared capacity pool the threshold changes the plan only in some cases; try different values on your numbers. The grid shows the planned load per sprint.

#### Max overload

How far a sprint may go above its capacity, as a share of a **full** sprint (0% to 10%, default **0%** = off), when that lets a piece of work fit. Example: a wave still needs 10 pd and the sprint has 9 pd free; with 10% of a 40 pd sprint (4 pd) the 10 pd stay in this sprint instead of 1 pd spilling over. It is applied on top of fast tracking, and an overloaded sprint is shown in orange on the load row. Use it only when the team agrees to stretch a little.

#### Item codes

The code is auto-assigned as `<prefix><separator><digits>` (for example `WP-01`, `BBB-001`, `FEAT.007`); you choose prefix, digits and separator. Codes typed by hand can be anything (`A1`, `FEAT.7`); the only forbidden character is a **comma**, because it separates the codes in `Depends On`.

<p align="center">
  <img src="assets/plan-preview.svg" alt="Plan preview: waves over sprints with sprint 0" width="100%">
</p>

**Limits and approximations**

- 40 sprints, 40 waves, 100 planned items, Backlog rows 2 to 501. The tab shows a red warning when a limit is exceeded.
- The wave table and the item list repeat the sprint label and start date above the coloured columns, so you can read them without scrolling back to the top grid (no freeze panes).
- **One plan per phase:** the Plan tab has two yellow cells, a Backlog column name (for example `Phase`) and a value (for example `Fase 1`). The plan then considers only the rows with that value; empty cells mean the whole backlog. To plan more phases, duplicate the Plan tab by hand (right click, Move or Copy, Create a copy), rename it and change the two cells: each copy keeps its own parameters and start date. Phases are independent in time, `Depends On` is ignored across phases too, and the limits (40 sprints, 40 waves, 100 items) apply per tab. `recompute --sheet "Plan 2"` reads a copied tab.
- Items of the same wave share the capacity; the plan does not order them inside the wave.
- The next wave may use the capacity left in the last sprint of a wave (see Fast tracking); the plan has one shared pool of capacity, there is no parallel work between waves.
- Dates are calendar dates: weekends and holidays are not modelled.
- A blank estimate counts as 0 and is flagged. Rows without a valid whole-number Priority are not planned; priority gaps are skipped.
- `Depends On` is not read by the plan: dependencies are respected only through the order of the waves (the Backlog flags a dependency that is not in an earlier wave), and fast tracking can relax that.

## Install

Requirements: **Python 3 with `openpyxl`** for the skills (`pip install openpyxl`); **Node 18+** only for the installer.

### Method 1: installer

Run it in the root of the project that should get the skills (replace `<owner>/<repo>`):

```
npx github:<owner>/<repo>
```

Options (from a local clone: `node bin/install.mjs --dest <project> ...`):

| Option | Meaning |
|---|---|
| `--target claude\|github\|all` | `claude` = `.claude/skills`, `github` = `.github/skills` (default `all`) |
| `--skills a,b` | only these skills (default: both) |
| `--mode copy\|link` | copy files or link to the clone (link falls back to copy if not allowed; `npx` always copies) |
| `--dest <dir>` | target project (default: current folder) |
| `--force` | replace skills that already exist (otherwise they are skipped) |
| `--dry-run` | show what would happen, change nothing |

### Method 2: manual copy

Copy each whole skill folder (with its `scripts/` and `templates/`) from `rs-skills/` to one of:

- `<project>/.claude/skills/<name>/`
- `<project>/.github/skills/<name>/`
- `~/.claude/skills/<name>/` (all your projects)

Each skill is self-contained and can be copied alone: `rs-prj-plan` only needs a workbook with a `Backlog` tab, not the other skill.

## Use

**1. Create the backlog.** Ask your agent, for example: *"create the backlog"* (or `/rs-prj-backlog create the backlog` in Claude Code). It asks for a code prefix, extra columns and dropdown values, creates `backlog.xlsx` and checks it. It then offers to enter your activities; you can also type them in Excel yourself. Fill in **Priority** and **Estimate (pd)** for every item.

**2. Create the plan.** Ask: *"create the plan"* (`/rs-prj-plan create the plan`). It asks for teams, people, sprint length, focus, sprint 0, release length, fast tracking, max overload and start date (accepting the defaults), adds the `Plan` tab and tells you when the plan ends. If a `Plan` tab already exists it asks before replacing it; regenerating resets the yellow cells and saves a backup first.

**3. Edit by hand.** Open the workbook in Excel and change what you need: priorities, estimates, titles, the yellow parameter cells. Checks and plan recalculate by themselves. Come back to the skills only for big changes (a new column, a new dropdown value, a new plan setup).

**Safety rules the scripts follow.** They only append: they never overwrite, move or delete what you typed. Structural changes save a backup copy next to the file (`<name>.backup-<date>-<time>.xlsx`). `rs-prj-plan` never touches the `Backlog` or `Lists` tabs. Close the workbook in Excel before a skill writes to it. Saved files have no stored formula results until Excel opens them and recalculates.

### Example

[`examples/book-room-backlog/book-room-backlog.xlsx`](examples/book-room-backlog/book-room-backlog.xlsx) is a complete workbook made with the real skills: a made-up project (Book Room, a meeting-room booking app) with 17 items in 6 priorities, `Area` and `Team` dropdowns, and a `Plan` tab for 2 teams of 3 people that runs over two releases. Open it in Excel to see the checks and the plan; the formula results appear after Excel recalculates.

### The scripts directly

You can run them without an agent:

```
python rs-skills/rs-prj-backlog/scripts/backlog.py init --file backlog.xlsx --prefix WP --column Owner --list Owner=Ann,Bob
python rs-skills/rs-prj-backlog/scripts/backlog.py add-rows --file backlog.xlsx --json '[{"Title": "Login", "Priority": 1, "Estimate (pd)": 30}]'
python rs-skills/rs-prj-backlog/scripts/backlog.py check --file backlog.xlsx
python rs-skills/rs-prj-plan/scripts/plan.py add-plan --file backlog.xlsx --start 2026-11-16 --fast-track 0.75 --max-overload 0
python rs-skills/rs-prj-plan/scripts/plan.py recompute --file backlog.xlsx
```

Other commands: `add-column`, `add-list-value`, `backup` (backlog) and `add-plan --regenerate` (plan). Run a command with `--help` for its options.

## Repository layout

```
bin/install.mjs                  installer (Node 18+, no dependencies)
rs-skills/rs-prj-backlog/        SKILL.md, scripts/backlog.py, templates/template.xlsx
rs-skills/rs-prj-plan/           SKILL.md, scripts/plan.py
examples/book-room-backlog/      sample workbook (backlog and plan) made with the skills
test/                            unit, installer and end-to-end tests
tools/                           dev-only generators (workbook template, README images)
assets/                          README images (SVG, with PNG copies)
```

Tests: `python -m unittest discover -s test` (the LibreOffice-based formula tests are skipped when `soffice` is not installed; Node is needed for the installer tests).

## Notes

- The formulas use classic Excel functions only (INDEX, MATCH, SUMIF, COUNTIF, SMALL), no 365-only features. They were verified by recalculating in LibreOffice and by comparing with an independent Python computation.
- The images are generated by `tools/build_assets.py` (`--png` renders the PNG copies with headless Edge or Chrome).

## License

MIT, see [LICENSE](LICENSE).
