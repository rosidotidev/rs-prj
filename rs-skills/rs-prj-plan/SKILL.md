---
name: rs-prj-plan
description: Add a formula-only sprint Plan tab to a backlog workbook made by rs-prj-backlog, after interviewing the user for team capacity (teams, people, sprint length, focus factor, sprint 0, release length, start date). Use when asked to plan the backlog, build a sprint or release plan, estimate how long the activities take, or change the plan setup, also in Italian (e.g. "crea il piano", "pianifica il backlog", "quanti sprint servono", "rigenera il piano").
---

# Sprint plan in Excel

Add a `Plan` tab to the user's backlog workbook. The skill is for the **start**
and for **big changes**. The tab is made only of formulas: afterwards the user
changes the yellow cells or the Backlog by hand and the plan recalculates, so
never ask the user to call this skill for a routine edit (a priority, an
estimate, the number of teams, the sprint length).

Talk to the user in their language. Everything written to files stays in
English. Keep it simple: do not add steps or concepts the user did not ask for.

## What you need

A workbook with a `Backlog` tab as made by `rs-prj-backlog` (headers in row 1, data
from row 2, headers found by name: Code, Title, Priority, Estimate (pd),
Depends On). If there is none, tell the user to use `rs-prj-backlog` first. The
plan only needs the items to have a **Priority** (whole number, 1 = first, same
number = parallel) and an **Estimate (pd)** in person-days, typed by the user.
Never invent estimates or priorities.

## The script

`scripts/plan.py` in this skill's folder (installed copies:
`.claude/skills/rs-prj-plan/` or `.github/skills/rs-prj-plan/`). Needs Python 3
and `openpyxl` (`pip install openpyxl`). Use `python` or `python3`, whichever
works.

| Command | Use |
|---|---|
| `add-plan --file F [options]` | add the `Plan` tab; refuses if one exists |
| `add-plan --file F --regenerate [options]` | replace the existing `Plan` tab (backup first) |
| `recompute --file F` | compute the plan in Python and print the waves (a cross-check of the formulas) |
| `backup --file F` | save a backup copy next to the file |

`add-plan` options and defaults: `--teams 1`, `--people 5` (per team),
`--days-per-week 5`, `--weeks 2` (sprint length), `--focus 0.8`,
`--sprint0 yes|no` (default yes), `--sprint0-pct 0.5`, `--per-release 4`,
`--fast-track 0.75` (fraction 0 to 1), `--max-overload 0` (fraction 0 to 0.1),
`--start YYYY-MM-DD` (default: next Monday).

Safety, always:

- The script never touches the `Backlog` or `Lists` tabs.
- It refuses to replace an existing `Plan` tab unless `--regenerate` is given,
  and then saves a backup first (`<name>.backup-<date>-<time>.xlsx`): tell the
  user the backup exists. Regenerating **resets the yellow cells** to the values
  you pass, so any values the user typed there are lost: say so.
- If the user may have the workbook open in Excel, ask them to close it first;
  the file is locked otherwise.
- Saving drops the stored formula results; Excel recalculates on opening.

## Create the plan

1. Find the workbook (ask for the path if unclear). If it has no `Backlog`
   tab, stop and point to `rs-prj-backlog`.
2. If it already has a `Plan` tab, ask whether to regenerate it (see above).
   Do not run `--regenerate` without a clear yes.
3. Interview the user, one question at a time, in plain words. Offer the
   default each time and accept "default" or "as usual":
   - How many **teams**, and how many **people per team** (default 1 and 5)?
   - **Sprint length** in weeks and **working days per week** (default 2 and 5).
   - **Focus factor**: share of the time spent on this backlog, as a percentage
     (default 80%). Convert to a fraction for `--focus` (80% = 0.8).
   - Does each release start with a **sprint 0** (a preparation sprint with
     reduced capacity)? Default yes at 50% of a normal sprint.
   - How many **sprints per release** (default 4, sprint 0 included)?
   - The **fast tracking** threshold (default 75%): the next priority may start in a
     sprint once the previous one is at least this share done. Then it takes all
     the capacity still free. 100% = the previous must be complete. Say it is a
     risk dial: the plan does not read `Depends On`, and with one shared capacity
     pool the plan changes only in some cases (tell the user to try values).
   - The **max overload** (default 0%, at most 10%): how much a sprint may go
     above its capacity, as a share of a full sprint, when that lets a piece of
     work fit instead of spilling a little to the next sprint. Use `--max-overload`.
   - The **start date** of the first release (default next Monday).
   Do not ask what the user already said.
4. Run `add-plan` with the answers.
5. Run `recompute` and tell the user in plain words what the plan says: how
   many waves, the end sprint and the end date. Mention any warning it prints
   (items without an estimate count as 0 person-days).
6. Tell the user in two or three lines that the plan is formulas only, that the
   yellow cells (top left) can be changed in Excel and everything recalculates,
   and that the Backlog tab drives it (Priority and Estimate (pd) columns).

## How the plan works (explain only if asked)

- Capacity per sprint = teams x people x working days x focus factor. Sprint 0
  (first sprint of each release, optional) counts at its percentage.
- Priority = wave. Waves are served in order, sprint by sprint, and fill the
  sprints without gaps: the next wave may take the capacity the previous one
  leaves, if the previous one is at least at the fast-tracking threshold at the
  end of that sprint (otherwise it waits). Example: sprint 40 pd, waves of
  10 / 20 / 20 pd: sprint 1 holds 10 + 20 + 10, sprint 2 the last 10 of wave 3.
  It is a risk dial, not a guarantee: a later wave may start before an earlier
  one it depends on has finished.
- **Max overload**: on top of fast tracking, a wave may exceed the sprint by up to
  this share of the FULL sprint capacity if that lets its remaining work fit (10 pd to
  do, 9 pd free, 10% of 40 pd = 4 pd: it all stays in the sprint). The load row
  of the grid turns orange for an overloaded sprint.
- Items of the same wave are treated as one block of work sharing the capacity;
  the plan does not order them inside the wave (an approximation).
- Sprints are labelled `R<release>-S<n>`, e.g. `R2-S0` = sprint 0 of release 2.
  Dates are calendar dates: weekends and holidays are not modelled.
- Planned items are listed by Priority, then by Backlog row. A blank estimate
  counts as 0 and is flagged. Priority gaps are skipped by the plan (and flagged
  in the Backlog's Check column). Rows without a valid whole-number Priority are
  not planned. `Depends On` is not read: the plan respects dependencies only
  because waves run one after the other.

## Limits

40 sprints, 40 waves, 100 planned items and Backlog rows 2 to 501. The tab
shows a red warning when a limit is exceeded. The fixed Backlog headers must
keep their names.

## Typical requests

- `/rs-prj-plan create the plan`
- `/rs-prj-plan we are two teams of four, sprints of three weeks`
- `/rs-prj-plan regenerate the plan`
- `/rs-prj-plan how long does the backlog take?`
