"""Tests for rs-prj-plan/scripts/plan.py. Run: python -m unittest discover -s test"""
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "rs-skills" / "rs-prj-plan" / "scripts"))
sys.path.insert(0, str(ROOT / "rs-skills" / "rs-prj-backlog" / "scripts"))
import plan  # noqa: E402
import backlog  # noqa: E402

SOFFICE = shutil.which("soffice") or next(
    (p for p in [r"C:\Program Files\LibreOffice\program\soffice.exe",
                 "/usr/bin/soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
     if Path(p).exists()), None)

# Hand-calculated case. Defaults: 1 team x 5 people x 10 days x 80% = 40 pd/sprint,
# sprint 0 = 50% = 20 pd, 4 sprints per release. Waves are served in order and fill the sprints
# without gaps (fast tracking: the next wave takes the capacity the previous one leaves).
#  wave 1: 50 pd: S0 takes 20, S1 takes 30            -> R1-S0 .. R1-S1
#  wave 2: 10 pd: S1 has 10 left                      -> R1-S1
#  wave 3: 70 pd: S2 takes 40, S3 takes 30            -> R1-S2 .. R1-S3
ROWS = [
    {"Title": "a", "Priority": 1, "Estimate (pd)": 30},
    {"Title": "b", "Priority": 1, "Estimate (pd)": 20},
    {"Title": "c", "Priority": 2, "Estimate (pd)": 10},
    {"Title": "d", "Priority": 3, "Estimate (pd)": 40},
    {"Title": "e", "Priority": 3, "Estimate (pd)": 30},
]
START = "2026-11-16"


def snapshot(path, sheets):
    wb = load_workbook(path)
    return {(ws.title, c.coordinate): c.value for ws in wb if ws.title in sheets
            for row in ws.iter_rows() for c in row if c.value is not None}


class PlanTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.f = self.tmp / "b.xlsx"
        backlog.main(["init", "--file", str(self.f), "--prefix", "wp"])
        backlog.main(["add-rows", "--file", str(self.f), "--json", json.dumps(ROWS)])

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def add_plan(self, *extra):
        return plan.main(["add-plan", "--file", str(self.f), "--start", START, *extra])

    def test_hand_calculated_case_python(self):
        self.assertEqual(self.add_plan(), 0)
        w = plan.run_plan(self.f)["waves"]
        got = [(x["wave"], x["pd"], x["sprints"], x["start_label"], x["end_label"]) for x in w]
        self.assertEqual(got, [(1, 50, 2, "R1-S0", "R1-S1"),
                               (2, 10, 1, "R1-S1", "R1-S1"),
                               (3, 70, 2, "R1-S2", "R1-S3")])
        self.assertEqual(w[0]["start_date"], date(2026, 11, 16))
        self.assertEqual(w[0]["end_date"], date(2026, 12, 13))     # 2 sprints x 14 days - 1
        self.assertEqual(w[2]["end_date"], date(2027, 1, 10))

    def test_changing_a_parameter_changes_the_plan(self):
        self.add_plan("--teams", "2", "--sprint0", "no")  # 80 pd/sprint, no sprint 0
        w = plan.run_plan(self.f)["waves"]
        # 80 pd per sprint: S1 = 50 + 10 + 20 of wave 3, S2 = the last 50 of wave 3
        self.assertEqual([(x["start_label"], x["end_label"]) for x in w],
                         [("R1-S1", "R1-S1"), ("R1-S1", "R1-S1"), ("R1-S1", "R1-S2")])

    def test_refuses_existing_plan_and_regenerates_with_backup(self):
        self.add_plan()
        self.assertEqual(self.add_plan(), 1)
        self.assertEqual(list(self.tmp.glob("b.backup-*.xlsx")), [])
        self.assertEqual(self.add_plan("--regenerate", "--teams", "2"), 0)
        self.assertEqual(len(list(self.tmp.glob("b.backup-*.xlsx"))), 1)
        self.assertEqual(load_workbook(self.f)["Plan"]["B3"].value, 2)

    def test_backlog_and_lists_untouched(self):
        before = snapshot(self.f, {"Backlog", "Lists"})
        self.add_plan()
        self.assertEqual(snapshot(self.f, {"Backlog", "Lists"}), before)
        self.add_plan("--regenerate")
        self.assertEqual(snapshot(self.f, {"Backlog", "Lists"}), before)

    def test_requires_backlog_and_headers(self):
        other = self.tmp / "o.xlsx"
        from openpyxl import Workbook
        Workbook().save(other)
        self.assertEqual(plan.main(["add-plan", "--file", str(other)]), 1)
        wb = load_workbook(self.f)
        wb["Backlog"]["D1"] = "Prio"   # fixed header renamed
        wb.save(self.f)
        self.assertEqual(self.add_plan(), 1)

    def test_bad_parameters(self):
        self.assertEqual(self.add_plan("--teams", "0"), 1)
        self.assertEqual(self.add_plan("--focus", "80"), 1)
        self.assertEqual(self.add_plan("--sprint0", "maybe"), 1)
        self.assertEqual(self.add_plan("--fast-track", "1.5"), 1)
        self.assertEqual(self.add_plan("--fast-track", "-0.1"), 1)
        self.assertEqual(plan.main(["add-plan", "--file", str(self.f), "--start", "16/11/2026"]), 1)

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_excel_formulas_match_python(self):
        # include a gap, a blank estimate and a non-integer priority
        backlog.main(["add-rows", "--file", str(self.f), "--json", json.dumps([
            {"Title": "f", "Priority": 5, "Estimate (pd)": 15},
            {"Title": "g", "Priority": 5},
            {"Title": "h", "Priority": 1.5, "Estimate (pd)": 4},
        ])])
        self.add_plan()
        out = self.tmp / "out"
        subprocess.run([SOFFICE, "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(self.f)],
                       check=True, capture_output=True, timeout=240)
        ws = load_workbook(out / "b.xlsx", data_only=True)["Plan"]
        res = plan.run_plan(self.f)
        self.assertEqual(len(res["waves"]), 4)  # priorities 1,2,3,5 (gap skipped)
        for i, w in enumerate(res["waves"]):
            r = plan.W_FIRST + i
            self.assertEqual(ws.cell(r, 1).value, w["wave"])
            self.assertAlmostEqual(ws.cell(r, 2).value, w["pd"])
            self.assertEqual(ws.cell(r, 4).value, w["sprints"])
            self.assertEqual(ws.cell(r, 7).value, w["start_label"])
            self.assertEqual(ws.cell(r, 8).value, w["end_label"])
            self.assertEqual(ws.cell(r, 9).value.date(), w["start_date"])
            self.assertEqual(ws.cell(r, 10).value.date(), w["end_date"])
        self.assertIn(ws.cell(plan.W_FIRST + 4, 1).value, (None, ""))  # no 5th wave
        # items: ordered by priority then row; blank estimate flagged
        titles = [ws.cell(plan.I_FIRST + i, 1).value for i in range(7)]
        self.assertEqual(titles, ["a", "b", "c", "d", "e", "f", "g"])
        self.assertEqual(ws.cell(plan.I_FIRST + 6, 8).value, "No estimate (counted as 0)")
        self.assertIn("no estimate", ws["G4"].value)
        # bars: wave 1 covers sprints 1-2 only
        self.assertEqual([ws.cell(plan.W_FIRST, plan.GRID_FIRST + n).value for n in range(4)], [1, 1, None, None])
        self.assertEqual(ws.cell(plan.W_TOTAL, 4).value, res["waves"][-1]["end_n"])
        # sprint label and start date repeated on the headers of both tables, same as the top grid
        for hr in (plan.W_HEAD, plan.I_HEAD):
            for n in (0, 1, 5, plan.SPRINTS - 1):
                c = plan.GRID_FIRST + n
                self.assertEqual(ws.cell(hr, c).value, ws.cell(plan.R_LABEL, c).value)
                self.assertEqual(ws.cell(hr - 1, c).value, ws.cell(plan.R_DATE, c).value)
        self.assertEqual(ws.cell(plan.W_TOTAL, plan.GRID_FIRST + 2).value, ws.cell(plan.R_LABEL, plan.GRID_FIRST + 2).value)
        self.assertIsNone(ws.freeze_panes)


    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_hand_edit_of_parameters_recalculates(self):
        self.add_plan()
        wb = load_workbook(self.f)
        wb["Plan"]["B3"] = 2          # two teams
        wb["Plan"]["B8"] = "No"       # no sprint 0
        wb.save(self.f)
        out = self.tmp / "out"
        subprocess.run([SOFFICE, "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(self.f)],
                       check=True, capture_output=True, timeout=240)
        ws = load_workbook(out / "b.xlsx", data_only=True)["Plan"]
        self.assertEqual([ws.cell(plan.W_FIRST + i, 8).value for i in range(3)], ["R1-S1", "R1-S1", "R1-S2"])
        self.assertEqual(ws["B13"].value, 80)

    # ---- task018: fast tracking
    def test_default_fast_track_is_75_percent(self):
        plan.main(["add-plan", "--file", str(self.f), "--start", START])
        self.assertEqual(load_workbook(self.f)["Plan"][plan.P["fasttrack"]].value, 0.75)
        self.assertEqual(plan.run_plan(self.f)["params"]["fasttrack"], 0.75)

    def ft_case(self, ft):
        """Waves of 10 / 20 / 20 pd on 40 pd sprints (1 team x 5 people x 10 days x 80%, no sprint 0)."""
        f = self.tmp / f"o{ft}.xlsx"
        backlog.main(["init", "--file", str(f), "--prefix", "o"])
        backlog.main(["add-rows", "--file", str(f), "--json", json.dumps([
            {"Title": "a", "Priority": 1, "Estimate (pd)": 10},
            {"Title": "b", "Priority": 2, "Estimate (pd)": 20},
            {"Title": "c", "Priority": 3, "Estimate (pd)": 20}])])
        plan.main(["add-plan", "--file", str(f), "--start", START, "--sprint0", "no", "--fast-track", str(ft)])
        return f

    def test_fast_tracking_fills_sprints_in_order(self):
        # sprint 1: 10 + 20 + 10 of wave 3; sprint 2: the last 10. A wave only waits while the
        # previous one is below the threshold AND the sprint is full, so the threshold does not
        # change this plan (known property of one shared capacity pool).
        for ft in (0, 0.75, 1):
            res = plan.run_plan(self.ft_case(ft))
            self.assertEqual([w["end_n"] for w in res["waves"]], [1, 1, 2], ft)
            self.assertEqual([s["planned"] for s in res["sprints"][:3]], [40, 10, 0], ft)

    def test_barber_like_example(self):
        # waves 6/6/9/13/11/5/9 pd, sprint 0 = 32 pd, sprints = 40 pd: the first four waves fill sprint 0
        f = self.tmp / "p.xlsx"
        backlog.main(["init", "--file", str(f), "--prefix", "p"])
        backlog.main(["add-rows", "--file", str(f), "--json", json.dumps(
            [{"Title": str(i), "Priority": i, "Estimate (pd)": e}
             for i, e in enumerate([6, 6, 9, 13, 11, 5, 9], start=1)])])
        plan.main(["add-plan", "--file", str(f), "--start", "2026-12-21", "--people", "4", "--focus", "1",
                   "--sprint0", "yes", "--sprint0-pct", "0.8", "--per-release", "3"])
        res = plan.run_plan(f)
        self.assertEqual([w["start_n"] for w in res["waves"]], [1, 1, 1, 1, 2, 2, 2])
        self.assertEqual([w["end_n"] for w in res["waves"]], [1, 1, 1, 2, 2, 2, 2])
        self.assertEqual([s["planned"] for s in res["sprints"][:3]], [32, 27, 0])

    def test_edge_cases(self):
        f = self.tmp / "e.xlsx"
        backlog.main(["init", "--file", str(f), "--prefix", "e"])
        backlog.main(["add-rows", "--file", str(f), "--json", json.dumps([
            {"Title": "big", "Priority": 1, "Estimate (pd)": 90},
            {"Title": "none", "Priority": 2},
            {"Title": "gap", "Priority": 4, "Estimate (pd)": 5}])])
        plan.main(["add-plan", "--file", str(f), "--start", START, "--sprint0", "no"])
        w = plan.run_plan(f)["waves"]
        self.assertEqual([x["wave"] for x in w], [1, 2, 4])            # priority gap skipped
        self.assertEqual((w[0]["start_n"], w[0]["end_n"]), (1, 3))      # wave bigger than a sprint
        self.assertEqual(w[1]["pd"], 0)                                 # 0 pd wave still gets a sprint
        self.assertEqual(w[1]["start_n"], w[1]["end_n"])
        # more than 40 sprints: the wave ends "beyond grid"
        g = self.tmp / "g.xlsx"
        backlog.main(["init", "--file", str(g), "--prefix", "g"])
        backlog.main(["add-rows", "--file", str(g), "--json", '[{"Title":"x","Priority":1,"Estimate (pd)":5000}]'])
        plan.main(["add-plan", "--file", str(g), "--start", START])
        self.assertEqual(plan.run_plan(g)["waves"][0]["end_label"], "beyond grid")

    def recalc(self, f):
        out = self.tmp / "out"
        subprocess.run([SOFFICE, "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(f)],
                       check=True, capture_output=True, timeout=240)
        return load_workbook(out / f.name, data_only=True)["Plan"]

    # ---- filter (one plan per phase)
    def phase_file(self):
        f = self.tmp / "ph.xlsx"
        backlog.main(["init", "--file", str(f), "--prefix", "ph"])
        backlog.main(["add-column", "--file", str(f), "--name", "Phase", "--list", "Fase 1,Fase 2"])
        rows = [("Fase 1", 1, 30), ("Fase 1", 1, 20), ("Fase 1", 2, 10),
                ("Fase 2", 1, 40), ("Fase 2", 2, 30), ("Fase 2", 2, 50)]
        backlog.main(["add-rows", "--file", str(f), "--json", json.dumps(
            [{"Title": f"t{i}", "Phase": ph, "Priority": pr, "Estimate (pd)": e}
             for i, (ph, pr, e) in enumerate(rows)])])
        plan.main(["add-plan", "--file", str(f), "--start", START])
        wb = load_workbook(f)
        for name, val in (("Plan", "Fase 1"), ("Plan 2", "Fase 2")):
            if name not in wb.sheetnames:
                wb.copy_worksheet(wb["Plan"]).title = name      # same as duplicating the tab by hand
            wb[name][plan.FILTER_COL] = "Phase"
            wb[name][plan.FILTER_VAL] = val
        wb.save(f)
        return f

    def test_filter_python(self):
        f = self.phase_file()
        self.assertEqual([(w["wave"], w["pd"]) for w in plan.run_plan(f, "Plan")["waves"]], [(1, 50), (2, 10)])
        self.assertEqual([(w["wave"], w["pd"]) for w in plan.run_plan(f, "Plan 2")["waves"]], [(1, 40), (2, 80)])
        wb = load_workbook(f)
        wb["Plan"][plan.FILTER_COL] = None                      # empty filter = whole backlog
        wb["Plan"][plan.FILTER_VAL] = None
        wb.save(f)
        self.assertEqual([(w["wave"], w["pd"]) for w in plan.run_plan(f, "Plan")["waves"]], [(1, 90), (2, 90)])

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_excel_filter_matches_recompute(self):
        f = self.phase_file()
        out = self.tmp / "out"
        subprocess.run([SOFFICE, "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(f)],
                       check=True, capture_output=True, timeout=240)
        wb = load_workbook(out / f.name, data_only=True)
        for name in ("Plan", "Plan 2"):
            ws, res = wb[name], plan.run_plan(f, name)
            self.assertEqual(ws["E9"].value, 1)
            for i, w in enumerate(res["waves"]):
                r = plan.W_FIRST + i
                self.assertEqual((ws.cell(r, 1).value, ws.cell(r, 2).value), (w["wave"], w["pd"]))
                self.assertEqual(ws.cell(r, 8).value, w["end_label"])
            self.assertIn(ws.cell(plan.W_FIRST + len(res["waves"]), 1).value, (None, ""))
            self.assertEqual([ws.cell(plan.I_FIRST + i, 1).value for i in range(3)][0][0], "t")
        # the value dropdown helper lists each value once
        ws = wb["Plan"]
        c = plan.DIST_COL + 2
        self.assertEqual([ws.cell(plan.KEY_FIRST + i, c).value for i in range(3)], ["Fase 1", "Fase 2", None])

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_excel_matches_recompute_fast_tracking(self):
        for ft in (0, 0.75, 1):
            f = self.ft_case(ft)
            ws, res = self.recalc(f), plan.run_plan(f)
            for i, w in enumerate(res["waves"]):
                r = plan.W_FIRST + i
                self.assertEqual((ws.cell(r, 5).value, ws.cell(r, 6).value), (w["start_n"], w["end_n"]), ft)
                self.assertEqual(ws.cell(r, 8).value, w["end_label"], ft)
            for n in range(6):
                self.assertAlmostEqual(ws.cell(plan.R_LOAD, plan.GRID_FIRST + n).value,
                                       res["sprints"][n]["planned"], 2, ft)

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_excel_barber_like_and_hand_edit(self):
        f = self.tmp / "p2.xlsx"
        backlog.main(["init", "--file", str(f), "--prefix", "p"])
        backlog.main(["add-rows", "--file", str(f), "--json", json.dumps(
            [{"Title": str(i), "Priority": i, "Estimate (pd)": e}
             for i, e in enumerate([6, 6, 9, 13, 11, 5, 9], start=1)])])
        plan.main(["add-plan", "--file", str(f), "--start", "2026-12-21", "--people", "4", "--focus", "1",
                   "--sprint0-pct", "0.8", "--per-release", "3"])
        wb = load_workbook(f)
        wb["Plan"][plan.P["fasttrack"]] = 0.9      # user types 90% in the yellow cell
        wb.save(f)
        ws, res = self.recalc(f), plan.run_plan(f)
        self.assertEqual(res["params"]["fasttrack"], 0.9)
        for i, w in enumerate(res["waves"]):
            r = plan.W_FIRST + i
            self.assertEqual((ws.cell(r, 5).value, ws.cell(r, 6).value), (w["start_n"], w["end_n"]))
        self.assertEqual([ws.cell(plan.W_FIRST + i, 5).value for i in range(7)], [1, 1, 1, 1, 2, 2, 2])

    # ---- task014: max overload
    def overload_case(self, mo, ov=1):
        """Waves of 31 / 10 pd on 40 pd sprints: 9 pd are free for the 10 pd wave."""
        f = self.tmp / f"x{mo}.xlsx"
        backlog.main(["init", "--file", str(f), "--prefix", "x"])
        backlog.main(["add-rows", "--file", str(f), "--json", json.dumps([
            {"Title": "a", "Priority": 1, "Estimate (pd)": 31},
            {"Title": "b", "Priority": 2, "Estimate (pd)": 10}])])
        plan.main(["add-plan", "--file", str(f), "--start", START, "--sprint0", "no",
                   "--fast-track", str(ov), "--max-overload", str(mo)])
        return f

    def test_max_overload_python(self):
        res = plan.run_plan(self.overload_case(0))
        self.assertEqual([w["end_n"] for w in res["waves"]], [1, 2])
        self.assertEqual([s["planned"] for s in res["sprints"][:2]], [40, 1])
        res = plan.run_plan(self.overload_case(0.1))
        self.assertEqual([w["end_n"] for w in res["waves"]], [1, 1])      # stays in sprint 1
        self.assertEqual(res["sprints"][0]["planned"], 41)
        self.assertTrue(res["sprints"][0]["overloaded"])
        res = plan.run_plan(self.overload_case(0.02))                      # 0.8 pd: not enough
        self.assertEqual([w["end_n"] for w in res["waves"]], [1, 2])

    def test_max_overload_default_and_limits(self):
        plan.main(["add-plan", "--file", str(self.f), "--start", START])
        self.assertEqual(load_workbook(self.f)["Plan"][plan.P["maxover"]].value, 0)
        self.assertEqual(self.add_plan("--regenerate", "--max-overload", "0.11"), 1)
        self.assertEqual(self.add_plan("--regenerate", "--max-overload", "-0.01"), 1)

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_excel_matches_recompute_with_overload(self):
        for mo in (0, 0.1):
            f = self.overload_case(mo)
            ws, res = self.recalc(f), plan.run_plan(f)
            for i, w in enumerate(res["waves"]):
                r = plan.W_FIRST + i
                self.assertEqual((ws.cell(r, 5).value, ws.cell(r, 6).value), (w["start_n"], w["end_n"]), mo)
            for n in range(3):
                self.assertAlmostEqual(ws.cell(plan.R_LOAD, plan.GRID_FIRST + n).value,
                                       res["sprints"][n]["planned"], 2, mo)


if __name__ == "__main__":
    unittest.main()
