"""Tests for rs-prj-backlog/scripts/backlog.py. Run: python -m unittest discover -s test"""
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "rs-skills" / "rs-prj-backlog" / "scripts" / "backlog.py"
sys.path.insert(0, str(SCRIPT.parent))
import backlog  # noqa: E402

SOFFICE = shutil.which("soffice") or next(
    (p for p in [r"C:\Program Files\LibreOffice\program\soffice.exe",
                 "/usr/bin/soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
     if Path(p).exists()), None)

ROWS = [
    {"Code": "A-01", "Title": "t1", "Description": "d", "Priority": 1, "Estimate (pd)": 5},
    {"Code": "A-02", "Title": "t2", "Priority": 2, "Estimate (pd)": 3, "Depends On": "A-01"},
    {"Code": "A-03", "Title": "t3", "Priority": 2, "Depends On": "A-02"},
    {"Code": "A-03", "Title": "t4", "Priority": 4, "Estimate (pd)": 2, "Depends On": "Z-9, A-01"},
    {"Code": "A-05", "Title": "t5", "Priority": 1.5, "Estimate (pd)": -1},
    {"Title": "x", "Estimate (pd)": 2},
    {"Code": "A-07", "Title": "t7", "Priority": 1, "Estimate (pd)": 1, "Depends On": "A-01,A-02"},
]


def run(*args):
    return backlog.main([str(a) for a in args])


def snapshot(path):
    wb = load_workbook(path)
    out = {}
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    out[(ws.title, c.coordinate)] = c.value
    return out


class BacklogTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.f = self.tmp / "b.xlsx"

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def init(self):
        self.assertEqual(run("init", "--file", self.f, "--prefix", "wp",
                             "--column", "Notes", "--column", "Area",
                             "--list", "Area=North,South"), 0)

    def test_init_and_no_overwrite(self):
        self.init()
        ws = load_workbook(self.f)["Backlog"]
        self.assertEqual(ws["A1"].value, "Code")            # headers in row 1, nothing above
        self.assertEqual(load_workbook(self.f)["Info"]["B2"].value, "WP")
        h = backlog.headers(ws)
        self.assertEqual(list(h)[:7], ["Code", "Title", "Description", "Priority",
                                       "Estimate (pd)", "Depends On", "Check"])
        self.assertIn("Notes", h)
        self.assertIn("Area", h)
        self.assertEqual(len(ws.data_validations.dataValidation) >= 3, True)
        self.assertEqual(load_workbook(self.f)["Lists"]["A1"].value, "Area")
        self.assertEqual(run("init", "--file", self.f), 1)  # refuses to overwrite

    def test_add_rows_autocode_and_keeps_user_cells(self):
        self.init()
        run("add-rows", "--file", self.f, "--json", json.dumps([{"Title": "first", "Priority": 1}]))
        wb = load_workbook(self.f)
        wb["Backlog"]["B3"] = "typed by hand"   # user edit in the next row
        wb.save(self.f)
        before = snapshot(self.f)
        run("add-rows", "--file", self.f, "--json", json.dumps([{"Title": "second"}]))
        after = snapshot(self.f)
        for k, v in before.items():
            self.assertEqual(after[k], v, k)          # nothing typed was changed
        ws = load_workbook(self.f)["Backlog"]
        self.assertEqual(ws["A2"].value, "WP-01")
        self.assertEqual(ws["B3"].value, "typed by hand")  # not overwritten
        self.assertEqual(ws["A4"].value, "WP-02")          # went to next empty row

    def test_unknown_column_and_check_column_refused(self):
        self.init()
        self.assertEqual(run("add-rows", "--file", self.f, "--json", '[{"Nope": 1}]'), 1)
        self.assertEqual(run("add-rows", "--file", self.f, "--json", '[{"Check": "x"}]'), 1)

    def test_structural_changes_backup_and_preserve(self):
        self.init()
        run("add-rows", "--file", self.f, "--json", json.dumps(ROWS))
        before = snapshot(self.f)
        self.assertEqual(run("add-column", "--file", self.f, "--name", "Owner", "--list", "Ann,Bob"), 0)
        self.assertEqual(run("add-list-value", "--file", self.f, "--list", "Area", "--value", "East"), 0)
        self.assertEqual(run("add-list-value", "--file", self.f, "--list", "Owner", "--value", "Cy"), 0)
        backups = list(self.tmp.glob("b.backup-*.xlsx"))
        self.assertEqual(len(backups), 3)  # one per structural change, none overwritten
        # the backup taken before the first change holds the original state
        self.assertEqual(any(snapshot(b) == before for b in backups), True)
        after = snapshot(self.f)
        for k, v in before.items():
            self.assertEqual(after[k], v, k)
        wl = load_workbook(self.f)["Lists"]
        vals = {wl.cell(1, c).value: [wl.cell(r, c).value for r in range(2, 6)] for c in (1, 2)}
        self.assertEqual(vals["Area"][:3], ["North", "South", "East"])
        self.assertEqual(vals["Owner"][:3], ["Ann", "Bob", "Cy"])
        self.assertEqual(run("add-column", "--file", self.f, "--name", "owner"), 1)  # duplicate name

    def test_check_python(self):
        self.init()
        run("add-rows", "--file", self.f, "--json", json.dumps(ROWS))
        issues = backlog.run_check(self.f)
        msgs = {r: m for r, (c, m) in issues.items()}
        self.assertEqual(msgs[4], "Duplicate code. Missing estimate. Dependency is not an earlier priority.")
        self.assertEqual(msgs[5], "Duplicate code. Priority gap. Unknown dependency.")
        self.assertEqual(msgs[6], "Priority must be a whole number. Negative estimate.")
        self.assertEqual(msgs[7], "Priority must be a whole number.")  # code was auto-assigned (WP-01)
        self.assertEqual(msgs[8], "Dependency is not an earlier priority.")
        self.assertEqual(sorted(msgs), [4, 5, 6, 7, 8])

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_excel_formulas_match_python(self):
        self.init()
        run("add-rows", "--file", self.f, "--json", json.dumps(ROWS))
        out = self.tmp / "out"
        subprocess.run([SOFFICE, "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(self.f)],
                       check=True, capture_output=True, timeout=180)
        ws = load_workbook(out / "b.xlsx", data_only=True)["Backlog"]
        h = backlog.headers(ws)
        chk = h["Check"]
        excel = {r: ws.cell(r, chk).value for r in range(2, 502) if ws.cell(r, chk).value}
        py = {r: m for r, (c, m) in backlog.run_check(self.f).items()}
        self.assertEqual(excel, py)
        wi = load_workbook(out / "b.xlsx", data_only=True)["Info"]
        self.assertEqual(wi["B3"].value, len(py))

    # ---- task012: flexible codes
    def codes(self):
        ws = load_workbook(self.f)["Backlog"]
        return [ws.cell(r, 1).value for r in range(2, 12) if ws.cell(r, 1).value]

    def test_digits_and_separator(self):
        self.assertEqual(run("init", "--file", self.f, "--prefix", "BBB", "--digits", "3"), 0)
        run("add-rows", "--file", self.f, "--json", json.dumps([{"Title": "a"}, {"Title": "b"}, {"Title": "c"}]))
        self.assertEqual(self.codes(), ["BBB-001", "BBB-002", "BBB-003"])
        f2 = self.tmp / "c.xlsx"
        run("init", "--file", f2, "--prefix", "wp", "--separator", ".", "--digits", "1")
        run("add-rows", "--file", f2, "--json", json.dumps([{"Title": "a"}]))
        f3 = self.tmp / "d.xlsx"
        run("init", "--file", f3, "--prefix", "x", "--separator", "")
        run("add-rows", "--file", f3, "--json", json.dumps([{"Title": "a"}, {"Title": "b"}]))
        f4 = self.tmp / "e.xlsx"
        run("init", "--file", f4, "--prefix", "")
        run("add-rows", "--file", f4, "--json", json.dumps([{"Title": "a"}, {"Title": "b"}]))
        v = lambda f: [load_workbook(f)["Backlog"].cell(r, 1).value for r in (2, 3)]
        self.assertEqual(v(f2)[0], "WP.1")
        self.assertEqual(v(f3), ["X01", "X02"])   # empty separator survives a save
        self.assertEqual(v(f4), ["01", "02"])     # empty prefix: only the number

    def test_counter_continues_after_any_width_and_ignores_other_codes(self):
        run("init", "--file", self.f, "--prefix", "BBB", "--digits", "3")
        run("add-rows", "--file", self.f, "--json", json.dumps([
            {"Code": "BBB-009", "Title": "a"}, {"Code": "FEAT.7", "Title": "b"},
            {"Code": "x1", "Title": "c"}, {"Title": "d"}]))
        self.assertEqual(self.codes(), ["BBB-009", "FEAT.7", "x1", "BBB-010"])
        run("add-rows", "--file", self.f, "--json", json.dumps([{"Code": "BBB-099", "Title": "e"}, {"Title": "f"}]))
        self.assertEqual(self.codes()[-1], "BBB-100")
        # mixed codes raise no code problem (rows have no priority/estimate here)
        self.assertEqual([r for r, (c, m) in backlog.run_check(self.f).items() if "code" in m.lower()], [])

    def test_comma_in_code_and_mixed_depends_on(self):
        run("init", "--file", self.f, "--prefix", "wp")
        run("add-rows", "--file", self.f, "--json", json.dumps([
            {"Code": "FEAT.7", "Title": "a", "Priority": 1, "Estimate (pd)": 1},
            {"Code": "x1", "Title": "b", "Priority": 2, "Estimate (pd)": 1, "Depends On": "feat.7"},
            {"Code": "a,b", "Title": "c", "Priority": 2, "Estimate (pd)": 1, "Depends On": "FEAT.7, X1"},
        ]))
        issues = backlog.run_check(self.f)
        self.assertEqual({r: m for r, (c, m) in issues.items()},
                         {4: "Comma not allowed in code. Dependency is not an earlier priority."})

    def test_old_workbook_without_digits_uses_two(self):
        run("init", "--file", self.f, "--prefix", "wp")
        wb = load_workbook(self.f)
        wb["Info"]["B4"] = None
        wb["Info"]["B5"] = None            # workbook made before task012
        wb.save(self.f)
        run("add-rows", "--file", self.f, "--json", json.dumps([{"Title": "a"}]))
        self.assertEqual(self.codes(), ["WP-01"])

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_excel_flags_comma(self):
        run("init", "--file", self.f, "--prefix", "wp")
        run("add-rows", "--file", self.f, "--json", json.dumps([
            {"Code": "a,b", "Title": "c", "Priority": 1, "Estimate (pd)": 1},
            {"Code": "FEAT.7", "Title": "d", "Priority": 1, "Estimate (pd)": 1}]))
        out = self.tmp / "out"
        subprocess.run([SOFFICE, "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(self.f)],
                       check=True, capture_output=True, timeout=180)
        ws = load_workbook(out / "b.xlsx", data_only=True)["Backlog"]
        self.assertEqual(ws.cell(2, 7).value, "Comma not allowed in code.")
        self.assertIn(ws.cell(3, 7).value, (None, ""))
        self.assertEqual(backlog.run_check(self.f)[2][1], "Comma not allowed in code.")


if __name__ == "__main__":
    unittest.main()
