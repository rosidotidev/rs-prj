"""Installer + end-to-end test: everything runs from an INSTALLED copy in a temp project.
Run: python -m unittest discover -s test   (needs Node 18+ for the installer tests)"""
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
INSTALL = ROOT / "bin" / "install.mjs"
NODE = shutil.which("node")
SKILLS = ["rs-prj-backlog", "rs-prj-plan"]


def node(*args):
    return subprocess.run([NODE, str(INSTALL), *map(str, args)], capture_output=True, text=True)


def py(script, *args, cwd):
    return subprocess.run([sys.executable, str(script), *map(str, args)],
                          capture_output=True, text=True, cwd=cwd)


@unittest.skipUnless(NODE, "Node not installed")
class InstallerTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_dry_run_changes_nothing(self):
        r = node("--dest", self.tmp, "--mode", "copy", "--dry-run")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(list(self.tmp.iterdir()), [])
        self.assertIn("rs-prj-plan", r.stdout)

    def test_install_both_targets(self):
        r = node("--dest", self.tmp, "--mode", "copy")
        self.assertEqual(r.returncode, 0, r.stderr)
        for base in (".claude/skills", ".github/skills"):
            for s in SKILLS:
                self.assertTrue((self.tmp / base / s / "SKILL.md").exists(), f"{base}/{s}")
        self.assertTrue((self.tmp / ".claude/skills/rs-prj-backlog/scripts/backlog.py").exists())
        self.assertTrue((self.tmp / ".claude/skills/rs-prj-backlog/templates/template.xlsx").exists())
        self.assertTrue((self.tmp / ".claude/skills/rs-prj-plan/scripts/plan.py").exists())
        self.assertEqual(list(self.tmp.rglob("__pycache__")), [])

    def test_target_and_skills_options(self):
        node("--dest", self.tmp, "--mode", "copy", "--target", "github", "--skills", "rs-prj-plan")
        self.assertTrue((self.tmp / ".github/skills/rs-prj-plan/SKILL.md").exists())
        self.assertFalse((self.tmp / ".github/skills/rs-prj-backlog").exists())
        self.assertFalse((self.tmp / ".claude").exists())
        self.assertNotEqual(node("--dest", self.tmp, "--skills", "nope").returncode, 0)

    def test_skip_existing_and_force(self):
        node("--dest", self.tmp, "--mode", "copy", "--target", "claude")
        marker = self.tmp / ".claude/skills/rs-prj-plan/MARK"
        marker.write_text("x")
        r = node("--dest", self.tmp, "--mode", "copy", "--target", "claude")
        self.assertIn("skip", r.stdout)
        self.assertTrue(marker.exists())              # untouched without --force
        node("--dest", self.tmp, "--mode", "copy", "--target", "claude", "--force")
        self.assertFalse(marker.exists())             # replaced with --force

    def test_link_mode_works_or_falls_back(self):
        r = node("--dest", self.tmp, "--mode", "link", "--target", "claude")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertTrue((self.tmp / ".claude/skills/rs-prj-plan/SKILL.md").exists())

    def _flow(self, skills_dir):
        proj = self.tmp
        bl = skills_dir / "rs-prj-backlog" / "scripts" / "backlog.py"
        pl = skills_dir / "rs-prj-plan" / "scripts" / "plan.py"
        f = proj / "backlog.xlsx"
        r = py(bl, "init", "--file", f, "--prefix", "wp", "--column", "Owner", "--list", "Owner=Ann,Bob", cwd=proj)
        self.assertEqual(r.returncode, 0, r.stderr)
        rows = [{"Title": "a", "Priority": 1, "Estimate (pd)": 30, "Owner": "Ann"},
                {"Title": "b", "Priority": 1, "Estimate (pd)": 20},
                {"Title": "c", "Priority": 2, "Estimate (pd)": 10, "Depends On": "WP-01"},
                {"Title": "d", "Priority": 3, "Estimate (pd)": 70, "Depends On": "WP-03"}]
        r = py(bl, "add-rows", "--file", f, "--json", json.dumps(rows), cwd=proj)
        self.assertEqual(r.returncode, 0, r.stderr)
        r = py(bl, "check", "--file", f, cwd=proj)
        self.assertIn("Issues: 0", r.stdout)
        r = py(pl, "add-plan", "--file", f, "--start", "2026-11-16", cwd=proj)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(py(pl, "add-plan", "--file", f, cwd=proj).returncode, 1)  # refuses
        r = py(pl, "recompute", "--file", f, "--json", cwd=proj)
        self.assertEqual(r.returncode, 0, r.stderr)
        waves = json.loads(r.stdout)["waves"]
        self.assertEqual([(w["start_label"], w["end_label"]) for w in waves],
                         [("R1-S0", "R1-S1"), ("R1-S1", "R1-S1"), ("R1-S2", "R1-S3")])

    def test_end_to_end_from_installed_copy(self):
        r = node("--dest", self.tmp, "--mode", "copy", "--target", "claude")
        self.assertEqual(r.returncode, 0, r.stderr)
        self._flow(self.tmp / ".claude" / "skills")

    def test_end_to_end_from_manual_copy(self):
        dst = self.tmp / ".github" / "skills"
        for s in SKILLS:
            shutil.copytree(ROOT / "rs-skills" / s, dst / s,
                            ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
        self._flow(dst)

    def test_each_skill_is_self_contained(self):
        # a skill folder copied alone must work (plan needs no backlog script, only a workbook)
        solo = self.tmp / "solo"
        shutil.copytree(ROOT / "rs-skills" / "rs-prj-plan", solo / "rs-prj-plan",
                        ignore=shutil.ignore_patterns("__pycache__"))
        shutil.copytree(ROOT / "rs-skills" / "rs-prj-backlog", self.tmp / "other" / "rs-prj-backlog",
                        ignore=shutil.ignore_patterns("__pycache__"))
        f = self.tmp / "b.xlsx"
        bl = self.tmp / "other" / "rs-prj-backlog" / "scripts" / "backlog.py"
        py(bl, "init", "--file", f, cwd=self.tmp)
        py(bl, "add-rows", "--file", f, "--json", '[{"Title":"x","Priority":1,"Estimate (pd)":5}]', cwd=self.tmp)
        r = py(solo / "rs-prj-plan" / "scripts" / "plan.py", "add-plan", "--file", f, cwd=self.tmp)
        self.assertEqual(r.returncode, 0, r.stderr)


if __name__ == "__main__":
    unittest.main()
