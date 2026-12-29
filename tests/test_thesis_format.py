"""Offline contract checks for the 985/211 doctoral-format evidence library."""

from __future__ import annotations

import json
import os
from pathlib import Path
import subprocess
import sys
import unittest


ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "presets" / "research-writing" / "skills" / "thesis-format-cn"
DATA = SKILL / "references" / "china-doctoral-formats.json"
QUERY = SKILL / "scripts" / "thesis_format.py"
REQUIREMENT_KEYS = (
    "paper_and_margins",
    "body_typography",
    "headings",
    "front_parts",
    "abstract_keywords",
    "toc_and_pagination",
    "figures_tables",
    "equations_units",
    "citations_references",
    "printing_submission",
    "other",
)


def run_query(*args: str) -> subprocess.CompletedProcess[str]:
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    return subprocess.run(
        [sys.executable, str(QUERY), *args],
        cwd=ROOT,
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=30,
    )


class ThesisFormatLibraryTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.payload = json.loads(DATA.read_text(encoding="utf-8"))
        cls.records = cls.payload["records"]

    def test_snapshot_has_full_unique_roster_and_explicit_coverage(self):
        self.assertEqual(len(self.records), 116)
        self.assertEqual(len({r["id"] for r in self.records}), 116)
        self.assertEqual(len({r["name"] for r in self.records}), 116)
        self.assertEqual(self.payload["schoolCount"], 116)
        self.assertEqual(
            self.payload["statusCounts"],
            {
                "official-current": 27,
                "official-historical": 11,
                "official-page-only": 12,
                "not-publicly-verified": 66,
            },
        )
        self.assertEqual(self.payload["schoolsWithAnyVerifiedRequirement"], 40)
        self.assertEqual(self.payload["schoolsWithAllRequirementFields"], 34)

    def test_every_record_is_explicit_and_official_claims_are_sourced(self):
        for record in self.records:
            with self.subTest(school=record["name"]):
                self.assertEqual(tuple(record["requirements"]), REQUIREMENT_KEYS)
                status = record["verification"]
                self.assertIn(status, self.payload["statusCounts"])
                if status in {"official-current", "official-historical"}:
                    self.assertTrue(record["sources"])
                for source in record["sources"]:
                    self.assertTrue(source["url"].startswith(("http://", "https://")))
                if status == "not-publicly-verified":
                    self.assertTrue(all(value is None for value in record["requirements"].values()))

    def test_query_returns_current_official_record_as_json(self):
        result = run_query("--school", "清华", "--json")
        self.assertEqual(result.returncode, 0, result.stderr)
        record = json.loads(result.stdout)
        self.assertEqual(record["name"], "清华大学")
        self.assertEqual(record["verification"], "official-current")
        self.assertTrue(record["requirements"]["paper_and_margins"])

    def test_query_warns_for_historical_and_unknown(self):
        historical = run_query("--school", "PKU")
        self.assertEqual(historical.returncode, 0, historical.stderr)
        self.assertIn("仅核实官方历史版", historical.stdout)
        self.assertIn("核对现行版本", historical.stdout)

        unverified = run_query("--school", "中国人民大学")
        self.assertEqual(unverified.returncode, 0, unverified.stderr)
        self.assertIn("未核实到公开官方规范", unverified.stdout)
        self.assertIn("未核实", unverified.stdout)

    def test_ambiguous_alias_refuses_to_guess(self):
        ambiguous = run_query("--school", "中国石油大学")
        self.assertEqual(ambiguous.returncode, 2)
        self.assertIn("中国石油大学（北京）", ambiguous.stderr)
        self.assertIn("中国石油大学（华东）", ambiguous.stderr)

    def test_committed_data_matches_reproducible_builder_output(self):
        builder = ROOT / "tools" / "build-thesis-format-library.py"
        before = (DATA.read_bytes(), (DATA.parent / "INDEX.md").read_bytes())
        result = subprocess.run(
            [sys.executable, str(builder)],
            cwd=ROOT,
            env=dict(os.environ, PYTHONIOENCODING="utf-8"),
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=60,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        after = (DATA.read_bytes(), (DATA.parent / "INDEX.md").read_bytes())
        self.assertEqual(before, after, "generated JSON/INDEX was stale; rebuild and commit it")


if __name__ == "__main__":
    unittest.main()
