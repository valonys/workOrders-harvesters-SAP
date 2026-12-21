"""Catalog, path fallbacks, and CLI labelling."""

from __future__ import annotations

import io
import sys
import unittest
from contextlib import redirect_stdout
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from iw29_export import catalog, cli, iw22_cleanup, iw22_priority, paths  # noqa: E402


class CatalogTests(unittest.TestCase):
    def test_every_cli_command_is_labelled(self):
        names = catalog.command_names()
        self.assertIn("catalog", names)
        self.assertIn("iw22-priority", names)
        self.assertIn("iw38", names)
        self.assertIn("ip10", names)
        self.assertIn("ip02", names)
        self.assertIn("ih06", names)
        self.assertIn("ih06-report", names)
        for item in catalog.HARVESTERS:
            self.assertTrue(item.label)
            self.assertTrue(item.does)
            self.assertTrue(item.sap)

    def test_iw38_command_is_documented_as_iw39(self):
        item = catalog.by_command("iw38")
        self.assertEqual(item.sap, "IW39")
        self.assertIn("IW39", item.does)

    def test_unimplemented_families_are_listed(self):
        codes = {code for code, _note in catalog.NOT_IN_THIS_REPO}
        self.assertTrue({"IH01", "IH08", "IP03", "IP16", "IP24"} <= codes)
        self.assertNotIn("IH06", codes)
        self.assertEqual(catalog.by_command("ih06").sap, "IH06")
        self.assertEqual(catalog.by_command("ip10").sap, "IP10")

    def test_cli_catalog_needs_no_config(self):
        buf = io.StringIO()
        with redirect_stdout(buf):
            code = cli.main(["catalog"])
        self.assertEqual(code, 0)
        text = buf.getvalue()
        self.assertIn("iw22-priority", text)
        self.assertIn("IW39", text)
        self.assertIn("IH01", text)
        self.assertIn("ip10", text)
        self.assertIn("ih06", text)

    def test_workflow_md_contains_catalog_markers(self):
        text = (PROJECT_ROOT / "WORKFLOW.md").read_text(encoding="utf-8")
        self.assertIn("<!-- catalog:start -->", text)
        self.assertIn("`iw22-cleanup`", text)
        self.assertIn("`iw22-priority`", text)
        self.assertIn("IW39", text)
        self.assertIn("`ip10`", text)
        self.assertIn("`ih06`", text)
        self.assertIn("`ih06-report`", text)


class DataPathTests(unittest.TestCase):
    def test_canonical_iw22_lists_exist(self):
        self.assertTrue(paths.IW22_CLEANUP_LIST.is_file())
        self.assertTrue(paths.IW22_PRIORITY_LIST.is_file())
        self.assertEqual(iw22_cleanup.DEFAULT_LIST, paths.IW22_CLEANUP_LIST)
        self.assertEqual(iw22_priority.DEFAULT_LIST, paths.IW22_PRIORITY_LIST)

    def test_first_existing_falls_back(self):
        missing = PROJECT_ROOT / "data" / "does-not-exist.csv"
        found = paths.first_existing(missing, paths.IW22_PRIORITY_LIST)
        self.assertEqual(found, paths.IW22_PRIORITY_LIST)


if __name__ == "__main__":
    unittest.main()
