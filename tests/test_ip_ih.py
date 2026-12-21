"""Stdlib tests for IP10 / IP02 / IH06 harvest helpers (no SAP)."""

from __future__ import annotations

import sys
import tempfile
import unittest
import zipfile
from datetime import date
from pathlib import Path
from unittest import mock

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from iw29_export.config import Config  # noqa: E402


def load_config_from_text(body: str) -> Config:
    with tempfile.TemporaryDirectory() as scratch:
        path = Path(scratch) / "config.toml"
        path.write_text(f"[sap]\nsystem = 'FR3'\n\n{body}", encoding="utf-8")
        return Config.load(path)


class Ip10LookaheadTests(unittest.TestCase):
    def test_next_date_skips_complete_history(self):
        from datetime import date

        from iw29_export.ip10 import next_plan_date

        calls = [
            ("14.02.2022", "New start Complete"),
            ("15.08.2029", "New start Hold"),
            ("15.02.2033", "Scheduled Hold"),
            ("15.08.2036", "Scheduled Hold"),
            ("15.02.2038", "Scheduled Hold"),
        ]
        self.assertEqual(next_plan_date(calls, date(2026, 10, 2)), "15.08.2029")

    def test_latest_completion_ignores_blanks(self):
        from iw29_export.ip10 import latest_completion_date

        calls = [
            ("14.02.2022", "New start Complete", "27.02.2022"),
            ("15.08.2029", "New start Hold", ""),
            ("06.01.2027", "New start Complete", "26.01.2026"),
        ]
        self.assertEqual(latest_completion_date(calls), "26.01.2026")

    def test_due_packages_come_from_the_plan_date_row(self):
        from datetime import date

        from iw29_export.ip10 import due_packages_for, parse_due_months, schedule_check

        calls = [
            ("06.01.2027", "New start Complete", "26.01.2026", "12"),
            ("04.01.2029", "New start Hold", "", "36"),
            ("04.01.2032", "Scheduled Hold", "", "48"),
        ]
        self.assertEqual(due_packages_for(calls, date(2026, 10, 6)), "36")
        self.assertEqual(schedule_check("26.01.2026", "36", "04.01.2029"), "✅")
        self.assertEqual(schedule_check("23.01.2023", "72", "23.01.2027"), "❌")
        self.assertEqual(schedule_check("01.01.2024", "36", "01.07.2027"), "✅")
        self.assertEqual(schedule_check("01.01.2024", "36", "01.08.2027"), "❌")
        self.assertEqual(schedule_check("26.01.2026", "", "04.01.2029"), "")
        self.assertEqual(parse_due_months("3 YR"), 36)

    def test_plan_ids_keep_punctuation(self):
        from iw29_export.ip10 import load_plans

        with tempfile.TemporaryDirectory() as scratch:
            listing = Path(scratch) / "plans.txt"
            listing.write_text(
                "AD/PS33113B1\n"
                r"AD\PS33113B1" + "\n"
                "ACPSV_311-53|A\n"
                "nope\n",
                encoding="utf-8",
            )
            self.assertEqual(
                load_plans(listing),
                ["AD/PS33113B1", r"AD\PS33113B1", "ACPSV_311-53|A", "nope"],
            )

    def test_list_of_five_writes_two_column_csv(self):
        from datetime import date

        from iw29_export.ip10 import load_plans, run

        config = load_config_from_text("[runtime]\nmock = true\n")
        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            listing = folder / "plans.txt"
            listing.write_text(
                "# header\n"
                "ACPSV31153A\n"
                "ACPSV54253A\n"
                "ACPSV54263A\n"
                "ACPSV70107A\n"
                "ACPSV00000\n",
                encoding="utf-8",
            )
            self.assertEqual(len(load_plans(listing)), 5)
            out = folder / "ip10_plan_dates.csv"
            rows = run(config, listing, out, today=date(2026, 10, 2))
            text = out.read_text(encoding="utf-8-sig")
            styles = zipfile.ZipFile(out.with_suffix(".xlsx")).read("xl/styles.xml").decode("utf-8")
        self.assertEqual(len(rows), 5)
        self.assertIn('name val="Tw Cen MT"', styles)
        self.assertIn('sz val="10"', styles)
        self.assertNotIn("Calibri", styles)
        self.assertTrue(
            text.startswith(
                "Inspection Plan,Completion Date,Due Packages,PlanDate,Checks,Seconds"
            )
        )
        self.assertEqual(len(text.splitlines()), 6)
        dated = [row for row in rows if row.plan != "ACPSV00000"]
        self.assertTrue(all(row.plan_date == "15.08.2029" for row in dated))
        self.assertTrue(all(row.completion_date == "27.02.2022" for row in dated))
        self.assertTrue(all(row.due_packages == "84" for row in dated))
        self.assertTrue(all(row.check == "✅" for row in dated))
        self.assertTrue(all(float(row.seconds) >= 0 for row in rows))
        history = next(row for row in rows if row.plan == "ACPSV00000")
        self.assertEqual(history.plan_date, "")
        self.assertEqual(history.completion_date, "27.02.2022")
        self.assertEqual(history.due_packages, "")
        self.assertEqual(history.check, "")

    def test_middle_date_stays_inside_the_current_year(self):
        from datetime import date

        from iw29_export.ip10 import middle_plan_call

        today = date(2026, 11, 9)
        calls = [
            ("15.03.2025", "Scheduled Hold", "", "12"),
            ("15.03.2026", "Scheduled Hold", "", "12"),
            ("20.12.2026", "Scheduled Hold", "", "24"),
            ("15.08.2027", "Scheduled Hold", "", "36"),
        ]
        self.assertEqual(middle_plan_call(calls, today)[0], "20.12.2026")
        overdue = [
            ("15.03.2026", "Scheduled Hold", "01.03.2026", "12"),
            ("15.08.2027", "Scheduled Hold", "", "36"),
        ]
        self.assertEqual(middle_plan_call(overdue, today)[0], "15.03.2026")
        self.assertEqual(middle_plan_call([("09.11.2026", "Hold", "", "12")], today)[0], "09.11.2026")
        self.assertIsNone(middle_plan_call([("15.08.2027", "Hold", "", "36")], today))
        completed = [("15.06.2026", "New start Complete", "20.06.2026", "12")]
        self.assertIsNone(middle_plan_call(completed, today))


class _FakeChildren:
    def __init__(self, nodes):
        self._nodes = nodes

    @property
    def Count(self):
        return len(self._nodes)

    def __call__(self, index):
        return self._nodes[index]


class _FakeNode:
    def __init__(self, kind, name, text="", children=None, node_id="", select=None):
        self.Type = kind
        self.Name = name
        self.Text = text
        self.Id = node_id or f"wnd[0]/usr/{name}"
        self.Children = _FakeChildren(children or [])
        if select is not None:
            self.select = select


class _FakeSession:
    def __init__(self, usr):
        self._usr = usr

    def optional(self, element_id):
        return self._usr if element_id == "wnd[0]/usr" else None

    def wait_ready(self, timeout_s=None):
        return None


class Ip10InternalTests(unittest.TestCase):
    def test_past_plan_dates_are_excluded(self):
        from iw29_export.ip10_internal import keep_call, rows_for_item

        today = date(2026, 10, 26)
        calls = [
            ("01.01.2025", "New start Complete", "15.01.2025", "12"),
            ("25.10.2026", "Scheduled Hold", "", "24"),
            ("26.10.2026", "Scheduled Hold", "", "36"),
            ("15.08.2027", "Scheduled Hold", "", "36"),
        ]
        self.assertFalse(keep_call(calls[0], today))
        self.assertFalse(keep_call(calls[1], today))
        self.assertTrue(keep_call(calls[2], today))
        rows = rows_for_item("ACLVHVZ7620A", calls, today, "1.00")
        self.assertEqual([row.plan_date for row in rows], ["26.10.2026", "15.08.2027"])
        self.assertTrue(all(row.completion_date == "15.01.2025" for row in rows))

    def test_mock_writes_csv_and_item_log(self):
        from iw29_export.ip10_internal import run

        config = load_config_from_text("[runtime]\nmock = true\n")
        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            listing = folder / "plans.txt"
            listing.write_text("ACLVHVZ7620A\nACLVHVZ0000\n", encoding="utf-8")
            out = folder / "ip10_internal_plan_dates.xlsx"
            log_path = folder / "ip10_internal_maintenance_items.txt"
            rows = run(
                config,
                listing,
                out,
                log_path=log_path,
                today=date(2026, 10, 26),
            )
            csv_path = out.with_suffix(".csv")
            text = csv_path.read_text(encoding="utf-8-sig")
            styles = zipfile.ZipFile(out).read("xl/styles.xml").decode("utf-8")
            log_text = log_path.read_text(encoding="utf-8")
        self.assertEqual(len(rows), 2)
        self.assertTrue(all(row.plan == "ACLVHVZ7620A" for row in rows))
        self.assertIn("Inspection Plan", text)
        self.assertIn("15.08.2027", text)
        self.assertIn("26.10.2026", text)
        self.assertNotIn("01.01.2025", text)
        self.assertIn('name val="Tw Cen MT"', styles)
        self.assertIn('sz val="10"', styles)
        self.assertIn("ACLVHVZ7620A\tACLVHVZ7620A-1\t", log_text)
        self.assertIn("ACLVHVZ0000\tACLVHVZ0000-1\t", log_text)
        self.assertNotIn("Non Intrusive", log_text)

    def test_plan_without_item_overview_reads_its_single_item(self):
        from iw29_export import ip10_internal

        usr = _FakeNode(
            "GuiUserArea",
            "usr",
            children=[
                _FakeNode("GuiTab", "T\\11", select=lambda: None),
                _FakeNode("GuiTextField", "RMIPM-WAPOS", "30034827", node_id="wnd[0]/usr/sub/txtRMIPM-WAPOS"),
                _FakeNode(
                    "GuiTextField",
                    "RMIPM-PSTXT",
                    "CLV/TOES7010 - Intrusive Major Insp.",
                    node_id="wnd[0]/usr/sub/txtRMIPM-PSTXT",
                ),
                _FakeNode("GuiTab", "T\\14", select=lambda: None),
            ],
        )
        session = _FakeSession(usr)
        items = ip10_internal._read_items(session)
        self.assertEqual(
            items,
            [(ip10_internal.SINGLE_ITEM_ROW, "30034827", "CLV/TOES7010 - Intrusive Major Insp.")],
        )

    def test_single_item_skips_overview_row_selection(self):
        from unittest import mock

        from iw29_export import ip10_internal

        with mock.patch.object(ip10_internal, "_select_item_row") as select_row, \
                mock.patch.object(ip10_internal, "_select_named", return_value=True), \
                mock.patch.object(ip10_internal, "_header_item", return_value="30034827"), \
                mock.patch.object(ip10_internal, "_read_call_table", return_value=[("04.01.2027", "Hold", "", "36")]):
            harvested = ip10_internal._read_item_calls(
                object(),
                [(ip10_internal.SINGLE_ITEM_ROW, "30034827", "Intrusive Major Insp.")],
            )
        select_row.assert_not_called()
        self.assertEqual(harvested, [("30034827", "Intrusive Major Insp.", [("04.01.2027", "Hold", "", "36")])])

    def test_two_item_plan_still_selects_overview_rows(self):
        from unittest import mock

        from iw29_export import ip10_internal

        with mock.patch.object(ip10_internal, "_select_item_row", return_value=True) as select_row, \
                mock.patch.object(ip10_internal, "_select_named", return_value=True), \
                mock.patch.object(ip10_internal, "_header_item", return_value="30013495"), \
                mock.patch.object(ip10_internal, "_read_call_table", return_value=[]):
            ip10_internal._read_item_calls(
                object(), [(1, "30013495", "Major Intrusive Inspection 6-EC-3220A")]
            )
        select_row.assert_called_once_with(mock.ANY, 1)

    def test_description_keeps_intrusive_and_internal_only(self):
        from iw29_export.ip10_internal import is_internal_description

        self.assertTrue(
            is_internal_description("CLV/HUVZ7620A - Intrusive Major Insp.")
        )
        self.assertTrue(is_internal_description("Internal visual inspection"))
        self.assertFalse(
            is_internal_description("CLV/HUVZ7620A - Non Intrusive Maj. Insp.")
        )
        self.assertFalse(is_internal_description("non-intrusive"))
        self.assertFalse(is_internal_description("NONINTRUSIVE check"))
        self.assertFalse(is_internal_description("Non Intr. Inspection"))
        self.assertTrue(
            is_internal_description("Major Intr. Inspection 5-DA-1175/BV")
        )


class _WaposCell:
    def __init__(self, visible_row: int):
        self.Name = "RMIPM-WAPOS"
        self.Id = f"wnd[0]/usr/tblSAPLIWP3TCTRL_0220/txtRMIPM-WAPOS[0,{visible_row}]"
        self.caretPosition = None
        self.focused = False

    def setFocus(self):
        self.focused = True


class _OverviewTable:
    def __init__(self, cell, position: int = 0):
        self.Children = _FakeChildren([cell])
        self.verticalScrollbar = type("Scroll", (), {"position": position})()
        self._row = type("Row", (), {"selected": False})()

    def getAbsoluteRow(self, absolute):
        self.verticalScrollbar.position = absolute
        return self._row


class Ip02Tests(unittest.TestCase):
    def test_past_only_item_keeps_the_latest_completion(self):
        from iw29_export.ip02 import rows_for_plan_item

        today = date(2026, 10, 28)
        calls = [
            ("01.01.2025", "New start Complete", "15.01.2025", "12"),
            ("01.06.2024", "Complete", "20.06.2024", "12"),
        ]
        rows = rows_for_plan_item("6DS5230A", "3001", "Major Insp.", calls, today, "1.20")
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0].item, "3001")
        self.assertEqual(rows[0].plan_date, "")
        self.assertEqual(rows[0].completion_date, "15.01.2025")
        self.assertEqual(rows[0].due_packages, "")

    def test_mock_keeps_every_item_on_a_two_item_plan(self):
        from iw29_export.ip02 import run

        config = load_config_from_text("[runtime]\nmock = true\n")
        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            listing = folder / "plans.txt"
            listing.write_text("ACLVHVZ7620A\nACLVHVZ0000\n", encoding="utf-8")
            out = folder / "ip02_plan_dates.csv"
            log_path = folder / "ip02_maintenance_items.txt"
            rows = run(
                config,
                listing,
                out,
                log_path=log_path,
                today=date(2026, 10, 26),
            )
            text = out.read_text(encoding="utf-8-sig")
            styles = zipfile.ZipFile(out.with_suffix(".xlsx")).read("xl/styles.xml").decode("utf-8")
            workbook = zipfile.ZipFile(out.with_suffix(".xlsx")).read("xl/workbook.xml").decode("utf-8")
            log_text = log_path.read_text(encoding="utf-8")
        intrusive = [row for row in rows if row.item == "ACLVHVZ7620A-1"]
        other = [row for row in rows if row.item == "ACLVHVZ7620A-2"]
        self.assertEqual([row.plan_date for row in intrusive], ["15.08.2027", "26.10.2026"])
        self.assertEqual(other[0].plan_date, "")
        self.assertEqual(other[0].completion_date, "15.01.2025")
        self.assertIn("Non Intrusive", text)
        self.assertIn("Non Intrusive", log_text)
        self.assertNotIn("01.01.2025", text)
        self.assertIn("Maintenance Item", text)
        self.assertIn('name val="Tw Cen MT"', styles)
        self.assertIn('sz val="10"', styles)
        self.assertIn("IP02", workbook)

    def test_two_item_plan_selects_each_row_before_the_call_tab(self):
        import time
        from unittest import mock

        from iw29_export import ip02

        overview = [(0, "3001", "Intrusive"), (1, "3002", "Non Intrusive")]
        calls = [("15.08.2027", "Scheduled Hold", "", "36")]
        with mock.patch.object(ip02, "_open_plan"), \
                mock.patch.object(ip02, "_read_items", return_value=overview), \
                mock.patch.object(ip02, "_select_item_row", return_value=True) as select_row, \
                mock.patch.object(ip02, "_select_named", return_value=True) as select_tab, \
                mock.patch.object(ip02, "_header_item", side_effect=["3001", "3002"]), \
                mock.patch.object(ip02, "_read_call_table", return_value=calls):
            rows, found = ip02._read_plan(
                object(), "6DS5230A", date(2026, 10, 28), time.perf_counter()
            )
        self.assertEqual([call.args[1] for call in select_row.call_args_list], [0, 1])
        self.assertEqual(select_tab.call_count, 2)
        self.assertEqual([row.item for row in rows], ["3001", "3002"])
        self.assertEqual([row.plan_date for row in rows], ["15.08.2027", "15.08.2027"])
        self.assertEqual(len(found), 2)

    def test_single_item_plan_skips_overview_selection(self):
        import time
        from unittest import mock

        from iw29_export import ip02

        overview = [(ip02.SINGLE_ITEM_ROW, "30034827", "Only item")]
        with mock.patch.object(ip02, "_open_plan"), \
                mock.patch.object(ip02, "_read_items", return_value=overview), \
                mock.patch.object(ip02, "_select_item_row") as select_row, \
                mock.patch.object(ip02, "_select_named", return_value=True), \
                mock.patch.object(ip02, "_header_item", return_value="30034827"), \
                mock.patch.object(ip02, "_read_call_table", return_value=[
                    ("04.01.2027", "Hold", "26.01.2026", "36")
                ]):
            rows, _found = ip02._read_plan(
                object(), "ACLVTOES7010", date(2026, 10, 28), time.perf_counter()
            )
        select_row.assert_not_called()
        self.assertEqual(rows[0].item, "30034827")
        self.assertEqual(rows[0].plan_date, "04.01.2027")

    def test_overview_selection_focuses_the_item_number(self):
        from unittest import mock

        from iw29_export import ip10_internal

        cell = _WaposCell(visible_row=0)
        table = _OverviewTable(cell, position=0)
        session = _FakeSession(None)
        with mock.patch.object(ip10_internal, "_select_named", return_value=True), \
                mock.patch.object(ip10_internal, "_table_named", return_value=table):
            selected = ip10_internal._select_item_row(session, 1)
        self.assertTrue(selected)
        self.assertTrue(table._row.selected)
        self.assertTrue(cell.focused)
        self.assertEqual(cell.caretPosition, 0)


class _AbnumCell:
    def __init__(self, visible_row: int):
        self.Name = "RMIPM-ABNUM"
        self.Id = f"wnd[0]/usr/tblSAPLIWP3TCTRL_0121/txtRMIPM-ABNUM[0,{visible_row}]"
        self.caretPosition = None
        self.focused = False

    def setFocus(self):
        self.focused = True


class Ip10WoTests(unittest.TestCase):
    def test_every_called_status_opens_the_order(self):
        from iw29_export.ip10_called import disposition
        from iw29_export.ip10_wo import opens_work_order

        for status in ("New start  Called", "Scheduled  Called", "Schedule Called"):
            self.assertTrue(opens_work_order(status), status)
            self.assertEqual(disposition("03.01.2027", status), "call", status)
        for status in ("New start  Complete", "Scheduled  Complete", "Scheduled  Hold", ""):
            self.assertFalse(opens_work_order(status), status)

    def test_only_2027_rows_that_are_not_called_are_released(self):
        from iw29_export.ip10_wo import needs_release

        self.assertTrue(needs_release("15.09.2027", "New start Hold"))
        self.assertTrue(needs_release("15.03.2027", "New start"))
        self.assertFalse(needs_release("15.08.2026", "Scheduled Hold"))
        self.assertFalse(needs_release("04.01.2027", "Schedule Called"))
        self.assertFalse(needs_release("04.01.2027", "Scheduled Complete"))
        self.assertFalse(needs_release("04.01.2027", "Skipped"))

    def test_mock_releases_2027_holds_and_reads_every_order(self):
        from iw29_export.ip10_wo import run

        config = load_config_from_text("[runtime]\nmock = true\n")
        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            listing = folder / "plans.txt"
            listing.write_text("ACLVTES3130B\nACLVTES31300\n", encoding="utf-8")
            out = folder / "ip10_wo_orders.csv"
            rows = run(config, listing, out)
            text = out.read_text(encoding="utf-8-sig")
            workbook = zipfile.ZipFile(out.with_suffix(".xlsx")).read("xl/workbook.xml").decode("utf-8")
        self.assertEqual(
            [(row.plan, row.plan_date) for row in rows],
            [
                ("ACLVTES3130B", "04.01.2027"),
                ("ACLVTES3130B", "15.09.2027"),
                ("ACLVTES3130B", "01.11.2027"),
                ("ACLVTES3130B", "15.03.2027"),
                ("ACLVTES31300", "01.06.2026"),
            ],
        )
        self.assertEqual(
            [row.order for row in rows],
            ["40000004", "73250005", "40000006", "73250007", "40000000"],
        )
        self.assertNotIn("15.08.2026", text)
        self.assertNotIn("Hold", text)
        self.assertTrue(text.startswith("Inspection Plan,PlanDate,Packages,Work Order,Seconds"))
        self.assertIn("IP10 WO", workbook)


class Ip10CalledTests(unittest.TestCase):
    def test_only_2027_schedule_called_rows_qualify(self):
        from iw29_export.ip10_called import disposition, keep_call

        self.assertTrue(keep_call("04.01.2027", "Schedule Called"))
        self.assertTrue(keep_call("01.11.2027", "Scheduled Called"))
        self.assertTrue(keep_call("04.01.2027", "SCHEDULE CALLED"))
        self.assertFalse(keep_call("01.06.2026", "Schedule Called"))
        self.assertFalse(keep_call("15.09.2027", "Scheduled Hold"))
        self.assertTrue(keep_call("03.01.2027", "New start  Called"))
        self.assertFalse(keep_call("", "Schedule Called"))
        self.assertEqual(disposition("04.01.2027", "Schedule Called"), "call")
        self.assertEqual(disposition("04.01.2027", "Released"), "call")
        self.assertEqual(disposition("15.03.2027", "New start"), "release")
        self.assertEqual(disposition("15.03.2027", "Not released"), "release")
        self.assertEqual(disposition("15.09.2027", "Scheduled Hold"), "release")
        self.assertEqual(disposition("15.09.2027", "New start Hold"), "release")
        self.assertEqual(disposition("15.09.2027", "New start Complete"), "")
        self.assertEqual(disposition("01.06.2026", "Scheduled Hold"), "")

    def test_iw38_orders_fill_only_the_released_rows(self):
        from iw29_export.ip10_called import CalledRow, assign_orders

        rows = [
            CalledRow("ACLVTES3130B", "04.01.2027", "36", "4001", "Called"),
            CalledRow("ACLVTES3130B", "15.03.2027", "12", "", "Released"),
            CalledRow("CLVOBJZ8660A", "07.01.2027", "24", "", "Released"),
        ]
        assign_orders(
            rows,
            [
                ("ACLVTES3130B", "15.03.2027", "73251210"),
                ("CLVOBJZ8660A", "01.01.2026", "70000001"),
                ("CLVOBJZ8660A", "", "70000002"),
            ],
        )
        self.assertEqual(rows[0].order, "4001")
        self.assertEqual(rows[1].order, "73251210")
        self.assertEqual(rows[2].order, "")
        lone = [CalledRow("CLBUOYCOMPC6", "07.01.2027", "30", "", "Released")]
        assign_orders(lone, [("", "", "73259999")])
        self.assertEqual(lone[0].order, "73259999")

    def test_mock_writes_the_2027_called_orders(self):
        from iw29_export.ip10_called import run

        config = load_config_from_text("[runtime]\nmock = true\n")
        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            listing = folder / "plans.txt"
            listing.write_text("ACLVTES3130B\nACLVTES31300\n", encoding="utf-8")
            out = folder / "ip10_called_orders.csv"
            rows = run(config, listing, out)
            text = out.read_text(encoding="utf-8-sig")
            workbook = zipfile.ZipFile(out.with_suffix(".xlsx")).read("xl/workbook.xml").decode("utf-8")
            styles = zipfile.ZipFile(out.with_suffix(".xlsx")).read("xl/styles.xml").decode("utf-8")
        self.assertEqual(
            [row.plan_date for row in rows],
            ["04.01.2027", "15.09.2027", "01.11.2027", "15.03.2027"],
        )
        self.assertEqual([row.packages for row in rows], ["36", "48", "36", "12"])
        self.assertEqual(
            [row.order for row in rows],
            ["40000004", "73250005", "40000006", "73250007"],
        )
        self.assertEqual(
            [row.action for row in rows],
            ["Called", "Released", "Called", "Released"],
        )
        self.assertTrue(all(row.plan == "ACLVTES3130B" for row in rows))
        self.assertEqual(rows[0].seconds, rows[1].seconds)
        self.assertGreaterEqual(float(rows[0].seconds), 0)
        self.assertTrue(
            text.startswith("Inspection Plan,PlanDate,Packages,Work Order,Action,Seconds")
        )
        self.assertNotIn("15.08.2026", text)
        self.assertIn("15.09.2027", text)
        self.assertIn("IP10 Called", workbook)
        self.assertIn('name val="Tw Cen MT"', styles)

    def test_read_plan_opens_only_the_matching_rows(self):
        from unittest import mock

        from iw29_export import ip10_called

        calls = [
            ip10_called.ScheduleCall(1, "15.08.2026", "Scheduled Hold", "24"),
            ip10_called.ScheduleCall(4, "04.01.2027", "Schedule Called", "36"),
            ip10_called.ScheduleCall(5, "15.09.2027", "New start Hold", "48"),
            ip10_called.ScheduleCall(6, "01.11.2027", "Scheduled Called", "3 YR"),
            ip10_called.ScheduleCall(8, "15.03.2027", "New start", "12"),
            ip10_called.ScheduleCall(9, "20.04.2027", "Scheduled Hold", "24"),
        ]
        with mock.patch.object(ip10_called, "_open_plan"), \
                mock.patch.object(ip10_called, "_read_schedule", return_value=calls), \
                mock.patch.object(ip10_called, "_open_order", side_effect=["4001", "4006"]) as open_order, \
                mock.patch.object(ip10_called, "_release_call") as release:
            rows = ip10_called._read_plan(object(), "ACLVTES3130B")
        self.assertEqual([call.args[2] for call in open_order.call_args_list], [4, 6])
        self.assertEqual([call.args[2] for call in release.call_args_list], [5, 8, 9])
        self.assertEqual(
            [row.plan_date for row in rows],
            ["04.01.2027", "15.09.2027", "01.11.2027", "15.03.2027", "20.04.2027"],
        )
        self.assertEqual(
            [row.action for row in rows],
            ["Called", "Released", "Called", "Released", "Released"],
        )
        self.assertEqual([row.order for row in rows], ["4001", "", "4006", "", ""])
        self.assertEqual(rows[2].packages, "36")

    def test_select_focuses_the_call_number_before_calls(self):
        from unittest import mock

        from iw29_export import ip10_called

        cell = _AbnumCell(visible_row=0)
        table = _OverviewTable(cell, position=0)
        session = _FakeSession(None)
        with mock.patch.object(ip10_called, "_schedule_table", return_value=table):
            selected = ip10_called._select_call_row(session, 4)
        self.assertTrue(selected)
        self.assertTrue(table._row.selected)
        self.assertTrue(cell.focused)
        self.assertEqual(cell.caretPosition, 0)

    def test_work_order_is_the_number_beside_the_wpm_type(self):
        from iw29_export import ip10_called

        class _Field:
            def __init__(self, kind, name, text, suffix):
                self.Type = kind
                self.Name = name
                self.Text = text
                self.text = text
                self.Id = f"wnd[0]/usr/subSUB_KOPF:SAPLCOIH:1102/{suffix}{name}"
                self.Children = _FakeChildren([])

        class _Status:
            text = ""

        class _Session(_FakeSession):
            def status(self):
                return _Status()

            def window_title(self):
                return "Display Planned Work Order 73251210: Central Header"

        header = type("Header", (), {})()
        header.Children = _FakeChildren(
            [
                _Field("GuiLabel", "CAUFVD-AUFNR", "Order", "lbl"),
                _Field("GuiCTextField", "CAUFVD-AUART", "WPM", "ctxt"),
                _Field("GuiTextField", "CAUFVD-AUFNR", "73251210", "txt"),
            ]
        )
        self.assertEqual(ip10_called._read_order(_Session(header)), "73251210")

    def test_visible_calls_use_the_absolute_row(self):
        from iw29_export.ip10_called import _visible_calls

        class _Cell:
            def __init__(self, name, row, text):
                self.Name = name
                self.Text = text
                self.Id = f"wnd[0]/usr/tblSAPLIWP3TCTRL_0121/txt{name}[1,{row}]"

        table = type("Table", (), {})()
        table.Children = _FakeChildren(
            [
                _Cell("RMIPM-NPLDA", 0, "04.01.2027"),
                _Cell("TERMFELD2", 0, "Schedule Called"),
                _Cell("TERMFELD3", 0, "36"),
            ]
        )
        calls = _visible_calls(table, 4)
        self.assertEqual(len(calls), 1)
        self.assertEqual(calls[0].absolute, 4)
        self.assertEqual(calls[0].plan_date, "04.01.2027")
        self.assertEqual(calls[0].scheduling_type, "Schedule Called")
        self.assertEqual(calls[0].packages, "36")


class Ih06Tests(unittest.TestCase):
    def test_tags_skip_comments_and_wrap_the_search(self):
        from iw29_export.errors import ExportError
        from iw29_export.ih06 import load_tags, search_pattern

        with tempfile.TemporaryDirectory() as scratch:
            listing = Path(scratch) / "tags.txt"
            listing.write_text(
                "# valves\n"
                "\n"
                "OB-PCV-25355\n"
                "ob-pcv-25355\n"
                "*OB-XV-1*\n",
                encoding="utf-8",
            )
            self.assertEqual(load_tags(listing), ["OB-PCV-25355", "*OB-XV-1*"])
            listing.write_text("# nothing\n", encoding="utf-8")
            with self.assertRaises(ExportError):
                load_tags(listing)
        self.assertEqual(search_pattern("OB-PCV-25355"), "*OB-PCV-25355*")
        self.assertEqual(search_pattern("*OB-XV-1*"), "*OB-XV-1*")
        self.assertEqual(search_pattern("OB-XV-?"), "OB-XV-?")

    def test_menu_prefers_maintenance_item_over_the_plan(self):
        from iw29_export.ih06 import menu_to_open, pick_menu

        leaves = [
            ("wnd[0]/mbar/menu[5]/menu[0]", "Environment > Equipment"),
            ("wnd[0]/mbar/menu[5]/menu[5]", "Environment > Maintenance item"),
            ("wnd[0]/mbar/menu[5]/menu[6]", "Environment > Maintenance plan"),
        ]
        self.assertEqual(pick_menu(leaves)[0], "wnd[0]/mbar/menu[5]/menu[5]")
        self.assertEqual(
            menu_to_open([("id", "Goto > Something else")], recorded_present=True)[0],
            "wnd[0]/mbar/menu[5]/menu[5]",
        )

    def test_verdict_is_yes_only_for_an_item_list(self):
        from iw29_export.ih06 import verdict

        self.assertEqual(
            verdict("No objects were selected", [], 0, "Maintenance Item List", "IP18"),
            ("No", "", "No objects were selected"),
        )
        self.assertEqual(
            verdict("", ["IPN-GH063303", "IPN-GH063303"], 2, "Maintenance Item List", "IP18"),
            ("Yes", "IPN-GH063303", ""),
        )
        self.assertEqual(
            verdict("", [], 4, "Maintenance Item List", "IP18")[0],
            "Yes",
        )
        self.assertEqual(
            verdict("", [], 4, "Functional Location List", "IH06"),
            ("", "", "still on the functional location list"),
        )
        self.assertEqual(
            verdict("No functional location found", [], None, "Functional Location", "IH06")[0],
            "No",
        )

    def test_mock_writes_yes_and_no(self):
        from iw29_export.ih06 import run

        config = load_config_from_text("[runtime]\nmock = true\n")
        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            listing = folder / "tags.txt"
            listing.write_text("OB-PCV-25355\nOB-PCV-25350\n", encoding="utf-8")
            out = folder / "ih06_inspection_plans.csv"
            rows = run(config, listing, out)
            text = out.read_text(encoding="utf-8-sig")
            styles = zipfile.ZipFile(out.with_suffix(".xlsx")).read("xl/styles.xml").decode("utf-8")
        self.assertEqual([row.has_plan for row in rows], ["Yes", "No"])
        self.assertEqual(rows[0].plans, "IP-OB-PCV-25355")
        self.assertEqual(rows[1].plans, "")
        self.assertIn("no inspection plan", rows[1].detail)
        self.assertIn('name val="Tw Cen MT"', styles)
        self.assertTrue(text.startswith("Tag,Has Plan,Plans,Seconds,Detail"))
        self.assertEqual(len(text.splitlines()), 3)


class Ih06ReportTests(unittest.TestCase):
    def test_report_tag_file_lists_the_recorded_tag(self):
        from iw29_export.ih06 import load_tags
        from iw29_export.ih06_report import DEFAULT_LIST
        from iw29_export.paths import IH06_REPORT_TAG_LIST

        self.assertEqual(DEFAULT_LIST, IH06_REPORT_TAG_LIST)
        self.assertTrue(IH06_REPORT_TAG_LIST.is_file())
        self.assertIn("TO-VF-2712", load_tags(IH06_REPORT_TAG_LIST))

    def test_mock_writes_order_and_blank_plan_rows(self):
        from iw29_export.ih06_report import run

        config = load_config_from_text("[runtime]\nmock = true\n")
        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            listing = folder / "report_tags.txt"
            listing.write_text("TO-VF-2712\nTO-VF-2710\n", encoding="utf-8")
            out = folder / "ih06_tag_report.csv"
            rows = run(config, listing, out)
            text = out.read_text(encoding="utf-8-sig")
            styles = zipfile.ZipFile(out.with_suffix(".xlsx")).read("xl/styles.xml").decode("utf-8")
            findings = (folder / "ih06_tag_report_findings.csv").read_text(encoding="utf-8-sig")
            workbook = zipfile.ZipFile(out.with_suffix(".xlsx")).read("xl/workbook.xml").decode("utf-8")
        self.assertEqual(rows[0].work_order, "63271454")
        self.assertEqual(rows[0].notification, "10000001")
        self.assertEqual(rows[1].work_order, "")
        self.assertIn("no maintenance plan", rows[1].detail)
        self.assertIn('name val="Tw Cen MT"', styles)
        self.assertTrue(text.startswith("Tag,Functional Location,Maintenance Plan,"))
        self.assertEqual(len(text.splitlines()), 3)
        self.assertIn('name="Findings"', workbook)
        self.assertIn("63271454", findings)
        self.assertIn("visual inspection complete", findings)
        self.assertIn("no maintenance plan", findings)

    def test_cli_mock_uses_the_report_tag_list(self):
        from iw29_export import cli

        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            config = folder / "config.toml"
            config.write_text("[sap]\nsystem = 'FR3'\n\n[runtime]\nmock = true\n", encoding="utf-8")
            listing = folder / "report_tags.txt"
            listing.write_text("TO-VF-2712\n", encoding="utf-8")
            out = folder / "report.csv"
            code = cli.main(
                [
                    "ih06-report",
                    "-c",
                    str(config),
                    "--mock",
                    "--list",
                    str(listing),
                    "--out",
                    str(out),
                    "-q",
                ]
            )
            self.assertEqual(code, 0)
            self.assertIn("63271454", out.read_text(encoding="utf-8-sig"))

    def test_findings_cache_replaces_the_previous_tag_summary(self):
        from iw29_export import ih06_findings

        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            first = ih06_findings.FindingSummary(tag="TO-VF-2712", summary="first note")
            second = ih06_findings.FindingSummary(tag="TO-VF-2712", summary="latest note")
            other = ih06_findings.FindingSummary(tag="TO-VF-2710", summary="other tag")
            ih06_findings.write_cache(root, [first, other])
            ih06_findings.write_cache(root, [second])
            cached = ih06_findings.read_cache(root)
            folder = ih06_findings.reset_tag_cache(root, "TO-VF-2712")
            (folder / "old.pdf").write_bytes(b"%PDF-old")
            ih06_findings.reset_tag_cache(root, "TO-VF-2712")
            self.assertFalse((folder / "old.pdf").exists())
        self.assertEqual(cached["TO-VF-2712"]["summary"], "latest note")
        self.assertEqual(cached["TO-VF-2710"]["summary"], "other tag")
        self.assertEqual(len(cached), 2)

    def test_cache_reset_rejects_parent_paths_and_keeps_distinct_folders(self):
        from iw29_export import ih06_findings

        with tempfile.TemporaryDirectory() as scratch:
            parent = Path(scratch)
            root = parent / "cache"
            root.mkdir()
            sibling = parent / "keep.txt"
            sibling.write_text("keep", encoding="utf-8")
            with self.assertRaises(ValueError):
                ih06_findings.reset_tag_cache(root, "..")
            with self.assertRaises(ValueError):
                ih06_findings.reset_tag_cache(root, ".")
            self.assertTrue(sibling.is_file())
            self.assertTrue(root.is_dir())
            first = ih06_findings.reset_tag_cache(root, "TO/VF-2712")
            (first / "one.pdf").write_bytes(b"%PDF-one")
            second = ih06_findings.reset_tag_cache(root, "TO_VF-2712")
            self.assertNotEqual(first, second)
            self.assertTrue((first / "one.pdf").is_file())
            self.assertFalse((second / "one.pdf").exists())

    def test_reports_read_lists_only_extracted_reports(self):
        from iw29_export import ih06_findings
        from iw29_export.ih06_report import ReportRow

        row = ReportRow(
            tag="TO-VF-2712",
            attachments="photo.jpg; scan.pdf; unread.pdf",
            order_text="visual inspection",
        )
        summary = ih06_findings.summarize_rows(
            "TO-VF-2712",
            [row],
            ["Findings: corrosion at the nozzle."],
            ["scan.pdf"],
        )
        self.assertEqual(summary.reports_read, "scan.pdf")
        self.assertNotIn("photo.jpg", summary.reports_read)
        self.assertNotIn("unread.pdf", summary.reports_read)

    def test_download_match_ignores_unrelated_files_and_keeps_colliding_names(self):
        from iw29_export import ih06_findings

        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch) / "tag"
            downloads = Path(scratch) / "Downloads"
            folder.mkdir()
            downloads.mkdir()
            unrelated = downloads / "invoice.pdf"
            unrelated.write_bytes(b"%PDF-invoice")
            exported = folder / "scan.pdf(1).pdf"
            exported.write_bytes(b"%PDF-scan")
            self.assertFalse(
                ih06_findings._is_requested_export(unrelated, folder, "scan.pdf", 1)
            )
            self.assertTrue(
                ih06_findings._is_requested_export(exported, folder, "scan.pdf", 1)
            )
            self.assertTrue(unrelated.is_file())
            (folder / "inspection_1.pdf").write_bytes(b"%PDF-first")
            other = ih06_findings._destination(folder, "inspection 1.pdf", 1)
            self.assertNotEqual(other.name, "inspection_1.pdf")
            self.assertTrue((folder / "inspection_1.pdf").is_file())

    def test_concurrent_cache_writes_keep_both_tags(self):
        import threading

        from iw29_export import ih06_findings

        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            errors = []

            def store(tag: str) -> None:
                try:
                    ih06_findings.write_cache(
                        root, [ih06_findings.FindingSummary(tag=tag, summary=tag)]
                    )
                except Exception as exc:
                    errors.append(exc)

            workers = [
                threading.Thread(target=store, args=(tag,))
                for tag in ("TO-VF-2712", "TO-VF-2710")
            ]
            for worker in workers:
                worker.start()
            for worker in workers:
                worker.join()
            cached = ih06_findings.read_cache(root)
        self.assertEqual(errors, [])
        self.assertEqual(cached["TO-VF-2712"]["summary"], "TO-VF-2712")
        self.assertEqual(cached["TO-VF-2710"]["summary"], "TO-VF-2710")

    def test_cli_rejects_a_parent_path_tag(self):
        from iw29_export import cli

        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            config = folder / "config.toml"
            config.write_text("[sap]\nsystem = 'FR3'\n\n[runtime]\nmock = true\n", encoding="utf-8")
            sibling = folder / "keep.txt"
            sibling.write_text("keep", encoding="utf-8")
            code = cli.main(
                [
                    "ih06-report",
                    "-c",
                    str(config),
                    "--mock",
                    "--tags",
                    "..",
                    "--out",
                    str(folder / "report.csv"),
                    "-q",
                ]
            )
            self.assertNotEqual(code, 0)
            self.assertTrue(sibling.is_file())

    def test_workbook_selects_only_the_first_sheet(self):
        from iw29_export import xlsx

        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "report.xlsx"
            xlsx.write_sheets(
                [
                    ("IH06 report", ["Tag"], [["TO-VF-2712"]], [18]),
                    ("Findings", ["Tag"], [["TO-VF-2712"]], [18]),
                ],
                path,
            )
            archive = zipfile.ZipFile(path)
            first = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
            second = archive.read("xl/worksheets/sheet2.xml").decode("utf-8")
        self.assertIn('tabSelected="1"', first)
        self.assertNotIn("tabSelected", second)

    def test_cli_json_summary_is_the_notes_text(self):
        import io
        import json
        from contextlib import redirect_stdout

        from iw29_export import cli

        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            config = folder / "config.toml"
            config.write_text("[sap]\nsystem = 'FR3'\n\n[runtime]\nmock = true\n", encoding="utf-8")
            out = folder / "report.csv"
            buf = io.StringIO()
            with redirect_stdout(buf):
                code = cli.main(
                    [
                        "ih06-report",
                        "-c",
                        str(config),
                        "--mock",
                        "--tags",
                        "TO-VF-2712",
                        "--out",
                        str(out),
                        "--json",
                        "-q",
                    ]
                )
            payload = json.loads(buf.getvalue())
        self.assertEqual(code, 0)
        self.assertEqual(payload["tag"], "TO-VF-2712")
        self.assertEqual(payload["engine"], "deterministic")
        self.assertIn("63271454", payload["summary"])
        self.assertIn("visual inspection complete", payload["summary"])


if __name__ == "__main__":
    unittest.main()
