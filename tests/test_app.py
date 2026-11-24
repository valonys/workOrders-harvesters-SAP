"""Stdlib-only tests: python -m unittest discover -s tests"""

from __future__ import annotations

import sys
import tempfile
import unittest
import zipfile
from datetime import date
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from iw29_export import convert, pipeline, xlsx  # noqa: E402
from iw29_export.config import Config  # noqa: E402
from iw29_export.errors import ConfigError  # noqa: E402

MOCK_CONFIG = """
[sap]
system = "FR3"

[selection]
transaction = "IW29"
lookback_days = 14

[[selection.filters]]
field = "SWERK"
values = ["1000"]

[[selection.filters]]
field = "ARBPL"
values = ["MECH01", "ELEC02"]

[export]
folder = '{folder}'
filename_pattern = "IW29_{{system}}_{{timestamp:%Y%m%d}}.xlsx"

[archive]
enabled = true
archive_after_days = 7

[dataset]
enabled = true

[runtime]
mock = true
log_folder = '{logs}'
"""


def load_config_from_text(body: str) -> Config:
    """Load a minimal config plus whatever section a test cares about."""
    with tempfile.TemporaryDirectory() as scratch:
        path = Path(scratch) / "config.toml"
        path.write_text(f"[sap]\nsystem = 'FR3'\n\n{body}", encoding="utf-8")
        return Config.load(path)


def _write_config(folder: Path) -> Path:
    export_folder = folder / "sync"
    config_path = folder / "config.toml"
    config_path.write_text(
        MOCK_CONFIG.format(folder=export_folder, logs=folder / "logs"),
        encoding="utf-8",
    )
    return config_path


class HeadlessTransportTests(unittest.TestCase):
    def test_missing_sdk_keeps_every_sap_harvest_on_gui(self):
        from iw29_export.sap_transport import GUI_HARVESTS, headless_detail

        detail = headless_detail({"pyrfc": False, "nwrfc_sdk": False, "rfc_com": True})
        self.assertIn("pyrfc is not installed", detail)
        self.assertIn("NetWeaver RFC SDK is not installed", detail)
        self.assertIn("silent logon", detail)
        self.assertIn("SAP GUI Scripting", detail)
        for command, transaction in GUI_HARVESTS:
            self.assertIn(command, detail)
            self.assertIn(transaction, detail)

    def test_probe_reports_the_three_interfaces(self):
        from iw29_export.sap_transport import probe

        found = probe()
        self.assertEqual(set(found), {"pyrfc", "nwrfc_sdk", "rfc_com"})
        self.assertTrue(all(isinstance(value, bool) for value in found.values()))


class ConfigTests(unittest.TestCase):
    def test_example_config_is_valid(self):
        config = Config.load(PROJECT_ROOT / "config.example.toml")
        self.assertEqual(config.sap.system, "FR3")
        self.assertEqual(config.selection.transaction, "IW29")
        self.assertTrue(any(f.field_name == "ARBPL" for f in config.selection.filters))
        self.assertTrue(config.powerbi.publish)
        self.assertEqual(config.powerbi.fpso_report, "FPSO_Inspection")

    def test_powerbi_section_defaults_when_omitted(self):
        with tempfile.TemporaryDirectory() as scratch:
            config = Config.load(_write_config(Path(scratch)))
        self.assertEqual(config.powerbi.workspace, "My workspace")
        self.assertTrue(config.powerbi.publish)
        self.assertTrue(config.powerbi.close_after)
        self.assertEqual(config.powerbi.clv_report, "CLV_Inspection")

    def test_dates_default_to_lookback_window(self):
        with tempfile.TemporaryDirectory() as scratch:
            config = Config.load(_write_config(Path(scratch)))
        date_from, date_to = config.selection.resolved_dates(date(2026, 7, 30))
        self.assertEqual(date_to, "30.07.2026")
        self.assertEqual(date_from, "16.07.2026")

    def test_notification_dates_default_to_open_ended(self):
        cfg = load_config_from_text("")
        window = cfg.selection.notification_date
        self.assertTrue(window.enabled)
        self.assertEqual(window.low, "")
        self.assertEqual(window.high, "31.12.9999")
        self.assertEqual((window.field_low, window.field_high), ("DATUV", "DATUB"))

    def test_notification_dates_can_be_narrowed(self):
        cfg = load_config_from_text(
            "[selection.notification_date]\nfrom = '01.01.2026'\nto = '31.12.2026'\n"
        )
        window = cfg.selection.notification_date
        self.assertEqual(window.low, "01.01.2026")
        self.assertEqual(window.describe(), "01.01.2026 to 31.12.2026")

    def test_notification_date_rejects_iso_format(self):
        with self.assertRaises(ConfigError):
            load_config_from_text("[selection.notification_date]\nto = '2026-12-31'\n")

    def test_bad_export_mode_is_rejected(self):
        with tempfile.TemporaryDirectory() as scratch:
            config = Config.load(_write_config(Path(scratch)))
            with self.assertRaises(ConfigError):
                config.with_overrides(**{"export.mode": "csv"})

    def test_plan_reports_folder_names_the_csv(self):
        cfg = load_config_from_text(
            "[plan_reports]\nfolder = 'C:\\\\share\\\\ip02_ip10'\n"
        )
        from iw29_export.ip02 import DEFAULT_OUT as IP02_OUT
        from iw29_export.ip10 import DEFAULT_OUT

        folder = Path(r"C:\share\ip02_ip10")
        self.assertEqual(cfg.plan_report_path(DEFAULT_OUT), folder / "ip10_plan_dates.csv")
        self.assertEqual(cfg.plan_report_path(IP02_OUT), folder / "ip02_plan_dates.csv")

    def test_plan_reports_folder_defaults_to_project_data(self):
        from iw29_export.ip10 import DEFAULT_OUT

        cfg = load_config_from_text("")
        self.assertIsNone(cfg.plan_reports.folder)
        self.assertEqual(cfg.plan_report_path(DEFAULT_OUT), DEFAULT_OUT)

    def test_filename_pattern_renders(self):
        with tempfile.TemporaryDirectory() as scratch:
            config = Config.load(_write_config(Path(scratch)))
        from datetime import datetime

        name = config.export.render_filename("FR3", datetime(2026, 7, 30, 6, 0))
        self.assertEqual(name, "IW29_FR3_20260730.xlsx")


class CoerceTests(unittest.TestCase):
    def test_sap_date(self):
        self.assertEqual(convert.coerce("30.07.2026"), date(2026, 7, 30))

    def test_european_decimal(self):
        self.assertEqual(convert.coerce("1.234,56"), 1234.56)

    def test_us_decimal(self):
        self.assertEqual(convert.coerce("1,234.56"), 1234.56)

    def test_trailing_minus(self):
        self.assertEqual(convert.coerce("42,50-"), -42.5)

    def test_leading_zero_stays_text(self):
        self.assertEqual(convert.coerce("000123"), "000123")

    def test_blank_becomes_none(self):
        self.assertIsNone(convert.coerce("   "))

    def test_text_is_trimmed(self):
        self.assertEqual(convert.coerce("  Pump fault "), "Pump fault")

    def test_far_future_yyyymmdd_is_not_a_date(self):
        # SAP order numbers like 73231022 must not become date(7323, 10, 22).
        self.assertEqual(convert.coerce("73231022"), 73231022)

    def test_order_header_stays_text(self):
        self.assertEqual(convert.coerce("73231022", header="Order"), "73231022")

    def test_identifier_repairs_mangled_order_date(self):
        self.assertEqual(convert.identifier_text("7323-10-22"), "73231022")
        self.assertEqual(convert.identifier_text(date(7323, 10, 22)), "73231022")
        self.assertEqual(convert.identifier_text(1981006), "73231022")


class NotifListTests(unittest.TestCase):
    def test_txt_list_skips_comments_and_dedupes(self):
        from iw29_export.notif_list import load_notification_numbers

        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "list.txt"
            path.write_text(
                "# header\n13073653\n13073654\n13073653\n",
                encoding="utf-8",
            )
            numbers = load_notification_numbers(path)
        self.assertEqual(numbers, ["13073653", "13073654"])

    def test_csv_list_uses_notification_column(self):
        from iw29_export.notif_list import load_notification_numbers

        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "list.csv"
            path.write_text(
                "Notification,Note\n13073653,alpha\n13073654,beta\n",
                encoding="utf-8",
            )
            numbers = load_notification_numbers(path)
        self.assertEqual(numbers, ["13073653", "13073654"])


class ParseTests(unittest.TestCase):
    def test_tab_delimited(self):
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "list.txt"
            path.write_text(
                "Notification\tCosts\tCreated\n"
                "10200001\t1.234,56\t30.07.2026\n"
                "10200002\t99,00\t29.07.2026\n",
                encoding="utf-8",
            )
            table = convert.read_sap_text(path)
        self.assertEqual(table.headers, ["Notification", "Costs", "Created"])
        self.assertEqual(table.row_count, 2)
        self.assertEqual(table.rows[0][1], 1234.56)
        self.assertEqual(table.rows[1][2], date(2026, 7, 29))

    def test_pipe_framed_list_with_rulers(self):
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "list.txt"
            path.write_text(
                "-------------------------\n"
                "|Notification|Work Ctr  |\n"
                "-------------------------\n"
                "|10200001    |MECH01    |\n"
                "-------------------------\n",
                encoding="utf-8",
            )
            table = convert.read_sap_text(path)
        self.assertEqual(table.headers, ["Notification", "Work Ctr"])
        self.assertEqual(table.rows, [[10200001, "MECH01"]])

    def test_iw29_download_shape(self):
        """What IW29 'Text with Tabs' actually produces: a page title, blank
        lines, then a header and rows that all start with a tab."""
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "list.txt"
            path.write_text(
                "30.07.2026          Dynamic List Display                    1\n"
                "\n"
                "\n"
                "\tP\tTyp\tCreated On\tMessage\n"
                "\n"
                "\t3\tNC\t07.10.2010\t13073653\n"
                "\t2\tNC\t27.01.2011\t13076382\n",
                encoding="utf-8",
            )
            table = convert.read_sap_text(path)
        self.assertEqual(table.headers, ["P", "Typ", "Created On", "Message"])
        self.assertEqual(table.row_count, 2)
        self.assertEqual(table.rows[0], [3, "NC", date(2010, 10, 7), 13073653])

    def test_repeated_page_header_is_dropped(self):
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "list.txt"
            path.write_text(
                "Notification\tWork Ctr\n"
                "10200001\tMECH01\n"
                "Notification\tWork Ctr\n"
                "10200002\tMECH02\n",
                encoding="utf-8",
            )
            table = convert.read_sap_text(path)
        self.assertEqual(table.row_count, 2)
        self.assertEqual(table.rows[1], [10200002, "MECH02"])

    def test_duplicate_headers_are_disambiguated(self):
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "list.txt"
            path.write_text("Status\tStatus\nA\tB\n", encoding="utf-8")
            table = convert.read_sap_text(path)
        self.assertEqual(table.headers, ["Status", "Status (2)"])


class XlsxTests(unittest.TestCase):
    def test_workbook_is_a_valid_package(self):
        table = convert.Table(
            headers=["Notification", "Created", "Costs", "Note"],
            rows=[
                [10200001, date(2026, 7, 30), 1234.56, 'Leak & <check> "now"'],
                [10200002, None, None, None],
            ],
        )
        with tempfile.TemporaryDirectory() as scratch:
            target = Path(scratch) / "out.xlsx"
            convert.write_xlsx(table, target, "IW29")
            with zipfile.ZipFile(target) as archive:
                self.assertIsNone(archive.testzip())
                names = set(archive.namelist())
                self.assertIn("xl/worksheets/sheet1.xml", names)
                self.assertIn("xl/styles.xml", names)
                sheet = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
        self.assertIn("Notification", sheet)
        self.assertIn("Leak &amp; &lt;check&gt;", sheet)
        self.assertIn('<autoFilter ref="A1:D3"/>', sheet)
        serial = (date(2026, 7, 30) - date(1899, 12, 30)).days
        self.assertIn(f"<v>{serial}</v>", sheet)

    def test_column_letters(self):
        self.assertEqual(xlsx.column_letter(1), "A")
        self.assertEqual(xlsx.column_letter(26), "Z")
        self.assertEqual(xlsx.column_letter(27), "AA")


class PipelineTests(unittest.TestCase):
    def test_mock_run_produces_workbook_and_dataset(self):
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            config = Config.load(_write_config(root))
            config = config.with_overrides(
                **{"export.staging_folder": root / "staging"}
            )
            result = pipeline.run(config)

            self.assertIsNotNone(result.workbook)
            self.assertTrue(result.workbook.is_file())
            self.assertGreater(result.row_count, 0)
            self.assertEqual(result.source, "mock")
            self.assertTrue(result.dataset_file.is_file())

            with zipfile.ZipFile(result.workbook) as archive:
                self.assertIsNone(archive.testzip())

            dataset_text = result.dataset_file.read_text(encoding="utf-8-sig")
            self.assertIn("run_timestamp", dataset_text.splitlines()[0])
            self.assertEqual(len(dataset_text.strip().splitlines()), result.row_count + 1)

            leftovers = list((root / "sync").glob("~$*"))
            self.assertEqual(leftovers, [], "temporary files should not be left behind")


class ScenarioTests(unittest.TestCase):
    def test_observation_scenario_is_one_sentence(self):
        from iw29_export import iw22_scenario

        text = """
Observation report
SITE PAZ / EP-PAZ (FPSO Pazflor)
Description of the observation :
Handrails loose - risk of falling down level.
Location :
P4-S4
Sub-Location :
Process Deck S4
Location Details :
S4 PD mezzanine
IMMEDIATE ACTIONS IMPLEMENTED ?
Call SPV and install hard barrier scaffolding.
Sent at :
Nov 27, 2024
"""
        sentence = iw22_scenario.summarize_text(text)
        self.assertTrue(sentence.endswith("."))
        self.assertIn("P4-S4", sentence)
        self.assertIn("handrails", sentence.lower())
        self.assertNotIn("|", sentence)

    def test_inspection_scenario_includes_location_and_findings(self):
        from iw29_export import iw22_scenario

        text = """
INSPECTION REPORT DGA-B17/FO/STP/INS
73234930               Serial number :  N/A P6 Structure
PAZ/FPSOT/HSG/STRUC /P6 Pedro Castelo 2026-03-22
General Comments
- A close visual inspection was carried out on P6 Structural Module.
Findings:
- Coating failure, general corrosion, and areas with severe corrosion were noted on cable tray supports and handrails
Recommendations:
- Paint touch up to be done
"""
        sentence = iw22_scenario.summarize_text(text)
        self.assertIn("P6", sentence)
        self.assertRegex(sentence.lower(), r"coating|corrosion|handrail")
        self.assertLessEqual(sentence.count("."), 2)

    def test_lookup_splits_by_fpso_and_adds_scenario(self):
        from iw29_export import iw22_lookup

        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            gir = root / "GIR"
            gir.mkdir()
            # Minimal fake PDF is not needed when fill_scenario=False
            (gir / "12345678.pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")
            dest = root / "iw22_notification_lookup.xlsx"
            result = iw22_lookup.build_lookup_xlsx(
                [("GIR", gir)],
                dest,
                fill_scenario=False,
                split_by_fpso=True,
                write_combined=True,
            )
            self.assertEqual(result.row_count, 1)
            self.assertTrue(dest.is_file())
            split = root / "iw22_notification_lookup_GIR.xlsx"
            self.assertTrue(split.is_file())
            self.assertIn(split, result.paths)


class ItemClassFixTests(unittest.TestCase):
    def test_correction_is_idempotent_and_keeps_join(self):
        from iw29_export.item_class_fix import apply_to_dataset

        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            dataset = folder / "dataset"
            dataset.mkdir()
            (dataset / "item_class_corrections.csv").write_text(
                "Site,Order,FromClass,ToClass\n"
                "GIR,73299999,Pressure Vessel (VII),Campaign\n",
                encoding="utf-8",
            )
            (dataset / "FPSO_item_class_lookup.csv").write_text(
                "Site,Order,ItemClass\n"
                "GIR,73299999,Pressure Vessel (VII)\n"
                "GIR,73166043,FU Items\n",
                encoding="utf-8",
            )
            (dataset / "FPSO_wo_fact.csv").write_text(
                "Site,ItemClass,WorkOrder,IsBacklog,IsCompleted,SECE,BacklogBucket\n"
                "GIR,Pressure Vessel (VII),73299999,False,False,NON SECE,\n"
                "GIR,FU Items,73166043,False,True,NON SECE,\n",
                encoding="utf-8",
            )
            report = apply_to_dataset(folder, persist_rules=False)
            self.assertEqual(report.lookup_changed, 1)
            self.assertEqual(report.fact_changed, 1)
            self.assertTrue(report.backups)
            report2 = apply_to_dataset(folder, persist_rules=False)
            self.assertEqual(report2.lookup_changed, 0)
            self.assertEqual(report2.fact_changed, 0)
            self.assertEqual(report2.missing_from_lookup, [])
            self.assertEqual(report2.order_mismatches, [])
            lookup_text = (dataset / "FPSO_item_class_lookup.csv").read_text(
                encoding="utf-8-sig"
            )
            self.assertIn("Campaign", lookup_text)
            self.assertNotIn("Pressure Vessel (VII)", lookup_text)

    def test_ensure_column_overrides_workbook_value(self):
        from iw29_export import convert, iw38_kpi
        from iw29_export.item_class_fix import CorrectionRule, write_rules

        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            dataset = folder / "dataset"
            dataset.mkdir()
            write_rules(
                dataset / "item_class_corrections.csv",
                [
                    CorrectionRule(
                        order="73299999",
                        from_class="Pressure Vessel (VII)",
                        to_class="Campaign",
                        site="GIR",
                    )
                ],
            )
            table = convert.Table(
                headers=["Item Class", "Order"],
                rows=[["Pressure Vessel (VII)", "73299999"]],
            )
            out = iw38_kpi.ensure_item_class_column(
                table, {}, folder=folder, site="GIR"
            )
            self.assertEqual(out.rows[0][0], "Campaign")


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


if __name__ == "__main__":
    unittest.main()
