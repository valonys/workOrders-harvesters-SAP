"""Stdlib-only tests for IW22 massive cleanup description uploads."""

from __future__ import annotations

import io
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from iw29_export import cli, iw22_cleanup, xlsx  # noqa: E402
from iw29_export.config import Config  # noqa: E402
from iw29_export.errors import ConfigError, ExportError, SapError, SapMessageError  # noqa: E402
from iw29_export.sap import StatusMessage  # noqa: E402


def _load_config(body: str = "") -> Config:
    with tempfile.TemporaryDirectory() as scratch:
        path = Path(scratch) / "config.toml"
        path.write_text(f"[sap]\nsystem = 'FR3'\n\n{body}", encoding="utf-8")
        return Config.load(path)


class _FakeChildren:
    def __init__(self, items):
        self._items = list(items)
        self.Count = len(self._items)

    def __call__(self, index):
        return self._items[index]


class _FakeField:
    def __init__(
        self,
        element_id: str,
        name: str,
        text: str = "",
        *,
        kind: str = "GuiTextField",
        changeable: bool = True,
        max_length: int = 40,
        truncate_at: int = 0,
    ):
        self.Id = element_id
        self.Name = name
        self.Type = kind
        self.Changeable = changeable
        self.MaxLength = max_length
        self._truncate_at = truncate_at
        self._text = text
        self.Children = _FakeChildren([])

    @property
    def text(self) -> str:
        return self._text

    @text.setter
    def text(self, value: str) -> None:
        if not self.Changeable:
            raise RuntimeError("Property is read-only")
        if self._truncate_at and len(value) > self._truncate_at:
            self._text = value[: self._truncate_at]
        else:
            self._text = value

    @property
    def Text(self) -> str:
        return self._text


class _FakeContainer:
    def __init__(self, children):
        self.Children = _FakeChildren(children)


class _FakeSession:
    """Minimal SapSession double simulating FR3 IW22 screens."""

    RECORDED_QMTXT = (
        "wnd[0]/usr/subSCREEN_1:SAPLIQS0:1050/"
        "subNOTIF_TYPE:SAPLIQS0:1051/txtVIQMEL-QMTXT"
    )
    RECORDED_QMNUM = "wnd[0]/usr/ctxtRIWO00-QMNUM"
    SAVE_BTN = "wnd[0]/tbar[0]/btn[11]"

    def __init__(
        self,
        *,
        current_text: str = "OLD/TEXT/HERE",
        qmtxt_id: str = RECORDED_QMTXT,
        changeable: bool = True,
        max_length: int = 40,
        truncate_at: int = 0,
        open_status: StatusMessage = StatusMessage("", ""),
        save_statuses=None,
        use_tree_fallback: bool = False,
        locked_error: bool = False,
    ):
        self.actions = []
        self.screen = "initial"
        self.qmtxt_id = qmtxt_id
        self.use_tree_fallback = use_tree_fallback
        self.locked_error = locked_error
        self.open_status = open_status
        self._save_statuses = list(
            save_statuses
            if save_statuses is not None
            else [StatusMessage("S", "Notification 13097355 saved")]
        )
        self._status = StatusMessage("", "")
        self.qmnum_field = _FakeField(
            self.RECORDED_QMNUM, "RIWO00-QMNUM", "", kind="GuiCTextField"
        )
        self.qmtxt_field = _FakeField(
            qmtxt_id,
            "VIQMEL-QMTXT",
            current_text,
            kind="GuiTextField",
            changeable=changeable,
            max_length=max_length,
            truncate_at=truncate_at,
        )
        self.label_field = _FakeField(
            qmtxt_id.replace("txtVIQMEL-QMTXT", "lblVIQMEL-QMTXT"),
            "VIQMEL-QMTXT",
            "Description",
            kind="GuiLabel",
        )
        self.save_pressed = 0
        self.maximised = False

    def maximise(self) -> None:
        self.maximised = True

    def start_transaction(self, code: str) -> None:
        self.actions.append(("tx", code))
        self.screen = "initial"
        self._status = StatusMessage("", "")

    def dismiss_popups(self, limit: int = 5):
        return []

    def wait_for_window(self, window: str = "wnd[1]", timeout_s: float = 8.0) -> bool:
        return False

    def exists(self, element_id: str) -> bool:
        if element_id == "wnd[1]":
            return False
        if element_id == self.SAVE_BTN:
            return self.screen == "edit"
        return self.optional(element_id) is not None

    def optional(self, element_id: str):
        if element_id == self.RECORDED_QMNUM and self.screen == "initial":
            return self.qmnum_field
        if element_id == "wnd[0]/usr":
            if self.screen == "edit":
                return _FakeContainer([self.label_field, self.qmtxt_field])
            return _FakeContainer([self.qmnum_field])
        if (
            self.screen == "edit"
            and not self.use_tree_fallback
            and element_id == self.qmtxt_id
        ):
            return self.qmtxt_field
        return None

    def set_text(self, element_id: str, value: str) -> None:
        self.actions.append(("set_text", element_id, value))
        field = self.optional(element_id)
        if field is None:
            raise SapError(f"Element not found: {element_id}")
        field.text = value

    def send_vkey(self, key: int, window: str = "wnd[0]") -> None:
        self.actions.append(("vkey", key, window))
        if self.screen == "initial" and key == 0:
            if self.locked_error:
                self._status = StatusMessage(
                    "E", "Notification 13097355 is currently being processed by USER1", "258"
                )
            else:
                self.screen = "edit"
                self._status = self.open_status
        elif self.screen == "edit" and key == 0:
            if self._status.message_type == "W":
                # Confirming the warning leaves ready for save / completes save
                self._status = StatusMessage("S", "Notification 13097355 saved")
                self.screen = "initial"

    def press(self, element_id: str) -> None:
        self.actions.append(("press", element_id))
        if element_id == self.SAVE_BTN:
            self.save_pressed += 1
            status = (
                self._save_statuses.pop(0)
                if self._save_statuses
                else StatusMessage("S", "Notification saved")
            )
            self._status = status
            if status.message_type.upper() == "S":
                self.screen = "initial"

    def status(self) -> StatusMessage:
        return self._status

    def raise_on_error(self) -> StatusMessage:
        if self._status.is_error:
            raise SapMessageError(
                self._status.message_type, self._status.text, self._status.number
            )
        return self._status

    def window_title(self) -> str:
        return (
            "Change PM Notification: 13097355"
            if self.screen == "edit"
            else "Change PM Notification: Initial Screen"
        )


class LoadCorrectionsTests(unittest.TestCase):
    def test_csv_with_comments_and_recorded_example(self):
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "cleanup.csv"
            path.write_text(
                "# Massive IW22 cleanup\n"
                "Notification,New Description\n"
                "13097355,A/SA/COA3/DCK2/GI23-XXX/DECK PLATE\n"
                "13097355,A/SA/COA3/DCK2/GI23-XXX/DECK PLATE\n"
                "13097356,S/PI/TBR1/FZ28/NSD/GI13-305/LEAK/2\n",
                encoding="utf-8",
            )
            items = iw22_cleanup.load_corrections(path)
        self.assertEqual(len(items), 2)
        self.assertEqual(items[0].notification, "13097355")
        self.assertEqual(items[0].description, "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")
        self.assertEqual(items[1].notification, "13097356")

    def test_semicolon_and_headerless_tab_or_space_files(self):
        with tempfile.TemporaryDirectory() as scratch:
            semi = Path(scratch) / "eu.csv"
            semi.write_text(
                "QMNUM;Corrected Description\n"
                "13097355;A/SA/COA3/DCK2/GI23-XXX/DECK PLATE\n",
                encoding="utf-8",
            )
            self.assertEqual(
                iw22_cleanup.load_corrections(semi)[0].description,
                "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE",
            )

            tsv = Path(scratch) / "raw.txt"
            tsv.write_text(
                "# headerless tab list\n"
                "13097355\tA/SA/COA3/DCK2/GI23-XXX/DECK PLATE\n",
                encoding="utf-8",
            )
            self.assertEqual(
                iw22_cleanup.load_corrections(tsv)[0].description,
                "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE",
            )

            spaced = Path(scratch) / "spaced.txt"
            spaced.write_text(
                "13097355   A/SA/COA3/DCK2/GI23-XXX/DECK PLATE\n",
                encoding="utf-8",
            )
            self.assertEqual(
                iw22_cleanup.load_corrections(spaced)[0].description,
                "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE",
            )

    def test_prefers_new_description_over_generic_description_column(self):
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "iw29_cleaned.csv"
            path.write_text(
                "FPSO,Notification,Description,New Description\n"
                "GIR,13097355,OLD BAD TEXT,A/SA/COA3/DCK2/GI23-XXX/DECK PLATE\n",
                encoding="utf-8",
            )
            items = iw22_cleanup.load_corrections(path)
        self.assertEqual(items[0].description, "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")
        self.assertEqual(items[0].expected, "OLD BAD TEXT")

    def test_loads_xlsx_workbook_with_inline_strings(self):
        with tempfile.TemporaryDirectory() as scratch:
            book = Path(scratch) / "cleanup.xlsx"
            xlsx.write(
                headers=["Notification", "Description", "New Description"],
                rows=[
                    [13097355, "OLD DECK PLATE", "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE"],
                    ["13097356.0", "OLD LINE", "S/PI/TBR1/FZ28/NSD/GI13-305/LEAK/2"],
                ],
                destination=book,
                sheet_name="Cleanup",
            )
            items = iw22_cleanup.load_corrections(book, sheet="Cleanup")
        self.assertEqual(
            [(item.notification, item.description, item.expected) for item in items],
            [
                ("13097355", "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE", "OLD DECK PLATE"),
                ("13097356", "S/PI/TBR1/FZ28/NSD/GI13-305/LEAK/2", "OLD LINE"),
            ],
        )

    def test_loads_xlsx_with_shared_strings(self):
        with tempfile.TemporaryDirectory() as scratch:
            book = Path(scratch) / "shared.xlsx"
            with zipfile.ZipFile(book, "w") as zf:
                zf.writestr(
                    "xl/workbook.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                    '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>'
                    "</workbook>",
                )
                zf.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/>'
                    "</Relationships>",
                )
                zf.writestr(
                    "xl/sharedStrings.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                    "<si><t>Notification</t></si>"
                    "<si><t>New Description</t></si>"
                    "<si><r><t>A/SA/COA3/DCK2/</t></r><r><t>GI23-XXX/DECK PLATE</t></r></si>"
                    "</sst>",
                )
                zf.writestr(
                    "xl/worksheets/sheet1.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                    "<sheetData>"
                    '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c></row>'
                    '<row r="2"><c r="A2"><v>13097355</v></c><c r="C2" t="s"><v>2</v></c></row>'
                    "</sheetData>"
                    "</worksheet>",
                )
            items = iw22_cleanup.load_corrections(book)
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0].notification, "13097355")
        self.assertEqual(items[0].description, "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")

    def test_rejects_over_40_chars_unless_allow_truncate(self):
        long_text = "A" * 45
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "long.csv"
            path.write_text(
                f"Notification,New Description\n13097355,{long_text}\n",
                encoding="utf-8",
            )
            with self.assertRaises(ConfigError):
                iw22_cleanup.load_corrections(path)
            truncated = iw22_cleanup.load_corrections(path, allow_truncate=True)
        self.assertEqual(len(truncated[0].description), 40)

    def test_rejects_conflicting_duplicates_and_empty_files(self):
        with tempfile.TemporaryDirectory() as scratch:
            conflict = Path(scratch) / "conflict.csv"
            conflict.write_text(
                "Notification,New Description\n"
                "13097355,FIRST TEXT\n"
                "13097355,SECOND TEXT\n",
                encoding="utf-8",
            )
            with self.assertRaises(ConfigError):
                iw22_cleanup.load_corrections(conflict)

            empty = Path(scratch) / "empty.csv"
            empty.write_text("# only comments\nNotification,New Description\n", encoding="utf-8")
            with self.assertRaises(ExportError):
                iw22_cleanup.load_corrections(empty)


class SapDriverTests(unittest.TestCase):
    def test_apply_one_updates_and_saves_following_recorded_flow(self):
        session = _FakeSession(current_text="OLD/BAD/DESCRIPTION")
        item = iw22_cleanup.CleanupItem(
            notification="13097355",
            description="A/SA/COA3/DCK2/GI23-XXX/DECK PLATE",
        )
        row = iw22_cleanup._apply_one(session, item)
        self.assertEqual(row.status, "updated")
        self.assertEqual(row.previous_description, "OLD/BAD/DESCRIPTION")
        self.assertEqual(row.new_description, "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")
        self.assertEqual(session.qmtxt_field.text, "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")
        self.assertEqual(session.save_pressed, 1)
        self.assertIn("saved", row.sap_status.lower())
        self.assertEqual(
            session.actions,
            [
                ("tx", "IW22"),
                ("set_text", _FakeSession.RECORDED_QMNUM, "13097355"),
                ("vkey", 0, "wnd[0]"),
                ("vkey", 0, "wnd[0]"),
                ("press", _FakeSession.SAVE_BTN),
            ],
        )

    def test_apply_one_falls_back_to_tree_walk_for_other_subscreens(self):
        session = _FakeSession(
            current_text="OLD/TEXT",
            qmtxt_id="wnd[0]/usr/subSCREEN_1:SAPLIQS0:7200/txtVIQMEL-QMTXT",
            use_tree_fallback=True,
        )
        item = iw22_cleanup.CleanupItem("13097355", "NEW/CLEAN/TEXT")
        row = iw22_cleanup._apply_one(session, item)
        self.assertEqual(row.status, "updated")
        self.assertEqual(session.qmtxt_field.text, "NEW/CLEAN/TEXT")
        self.assertEqual(session.save_pressed, 1)

    def test_apply_one_skips_save_when_already_matching(self):
        target = "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE"
        session = _FakeSession(current_text=target)
        row = iw22_cleanup._apply_one(session, iw22_cleanup.CleanupItem("13097355", target))
        self.assertEqual(row.status, "unchanged")
        self.assertEqual(session.save_pressed, 0)

    def test_apply_one_dry_run_reads_without_editing_or_saving(self):
        session = _FakeSession(current_text="OLD/TEXT")
        row = iw22_cleanup._apply_one(
            session,
            iw22_cleanup.CleanupItem("13097355", "NEW/TEXT"),
            dry_run=True,
        )
        self.assertEqual(row.status, "dry-run")
        self.assertEqual(row.previous_description, "OLD/TEXT")
        self.assertEqual(session.qmtxt_field.text, "OLD/TEXT")
        self.assertEqual(session.save_pressed, 0)

    def test_apply_one_reports_readonly_display_mode(self):
        session = _FakeSession(
            current_text="OLD/TEXT",
            changeable=False,
            open_status=StatusMessage("I", "Notification 13097355 is completed"),
        )
        row = iw22_cleanup._apply_one(
            session, iw22_cleanup.CleanupItem("13097355", "NEW/TEXT")
        )
        self.assertEqual(row.status, "failed")
        self.assertIn("read-only", row.detail)
        self.assertEqual(session.save_pressed, 0)

    def test_apply_one_respects_check_current_guard(self):
        session = _FakeSession(current_text="CHANGED/BY/SOMEONE")
        item = iw22_cleanup.CleanupItem(
            notification="13097355",
            description="NEW/TEXT",
            expected="EXPECTED/OLD/TEXT",
        )
        row = iw22_cleanup._apply_one(session, item, check_current=True)
        self.assertEqual(row.status, "skipped")
        self.assertEqual(session.save_pressed, 0)

    def test_apply_one_aborts_before_save_on_sap_truncation(self):
        session = _FakeSession(current_text="OLD", truncate_at=10)
        item = iw22_cleanup.CleanupItem("13097355", "THIS IS LONGER THAN TEN")
        with self.assertRaises(SapError):
            iw22_cleanup._apply_one(session, item)
        self.assertEqual(session.save_pressed, 0)

    def test_apply_one_confirms_save_warning(self):
        session = _FakeSession(
            current_text="OLD",
            save_statuses=[StatusMessage("W", "Check task dates")],
        )
        row = iw22_cleanup._apply_one(
            session, iw22_cleanup.CleanupItem("13097355", "NEW/CLEAN/TEXT")
        )
        self.assertEqual(row.status, "updated")
        self.assertEqual(session.save_pressed, 1)

    def test_run_isolates_row_errors_and_writes_audit_log(self):
        config = _load_config()
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            listing = root / "cleanup.csv"
            listing.write_text(
                "Notification,New Description\n"
                "13097355,A/SA/COA3/DCK2/GI23-XXX/DECK PLATE\n"
                "13097356,S/PI/TBR1/FZ28/NSD/GI13-305/LEAK/2\n",
                encoding="utf-8",
            )
            out = root / "results.csv"
            fake_session = _FakeSession()

            class _FakeGui:
                def session(self_inner):
                    from contextlib import nullcontext

                    return nullcontext(fake_session)

            side_effects = [
                SapMessageError("E", "Notification 13097355 locked", "258"),
                iw22_cleanup.CleanupRow(
                    notification="13097356",
                    previous_description="OLD",
                    new_description="S/PI/TBR1/FZ28/NSD/GI13-305/LEAK/2",
                    status="updated",
                    sap_status="[S] Notification 13097356 saved",
                ),
            ]
            with mock.patch.object(iw22_cleanup, "resolve", return_value=""), \
                    mock.patch.object(iw22_cleanup.SapGui, "from_config", return_value=_FakeGui()), \
                    mock.patch.object(iw22_cleanup, "_apply_one", side_effect=side_effects):
                rows = iw22_cleanup.run(config, listing, out)
            csv_text = out.read_text(encoding="utf-8-sig")
            xlsx_path = out.with_suffix(".xlsx")
            self.assertTrue(xlsx_path.is_file())
            with zipfile.ZipFile(xlsx_path) as zf:
                styles = zf.read("xl/styles.xml").decode("utf-8")
                wb = zf.read("xl/workbook.xml").decode("utf-8")
        self.assertEqual([r.status for r in rows], ["failed", "updated"])
        self.assertIn("locked", rows[0].detail)
        self.assertTrue(
            csv_text.startswith(
                "Notification,Previous Description,New Description,Status,SAP Status,Seconds,Detail"
            )
        )
        self.assertIn('name val="Tw Cen MT"', styles)
        self.assertIn("IW22 Cleanup", wb)

    def test_run_flushes_partial_audit_log_on_keyboard_interrupt(self):
        config = _load_config()
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            listing = root / "cleanup.csv"
            listing.write_text(
                "Notification,New Description\n"
                "13097355,FIRST CLEAN TEXT\n"
                "13097356,SECOND CLEAN TEXT\n",
                encoding="utf-8",
            )
            out = root / "partial.csv"
            fake_session = _FakeSession()

            class _FakeGui:
                def session(self_inner):
                    from contextlib import nullcontext

                    return nullcontext(fake_session)

            side_effects = [
                iw22_cleanup.CleanupRow(
                    notification="13097355",
                    previous_description="OLD FIRST",
                    new_description="FIRST CLEAN TEXT",
                    status="updated",
                ),
                KeyboardInterrupt(),
            ]
            with mock.patch.object(iw22_cleanup, "resolve", return_value=""), \
                    mock.patch.object(iw22_cleanup.SapGui, "from_config", return_value=_FakeGui()), \
                    mock.patch.object(iw22_cleanup, "_apply_one", side_effect=side_effects):
                with self.assertRaises(KeyboardInterrupt):
                    iw22_cleanup.run(config, listing, out)
            self.assertTrue(out.is_file())
            self.assertTrue(out.with_suffix(".xlsx").is_file())
            self.assertIn("13097355,OLD FIRST,FIRST CLEAN TEXT,updated", out.read_text(encoding="utf-8-sig"))


class MockAndCliTests(unittest.TestCase):
    def test_mock_run_and_cli_integration(self):
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            cfg = root / "config.toml"
            cfg.write_text(
                f"[sap]\nsystem = 'FR3'\n\n"
                f"[export]\nfolder = '{root / 'export'}'\n\n"
                f"[runtime]\nlog_folder = '{root / 'logs'}'\n",
                encoding="utf-8",
            )
            listing = root / "cleanup.csv"
            listing.write_text(
                "Notification,Description,New Description\n"
                "13097355,OLD DECK,A/SA/COA3/DCK2/GI23-XXX/DECK PLATE\n"
                "13097350,SAME,SAME\n"
                "13097359,EXPECTED,NEW/DESC\n",
                encoding="utf-8",
            )
            out = root / "iw22_cleanup_results.csv"

            buf = io.StringIO()
            with redirect_stdout(buf):
                code = cli.main(
                    [
                        "iw22-cleanup",
                        "-c",
                        str(cfg),
                        "--mock",
                        "--check-current",
                        "--list",
                        str(listing),
                        "--out",
                        str(out),
                    ]
                )
            self.assertEqual(code, 0)
            self.assertTrue(out.is_file())
            self.assertTrue(out.with_suffix(".xlsx").is_file())
            output = buf.getvalue()
            self.assertIn("1 updated, 1 unchanged, 0 dry-run, 1 skipped, 0 failed", output)

            # Dry-run + limit
            out_dry = root / "dry.csv"
            buf_dry = io.StringIO()
            with redirect_stdout(buf_dry):
                code_dry = cli.main(
                    [
                        "iw22-cleanup",
                        "-c",
                        str(cfg),
                        "--mock",
                        "--dry-run",
                        "--limit",
                        "1",
                        "--list",
                        str(listing),
                        "--out",
                        str(out_dry),
                    ]
                )
            self.assertEqual(code_dry, 0)
            self.assertIn("0 updated, 0 unchanged, 1 dry-run, 0 skipped, 0 failed", buf_dry.getvalue())
            self.assertEqual(len(out_dry.read_text(encoding="utf-8-sig").splitlines()), 2)

    def test_plan_reports_folder_config_override(self):
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            reports_dir = root / "synced_reports"
            cfg = _load_config(f"[plan_reports]\nfolder = '{reports_dir}'\n")
            resolved = cfg.plan_report_path(iw22_cleanup.DEFAULT_OUT)
        self.assertEqual(resolved, reports_dir / "iw22_cleanup_results.csv")


if __name__ == "__main__":
    unittest.main()
