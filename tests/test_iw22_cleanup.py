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
        require_focus_to_dirty: bool = False,
    ):
        self.Id = element_id
        self.Name = name
        self.Type = kind
        self.Changeable = changeable
        self.MaxLength = max_length
        self._truncate_at = truncate_at
        self._require_focus_to_dirty = require_focus_to_dirty
        self._text = text
        self._committed = text
        self._dirty = False
        self._focused = False
        self.caretPosition = 0
        self.focus_calls = 0
        self.Children = _FakeChildren([])

    def setFocus(self) -> None:
        self._focused = True
        self.focus_calls += 1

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
        # Mirror real SAP GUI Scripting: without focus the dynpro field can look
        # updated in .text while Save still treats the document as unchanged.
        if self._focused or not self._require_focus_to_dirty:
            self._dirty = self._text != self._committed

    @property
    def Text(self) -> str:
        return self._text

    def commit(self) -> bool:
        if not self._dirty:
            return False
        self._committed = self._text
        self._dirty = False
        return True

    def reload_committed(self) -> None:
        self._text = self._committed
        self._dirty = False
        self._focused = False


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
        require_focus_to_dirty: bool = False,
        lie_about_save: bool = False,
    ):
        self.actions = []
        self.screen = "initial"
        self.qmtxt_id = qmtxt_id
        self.use_tree_fallback = use_tree_fallback
        self.locked_error = locked_error
        self.require_focus_to_dirty = require_focus_to_dirty
        self.lie_about_save = lie_about_save
        self.open_status = open_status
        self._pending_okcd = ""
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
            require_focus_to_dirty=require_focus_to_dirty,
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
        if element_id == "wnd[0]/tbar[0]/okcd":
            self._pending_okcd = value
            return
        field = self.optional(element_id)
        if field is None:
            raise SapError(f"Element not found: {element_id}")
        field.text = value

    def send_vkey(self, key: int, window: str = "wnd[0]") -> None:
        self.actions.append(("vkey", key, window))
        if key == 0 and self._pending_okcd:
            command = self._pending_okcd.strip().upper()
            self._pending_okcd = ""
            if command == "/N":
                self.screen = "menu"
                self._status = StatusMessage("", "")
                return
        if self.screen == "initial" and key == 0:
            if self.locked_error:
                self._status = StatusMessage(
                    "E", "Notification 13097355 is currently being processed by USER1", "258"
                )
            else:
                self.screen = "edit"
                self.qmtxt_field.reload_committed()
                self._status = self.open_status
        elif self.screen == "edit" and key == 0:
            if self._status.message_type == "W":
                # Confirming the warning completes the pending save.
                if self.qmtxt_field.commit():
                    self._status = StatusMessage("S", "Notification 13097355 saved")
                else:
                    self._status = StatusMessage("I", "No changes were made")
                self.screen = "initial"

    def press(self, element_id: str) -> None:
        self.actions.append(("press", element_id))
        if element_id == self.SAVE_BTN:
            self.save_pressed += 1
            if self.lie_about_save:
                # Pretend Save succeeded while leaving the DB on the old text.
                self.qmtxt_field._dirty = False
                self.qmtxt_field._text = self.qmtxt_field._committed
                self._status = StatusMessage("S", "Notification 13097355 saved")
                self.screen = "initial"
                return
            if not self.qmtxt_field._dirty:
                self.qmtxt_field.reload_committed()
                self._status = StatusMessage("I", "No changes were made")
                self.screen = "initial"
                return
            status = (
                self._save_statuses.pop(0)
                if self._save_statuses
                else StatusMessage("S", "Notification saved")
            )
            self._status = status
            if status.message_type.upper() == "S":
                self.qmtxt_field.commit()
                self.screen = "initial"
            elif status.message_type.upper() != "W":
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

    def test_csv_preserves_hash_lines_inside_quoted_descriptions(self):
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "quoted.csv"
            path.write_text(
                '# comment with "unmatched quote\n'
                "Notification,New Description\n"
                '13097355,"DECK PLATE\n'
                '#2 AREA"\n',
                encoding="utf-8",
            )
            items = iw22_cleanup.load_corrections(path)
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0].description, "DECK PLATE #2 AREA")

    def test_txt_whitespace_record_with_comma_in_description(self):
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "cleanup.txt"
            path.write_text(
                "# headerless whitespace list\n"
                "13097355 Refit valve, port\n",
                encoding="utf-8",
            )
            items = iw22_cleanup.load_corrections(path)
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0].notification, "13097355")
        self.assertEqual(items[0].description, "Refit valve, port")

    def test_xlsx_excludes_phonetic_rph_runs_in_shared_and_inline_strings(self):
        with tempfile.TemporaryDirectory() as scratch:
            book = Path(scratch) / "phonetic.xlsx"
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
                    "<si><t>VALVE</t><rPh sb=\"0\" eb=\"5\"><t>PHONETIC</t></rPh></si>"
                    "</sst>",
                )
                zf.writestr(
                    "xl/worksheets/sheet1.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                    "<sheetData>"
                    '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
                    '<row r="2"><c r="A2"><v>13097355</v></c><c r="B2" t="s"><v>2</v></c></row>'
                    '<row r="3"><c r="A3"><v>13097356</v></c>'
                    '<c r="B3" t="inlineStr"><is><r><t>DECK</t></r>'
                    '<rPh sb="0" eb="4"><t>HINT</t></rPh></is></c></row>'
                    "</sheetData>"
                    "</worksheet>",
                )
            items = iw22_cleanup.load_corrections(book)
        self.assertEqual(
            [(i.notification, i.description) for i in items],
            [("13097355", "VALVE"), ("13097356", "DECK")],
        )

    def test_zero_padded_and_expected_description_conflicts_are_caught(self):
        with tempfile.TemporaryDirectory() as scratch:
            padded_conflict = Path(scratch) / "padded_conflict.csv"
            padded_conflict.write_text(
                "Notification,New Description\n"
                "13097355,FIRST TEXT\n"
                "000013097355,SECOND TEXT\n",
                encoding="utf-8",
            )
            with self.assertRaises(ConfigError):
                iw22_cleanup.load_corrections(padded_conflict)

            padded_same = Path(scratch) / "padded_same.csv"
            padded_same.write_text(
                "Notification,New Description\n"
                "13097355,SAME TEXT\n"
                "000013097355,SAME TEXT\n",
                encoding="utf-8",
            )
            coalesced = iw22_cleanup.load_corrections(padded_same)
            self.assertEqual(len(coalesced), 1)
            self.assertEqual(coalesced[0].notification, "13097355")

            expected_conflict = Path(scratch) / "expected_conflict.csv"
            expected_conflict.write_text(
                "Notification,Expected Description,New Description\n"
                "13097355,OLD A,NEW TEXT\n"
                "13097355,OLD B,NEW TEXT\n",
                encoding="utf-8",
            )
            with self.assertRaises(ConfigError):
                iw22_cleanup.load_corrections(expected_conflict)

    def test_loads_notification_only_txt_and_single_column_csv(self):
        with tempfile.TemporaryDirectory() as scratch:
            txt = Path(scratch) / "iw22_cleanup_notifications.txt"
            txt.write_text(
                "# Paste one notification per line\n"
                "\n"
                "13097355\n"
                "13097355\n"
                "13097356\n",
                encoding="utf-8",
            )
            items = iw22_cleanup.load_corrections(txt)
            self.assertEqual(
                [(i.notification, i.description) for i in items],
                [("13097355", ""), ("13097356", "")],
            )

            one_col_csv = Path(scratch) / "notifs.csv"
            one_col_csv.write_text(
                "Notification\n13097355\n13097356\n",
                encoding="utf-8",
            )
            csv_items = iw22_cleanup.load_corrections(one_col_csv)
            self.assertEqual(
                [(i.notification, i.description) for i in csv_items],
                [("13097355", ""), ("13097356", "")],
            )

    def test_swap_description_token_st_to_sa_rules(self):
        self.assertEqual(
            iw22_cleanup.swap_description_token("A/ST/COA3/DCK2/GI23-XXX/DECK PLATE"),
            ("A/SA/COA3/DCK2/GI23-XXX/DECK PLATE", "swap"),
        )
        self.assertEqual(
            iw22_cleanup.swap_description_token("A/SA/COA3/DCK2/GI23-XXX/DECK PLATE"),
            ("A/SA/COA3/DCK2/GI23-XXX/DECK PLATE", "already"),
        )
        # Segment 1 already SA: leave as-is even if ST appears later
        self.assertEqual(
            iw22_cleanup.swap_description_token("A/SA/COA3/DCK2/ST/DECK PLATE"),
            ("A/SA/COA3/DCK2/ST/DECK PLATE", "already"),
        )
        self.assertEqual(
            iw22_cleanup.swap_description_token("A/st/COA3/DCK2/GI23-XXX/DECK PLATE"),
            ("A/SA/COA3/DCK2/GI23-XXX/DECK PLATE", "swap"),
        )
        self.assertEqual(
            iw22_cleanup.swap_description_token("ST/COA3/DCK2/DECK PLATE"),
            ("SA/COA3/DCK2/DECK PLATE", "swap"),
        )
        self.assertEqual(
            iw22_cleanup.swap_description_token("S/PI/TBR1/FZ28/LEAK"),
            ("S/PI/TBR1/FZ28/LEAK", "missing"),
        )
        # Never corrupt words containing ST like STEEL or STATION
        self.assertEqual(
            iw22_cleanup.swap_description_token("REPAIR STEEL DECK STATION"),
            ("REPAIR STEEL DECK STATION", "missing"),
        )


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
        self.assertGreaterEqual(session.qmtxt_field.focus_calls, 1)
        self.assertEqual(session.qmtxt_field.caretPosition, 4)
        self.assertEqual(row.detail, "verified after reopen")
        self.assertIn("saved", row.sap_status.lower())
        self.assertEqual(
            session.actions,
            [
                ("tx", "IW22"),
                ("set_text", _FakeSession.RECORDED_QMNUM, "13097355"),
                ("vkey", 0, "wnd[0]"),
                ("vkey", 0, "wnd[0]"),
                ("press", _FakeSession.SAVE_BTN),
                # Post-save reopen verification, then /n leave.
                ("tx", "IW22"),
                ("set_text", _FakeSession.RECORDED_QMNUM, "13097355"),
                ("vkey", 0, "wnd[0]"),
                ("set_text", "wnd[0]/tbar[0]/okcd", "/n"),
                ("vkey", 0, "wnd[0]"),
            ],
        )
        self.assertEqual(session.screen, "menu")

    def test_apply_one_fails_when_save_does_not_persist_without_focus(self):
        """Regression: .text alone looked updated, Save exited, SAP stayed on ST."""
        session = _FakeSession(
            current_text="A/ST/COA3/DCK2/GI23-XXX/DECK PLATE",
            require_focus_to_dirty=True,
        )
        item = iw22_cleanup.CleanupItem("13097355", "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")

        # Bypass the helper so the field is written without focus/caret, like
        # the old driver did.
        with mock.patch.object(
            iw22_cleanup,
            "_set_editable_text",
            side_effect=lambda field, value: setattr(field, "text", value),
        ):
            with self.assertRaises(SapError) as ctx:
                iw22_cleanup._apply_one(session, item)
        self.assertIn("No changes were made", str(ctx.exception))
        self.assertEqual(session.qmtxt_field._committed, "A/ST/COA3/DCK2/GI23-XXX/DECK PLATE")

    def test_apply_one_fails_when_save_reports_success_but_description_unchanged(self):
        """Save status S is not enough; reopen must still see the new description."""
        session = _FakeSession(
            current_text="A/ST/COA3/DCK2/GI23-XXX/DECK PLATE",
            lie_about_save=True,
        )
        with self.assertRaises(SapError) as ctx:
            iw22_cleanup._apply_one(
                session,
                iw22_cleanup.CleanupItem("13097355", "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE"),
            )
        self.assertIn("did not persist description", str(ctx.exception))
        self.assertEqual(session.qmtxt_field._committed, "A/ST/COA3/DCK2/GI23-XXX/DECK PLATE")
        self.assertEqual(session.screen, "menu")

    def test_apply_one_persists_when_focus_marks_field_dirty(self):
        session = _FakeSession(
            current_text="A/ST/COA3/DCK2/GI23-XXX/DECK PLATE",
            require_focus_to_dirty=True,
        )
        row = iw22_cleanup._apply_one(
            session, iw22_cleanup.CleanupItem("13097355", "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")
        )
        self.assertEqual(row.status, "updated")
        self.assertEqual(session.qmtxt_field._committed, "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")
        self.assertEqual(row.detail, "verified after reopen")
        self.assertEqual(session.screen, "menu")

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

    def test_apply_one_aborts_before_save_when_readback_missing_or_empty(self):
        session = _FakeSession(current_text="OLD")
        item = iw22_cleanup.CleanupItem("13097355", "NEW/CLEAN/TEXT")
        # Simulate SAP clearing the description field on Enter without an error status.
        orig_send_vkey = session.send_vkey

        def _clear_on_second_enter(key: int, window: str = "wnd[0]") -> None:
            if session.screen == "edit" and key == 0:
                session.qmtxt_field._text = ""
            orig_send_vkey(key, window)

        session.send_vkey = _clear_on_second_enter
        with self.assertRaises(SapError):
            iw22_cleanup._apply_one(session, item)
        self.assertEqual(session.save_pressed, 0)

        # Simulate field disappearing after Enter.
        session2 = _FakeSession(current_text="OLD")
        with mock.patch.object(
            iw22_cleanup,
            "_optional_qmtxt_field",
            side_effect=[session2.qmtxt_field, None],
        ):
            with self.assertRaises(SapError):
                iw22_cleanup._apply_one(session2, item)
        self.assertEqual(session2.save_pressed, 0)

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
        save_idx = session.actions.index(("press", _FakeSession.SAVE_BTN))
        self.assertIn(("vkey", 0, "wnd[0]"), session.actions[save_idx + 1 :])
        # Leaves IW22 after verification so the attached session is unlocked.
        self.assertEqual(session.screen, "menu")
        self.assertEqual(session.qmtxt_field._committed, "NEW/CLEAN/TEXT")
        self.assertIn("saved", row.sap_status.lower())
        self.assertEqual(row.detail, "verified after reopen")

    def test_apply_one_token_swap_st_to_sa_and_leaves_sa_unchanged(self):
        # ST -> SA updates and saves
        session_st = _FakeSession(current_text="A/ST/COA3/DCK2/GI23-XXX/DECK PLATE")
        row_st = iw22_cleanup._apply_one(
            session_st, iw22_cleanup.CleanupItem("13097355")
        )
        self.assertEqual(row_st.status, "updated")
        self.assertEqual(row_st.previous_description, "A/ST/COA3/DCK2/GI23-XXX/DECK PLATE")
        self.assertEqual(row_st.new_description, "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")
        self.assertEqual(session_st.qmtxt_field.text, "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")
        self.assertEqual(session_st.save_pressed, 1)

        # Already SA -> left as-is without saving
        session_sa = _FakeSession(current_text="A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")
        row_sa = iw22_cleanup._apply_one(
            session_sa, iw22_cleanup.CleanupItem("13097355")
        )
        self.assertEqual(row_sa.status, "unchanged")
        self.assertEqual(row_sa.detail, "already SA")
        self.assertEqual(session_sa.save_pressed, 0)

        # Neither ST nor SA -> skipped without saving
        session_other = _FakeSession(current_text="S/PI/TBR1/FZ28/LEAK")
        row_other = iw22_cleanup._apply_one(
            session_other, iw22_cleanup.CleanupItem("13097356")
        )
        self.assertEqual(row_other.status, "skipped")
        self.assertIn("/ST/", row_other.detail)
        self.assertEqual(session_other.save_pressed, 0)

        # Dry-run previews ST -> SA without touching SAP
        session_dry = _FakeSession(current_text="A/ST/COA3/DCK2/GI23-XXX/DECK PLATE")
        row_dry = iw22_cleanup._apply_one(
            session_dry, iw22_cleanup.CleanupItem("13097355"), dry_run=True
        )
        self.assertEqual(row_dry.status, "dry-run")
        self.assertEqual(row_dry.new_description, "A/SA/COA3/DCK2/GI23-XXX/DECK PLATE")
        self.assertEqual(session_dry.save_pressed, 0)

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

    def test_pending_row_persisted_before_save_on_interrupt(self):
        config = _load_config()
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            listing = root / "cleanup.csv"
            listing.write_text(
                "Notification,New Description\n13097355,NEW/TEXT\n",
                encoding="utf-8",
            )
            out = root / "audit.csv"
            fake_session = _FakeSession(current_text="ORIGINAL/OLD/TEXT")

            class _FakeGui:
                def session(self_inner):
                    from contextlib import nullcontext

                    return nullcontext(fake_session)

            with mock.patch.object(iw22_cleanup, "resolve", return_value=""), \
                    mock.patch.object(iw22_cleanup.SapGui, "from_config", return_value=_FakeGui()), \
                    mock.patch.object(
                        iw22_cleanup, "_save_notification", side_effect=KeyboardInterrupt
                    ):
                with self.assertRaises(KeyboardInterrupt):
                    iw22_cleanup.run(config, listing, out)
            csv_text = out.read_text(encoding="utf-8-sig")
            self.assertIn("13097355,ORIGINAL/OLD/TEXT,NEW/TEXT,pending", csv_text)

    def test_close_dialogs_failure_does_not_abort_batch(self):
        config = _load_config()
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            listing = root / "cleanup.csv"
            listing.write_text(
                "Notification,New Description\n"
                "13097355,FIRST\n"
                "13097356,SECOND\n",
                encoding="utf-8",
            )
            out = root / "results.csv"
            fake_session = _FakeSession()
            fake_session.dismiss_popups = mock.Mock(side_effect=SapError("stuck popup"))

            class _FakeGui:
                def session(self_inner):
                    from contextlib import nullcontext

                    return nullcontext(fake_session)

            side_effects = [
                SapMessageError("E", "Locked", "258"),
                iw22_cleanup.CleanupRow(
                    notification="13097356",
                    previous_description="OLD",
                    new_description="SECOND",
                    status="updated",
                ),
            ]
            with mock.patch.object(iw22_cleanup, "resolve", return_value=""), \
                    mock.patch.object(iw22_cleanup.SapGui, "from_config", return_value=_FakeGui()), \
                    mock.patch.object(iw22_cleanup, "_apply_one", side_effect=side_effects):
                rows = iw22_cleanup.run(config, listing, out)
        self.assertEqual([r.status for r in rows], ["failed", "updated"])
        self.assertIn("Locked", rows[0].detail)

    def test_keyboard_interrupt_is_not_masked_when_final_flush_fails(self):
        config = _load_config()
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            listing = root / "cleanup.csv"
            listing.write_text(
                "Notification,New Description\n"
                "13097355,FIRST\n"
                "13097356,SECOND\n",
                encoding="utf-8",
            )
            out = root / "locked.csv"
            fake_session = _FakeSession()

            class _FakeGui:
                def session(self_inner):
                    from contextlib import nullcontext

                    return nullcontext(fake_session)

            side_effects = [
                iw22_cleanup.CleanupRow(
                    notification="13097355",
                    previous_description="OLD",
                    new_description="FIRST",
                    status="updated",
                ),
                KeyboardInterrupt(),
            ]
            with mock.patch.object(iw22_cleanup, "resolve", return_value=""), \
                    mock.patch.object(iw22_cleanup.SapGui, "from_config", return_value=_FakeGui()), \
                    mock.patch.object(iw22_cleanup, "_apply_one", side_effect=side_effects), \
                    mock.patch.object(
                        iw22_cleanup, "write_csv", side_effect=ExportError("locked in Excel")
                    ):
                with self.assertRaises(KeyboardInterrupt):
                    iw22_cleanup.run(config, listing, out)

    def test_rejects_overlap_unusable_destination_and_negative_limit_before_sap(self):
        config = _load_config()
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            listing = root / "corrections.csv"
            listing.write_text(
                "Notification,New Description\n13097355,NEW/TEXT\n",
                encoding="utf-8",
            )
            with mock.patch.object(iw22_cleanup.SapGui, "from_config") as from_cfg:
                # Overlapping CSV input/output
                with self.assertRaises(ConfigError):
                    iw22_cleanup.run(config, listing, listing)
                # Negative limit
                with self.assertRaises(ConfigError):
                    iw22_cleanup.run(config, listing, root / "out.csv", limit=-1)
                # Parent path is an existing file
                blocker = root / "not_a_dir"
                blocker.write_text("file", encoding="utf-8")
                with self.assertRaises(ExportError):
                    iw22_cleanup.run(config, listing, blocker / "out.csv")
                from_cfg.assert_not_called()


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

    def test_cli_quiet_effective_csv_path_negative_limit_and_partial_failure_exit(self):
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            cfg = root / "config.toml"
            cfg.write_text(
                f"[sap]\nsystem = 'FR3'\n\n"
                f"[export]\nfolder = '{root / 'export'}'\n\n"
                f"[runtime]\nlog_folder = '{root / 'logs'}'\n"
                f"[plan_reports]\nfolder = '{root / 'reports'}'\n",
                encoding="utf-8",
            )
            listing = root / "cleanup.csv"
            listing.write_text(
                "Notification,New Description\n13097355,NEW/TEXT\n",
                encoding="utf-8",
            )

            # --out without .csv suffix reports effective .csv path
            out_no_ext = root / "custom_results"
            buf = io.StringIO()
            with redirect_stdout(buf):
                code = cli.main(
                    [
                        "iw22-cleanup",
                        "-c",
                        str(cfg),
                        "--mock",
                        "--list",
                        str(listing),
                        "--out",
                        str(out_no_ext),
                    ]
                )
            self.assertEqual(code, 0)
            self.assertIn(f"-> {out_no_ext.with_suffix('.csv')}", buf.getvalue())

            # --quiet suppresses console output
            buf_quiet = io.StringIO()
            with redirect_stdout(buf_quiet):
                code_q = cli.main(
                    [
                        "iw22-cleanup",
                        "-c",
                        str(cfg),
                        "--mock",
                        "--quiet",
                        "--list",
                        str(listing),
                    ]
                )
            self.assertEqual(code_q, 0)
            self.assertEqual(buf_quiet.getvalue(), "")

            # Second default run allocates a distinct rollback audit file
            with redirect_stdout(io.StringIO()):
                code_q2 = cli.main(
                    [
                        "iw22-cleanup",
                        "-c",
                        str(cfg),
                        "--mock",
                        "--quiet",
                        "--list",
                        str(listing),
                    ]
                )
            self.assertEqual(code_q2, 0)
            csv_reports = sorted((root / "reports").glob("iw22_cleanup_results_*.csv"))
            self.assertEqual(len(csv_reports), 2)

            # Negative --limit returns ConfigError exit code (2)
            with redirect_stdout(io.StringIO()):
                code_neg = cli.main(
                    [
                        "iw22-cleanup",
                        "-c",
                        str(cfg),
                        "--mock",
                        "--limit",
                        "-1",
                        "--list",
                        str(listing),
                    ]
                )
            self.assertEqual(code_neg, ConfigError.exit_code)

            # Nonzero exit status whenever ANY notification fails (even if another is unchanged)
            partial_rows = [
                iw22_cleanup.CleanupRow("13097350", "SAME", "SAME", status="unchanged"),
                iw22_cleanup.CleanupRow("13097355", "OLD", "NEW", status="failed", detail="locked"),
            ]
            with mock.patch.object(iw22_cleanup, "run", return_value=partial_rows), \
                    redirect_stdout(io.StringIO()):
                code_fail = cli.main(
                    [
                        "iw22-cleanup",
                        "-c",
                        str(cfg),
                        "--list",
                        str(listing),
                    ]
                )
            self.assertEqual(code_fail, 1)

            # Notification-only .txt file runs in ST -> SA swap mode
            txt_list = root / "iw22_cleanup_notifications.txt"
            txt_list.write_text(
                "# One notification per line\n13097355\n13097350\n",
                encoding="utf-8",
            )
            txt_out = root / "txt_audit.csv"
            buf_txt = io.StringIO()
            with redirect_stdout(buf_txt):
                code_txt = cli.main(
                    [
                        "iw22-cleanup",
                        "-c",
                        str(cfg),
                        "--mock",
                        "--list",
                        str(txt_list),
                        "--out",
                        str(txt_out),
                    ]
                )
            self.assertEqual(code_txt, 0)
            self.assertIn("1 updated, 1 unchanged", buf_txt.getvalue())
            self.assertIn("A/ST/COA3/DCK2/GI23-XXX/DECK PLATE", txt_out.read_text(encoding="utf-8-sig"))
            self.assertIn("A/SA/COA3/DCK2/GI23-XXX/DECK PLATE", txt_out.read_text(encoding="utf-8-sig"))

            # Identical --from-token and --to-token rejected
            with redirect_stdout(io.StringIO()):
                code_same = cli.main(
                    [
                        "iw22-cleanup",
                        "-c",
                        str(cfg),
                        "--mock",
                        "--from-token",
                        "SA",
                        "--to-token",
                        "SA",
                        "--list",
                        str(txt_list),
                        "--out",
                        str(root / "same_tok.csv"),
                    ]
                )
            self.assertEqual(code_same, ConfigError.exit_code)


if __name__ == "__main__":
    unittest.main()
