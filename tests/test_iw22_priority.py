"""Stdlib-only tests for IW22 VIQMEL-QMCOD priority uploads."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

PROJECT_ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT_ROOT))
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from iw29_export import iw22_priority, xlsx  # noqa: E402
from iw29_export.config import Config  # noqa: E402
from iw29_export.errors import ConfigError, SapError  # noqa: E402
from iw29_export.sap import StatusMessage  # noqa: E402
from tests.test_iw22_cleanup import _FakeField, _FakeSession  # noqa: E402


def _load_config() -> Config:
    with tempfile.TemporaryDirectory() as scratch:
        path = Path(scratch) / "config.toml"
        path.write_text("[sap]\nsystem = 'FR3'\n", encoding="utf-8")
        return Config.load(path)


class _PriorityFakeSession(_FakeSession):
    """Extends the IW22 cleanup fake with the recorded QMCOD field + tab."""

    RECORDED_TAB = r"wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB01"
    RECORDED_QMCOD = (
        r"wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB01/ssubSUB_GROUP_10:SAPLIQS0:7235/"
        r"subCUSTOM_SCREEN:SAPLIQS0:7212/subSUBSCREEN_2:SAPLIQS0:7715/ctxtVIQMEL-QMCOD"
    )

    def __init__(self, *, current_code: str = "0000", **kwargs):
        super().__init__(current_text="IGNORED/DESC", **kwargs)
        self.qmcod_field = _FakeField(
            self.RECORDED_QMCOD,
            "VIQMEL-QMCOD",
            current_code,
            kind="GuiCTextField",
            changeable=kwargs.get("changeable", True),
            require_focus_to_dirty=kwargs.get("require_focus_to_dirty", False),
        )
        self.tab_selected = 0

    def optional(self, element_id: str):
        if element_id == self.RECORDED_TAB:
            return self.qmcod_field  # presence only; select() is tracked separately
        if (
            self.screen == "edit"
            and not self.use_tree_fallback
            and element_id == self.RECORDED_QMCOD
        ):
            return self.qmcod_field
        if element_id == "wnd[0]/usr" and self.screen == "edit":
            from tests.test_iw22_cleanup import _FakeContainer

            return _FakeContainer(
                [self.label_field, self.qmtxt_field, self.qmcod_field]
            )
        return super().optional(element_id)

    def exists(self, element_id: str) -> bool:
        if element_id == self.RECORDED_TAB:
            return self.screen == "edit"
        return super().exists(element_id)

    def select(self, element_id: str) -> None:
        self.actions.append(("select", element_id))
        if element_id == self.RECORDED_TAB:
            self.tab_selected += 1

    def press(self, element_id: str) -> None:
        # Commit QMCOD dirty flag on Save, mirroring the QMTXT fake.
        if element_id == self.SAVE_BTN and self.screen == "edit":
            self.save_pressed += 1
            if self.lie_about_save:
                self.qmcod_field._dirty = False
                self.qmcod_field._text = self.qmcod_field._committed
                self._status = StatusMessage("S", "Notification 43016511 saved")
                self.screen = "initial"
                self.actions.append(("press", element_id))
                return
            if not self.qmcod_field._dirty:
                self.qmcod_field.reload_committed()
                self._status = StatusMessage("I", "No changes were made")
                self.screen = "initial"
                self.actions.append(("press", element_id))
                return
            status = (
                self._save_statuses.pop(0)
                if self._save_statuses
                else StatusMessage("S", "Notification saved")
            )
            self._status = status
            if status.message_type.upper() == "S":
                self.qmcod_field.commit()
                self.screen = "initial"
            elif status.message_type.upper() != "W":
                self.screen = "initial"
            self.actions.append(("press", element_id))
            return
        super().press(element_id)

    def send_vkey(self, key: int, window: str = "wnd[0]") -> None:
        if key == 0 and self._pending_okcd:
            command = self._pending_okcd.strip().upper()
            self._pending_okcd = ""
            self.actions.append(("vkey", key, window))
            if command == "/N":
                self.screen = "menu"
                self._status = StatusMessage("", "")
                return
        if self.screen == "initial" and key == 0:
            self.actions.append(("vkey", key, window))
            if self.locked_error:
                self._status = StatusMessage(
                    "E", "Notification is currently being processed", "258"
                )
            else:
                self.screen = "edit"
                self.qmtxt_field.reload_committed()
                self.qmcod_field.reload_committed()
                self._status = self.open_status
            return
        if self.screen == "edit" and key == 0 and self._status.message_type == "W":
            self.actions.append(("vkey", key, window))
            if self.qmcod_field.commit():
                self._status = StatusMessage("S", "Notification saved")
            else:
                self._status = StatusMessage("I", "No changes were made")
            self.screen = "initial"
            return
        super().send_vkey(key, window)


class LoadPriorityListTests(unittest.TestCase):
    def test_loads_headerless_xlsx_like_clv_workbook(self):
        with tempfile.TemporaryDirectory() as scratch:
            book = Path(scratch) / "priority.xlsx"
            xlsx.write(
                headers=["43016183", "0004", "3"],
                rows=[
                    ["43016511", "0001", "0"],
                    ["43018390", "1", "0"],  # unpadded -> 0001
                ],
                destination=book,
                sheet_name="Sheet1",
            )
            # First row used as data when it looks like a notification.
            items = iw22_priority.load_priority_list(book)
        self.assertEqual(
            [(i.notification, i.code) for i in items],
            [
                ("43016183", "0004"),
                ("43016511", "0001"),
                ("43018390", "0001"),
            ],
        )

    def test_loads_csv_with_headers_and_rejects_conflicts(self):
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "codes.csv"
            path.write_text(
                "Notification,Priority Code\n43016511,0001\n43016511,0002\n",
                encoding="utf-8",
            )
            with self.assertRaises(ConfigError):
                iw22_priority.load_priority_list(path)

            good = Path(scratch) / "good.csv"
            good.write_text(
                "Notification,Code\n43016511,0001\n43016511,0001\n43018390,0003\n",
                encoding="utf-8",
            )
            items = iw22_priority.load_priority_list(good)
        self.assertEqual(
            [(i.notification, i.code) for i in items],
            [("43016511", "0001"), ("43018390", "0003")],
        )

    def test_repo_clv_priority_list_loads(self):
        path = PROJECT_ROOT / "data" / "iw22" / "priority_codes.csv"
        if not path.is_file():
            self.skipTest("data/iw22/priority_codes.csv missing")
        items = iw22_priority.load_priority_list(path)
        self.assertEqual(len(items), 166)
        self.assertTrue(all(item.code.startswith("000") for item in items))
        self.assertEqual(items[0].notification, "43016183")
        self.assertEqual(items[0].code, "0004")


class SapDriverTests(unittest.TestCase):
    def test_apply_one_sets_qmcod_with_focus_and_verifies(self):
        session = _PriorityFakeSession(current_code="0000")
        row = iw22_priority._apply_one(
            session, iw22_priority.PriorityItem("43016511", "0001")
        )
        self.assertEqual(row.status, "updated")
        self.assertEqual(row.previous_code, "0000")
        self.assertEqual(row.new_code, "0001")
        self.assertEqual(session.qmcod_field._committed, "0001")
        self.assertGreaterEqual(session.qmcod_field.focus_calls, 1)
        self.assertEqual(session.qmcod_field.caretPosition, 4)
        self.assertEqual(session.tab_selected, 2)  # apply + verify
        self.assertEqual(row.detail, "verified after reopen")
        self.assertEqual(session.screen, "menu")
        self.assertIn(("select", _PriorityFakeSession.RECORDED_TAB), session.actions)
        self.assertIn(("press", _FakeSession.SAVE_BTN), session.actions)

    def test_apply_one_skips_when_already_matching(self):
        session = _PriorityFakeSession(current_code="0003")
        row = iw22_priority._apply_one(
            session, iw22_priority.PriorityItem("43018390", "0003")
        )
        self.assertEqual(row.status, "unchanged")
        self.assertEqual(session.save_pressed, 0)

    def test_apply_one_dry_run_does_not_save(self):
        session = _PriorityFakeSession(current_code="0000")
        row = iw22_priority._apply_one(
            session,
            iw22_priority.PriorityItem("43016511", "0001"),
            dry_run=True,
        )
        self.assertEqual(row.status, "dry-run")
        self.assertEqual(session.qmcod_field._committed, "0000")
        self.assertEqual(session.save_pressed, 0)

    def test_apply_one_fails_when_save_does_not_persist(self):
        session = _PriorityFakeSession(current_code="0000", lie_about_save=True)
        with self.assertRaises(SapError) as ctx:
            iw22_priority._apply_one(
                session, iw22_priority.PriorityItem("43016511", "0001")
            )
        self.assertIn("did not persist priority code", str(ctx.exception))
        self.assertEqual(session.qmcod_field._committed, "0000")

    def test_save_priority_defers_no_change_to_verify(self):
        session = mock.MagicMock()
        no_change = StatusMessage("I", "No changes were made")
        session.raise_on_error.return_value = no_change
        with mock.patch.object(iw22_priority.cleanup, "_press_save"), mock.patch.object(
            iw22_priority.cleanup, "_confirm_save_popups"
        ), mock.patch.object(
            iw22_priority, "_still_on_priority_screen", return_value=True
        ):
            status = iw22_priority._save_priority(session)
        self.assertEqual(status, no_change)

    def test_save_priority_still_raises_when_stuck_with_warning_status(self):
        session = mock.MagicMock()
        # Non-S status that is not a no-change marker, while edit screen remains.
        stuck = StatusMessage("W", "Complete required field XYZ")
        session.raise_on_error.return_value = stuck
        session.window_title.return_value = "Change PM Notification"
        with mock.patch.object(iw22_priority.cleanup, "_press_save"), mock.patch.object(
            iw22_priority.cleanup, "_confirm_save_popups"
        ), mock.patch.object(
            iw22_priority, "_still_on_priority_screen", return_value=True
        ):
            with self.assertRaises(SapError) as ctx:
                iw22_priority._save_priority(session)
        self.assertIn("stayed on the notification screen", str(ctx.exception))

    def test_failed_notification_leaves_transaction(self):
        config = _load_config()
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            listing = root / "codes.csv"
            listing.write_text(
                "Notification,Code\n43016511,0001\n43016512,0002\n",
                encoding="utf-8",
            )
            out = root / "out.csv"
            fake_session = _PriorityFakeSession()

            class _FakeGui:
                def session(self_inner):
                    from contextlib import nullcontext

                    return nullcontext(fake_session)

            leave = mock.Mock(side_effect=SapError("leave failed"))
            side_effects = [
                SapError("QMCOD missing"),
                iw22_priority.PriorityRow(
                    notification="43016512",
                    previous_code="0000",
                    new_code="0002",
                    status="updated",
                ),
            ]
            with mock.patch.object(iw22_priority, "resolve", return_value=""), mock.patch.object(
                iw22_priority.SapGui, "from_config", return_value=_FakeGui()
            ), mock.patch.object(
                iw22_priority, "_apply_one", side_effect=side_effects
            ), mock.patch.object(
                iw22_priority.cleanup, "_close_dialogs"
            ) as close_dialogs, mock.patch.object(
                iw22_priority.cleanup, "_leave_transaction", leave
            ):
                rows = iw22_priority.run(config, listing, out)
        self.assertEqual([r.status for r in rows], ["failed", "updated"])
        self.assertIn("QMCOD missing", rows[0].detail)
        close_dialogs.assert_called()
        leave.assert_called()

    def test_run_mock_writes_audit(self):
        config = _load_config()
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            listing = root / "codes.csv"
            listing.write_text(
                "Notification,Code\n43016511,0001\n43016510,0002\n",
                encoding="utf-8",
            )
            out = root / "out.csv"
            from dataclasses import replace

            config = replace(config, runtime=replace(config.runtime, mock=True))
            rows = iw22_priority.run(config, listing, out)
            self.assertEqual([r.status for r in rows], ["updated", "unchanged"])
            self.assertTrue(out.is_file())
            self.assertTrue(out.with_suffix(".xlsx").is_file())


if __name__ == "__main__":
    unittest.main()
