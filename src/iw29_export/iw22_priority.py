"""Optional feature: batch-set IW22 coding priority (VIQMEL-QMCOD).

Not required for IW29 export. Follows the recorded FR3 IW22 priority VBS:
  /nIW22 -> enter RIWO00-QMNUM -> Enter -> select Notification tab ->
  focus+set VIQMEL-QMCOD + caret -> Enter -> Save (btn[11])
  (-> Enter -> Save again when SAP leaves a warning on the edit screen) ->
  reopen and verify the code persisted.

Input is a Notification + 000N code list (Excel col A / col B, or CSV). Column C
in the CLV priority workbook is only a 0-based index of the code and is ignored.
"""

from __future__ import annotations

import csv
import hashlib
import re
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

from .config import PROJECT_ROOT, Config
from .credentials import resolve
from .errors import ConfigError, ExportError, SapError
from .logging_setup import get_logger
from .paths import IW22_PRIORITY_LIST, IW22_PRIORITY_LIST_LEGACY, first_existing
from .sap import VKEY_ENTER, SapGui, SapSession

from . import iw22_cleanup as cleanup

log = get_logger("iw22_priority")

DEFAULT_LIST = first_existing(IW22_PRIORITY_LIST, IW22_PRIORITY_LIST_LEGACY)
DEFAULT_OUT = PROJECT_ROOT / "data" / "iw22_priority_results.csv"

FONT_NAME = cleanup.FONT_NAME
FONT_SIZE = cleanup.FONT_SIZE

COLUMNS = (
    "Notification",
    "Previous Code",
    "New Code",
    "Status",
    "SAP Status",
    "Seconds",
    "Detail",
)
_WIDTHS = (16, 14, 14, 14, 42, 12, 48)
_CHECKPOINT_EVERY = 25

# Recorded FR3 path: Notification tab + custom coding field.
_QMCOD_TAB = r"wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB01"
_QMCOD_FIELDS = (
    r"wnd[0]/usr/tabsTAB_GROUP_10/tabp10\TAB01/ssubSUB_GROUP_10:SAPLIQS0:7235/"
    r"subCUSTOM_SCREEN:SAPLIQS0:7212/subSUBSCREEN_2:SAPLIQS0:7715/ctxtVIQMEL-QMCOD",
    "wnd[0]/usr/ctxtVIQMEL-QMCOD",
    "wnd[0]/usr/txtVIQMEL-QMCOD",
)
_QMCOD_NAME = "VIQMEL-QMCOD"

_NOTIF_ALIASES = (
    "notification",
    "qmnum",
    "message",
    "notif",
    "notification number",
    "notif no",
    "notification no",
    "notification id",
)
_CODE_ALIASES = (
    "code",
    "qmcod",
    "viqmel qmcod",
    "priority",
    "priority code",
    "coding",
    "coding code",
    "prod priority",
    "production priority",
    "sequence",
    "seq",
    "000",
)

ProgressFn = Callable[[str], None]


@dataclass(frozen=True)
class PriorityItem:
    notification: str
    code: str


@dataclass
class PriorityRow:
    notification: str
    previous_code: str = ""
    new_code: str = ""
    status: str = ""  # updated | unchanged | dry-run | skipped | failed
    sap_status: str = ""
    seconds: str = ""
    detail: str = ""


def load_priority_list(path: Path, *, sheet: str = "") -> List[PriorityItem]:
    """Load Notification + 000N priority code rows from CSV/TSV/TXT/XLSX."""
    if not path.is_file():
        raise ConfigError(f"Priority list file not found: {path}")

    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        raw_rows = cleanup._read_xlsx_rows(path, sheet=sheet)
    elif suffix in {".csv", ".tsv", ".txt", ".list"}:
        raw_rows = cleanup._read_delimited_rows(path)
    else:
        raise ConfigError(
            f"Unsupported priority list type '{suffix}'. Use .csv, .tsv, .txt, or .xlsx."
        )
    if not raw_rows:
        raise ExportError(f"No priority rows found in {path.name}.")

    items = _parse_rows(raw_rows, source_name=path.name)
    if not items:
        raise ExportError(f"No priority rows found in {path.name}.")
    log.info("Loaded %d IW22 priority row(s) from %s", len(items), path.name)
    return items


def resolve_output_path(config: Config, out: Optional[Path] = None) -> Path:
    if out is not None:
        target = Path(out).expanduser()
        if target.is_dir():
            return cleanup._allocate_default_run_path(target, stem=DEFAULT_OUT.stem)
        return cleanup._effective_csv_path(target)
    if hasattr(config, "plan_report_path"):
        default = config.plan_report_path(DEFAULT_OUT)
    else:
        default = DEFAULT_OUT
    return cleanup._allocate_default_run_path(default.parent, stem=default.stem)


def write_csv(
    path: Path,
    rows: Sequence[PriorityRow],
    *,
    write_workbook: bool = True,
) -> Path:
    csv_path = cleanup._effective_csv_path(path)
    table_rows = [_table_row(row) for row in rows]

    def _produce(staged: Path) -> None:
        with staged.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(COLUMNS)
            writer.writerows(table_rows)

    cleanup.deliver(csv_path, _produce)
    log.info("Wrote %d row(s) to %s", len(rows), csv_path)
    if write_workbook:
        _write_workbook(csv_path.with_suffix(".xlsx"), table_rows)
    return csv_path


def run(
    config: Config,
    list_path: Path,
    out_path: Optional[Path] = None,
    *,
    dry_run: bool = False,
    limit: int = 0,
    sheet: str = "",
    password: Optional[str] = None,
    progress: Optional[ProgressFn] = None,
) -> List[PriorityRow]:
    """Apply VIQMEL-QMCOD values from ``list_path`` and write an audit log."""
    if limit < 0:
        raise ConfigError(
            f"--limit must be 0 (unlimited) or a positive integer, got {limit}."
        )

    emit = progress or (lambda message: log.info("%s", message))
    if out_path is None or out_path == DEFAULT_OUT or out_path.is_dir():
        csv_path = resolve_output_path(
            config, out_path if (out_path is not None and out_path.is_dir()) else None
        )
    else:
        csv_path = cleanup._effective_csv_path(out_path)
    xlsx_path = csv_path.with_suffix(".xlsx")

    cleanup._check_output_collision(list_path, csv_path, xlsx_path)
    items = load_priority_list(list_path, sheet=sheet)
    if limit > 0:
        items = items[:limit]
        emit(f"Limiting IW22 priority update to first {len(items)} notification(s).")

    cleanup._validate_output_destination(csv_path, xlsx_path)
    lock_path = _lock_path(config, csv_path)
    timeout_s = int(getattr(config.runtime, "lock_timeout_s", 0) or 0)

    with cleanup._exclusive_lock(lock_path, timeout_s):
        if config.runtime.mock:
            rows = [_mock_row(item, dry_run=dry_run) for item in items]
            write_csv(csv_path, rows)
            return rows

        secret = password if password is not None else resolve(config)
        gui = SapGui.from_config(config, secret)
        rows: List[PriorityRow] = []
        mode_tag = "DRY-RUN " if dry_run else ""
        in_flight_exc: Optional[BaseException] = None
        try:
            with gui.session() as session:
                session.maximise()
                for index, item in enumerate(items, start=1):
                    emit(
                        f"[{index}/{len(items)}] {mode_tag}IW22 priority "
                        f"{item.notification} -> {item.code}"
                    )
                    started = time.perf_counter()
                    pending_index: Optional[int] = None

                    def _record_pending(pending_row: PriorityRow) -> None:
                        nonlocal pending_index
                        rows.append(pending_row)
                        pending_index = len(rows) - 1
                        _checkpoint_csv(csv_path, rows)

                    try:
                        result = _apply_one(
                            session,
                            item,
                            dry_run=dry_run,
                            on_pending=_record_pending,
                        )
                        result.seconds = _elapsed_seconds(started)
                        log.info(
                            "%s -> %s (%ss)%s",
                            item.notification,
                            result.status,
                            result.seconds,
                            f" [{result.detail}]" if result.detail else "",
                        )
                    except Exception as exc:
                        log.exception("Failed on notification %s", item.notification)
                        prev = (
                            rows[pending_index].previous_code
                            if pending_index is not None
                            else ""
                        )
                        new_code = (
                            rows[pending_index].new_code
                            if pending_index is not None
                            else item.code
                        )
                        result = PriorityRow(
                            notification=item.notification,
                            previous_code=prev,
                            new_code=new_code,
                            status="failed",
                            seconds=_elapsed_seconds(started),
                            detail=str(exc),
                        )
                        try:
                            cleanup._close_dialogs(session)
                            cleanup._leave_transaction(session)
                        except Exception:
                            # Keep the original failure; unlock best-effort only.
                            log.debug(
                                "Could not leave IW22 after failed priority update "
                                "for %s",
                                item.notification,
                                exc_info=True,
                            )
                    if pending_index is not None:
                        rows[pending_index] = result
                    else:
                        rows.append(result)
                    if index % _CHECKPOINT_EVERY == 0:
                        _checkpoint_csv(csv_path, rows)
        except BaseException as exc:
            in_flight_exc = exc
            raise
        finally:
            if rows:
                try:
                    write_csv(csv_path, rows)
                except Exception as flush_exc:
                    if in_flight_exc is not None:
                        log.error(
                            "Could not flush partial audit log %s after %s: %s",
                            csv_path,
                            type(in_flight_exc).__name__,
                            flush_exc,
                        )
                    else:
                        raise
        return rows


# ------------------------------------------------------------------ SAP driver


def _apply_one(
    session: SapSession,
    item: PriorityItem,
    *,
    dry_run: bool = False,
    on_pending: Optional[Callable[[PriorityRow], None]] = None,
) -> PriorityRow:
    cleanup._close_dialogs(session)
    open_status = cleanup._open_notification(session, item.notification)
    _select_qmcod_tab(session)
    field = _find_qmcod_field(session)
    previous = _normalise_code(cleanup._field_text(field)) or cleanup._field_text(field)
    target = item.code

    if previous == target:
        cleanup._leave_transaction(session)
        return PriorityRow(
            notification=item.notification,
            previous_code=previous,
            new_code=target,
            status="unchanged",
            sap_status=cleanup._status_text(open_status),
            detail="already matches",
        )

    if not cleanup._is_changeable(field):
        hint = cleanup._status_text(open_status) or session.window_title() or "display mode"
        cleanup._leave_transaction(session)
        return PriorityRow(
            notification=item.notification,
            previous_code=previous,
            new_code=target,
            status="failed",
            sap_status=cleanup._status_text(open_status),
            detail=f"VIQMEL-QMCOD is read-only ({hint})",
        )

    if dry_run:
        cleanup._leave_transaction(session)
        return PriorityRow(
            notification=item.notification,
            previous_code=previous,
            new_code=target,
            status="dry-run",
            sap_status=cleanup._status_text(open_status),
            detail="would update",
        )

    cleanup._set_editable_text(field, target)
    session.send_vkey(VKEY_ENTER)
    session.dismiss_popups()
    session.raise_on_error()

    refreshed = _optional_qmcod_field(session)
    if refreshed is None:
        raise SapError(
            f"Could not re-read VIQMEL-QMCOD after Enter for {item.notification}; "
            "aborted before Save."
        )
    actual = _normalise_code(cleanup._field_text(refreshed)) or cleanup._field_text(
        refreshed
    )
    if actual != target:
        raise SapError(
            f"SAP priority code readback mismatch for {item.notification}: "
            f"expected {target!r}, got {actual!r}; aborted before Save."
        )

    if on_pending is not None:
        on_pending(
            PriorityRow(
                notification=item.notification,
                previous_code=previous,
                new_code=target,
                status="pending",
                detail="save in progress",
            )
        )

    save_status = _save_priority(session)
    verified = _verify_persisted_code(session, item.notification, target)
    return PriorityRow(
        notification=item.notification,
        previous_code=previous,
        new_code=verified,
        status="updated",
        sap_status=cleanup._status_text(save_status),
        detail="verified after reopen",
    )


def _save_priority(session: SapSession):
    """Save matching the recorded VBS: Save, then Enter+Save if still editing."""
    cleanup._press_save(session)
    cleanup._confirm_save_popups(session)
    status = session.raise_on_error()

    if status.message_type.upper() == "W" and _still_on_priority_screen(session):
        log.info("Confirming IW22 priority save warning: %s", status)
        session.send_vkey(VKEY_ENTER)
        cleanup._confirm_save_popups(session)
        status = session.raise_on_error()
        if _still_on_priority_screen(session):
            cleanup._press_save(session)
            cleanup._confirm_save_popups(session)
            status = session.raise_on_error()

    # Recorded VBS pressed Save twice with Enter between when the screen stayed open.
    if _still_on_priority_screen(session):
        log.info("IW22 priority still on edit screen after Save; confirming like VBS.")
        session.send_vkey(VKEY_ENTER)
        cleanup._confirm_save_popups(session)
        status = session.raise_on_error()
        if _still_on_priority_screen(session):
            cleanup._press_save(session)
            cleanup._confirm_save_popups(session)
            status = session.raise_on_error()

    # A second Save (VBS confirm path) can report "no changes" after the first
    # Save already persisted QMCOD. Let `_verify_persisted_code` decide.
    if (
        _still_on_priority_screen(session)
        and status.message_type.upper() != "S"
        and not cleanup._looks_like_no_change_status(status)
    ):
        raise SapError(
            "IW22 stayed on the notification screen after priority Save "
            f"({status or session.window_title() or 'no status'})."
        )
    return status


def _verify_persisted_code(session: SapSession, number: str, expected: str) -> str:
    cleanup._open_notification(session, number)
    try:
        _select_qmcod_tab(session)
        field = _find_qmcod_field(session)
        raw = cleanup._field_text(field)
        actual = _normalise_code(raw) or raw
        if actual != expected:
            raise SapError(
                f"IW22 Save did not persist priority code for {number}: "
                f"expected {expected!r}, got {actual!r}."
            )
        return actual
    finally:
        cleanup._leave_transaction(session)


def _still_on_priority_screen(session: SapSession) -> bool:
    return _optional_qmcod_field(session) is not None


def _select_qmcod_tab(session: SapSession) -> None:
    if session.exists(_QMCOD_TAB):
        try:
            session.select(_QMCOD_TAB)
        except Exception:
            log.debug("Could not select IW22 priority tab %s", _QMCOD_TAB, exc_info=True)


def _find_qmcod_field(session: SapSession) -> Any:
    field = _optional_qmcod_field(session)
    if field is not None:
        return field
    status = session.status()
    raise SapError(
        "IW22 priority field VIQMEL-QMCOD was not on screen. "
        f"Status: {status.text or session.window_title() or 'no field'}"
    )


def _optional_qmcod_field(session: SapSession) -> Optional[Any]:
    for element_id in _QMCOD_FIELDS:
        field = session.optional(element_id)
        if field is not None:
            return field
    user = session.optional("wnd[0]/usr")
    if user is not None:
        return cleanup._walk_input_node(user, _QMCOD_NAME)
    return None


# --------------------------------------------------------------- input parsing


def _parse_rows(
    raw_rows: Sequence[Sequence[str]], *, source_name: str
) -> List[PriorityItem]:
    first = raw_rows[0]
    headerless = bool(first) and cleanup._looks_like_notification(first[0])
    if headerless:
        notif_idx = 0
        code_idx = 1 if len(first) > 1 else None
        data_rows = list(enumerate(raw_rows, start=1))
    else:
        notif_idx, code_idx = _resolve_columns(first, source_name)
        data_rows = list(enumerate(raw_rows[1:], start=2))

    if code_idx is None:
        raise ConfigError(
            f"Could not find a Priority/Code column in {source_name}. "
            "Expected Notification in col A and 000N code in col B."
        )

    seen: Dict[str, str] = {}
    items: List[PriorityItem] = []
    for row_num, row in data_rows:
        raw_notif = row[notif_idx] if notif_idx < len(row) else ""
        raw_code = row[code_idx] if code_idx < len(row) else ""
        if not raw_notif and not raw_code:
            continue
        notification = cleanup._normalise_notification(raw_notif)
        if not notification:
            raise ConfigError(
                f"Invalid notification number {raw_notif!r} on row {row_num} "
                f"of {source_name}."
            )
        code = _normalise_code(raw_code)
        if not code:
            raise ConfigError(
                f"Invalid priority code {raw_code!r} for notification "
                f"{notification} on row {row_num} of {source_name}."
            )
        dedup = notification.zfill(12)
        previous = seen.get(dedup)
        if previous is not None:
            if previous != code:
                raise ConfigError(
                    f"Conflicting priority codes for notification {notification} in "
                    f"{source_name}: {previous!r} vs {code!r}."
                )
            continue
        seen[dedup] = code
        items.append(PriorityItem(notification=notification, code=code))
    return items


def _resolve_columns(headers: Sequence[str], source_name: str) -> Tuple[int, Optional[int]]:
    normalised = [cleanup._norm_header(h) for h in headers]
    notif_idx = cleanup._find_header(normalised, _NOTIF_ALIASES)
    if notif_idx is None:
        raise ConfigError(
            f"Could not find a Notification column in {source_name} "
            f"(headers: {', '.join(headers)})."
        )
    code_idx = cleanup._find_header(normalised, _CODE_ALIASES, exclude={notif_idx})
    if code_idx is None and len(headers) >= 2:
        # Headerless-looking two-column sheet mis-detected as headered: use col B.
        if cleanup._looks_like_notification(headers[0]):
            return 0, 1
    return notif_idx, code_idx


def _normalise_code(raw: str) -> str:
    text = str(raw or "").strip()
    if not text:
        return ""
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".", 1)[0]
    if not text.isdigit():
        return ""
    # SAP coding values are zero-padded (0001); keep at least 4 digits.
    return text.zfill(4)


# --------------------------------------------------------------- output & mock


def _write_workbook(path: Path, table_rows: Sequence[Sequence[str]]) -> Path:
    from .xlsx import write

    def _produce(staged: Path) -> None:
        kwargs = dict(
            headers=COLUMNS,
            rows=table_rows,
            destination=staged,
            sheet_name="IW22 Priority",
            column_widths=_WIDTHS,
        )
        try:
            write(**kwargs, font_name=FONT_NAME, font_size=FONT_SIZE)
        except TypeError:
            write(**kwargs)

    try:
        cleanup.deliver(path, _produce)
    except (PermissionError, ExportError):
        log.warning("Could not overwrite %s; it is open elsewhere.", path.name)
        return path
    log.info("Wrote %s in %s %s", path.name, FONT_NAME, FONT_SIZE)
    return path


def _checkpoint_csv(out_path: Path, rows: Sequence[PriorityRow]) -> None:
    try:
        write_csv(out_path, rows, write_workbook=False)
    except Exception as exc:
        log.warning("Checkpoint write skipped (%s): %s", out_path.name, exc)


def _mock_row(item: PriorityItem, *, dry_run: bool = False) -> PriorityRow:
    started = time.perf_counter()
    if item.notification.endswith("0"):
        return PriorityRow(
            notification=item.notification,
            previous_code=item.code,
            new_code=item.code,
            status="unchanged",
            seconds=_elapsed_seconds(started),
            detail="already matches",
        )
    previous = "0000"
    if dry_run:
        return PriorityRow(
            notification=item.notification,
            previous_code=previous,
            new_code=item.code,
            status="dry-run",
            seconds=_elapsed_seconds(started),
            detail="would update",
        )
    return PriorityRow(
        notification=item.notification,
        previous_code=previous,
        new_code=item.code,
        status="updated",
        sap_status=f"[S] Notification {item.notification} saved",
        seconds=_elapsed_seconds(started),
        detail="verified after reopen",
    )


def _table_row(row: PriorityRow) -> List[str]:
    return [
        row.notification,
        row.previous_code,
        row.new_code,
        row.status,
        row.sap_status,
        row.seconds,
        row.detail,
    ]


def _elapsed_seconds(started: float) -> str:
    return f"{time.perf_counter() - started:.2f}"


def _lock_path(config: Config, csv_path: Path) -> Path:
    digest = hashlib.sha256(str(csv_path.resolve(strict=False)).encode()).hexdigest()[:12]
    return config.log_folder / f"iw22_priority_{digest}.lock"
