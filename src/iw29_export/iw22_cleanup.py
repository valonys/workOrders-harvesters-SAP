"""Batch-update IW22 notification descriptions (VIQMEL-QMTXT) from a cleanup file.

Follows the recorded FR3 IW22 flow for every notification in the input file:
  /nIW22 -> enter RIWO00-QMNUM -> Enter -> update VIQMEL-QMTXT -> Enter -> Save (btn[11])

Before changing anything, each notification's current description is read and
recorded in the output CSV and Tw Cen MT 10 workbook so the run doubles as an
audit and rollback log. Notifications whose live description already matches the
target are skipped without saving, making partial re-runs safe and idempotent.
"""

from __future__ import annotations

import csv
import re
import time
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

from .config import PROJECT_ROOT, Config
from .credentials import resolve
from .errors import ConfigError, ExportError, SapError
from .files import deliver
from .logging_setup import get_logger
from .sap import (
    VKEY_ENTER,
    VKEY_F12_CANCEL,
    SapGui,
    SapSession,
    relative_id,
)

log = get_logger("iw22_cleanup")

DEFAULT_LIST = PROJECT_ROOT / "data" / "iw22_cleanup_corrections.csv"
DEFAULT_OUT = PROJECT_ROOT / "data" / "iw22_cleanup_results.csv"

# SAP ECC VIQMEL-QMTXT is CHAR40; silently truncating can drop trailing tokens
# such as the inspector priority digit.
MAX_DESCRIPTION_LEN = 40

FONT_NAME = "Tw Cen MT"
FONT_SIZE = 10

COLUMNS = (
    "Notification",
    "Previous Description",
    "New Description",
    "Status",
    "SAP Status",
    "Seconds",
    "Detail",
)
_WIDTHS = (16, 44, 44, 14, 42, 12, 48)
_CHECKPOINT_EVERY = 25

_NOTIF_RE = re.compile(r"^\d{6,12}$")

_QMNUM_FIELDS = (
    "wnd[0]/usr/ctxtRIWO00-QMNUM",
    "wnd[0]/usr/ctxtQMNUM",
    "wnd[0]/usr/txtRIWO00-QMNUM",
    "wnd[0]/usr/txtQMNUM",
)

# Recorded FR3 path first; subscreen numbers vary by notification type, so
# _find_qmtxt_field falls back to walking wnd[0]/usr for VIQMEL-QMTXT.
_QMTXT_FIELDS = (
    "wnd[0]/usr/subSCREEN_1:SAPLIQS0:1050/subNOTIF_TYPE:SAPLIQS0:1051/txtVIQMEL-QMTXT",
    "wnd[0]/usr/subSCREEN_1:SAPLIQS0:1060/subNOTIF_TYPE:SAPLIQS0:1061/txtVIQMEL-QMTXT",
    "wnd[0]/usr/txtVIQMEL-QMTXT",
)
_QMTXT_NAME = "VIQMEL-QMTXT"
_SAVE_BUTTON = "wnd[0]/tbar[0]/btn[11]"
_CONFIRM_BUTTON = "wnd[1]/usr/btnBUTTON_1"
_VKEY_SAVE = 11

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

# Explicit replacement columns always take precedence over a generic Description
# column so sheets shaped like (Notification, Description, New Description)
# never overwrite with the old text.
_TARGET_DESC_ALIASES = (
    "new description",
    "corrected description",
    "clean description",
    "cleaned description",
    "target description",
    "updated description",
    "to description",
    "todescription",
    "new short text",
    "new qmtxt",
    "new text",
    "cleanup description",
    "correction",
)
_GENERIC_DESC_ALIASES = (
    "description",
    "qmtxt",
    "viqmel qmtxt",
    "short text",
    "notification description",
    "notif description",
    "text",
)
_EXPECTED_DESC_ALIASES = (
    "expected description",
    "current description",
    "old description",
    "previous description",
    "from description",
    "fromdescription",
    "original description",
)

ProgressFn = Callable[[str], None]


@dataclass(frozen=True)
class CleanupItem:
    """One notification short-text correction to upload via IW22."""

    notification: str
    description: str
    expected: str = ""


@dataclass
class CleanupRow:
    """Audit outcome for one notification in a cleanup batch."""

    notification: str
    previous_description: str = ""
    new_description: str = ""
    status: str = ""  # updated | unchanged | dry-run | skipped | failed
    sap_status: str = ""
    seconds: str = ""
    detail: str = ""


def load_corrections(
    path: Path,
    *,
    sheet: str = "",
    allow_truncate: bool = False,
) -> List[CleanupItem]:
    """Load notification -> new description corrections from CSV, TSV/TXT, or XLSX.

    Supported formats:
      - ``.csv`` / ``.tsv`` / ``.txt`` / ``.list``: comma, semicolon, tab, or
        first-whitespace separated, with or without a header row. Blank lines
        and ``#`` comments are ignored.
      - ``.xlsx`` / ``.xlsm``: stdlib XML reader (no Excel or openpyxl needed).
    """
    if not path.is_file():
        raise ConfigError(f"Cleanup corrections file not found: {path}")

    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        raw_rows = _read_xlsx_rows(path, sheet=sheet)
    elif suffix in {".csv", ".tsv", ".txt", ".list"}:
        raw_rows = _read_delimited_rows(path)
    else:
        raise ConfigError(
            f"Unsupported corrections file type '{suffix}'. "
            "Use .csv, .tsv, .txt, or .xlsx."
        )

    if not raw_rows:
        raise ExportError(f"No cleanup corrections found in {path.name}.")

    items = _parse_rows(raw_rows, source_name=path.name, allow_truncate=allow_truncate)
    if not items:
        raise ExportError(f"No cleanup corrections found in {path.name}.")
    log.info("Loaded %d IW22 cleanup correction(s) from %s", len(items), path.name)
    return items


def write_csv(
    path: Path,
    rows: Sequence[CleanupRow],
    *,
    write_workbook: bool = True,
) -> Path:
    """Atomically deliver the results CSV and (by default) a Tw Cen MT 10 workbook."""
    csv_path = path if path.suffix.lower() == ".csv" else path.with_suffix(".csv")
    table_rows = [_table_row(row) for row in rows]

    def _produce(staged: Path) -> None:
        with staged.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(COLUMNS)
            writer.writerows(table_rows)

    try:
        deliver(csv_path, _produce)
    except (PermissionError, ExportError):
        log.warning("Could not overwrite %s; it is open elsewhere.", csv_path.name)
        raise
    log.info("Wrote %d row(s) to %s", len(rows), csv_path)
    if write_workbook:
        _write_workbook(csv_path.with_suffix(".xlsx"), table_rows)
    return csv_path


def run(
    config: Config,
    list_path: Path,
    out_path: Path,
    *,
    dry_run: bool = False,
    limit: int = 0,
    sheet: str = "",
    check_current: bool = False,
    allow_truncate: bool = False,
    password: Optional[str] = None,
    progress: Optional[ProgressFn] = None,
) -> List[CleanupRow]:
    """Apply IW22 description corrections from ``list_path`` and write an audit log."""
    emit = progress or (lambda message: log.info("%s", message))
    items = load_corrections(
        list_path, sheet=sheet, allow_truncate=allow_truncate
    )
    if limit > 0:
        items = items[:limit]
        emit(f"Limiting IW22 cleanup to first {len(items)} notification(s).")

    if config.runtime.mock:
        rows = [
            _mock_row(item, dry_run=dry_run, check_current=check_current)
            for item in items
        ]
        write_csv(out_path, rows)
        return rows

    secret = password if password is not None else resolve(config)
    gui = SapGui.from_config(config, secret)
    rows: List[CleanupRow] = []
    mode_tag = "DRY-RUN " if dry_run else ""
    try:
        with gui.session() as session:
            session.maximise()
            for index, item in enumerate(items, start=1):
                emit(f"[{index}/{len(items)}] {mode_tag}IW22 {item.notification}")
                started = time.perf_counter()
                try:
                    result = _apply_one(
                        session,
                        item,
                        dry_run=dry_run,
                        check_current=check_current,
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
                    result = CleanupRow(
                        notification=item.notification,
                        new_description=item.description,
                        status="failed",
                        seconds=_elapsed_seconds(started),
                        detail=str(exc),
                    )
                    _close_dialogs(session)
                rows.append(result)
                if index % _CHECKPOINT_EVERY == 0:
                    _checkpoint_csv(out_path, rows)
    finally:
        if rows:
            write_csv(out_path, rows)
    return rows


# ------------------------------------------------------------------ SAP driver


def _apply_one(
    session: SapSession,
    item: CleanupItem,
    *,
    dry_run: bool = False,
    check_current: bool = False,
) -> CleanupRow:
    _close_dialogs(session)
    open_status = _open_notification(session, item.notification)
    field = _find_qmtxt_field(session)
    previous = _field_text(field)

    if previous == item.description:
        return CleanupRow(
            notification=item.notification,
            previous_description=previous,
            new_description=item.description,
            status="unchanged",
            sap_status=_status_text(open_status),
            detail="already matches",
        )

    if check_current and item.expected and previous != item.expected:
        return CleanupRow(
            notification=item.notification,
            previous_description=previous,
            new_description=item.description,
            status="skipped",
            sap_status=_status_text(open_status),
            detail=(
                f"current description {previous!r} did not match "
                f"expected {item.expected!r}"
            ),
        )

    if not _is_changeable(field):
        hint = _status_text(open_status) or session.window_title() or "display mode"
        return CleanupRow(
            notification=item.notification,
            previous_description=previous,
            new_description=item.description,
            status="failed",
            sap_status=_status_text(open_status),
            detail=f"VIQMEL-QMTXT is read-only ({hint})",
        )

    max_len = _field_max_length(field)
    if max_len and len(item.description) > max_len:
        raise SapError(
            f"Description ({len(item.description)} chars) exceeds SAP field "
            f"limit ({max_len} chars) for {item.notification}."
        )

    if dry_run:
        return CleanupRow(
            notification=item.notification,
            previous_description=previous,
            new_description=item.description,
            status="dry-run",
            sap_status=_status_text(open_status),
            detail="would update",
        )

    field.text = item.description
    session.send_vkey(VKEY_ENTER)
    session.dismiss_popups()
    session.raise_on_error()

    # Re-read after Enter so a silent SAP truncation is caught before Save.
    refreshed = _optional_qmtxt_field(session)
    if refreshed is not None:
        actual = _field_text(refreshed)
        if actual and len(actual) < len(item.description):
            raise SapError(
                f"SAP truncated description for {item.notification} to "
                f"{len(actual)} chars ({actual!r}); aborted before Save."
            )

    save_status = _save_notification(session)
    return CleanupRow(
        notification=item.notification,
        previous_description=previous,
        new_description=item.description,
        status="updated",
        sap_status=_status_text(save_status),
    )


def _open_notification(session: SapSession, number: str):
    session.start_transaction("IW22")
    session.dismiss_popups()
    field_id = _find_qmnum_field(session)
    session.set_text(field_id, number)
    session.send_vkey(VKEY_ENTER)
    session.dismiss_popups()
    return session.raise_on_error()


def _save_notification(session: SapSession):
    _press_save(session)
    _confirm_save_popups(session)
    status = session.raise_on_error()

    # Some IW22 warnings leave the edit screen open until Enter confirms them.
    if status.message_type.upper() == "W" and _still_on_edit_screen(session):
        log.info("Confirming IW22 save warning: %s", status)
        session.send_vkey(VKEY_ENTER)
        _confirm_save_popups(session)
        status = session.raise_on_error()
        if _still_on_edit_screen(session):
            _press_save(session)
            _confirm_save_popups(session)
            status = session.raise_on_error()

    if _still_on_edit_screen(session) and status.message_type.upper() != "S":
        raise SapError(
            "IW22 stayed on the notification screen after Save "
            f"({status or session.window_title() or 'no status'})."
        )
    return status


def _press_save(session: SapSession) -> None:
    if session.exists(_SAVE_BUTTON):
        session.press(_SAVE_BUTTON)
    else:
        session.send_vkey(_VKEY_SAVE)


def _confirm_save_popups(session: SapSession) -> None:
    if not session.wait_for_window("wnd[1]", timeout_s=1.0):
        return
    if session.exists(_CONFIRM_BUTTON):
        session.press(_CONFIRM_BUTTON)
    session.dismiss_popups()


def _close_dialogs(session: SapSession) -> None:
    for _ in range(3):
        if not session.exists("wnd[1]"):
            break
        try:
            session.send_vkey(VKEY_F12_CANCEL, "wnd[1]")
        except Exception:
            break
    session.dismiss_popups()


def _still_on_edit_screen(session: SapSession) -> bool:
    return _optional_qmtxt_field(session) is not None


def _find_qmnum_field(session: SapSession) -> str:
    for element_id in _QMNUM_FIELDS:
        if session.exists(element_id):
            return element_id
    user = session.optional("wnd[0]/usr")
    if user is not None:
        found = _walk_input_id(user, "QMNUM")
        if found:
            return found
    raise SapError(
        "IW22 notification number field RIWO00-QMNUM was not on screen. "
        "Run `python -m iw29_export inspect` on IW22 to check the field id."
    )


def _find_qmtxt_field(session: SapSession) -> Any:
    field = _optional_qmtxt_field(session)
    if field is not None:
        return field
    status = session.status()
    raise SapError(
        "IW22 description field VIQMEL-QMTXT was not on screen. "
        f"Status: {status.text or session.window_title() or 'no field'}"
    )


def _optional_qmtxt_field(session: SapSession) -> Optional[Any]:
    for element_id in _QMTXT_FIELDS:
        field = session.optional(element_id)
        if field is not None:
            return field
    user = session.optional("wnd[0]/usr")
    if user is not None:
        return _walk_input_node(user, _QMTXT_NAME)
    return None


def _walk_input_id(node: Any, needle: str, depth: int = 0) -> str:
    found = _walk_input_node(node, needle, depth=depth)
    if found is None:
        return ""
    try:
        return relative_id(str(found.Id))
    except Exception:
        return ""


def _walk_input_node(node: Any, name: str, depth: int = 0) -> Optional[Any]:
    if node is None or depth > 10:
        return None
    try:
        count = int(node.Children.Count)
    except Exception:
        return None
    wanted = name.upper()
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        child_name = _attr(child, "Name").upper()
        child_id = _attr(child, "Id").upper()
        kind = _attr(child, "Type").upper()
        named = child_name == wanted or child_id.endswith(wanted) or wanted in child_name
        if named and _is_input(child_id, kind) and "TBL" not in child_id:
            return child
        nested = _walk_input_node(child, name, depth + 1)
        if nested is not None:
            return nested
    return None


def _is_input(element_id: str, kind: str) -> bool:
    if "LBL" in element_id or kind == "GUILABEL":
        return False
    if kind in {"GUITEXTFIELD", "GUICTEXTFIELD"}:
        return True
    return "/TXT" in element_id or "/CTXT" in element_id


def _is_changeable(field: Any) -> bool:
    for prop in ("Changeable", "changeable"):
        try:
            value = getattr(field, prop)
        except AttributeError:
            continue
        except Exception:
            return True
        if isinstance(value, bool):
            return value
    return True


def _field_max_length(field: Any) -> int:
    for prop in ("MaxLength", "maxLength"):
        try:
            value = int(getattr(field, prop))
        except Exception:
            continue
        if value > 0:
            return value
    return 0


def _field_text(node: Any) -> str:
    for prop in ("text", "Text"):
        value = _attr(node, prop)
        if value:
            return value
    return ""


def _attr(node: Any, name: str) -> str:
    try:
        return str(getattr(node, name) or "").strip()
    except Exception:
        return ""


def _status_text(status: Any) -> str:
    if status is None:
        return ""
    text = getattr(status, "text", "") or ""
    if not text:
        return ""
    return str(status)


# --------------------------------------------------------------- input parsing


def _read_delimited_rows(path: Path) -> List[List[str]]:
    lines = [
        line
        for line in path.read_text(encoding="utf-8-sig").splitlines()
        if line.strip() and not line.lstrip().startswith("#")
    ]
    if not lines:
        return []

    delimiter = _detect_delimiter(lines[0])
    if delimiter is not None:
        return [
            [cell.strip() for cell in row]
            for row in csv.reader(lines, delimiter=delimiter)
            if any(cell.strip() for cell in row)
        ]

    # Whitespace-delimited text file: Notification <spaces> New Description
    rows: List[List[str]] = []
    for line in lines:
        parts = re.split(r"\s+", line.strip(), maxsplit=1)
        rows.append([part.strip() for part in parts])
    return rows


def _detect_delimiter(first_line: str) -> Optional[str]:
    if "\t" in first_line:
        return "\t"
    semicolons = first_line.count(";")
    commas = first_line.count(",")
    if semicolons and semicolons >= commas:
        return ";"
    if commas:
        return ","
    return None


def _read_xlsx_rows(path: Path, sheet: str = "") -> List[List[str]]:
    """Minimal stdlib .xlsx reader so cleanup workbooks work without openpyxl/Excel."""
    ns_main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    ns_rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    try:
        archive = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile) as exc:
        raise ConfigError(f"Cannot open workbook {path.name}: {exc}") from exc

    with archive:
        shared = _read_shared_strings(archive, ns_main)
        sheet_target = _resolve_sheet_target(archive, ns_main, ns_rel, sheet)
        try:
            sheet_root = ET.fromstring(archive.read(sheet_target))
        except KeyError as exc:
            raise ConfigError(
                f"Worksheet data '{sheet_target}' missing in {path.name}."
            ) from exc

    rows: List[List[str]] = []
    sheet_data = sheet_root.find(f"{ns_main}sheetData")
    if sheet_data is None:
        return rows

    for row_el in sheet_data.findall(f"{ns_main}row"):
        cells: Dict[int, str] = {}
        next_col = 0
        for cell_el in row_el.findall(f"{ns_main}c"):
            ref = cell_el.attrib.get("r", "")
            col_idx = _col_index_from_ref(ref) if ref else next_col
            next_col = col_idx + 1
            cells[col_idx] = _read_xlsx_cell(cell_el, shared, ns_main)
        if not cells:
            continue
        width = max(cells) + 1
        values = [cells.get(i, "").strip() for i in range(width)]
        if not any(values) or values[0].startswith("#"):
            continue
        rows.append(values)
    return rows


def _read_shared_strings(archive: zipfile.ZipFile, ns_main: str) -> List[str]:
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []
    root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    strings: List[str] = []
    for si in root.findall(f"{ns_main}si"):
        chunks = [t.text or "" for t in si.iter(f"{ns_main}t")]
        strings.append("".join(chunks))
    return strings


def _resolve_sheet_target(
    archive: zipfile.ZipFile, ns_main: str, ns_rel: str, wanted: str
) -> str:
    wb_root = ET.fromstring(archive.read("xl/workbook.xml"))
    rels: Dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in archive.namelist():
        rel_root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        for rel in rel_root:
            rid = rel.attrib.get("Id", "")
            target = rel.attrib.get("Target", "")
            if rid and target:
                rels[rid] = target

    sheets = wb_root.findall(f".//{ns_main}sheet")
    if not sheets:
        raise ConfigError("Workbook contains no worksheets.")

    chosen = None
    if wanted:
        wanted_key = wanted.strip().lower()
        for el in sheets:
            if el.attrib.get("name", "").strip().lower() == wanted_key:
                chosen = el
                break
        if chosen is None:
            names = ", ".join(el.attrib.get("name", "") for el in sheets)
            raise ConfigError(
                f"Worksheet {wanted!r} not found (available: {names})."
            )
    else:
        chosen = sheets[0]

    rid = chosen.attrib.get(f"{ns_rel}id", "")
    target = rels.get(rid, "worksheets/sheet1.xml").lstrip("/")
    return target if target.startswith("xl/") else f"xl/{target}"


def _read_xlsx_cell(cell_el: ET.Element, shared: Sequence[str], ns_main: str) -> str:
    cell_type = cell_el.attrib.get("t", "")
    if cell_type == "inlineStr":
        return "".join(t.text or "" for t in cell_el.iter(f"{ns_main}t"))
    val_el = cell_el.find(f"{ns_main}v")
    if val_el is None or val_el.text is None:
        return ""
    raw = val_el.text
    if cell_type == "s":
        try:
            return shared[int(raw)]
        except (ValueError, IndexError):
            return ""
    return raw


def _col_index_from_ref(ref: str) -> int:
    letters = "".join(ch for ch in ref if ch.isalpha()).upper()
    index = 0
    for ch in letters:
        index = index * 26 + (ord(ch) - ord("A") + 1)
    return max(index - 1, 0)


def _parse_rows(
    raw_rows: Sequence[Sequence[str]],
    *,
    source_name: str,
    allow_truncate: bool,
) -> List[CleanupItem]:
    first = raw_rows[0]
    headerless = bool(first) and _looks_like_notification(first[0])
    if headerless:
        notif_idx, desc_idx, expected_idx = 0, 1, None
        data_rows = list(enumerate(raw_rows, start=1))
    else:
        notif_idx, desc_idx, expected_idx = _resolve_columns(first, source_name)
        data_rows = list(enumerate(raw_rows[1:], start=2))

    seen: Dict[str, str] = {}
    items: List[CleanupItem] = []
    too_long: List[str] = []

    for row_num, row in data_rows:
        raw_notif = row[notif_idx] if notif_idx < len(row) else ""
        raw_desc = row[desc_idx] if desc_idx < len(row) else ""
        raw_expected = (
            row[expected_idx]
            if expected_idx is not None and expected_idx < len(row)
            else ""
        )
        if not raw_notif and not raw_desc:
            continue

        notification = _normalise_notification(raw_notif)
        if not notification:
            raise ConfigError(
                f"Invalid notification number {raw_notif!r} on row {row_num} "
                f"of {source_name}."
            )
        description = _clean_description(raw_desc)
        if not description:
            raise ConfigError(
                f"Blank new description for notification {notification} on "
                f"row {row_num} of {source_name}."
            )
        if len(description) > MAX_DESCRIPTION_LEN:
            if allow_truncate:
                trimmed = description[:MAX_DESCRIPTION_LEN].rstrip()
                log.warning(
                    "Truncating %s description from %d to %d chars: %r -> %r",
                    notification,
                    len(description),
                    len(trimmed),
                    description,
                    trimmed,
                )
                description = trimmed
            else:
                too_long.append(
                    f"row {row_num} {notification} ({len(description)} chars: "
                    f"{description!r})"
                )
                continue

        expected = _clean_description(raw_expected)
        previous = seen.get(notification)
        if previous is not None:
            if previous == description:
                continue
            raise ConfigError(
                f"Conflicting descriptions for notification {notification} in "
                f"{source_name}: {previous!r} vs {description!r}."
            )
        seen[notification] = description
        items.append(
            CleanupItem(
                notification=notification,
                description=description,
                expected=expected,
            )
        )

    if too_long:
        sample = "; ".join(too_long[:10])
        more = f" (+{len(too_long) - 10} more)" if len(too_long) > 10 else ""
        raise ConfigError(
            f"{len(too_long)} description(s) exceed SAP's {MAX_DESCRIPTION_LEN}-character "
            f"VIQMEL-QMTXT limit in {source_name}: {sample}{more}. "
            "Shorten them or pass --allow-truncate."
        )
    return items


def _resolve_columns(
    headers: Sequence[str], source_name: str
) -> Tuple[int, int, Optional[int]]:
    normalised = [_norm_header(h) for h in headers]

    notif_idx = _find_header(normalised, _NOTIF_ALIASES)
    if notif_idx is None:
        raise ConfigError(
            f"Could not find a Notification column in {source_name} "
            f"(headers: {', '.join(headers)})."
        )

    explicit_target = _find_header(
        normalised, _TARGET_DESC_ALIASES, exclude={notif_idx}
    )
    if explicit_target is not None:
        desc_idx = explicit_target
    else:
        desc_idx = _find_header(
            normalised, _GENERIC_DESC_ALIASES, exclude={notif_idx}
        )
    if desc_idx is None:
        raise ConfigError(
            f"Could not find a Description / New Description column in "
            f"{source_name} (headers: {', '.join(headers)})."
        )

    expected_idx = _find_header(
        normalised, _EXPECTED_DESC_ALIASES, exclude={notif_idx, desc_idx}
    )
    if expected_idx is None and explicit_target is not None:
        expected_idx = _find_header(
            normalised, _GENERIC_DESC_ALIASES, exclude={notif_idx, desc_idx}
        )
    return notif_idx, desc_idx, expected_idx


def _find_header(
    normalised: Sequence[str],
    aliases: Sequence[str],
    *,
    exclude: Optional[set] = None,
) -> Optional[int]:
    skip = exclude or set()
    for alias in aliases:
        for index, name in enumerate(normalised):
            if index in skip:
                continue
            if name == alias:
                return index
    return None


def _norm_header(text: str) -> str:
    cleaned = re.sub(r"[^a-z0-9]+", " ", (text or "").strip().lower())
    return " ".join(cleaned.split())


def _looks_like_notification(raw: str) -> bool:
    return bool(_normalise_notification(raw))


def _normalise_notification(raw: str) -> str:
    text = str(raw or "").strip()
    if not text:
        return ""
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".", 1)[0]
    return text if _NOTIF_RE.match(text) else ""


def _clean_description(raw: str) -> str:
    text = str(raw or "").replace("\r\n", " ").replace("\r", " ").replace("\n", " ")
    return text.strip()


# --------------------------------------------------------------- output & mock


def _write_workbook(path: Path, table_rows: Sequence[Sequence[str]]) -> Path:
    """Tw Cen MT 10 workbook beside the CSV. A locked workbook never fails the CSV."""
    from .xlsx import write

    def _produce(staged: Path) -> None:
        write(
            headers=COLUMNS,
            rows=table_rows,
            destination=staged,
            sheet_name="IW22 Cleanup",
            column_widths=_WIDTHS,
            font_name=FONT_NAME,
            font_size=FONT_SIZE,
        )

    try:
        deliver(path, _produce)
    except (PermissionError, ExportError):
        log.warning("Could not overwrite %s; it is open elsewhere.", path.name)
        return path
    log.info("Wrote %s in %s %s", path.name, FONT_NAME, FONT_SIZE)
    return path


def _checkpoint_csv(out_path: Path, rows: Sequence[CleanupRow]) -> None:
    try:
        write_csv(out_path, rows, write_workbook=False)
    except Exception as exc:
        log.warning("Checkpoint write skipped (%s): %s", out_path.name, exc)


def _mock_row(
    item: CleanupItem,
    *,
    dry_run: bool = False,
    check_current: bool = False,
) -> CleanupRow:
    """Deterministic simulation so massive batches can be rehearsed without SAP."""
    started = time.perf_counter()
    if item.notification.endswith("0"):
        previous = item.description
        return CleanupRow(
            notification=item.notification,
            previous_description=previous,
            new_description=item.description,
            status="unchanged",
            seconds=_elapsed_seconds(started),
            detail="already matches",
        )

    previous = item.expected or f"OLD/{item.notification}"
    if check_current and item.expected and item.notification.endswith("9"):
        previous = f"MISMATCH/{item.notification}"
        return CleanupRow(
            notification=item.notification,
            previous_description=previous,
            new_description=item.description,
            status="skipped",
            seconds=_elapsed_seconds(started),
            detail=(
                f"current description {previous!r} did not match "
                f"expected {item.expected!r}"
            ),
        )

    if dry_run:
        return CleanupRow(
            notification=item.notification,
            previous_description=previous,
            new_description=item.description,
            status="dry-run",
            seconds=_elapsed_seconds(started),
            detail="would update",
        )

    return CleanupRow(
        notification=item.notification,
        previous_description=previous,
        new_description=item.description,
        status="updated",
        sap_status=f"[S] Notification {item.notification} saved",
        seconds=_elapsed_seconds(started),
    )


def _table_row(row: CleanupRow) -> List[str]:
    return [
        row.notification,
        row.previous_description,
        row.new_description,
        row.status,
        row.sap_status,
        row.seconds,
        row.detail,
    ]


def _elapsed_seconds(started: float) -> str:
    return f"{time.perf_counter() - started:.2f}"
