"""Does each functional-location tag have an inspection plan?

ih06_insp-Plan-checks.vbs opens /nIH06, searches the functional location as
*tag*, executes, chooses a menu, and executes again. On the functional-location
list that menu is Environment > Maintenance item: the maintenance items hanging
off the tag. This project calls those maintenance plans inspection plans. A
non-empty item list means the tag has one. An empty list, or no functional
location at all, means it does not.

Tags live in a text file, one per line. The search is wrapped as *tag* unless
the line already contains a wildcard.
"""

from __future__ import annotations

import csv
import time
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from .config import PROJECT_ROOT, Config
from .credentials import resolve
from .errors import ConfigError, ExportError, SapError, SapMessageError
from .files import deliver
from .ip10 import _elapsed_seconds, write_plan_workbook
from .logging_setup import get_logger
from .paths import IH06_TAG_LIST, IH06_TAG_LIST_LEGACY, first_existing
from .sap import SapGui, SapSession, relative_id

log = get_logger("ih06")

DEFAULT_LIST = first_existing(IH06_TAG_LIST, IH06_TAG_LIST_LEGACY)
DEFAULT_OUT = PROJECT_ROOT / "data" / "ih06_inspection_plans.csv"

COLUMNS = ("Tag", "Has Plan", "Plans", "Seconds", "Detail")
_WIDTHS = (28, 12, 42, 12, 48)
_TAG_MAX = 80
_PLAN_CAP = 30

_STRNO = "wnd[0]/usr/ctxtSTRNO-LOW"
_EXECUTE = "wnd[0]/tbar[1]/btn[8]"
# The recording's menu[5]/menu[5]. Used only when the visible label is absent,
# because menu indexes move between screens.
_RECORDED_MENU = "wnd[0]/mbar/menu[5]/menu[5]"

_GRIDS = (
    "wnd[0]/usr/cntlGRID1/shellcont/shell",
    "wnd[0]/usr/cntlCONTAINER/shellcont/shell",
    "wnd[0]/usr/cntlALV_CONTAINER/shellcont/shell",
    "wnd[0]/usr/cntlALV_CONTAINER_1/shellcont/shell",
    "wnd[0]/usr/cntlCUSTOM_CONTROL/shellcont/shell",
)

# Lower score wins. "Maintenance item" is the list the recording executes.
_MENU_SCORES = (
    (1, "environment", "maintenance item"),
    (2, "environment", "inspection plan"),
    (3, "environment", "maintenance plan"),
    (4, "", "maintenance item"),
    (5, "", "inspection plan"),
    (6, "", "maintenance plan"),
)

_NO_HIT = (
    "no objects",
    "no data",
    "no entries",
    "no entry",
    "no hits",
    "no hit",
    "not found",
    "does not exist",
    "no maintenance",
    "no items",
    "no inspection",
    "no functional",
    "list contains no data",
    "nothing selected",
    "no records",
    "no suitable",
)

_PLAN_TRANSACTIONS = {"IP02", "IP03", "IP10", "IP17", "IP18", "IP19"}


@dataclass
class Ih06Row:
    tag: str
    has_plan: str = ""
    plans: str = ""
    seconds: str = ""
    detail: str = ""


def load_tags(path: Path) -> List[str]:
    """One functional-location tag per line. Comments and blanks are ignored."""
    if not path.is_file():
        raise ConfigError(f"Tag list not found: {path}")
    tags: List[str] = []
    seen = set()
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        text = line.strip()
        if not text or text.startswith("#"):
            continue
        tag = text.split()[0].strip()
        if not _is_tag(tag):
            raise ConfigError(f"Not a functional-location tag: {tag!r} in {path.name}")
        key = tag.upper()
        if key in seen:
            continue
        seen.add(key)
        tags.append(tag)
    if not tags:
        raise ExportError(f"No tags found in {path.name}.")
    log.info("Loaded %d tag(s) from %s", len(tags), path.name)
    return tags


def search_pattern(tag: str) -> str:
    """IH06 functional-location value. The recording searches ``*tag*``."""
    text = tag.strip()
    if "*" in text or "?" in text:
        return text
    return f"*{text}*"


def no_hit(text: str) -> bool:
    """True when SAP is saying the selection came back empty."""
    folded = " ".join((text or "").casefold().split())
    if not folded:
        return False
    return any(marker in folded for marker in _NO_HIT)


def on_plan_screen(title: str, transaction: str) -> bool:
    """True once IH06 has left the functional-location list for the items."""
    code = (transaction or "").strip().upper()
    if code in _PLAN_TRANSACTIONS:
        return True
    blob = f"{title} {transaction}".casefold()
    if "functional location" in blob and not any(
        phrase in blob for phrase in ("maintenance item", "inspection plan", "maintenance plan")
    ):
        return False
    return any(
        phrase in blob for phrase in ("maintenance item", "inspection plan", "maintenance plan")
    )


def pick_menu(leaves: Sequence[Tuple[str, str]]) -> Optional[Tuple[str, str]]:
    """Choose ``(element id, label path)`` for the inspection-plan menu.

    ``leaves`` are the menu bar's leaf entries, as ``screen_dump`` prints them.
    Maintenance item wins over maintenance plan: that is the list the recording
    executes a second time.
    """
    best: Optional[Tuple[int, str, str]] = None
    for element_id, path in leaves:
        score = _menu_score(path)
        if score == 0:
            continue
        if best is None or score < best[0]:
            best = (score, element_id, path)
    if best is None:
        return None
    return best[1], best[2]


def menu_to_open(
    leaves: Sequence[Tuple[str, str]], recorded_present: bool
) -> Tuple[str, str]:
    """Label match, or the recorded menu id when the label is not on the screen."""
    chosen = pick_menu(leaves)
    if chosen:
        return chosen
    if recorded_present:
        return _RECORDED_MENU, "recorded menu[5]/menu[5]"
    raise SapError(
        "IH06 has no Environment > Maintenance item menu, and the recorded "
        f"path {_RECORDED_MENU} is not on this screen."
    )


def verdict(
    status_text: str,
    plan_ids: Sequence[str],
    row_count: Optional[int],
    title: str,
    transaction: str,
) -> Tuple[str, str, str]:
    """``(Has Plan, plan ids, detail)`` after the maintenance-item execute.

    Has Plan is ``Yes``, ``No``, or blank when the screen could not be read.
    Functional-location rows are not plans: those stay blank rather than Yes.
    """
    ids: List[str] = []
    seen = set()
    for plan_id in plan_ids:
        token = (plan_id or "").strip()
        if not token or token.upper() in seen:
            continue
        seen.add(token.upper())
        ids.append(token)
    if ids:
        shown = ids[:_PLAN_CAP]
        detail = f"{len(ids)} inspection plans" if len(ids) > _PLAN_CAP else ""
        return "Yes", "; ".join(shown), detail
    if on_plan_screen(title, transaction):
        if no_hit(status_text) or row_count == 0:
            return "No", "", _clean(status_text) or "no inspection plan"
        if row_count and row_count > 0:
            return "Yes", "", f"{row_count} maintenance item(s)"
        return "", "", "could not read the inspection-plan list"
    if no_hit(status_text) or row_count == 0:
        return "No", "", _clean(status_text) or "no functional location"
    if "functional location" in (title or "").casefold():
        return "", "", "still on the functional location list"
    where = _clean(title) or _clean(transaction) or _clean(status_text) or "unknown screen"
    return "", "", f"could not open the inspection-plan list ({where})"


def write_csv(path: Path, rows: Sequence[Ih06Row]) -> Path:
    """CSV is the file to open. The workbook beside it is Tw Cen MT 10."""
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
    write_plan_workbook(
        csv_path.with_suffix(".xlsx"),
        table_rows,
        headers=COLUMNS,
        column_widths=_WIDTHS,
        sheet_name="IH06",
    )
    return csv_path


def run(
    config: Config,
    list_path: Path,
    out_path: Path,
    password: Optional[str] = None,
) -> List[Ih06Row]:
    tags = load_tags(list_path)
    if config.runtime.mock:
        rows = [_mock_row(tag) for tag in tags]
        write_csv(out_path, rows)
        return rows

    secret = password if password is not None else resolve(config)
    gui = SapGui.from_config(config, secret)
    rows: List[Ih06Row] = []
    with gui.session() as session:
        for index, tag in enumerate(tags, start=1):
            log.info("[%d/%d] %s", index, len(tags), tag)
            started = time.perf_counter()
            try:
                found = _check_tag(session, tag)
                found.seconds = _elapsed_seconds(started)
                log.info(
                    "%s -> %s %s %ss%s",
                    tag,
                    found.has_plan or "<unread>",
                    found.plans or "<no plan id>",
                    found.seconds,
                    f" ({found.detail})" if found.detail else "",
                )
            except Exception as exc:
                log.exception("Failed on tag %s", tag)
                found = Ih06Row(
                    tag=tag,
                    seconds=_elapsed_seconds(started),
                    detail=str(exc),
                )
            rows.append(found)
    write_csv(out_path, rows)
    return rows


def _is_tag(tag: str) -> bool:
    if not 1 <= len(tag) <= _TAG_MAX:
        return False
    if any(ord(ch) < 32 for ch in tag):
        return False
    return any(ch.isalnum() for ch in tag)


def _menu_score(path: str) -> int:
    text = (path or "").casefold().replace("&", "")
    for score, group, leaf in _MENU_SCORES:
        if leaf in text and (not group or group in text):
            return score
    return 0


def _clean(text: str) -> str:
    return " ".join((text or "").split())


def _table_row(row: Ih06Row) -> List[str]:
    return [row.tag, row.has_plan, row.plans, row.seconds, row.detail]


def _mock_row(tag: str) -> Ih06Row:
    """A tag ending in 0 has no plan. Anything else has one stable plan id."""
    started = time.perf_counter()
    bare = tag.strip("*")
    if bare.upper().endswith("0"):
        return Ih06Row(
            tag=tag,
            has_plan="No",
            seconds=_elapsed_seconds(started),
            detail="no inspection plan",
        )
    return Ih06Row(
        tag=tag,
        has_plan="Yes",
        plans=f"IP-{bare}",
        seconds=_elapsed_seconds(started),
    )


def _check_tag(session: SapSession, tag: str) -> Ih06Row:
    session.start_transaction("IH06")
    session.dismiss_popups()
    session.set_text(_find_strno(session), search_pattern(tag))
    notes = _execute(session)
    missed = _first_no_hit(notes)
    if missed:
        return Ih06Row(tag=tag, has_plan="No", detail=missed)
    status = session.status()
    if status.is_error:
        raise SapMessageError(status.message_type, status.text, status.number)

    element_id, label = menu_to_open(_menu_leaves(session), session.exists(_RECORDED_MENU))
    log.info("Opening %s", label)
    session.select(element_id)
    session.dismiss_popups()
    # The recording presses Execute again: the menu opens the item selection.
    # Skip that press only when the item list is already on screen with rows,
    # because F8 on a result list is not Execute.
    if _needs_second_execute(session):
        notes = _execute(session)
    else:
        notes = [session.status().text]
    missed = _first_no_hit(notes)
    status = session.status()
    if missed:
        return Ih06Row(tag=tag, has_plan="No", detail=missed)
    if status.is_error:
        raise SapMessageError(status.message_type, status.text, status.number)

    plan_ids, row_count = _read_plans(session)
    has_plan, plans, detail = verdict(
        " ".join(note for note in notes if note),
        plan_ids,
        row_count,
        session.window_title(),
        session.transaction,
    )
    return Ih06Row(tag=tag, has_plan=has_plan, plans=plans, detail=detail)


def _first_no_hit(messages: Sequence[str]) -> str:
    for message in messages:
        if no_hit(message):
            return _clean(message)
    return ""


def _execute(session: SapSession) -> List[str]:
    """Press Execute (F8) and return popup text plus the status bar."""
    if session.exists(_EXECUTE):
        session.press(_EXECUTE)
    else:
        session.send_vkey(8)
    notes = [_clean(text) for text in session.dismiss_popups()]
    status = _clean(session.status().text)
    if status:
        notes.append(status)
    return [note for note in notes if note]


def _needs_second_execute(session: SapSession) -> bool:
    """True when the menu stopped on a selection screen, as the recording does."""
    plan_ids, row_count = _read_plans(session)
    on_items = on_plan_screen(session.window_title(), session.transaction)
    if plan_ids or (row_count and row_count > 0 and on_items):
        return False
    tip = _tooltip(session, _EXECUTE)
    if "execut" in tip.casefold():
        return True
    if "selection" in session.window_title().casefold():
        return True
    return not on_items


def _tooltip(session: SapSession, element_id: str) -> str:
    node = session.optional(element_id)
    if node is None:
        return ""
    try:
        return str(getattr(node, "Tooltip", "") or "")
    except Exception:
        return ""


def _find_strno(session: SapSession) -> str:
    if session.exists(_STRNO):
        return _STRNO
    user = session.optional("wnd[0]/usr")
    found = _walk_strno(user) if user is not None else ""
    if found:
        return found
    raise SapError(
        "IH06 functional-location field STRNO was not on screen. "
        "Run inspect on IH06 and record the field id."
    )


def _walk_strno(node, depth: int = 0) -> str:
    if depth > 6:
        return ""
    try:
        count = int(node.Children.Count)
    except Exception:
        return ""
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        element_id = ""
        try:
            element_id = relative_id(str(child.Id))
        except Exception:
            element_id = ""
        if "STRNO" in element_id.upper():
            return element_id
        nested = _walk_strno(child, depth + 1)
        if nested:
            return nested
    return ""


def _menu_leaves(session: SapSession) -> List[Tuple[str, str]]:
    bar = session.optional("wnd[0]/mbar")
    if bar is None:
        return []
    found: List[Tuple[str, str]] = []
    try:
        count = int(bar.Children.Count)
    except Exception:
        return []
    for index in range(count):
        try:
            child = bar.Children(index)
        except Exception:
            continue
        _collect_leaves(child, found, "")
    return found


def _collect_leaves(node, found: List[Tuple[str, str]], prefix: str, depth: int = 0) -> None:
    if depth > 3:
        return
    try:
        label = str(node.Text or "").strip()
    except Exception:
        return
    path = f"{prefix} > {label}" if prefix else label
    try:
        count = int(node.Children.Count)
    except Exception:
        count = 0
    if count == 0 and path:
        try:
            element_id = relative_id(str(node.Id))
        except Exception:
            return
        found.append((element_id, path))
        return
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        _collect_leaves(child, found, path, depth + 1)


def _read_plans(session: SapSession) -> Tuple[List[str], Optional[int]]:
    """Plan ids from a Maintenance plan column, plus the list's row count."""
    grid = _find_grid(session)
    if grid is not None:
        return _plans_from_grid(grid)
    return [], _table_rows(session)


def _find_grid(session: SapSession):
    for element_id in _GRIDS:
        grid = session.optional(element_id)
        if grid is not None:
            return grid
    user = session.optional("wnd[0]/usr")
    return _walk_grid(user) if user is not None else None


def _walk_grid(node, depth: int = 0):
    if depth > 6:
        return None
    try:
        count = int(node.Children.Count)
    except Exception:
        return None
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        try:
            kind = str(child.Type)
        except Exception:
            kind = ""
        if kind == "GuiShell":
            try:
                int(child.RowCount)
                return child
            except Exception:
                pass
        found = _walk_grid(child, depth + 1)
        if found is not None:
            return found
    return None


def _plans_from_grid(grid) -> Tuple[List[str], Optional[int]]:
    try:
        count = int(grid.RowCount)
    except Exception:
        count = None
    column = _plan_column(_grid_columns(grid))
    if not column or not count:
        return [], count
    values = []
    for index in range(min(count, 200)):
        try:
            values.append(str(grid.GetCellValue(index, column) or ""))
        except Exception:
            continue
    return _plan_ids(values), count


def _grid_columns(grid) -> dict:
    titled = {}
    try:
        order = grid.ColumnOrder
        count = int(grid.ColumnCount)
    except Exception:
        return titled
    for index in range(count):
        try:
            name = str(order(index))
        except Exception:
            try:
                name = str(order.Item(index))
            except Exception:
                continue
        try:
            title = str(grid.GetColumnTitle(name) or name)
        except Exception:
            title = name
        titled[title.casefold()] = name
        titled[name.casefold()] = name
    return titled


def _plan_column(titled: dict) -> str:
    for title, name in titled.items():
        if title in {"warpl", "maintenance plan", "inspection plan"}:
            return name
    for title, name in titled.items():
        if any(skip in title for skip in ("text", "desc", "description")):
            continue
        if "maintenance plan" in title or "inspection plan" in title:
            return name
    return ""


def _plan_ids(values: Sequence[str]) -> List[str]:
    found: List[str] = []
    seen = set()
    for raw in values:
        token = (raw or "").strip().split()[0] if (raw or "").strip() else ""
        if len(token) < 2 or not any(ch.isalnum() for ch in token):
            continue
        key = token.upper()
        if key in seen:
            continue
        seen.add(key)
        found.append(token)
    return found


def _table_rows(session: SapSession) -> Optional[int]:
    user = session.optional("wnd[0]/usr")
    if user is None:
        return None
    tables: List[int] = []
    _collect_table_rows(user, tables)
    if not tables:
        return None
    return max(tables)


def _collect_table_rows(node, found: List[int], depth: int = 0) -> None:
    if depth > 6:
        return
    try:
        count = int(node.Children.Count)
    except Exception:
        return
    for index in range(count):
        try:
            child = node.Children(index)
        except Exception:
            continue
        try:
            kind = str(child.Type)
        except Exception:
            kind = ""
        if kind == "GuiTableControl":
            try:
                found.append(int(child.RowCount))
            except Exception:
                pass
        _collect_table_rows(child, found, depth + 1)
