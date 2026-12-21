"""Deterministic inspection-finding summaries for ih06-report.

Each tag keeps one cache record and one folder of the latest report files.
A new harvest replaces that tag's cache. It does not append history.

The summary engine is rule-based. A later LLM can fill the same summary
field; this module does not call one.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import time
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence

from . import iw22_attachments as gos
from . import iw22_scenario
from . import lock
from .config import PROJECT_ROOT
from .logging_setup import get_logger
from .paths import DATA

log = get_logger("ih06_findings")

ENGINE = "deterministic"
SUMMARY_LIMIT = 1600
EXCERPT_LIMIT = 480
MAX_REPORTS_PER_TAG = 8
MAX_REPORT_BYTES = 8 * 1024 * 1024
MAX_TAG_BYTES = 24 * 1024 * 1024
CACHE_LOCK_TIMEOUT_S = 120
DEFAULT_CACHE = DATA / "ih06" / "findings_cache"

FINDING_COLUMNS = (
    "Tag",
    "Summary",
    "Work Orders",
    "Notifications",
    "Descriptions",
    "Reports Read",
    "Engine",
    "Updated",
    "Detail",
)
FINDING_WIDTHS = (18, 72, 22, 22, 42, 36, 16, 20, 28)

_FINDING_HINT = re.compile(
    r"\b(?:finding|findings|anomaly|corrosion|crack|pitting|leak|"
    r"recommend|thickness|complete|inspect)\b",
    re.IGNORECASE,
)
_SAFE_TAG = re.compile(r"[^A-Za-z0-9._-]+")
_ATTACHMENT_ID_COLUMNS = ("BITM_ID", "DOC_ID", "ATTA_ID", "OBJ_ID", "INSTID")
_SKIP_DOWNLOAD_SUFFIXES = {".tmp", ".partial", ".crdownload"}


@dataclass
class FindingSummary:
    tag: str
    summary: str = ""
    work_orders: str = ""
    notifications: str = ""
    descriptions: str = ""
    reports_read: str = ""
    engine: str = ENGINE
    updated: str = ""
    detail: str = ""

    def as_row(self) -> List[str]:
        return [
            self.tag,
            self.summary,
            self.work_orders,
            self.notifications,
            self.descriptions,
            self.reports_read,
            self.engine,
            self.updated,
            self.detail,
        ]

    def as_json(self) -> Dict[str, str]:
        return asdict(self)


@dataclass
class ReportBudget:
    files: int = 0
    bytes: int = 0
    texts: List[str] = field(default_factory=list)
    names: List[str] = field(default_factory=list)
    read_names: List[str] = field(default_factory=list)
    seen: List[str] = field(default_factory=list)


def cache_root_for(report_path: Path) -> Path:
    """Keep the default cache under data/ih06; tests write beside --out."""
    resolved = report_path.resolve()
    data_root = (PROJECT_ROOT / "data").resolve()
    try:
        resolved.relative_to(data_root)
    except ValueError:
        return resolved.parent / "ih06_findings_cache"
    return DEFAULT_CACHE


def safe_tag(tag: str) -> str:
    cleaned = _SAFE_TAG.sub("_", (tag or "").strip().strip("*"))
    return cleaned or "tag"


def cache_folder_name(tag: str) -> str:
    """Readable folder name plus a digest, so two tags never share a folder."""
    key = _tag_key(tag)
    if not key or key in {".", ".."}:
        raise ValueError(f"Tag {tag!r} cannot be used as a cache folder.")
    readable = _SAFE_TAG.sub("_", key).strip("._") or "tag"
    if readable in {".", ".."}:
        readable = "tag"
    digest = hashlib.sha256(key.encode("utf-8")).hexdigest()[:10]
    return f"{readable}-{digest}"


def tag_folder(cache_root: Path, tag: str) -> Path:
    return cache_root / cache_folder_name(tag)


def reset_tag_cache(cache_root: Path, tag: str) -> Path:
    """Replace this tag's report folder. Other tags stay as they are."""
    root = cache_root.resolve()
    folder = tag_folder(root, tag).resolve()
    if folder == root or root not in folder.parents:
        raise ValueError(f"Refusing to reset a cache folder outside {root}.")
    if folder.exists():
        shutil.rmtree(folder)
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def notes_for_tag(tag: str, cache_root: Optional[Path] = None) -> str:
    """Latest cached summary for the inspection notes box, or empty."""
    record = read_cache(cache_root or DEFAULT_CACHE).get(_tag_key(tag))
    if not record:
        return ""
    return str(record.get("summary") or "")


def read_cache(cache_root: Path) -> Dict[str, Dict[str, str]]:
    path = cache_root / "index.json"
    if not path.is_file():
        return {}
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        log.warning("Findings cache %s could not be read.", path)
        return {}
    tags = payload.get("tags") if isinstance(payload, dict) else None
    if not isinstance(tags, dict):
        return {}
    return {str(key): value for key, value in tags.items() if isinstance(value, dict)}


def write_cache(cache_root: Path, summaries: Sequence[FindingSummary]) -> Path:
    """Replace the cache entry for each harvested tag. Do not append."""
    cache_root.mkdir(parents=True, exist_ok=True)
    path = cache_root / "index.json"
    with lock.exclusive(cache_root / "index.lock", CACHE_LOCK_TIMEOUT_S):
        current = read_cache(cache_root)
        for item in summaries:
            current[_tag_key(item.tag)] = item.as_json()
        _write_index(path, current)
    return path


def summarize_rows(
    tag: str,
    rows: Sequence[object],
    report_texts: Sequence[str] = (),
    report_names: Sequence[str] = (),
) -> FindingSummary:
    """Build one notes paragraph from SAP descriptions and report text."""
    orders = _unique(getattr(row, "work_order", "") for row in rows)
    notifications = _unique(getattr(row, "notification", "") for row in rows)
    descriptions = _unique(
        text
        for row in rows
        for text in (
            getattr(row, "item_text", ""),
            getattr(row, "order_text", ""),
            getattr(row, "notification_text", ""),
        )
    )
    listed = _unique(
        name
        for row in rows
        for name in str(getattr(row, "attachments", "") or "").split(";")
    )
    read = _unique(report_names)
    details = _unique(getattr(row, "detail", "") for row in rows)

    parts: List[str] = []
    bare = tag.strip().strip("*")
    if orders or descriptions or listed or report_texts:
        head = bare
        if orders:
            head += f". Work order {', '.join(orders)}"
        if notifications:
            head += f". Notification {', '.join(notifications)}"
        parts.append(head + ".")
    if descriptions:
        parts.append("Descriptions: " + "; ".join(descriptions) + ".")
    for text in report_texts:
        excerpt = _report_excerpt(text)
        if excerpt:
            parts.append(excerpt)
    if listed and not report_texts:
        parts.append("Reports listed: " + "; ".join(listed) + ".")
    if not parts:
        reason = details[0] if details else "no maintenance plan or report description"
        parts.append(f"{bare}: {reason}.")

    summary = _clip(" ".join(parts), SUMMARY_LIMIT)
    return FindingSummary(
        tag=bare,
        summary=summary,
        work_orders=", ".join(orders),
        notifications=", ".join(notifications),
        descriptions="; ".join(descriptions),
        reports_read="; ".join(read),
        engine=ENGINE,
        updated=datetime.now().replace(microsecond=0).isoformat(sep=" "),
        detail="; ".join(details),
    )


def collect_open_reports(
    session,
    folder: Path,
    budget: ReportBudget,
    source: str = "",
) -> None:
    """Download PDFs from the attachment list already on screen.

    The caller opens and closes the GOS list. Files already in ``folder``
    are the latest set for this tag.
    """
    grid = gos._attachment_grid(session)
    if grid is None:
        return
    for index in range(gos._row_count(grid)):
        if budget.files >= MAX_REPORTS_PER_TAG or budget.bytes >= MAX_TAG_BYTES:
            log.info("Report cache for this tag is full; later files are listed only.")
            return
        name = gos._cell_text(grid, index, "BITM_DESCR") or gos._cell_text(
            grid, index, "DESCRIPTION"
        )
        if not name or not name.lower().endswith(".pdf"):
            continue
        identity = _attachment_identity(grid, index, name, source)
        if identity in budget.seen:
            continue
        saved = _download_row(session, grid, index, folder, name)
        grid = gos._ensure_attachment_grid(session, grid)
        if saved is None:
            continue
        if not _inside(saved, folder):
            log.info("Leaving %s outside the tag cache; it is not the exported report.", saved)
            continue
        try:
            size = saved.stat().st_size
        except OSError:
            continue
        if size > MAX_REPORT_BYTES or budget.bytes + size > MAX_TAG_BYTES:
            log.info("Skipping oversized report %s (%s bytes).", saved.name, size)
            try:
                saved.unlink()
            except OSError:
                pass
            continue
        budget.seen.append(identity)
        budget.files += 1
        budget.bytes += size
        budget.names.append(name)
        text = iw22_scenario.extract_pdf_text(saved, max_pages=6)
        if text:
            budget.texts.append(text)
            budget.read_names.append(name)


def _download_row(session, grid, index: int, folder: Path, name: str) -> Optional[Path]:
    folder.mkdir(parents=True, exist_ok=True)
    watch = gos._watch_dirs(folder)
    before = {item: gos._snapshot_files(item) for item in watch}
    before[folder] = gos._snapshot_files(folder)
    if not gos._export_or_open(session, grid, index, folder, safe_tag(name), index + 1, name):
        return None
    saved = _wait_for_requested_file(before, folder, name, index + 1, timeout_s=20.0)
    if saved is None:
        return None
    target = _destination(folder, name, index)
    if saved.resolve() != target.resolve():
        try:
            shutil.move(str(saved), str(target))
        except OSError:
            return saved if _inside(saved, folder) and saved.is_file() else None
    return target if target.is_file() else None


def _wait_for_requested_file(
    before_by_folder: dict,
    folder: Path,
    name: str,
    seq: int,
    timeout_s: float = 20.0,
) -> Optional[Path]:
    """Return the exported report. Leave any other new file where it is."""
    deadline = time.monotonic() + timeout_s
    while time.monotonic() < deadline:
        for watched, before in before_by_folder.items():
            try:
                for path in watched.iterdir():
                    if not path.is_file() or path.name.startswith("~$"):
                        continue
                    if path.suffix.lower() in _SKIP_DOWNLOAD_SUFFIXES:
                        continue
                    previous = before.get(path.name)
                    try:
                        mtime = path.stat().st_mtime
                    except OSError:
                        continue
                    if previous is not None and mtime <= previous + 0.5:
                        continue
                    if not gos._file_stable(path):
                        continue
                    if _is_requested_export(path, folder, name, seq):
                        return path
            except OSError:
                continue
        time.sleep(0.4)
    return None


def _is_requested_export(path: Path, folder: Path, name: str, seq: int) -> bool:
    """Accept only the requested PDF, by folder placement or expected name."""
    expected_prefix = f"{safe_tag(name)}({seq})".casefold()
    lowered = path.name.casefold()
    if lowered.startswith(expected_prefix):
        return True
    if path.suffix.lower() != ".pdf":
        return False
    return lowered in {name.casefold(), _safe_filename(name).casefold()}


def _destination(folder: Path, name: str, index: int) -> Path:
    base = _safe_filename(name)
    stem = Path(base).stem or "report"
    suffix = Path(base).suffix or ".pdf"
    candidate = folder / f"{stem}{suffix}"
    if not candidate.exists():
        return candidate
    serial = index + 1
    while True:
        candidate = folder / f"{stem}_{serial}{suffix}"
        if not candidate.exists():
            return candidate
        serial += 1


def _attachment_identity(grid, index: int, name: str, source: str) -> str:
    for column in _ATTACHMENT_ID_COLUMNS:
        value = gos._cell_text(grid, index, column)
        if value:
            return f"{source}|{value}"
    return f"{source}|row{index}|{name.casefold()}"


def _inside(path: Path, folder: Path) -> bool:
    try:
        path.resolve().relative_to(folder.resolve())
    except (OSError, ValueError):
        return False
    return True


def _write_index(path: Path, current: Dict[str, Dict[str, str]]) -> None:
    staged = path.with_name(f".{path.name}.{os.getpid()}.tmp")
    staged.write_text(
        json.dumps({"tags": current}, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    os.replace(staged, path)


def _report_excerpt(text: str) -> str:
    modelled = iw22_scenario.summarize_text(text)
    if modelled:
        return _clip(modelled, EXCERPT_LIMIT)
    sentences = re.split(r"(?<=[.!?])\s+", " ".join(text.split()))
    picked = [sentence for sentence in sentences if _FINDING_HINT.search(sentence)]
    if not picked:
        picked = sentences[:2]
    return _clip(" ".join(picked), EXCERPT_LIMIT)


def _unique(values: Iterable[object]) -> List[str]:
    found: List[str] = []
    seen = set()
    for value in values:
        text = " ".join(str(value or "").split())
        key = text.casefold()
        if not text or key in seen:
            continue
        seen.add(key)
        found.append(text)
    return found


def _clip(text: str, limit: int) -> str:
    text = " ".join(text.split())
    if len(text) <= limit:
        return text
    cut = text[: limit - 1]
    space = cut.rfind(" ")
    if space > limit // 2:
        cut = cut[:space]
    return cut.rstrip(" ,;.") + "…"


def _safe_filename(name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", name).strip("._")
    return cleaned or "report.pdf"


def _tag_key(tag: str) -> str:
    return tag.strip().strip("*").upper()
