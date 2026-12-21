"""Deterministic inspection-finding summaries for ih06-report.

Each tag keeps one cache record and one folder of the latest report files.
A new harvest replaces that tag's cache. It does not append history.

The summary engine is rule-based. A later LLM can fill the same summary
field; this module does not call one.
"""

from __future__ import annotations

import json
import re
import shutil
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence

from . import iw22_attachments as gos
from . import iw22_scenario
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


def tag_folder(cache_root: Path, tag: str) -> Path:
    return cache_root / safe_tag(tag)


def reset_tag_cache(cache_root: Path, tag: str) -> Path:
    """Replace this tag's report folder. Other tags stay as they are."""
    folder = tag_folder(cache_root, tag)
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
    current = read_cache(cache_root)
    for item in summaries:
        current[_tag_key(item.tag)] = item.as_json()
    path = cache_root / "index.json"
    path.write_text(
        json.dumps({"tags": current}, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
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
    reports = _unique(
        name
        for row in rows
        for name in str(getattr(row, "attachments", "") or "").split(";")
    )
    reports = _unique([*reports, *report_names])
    details = _unique(getattr(row, "detail", "") for row in rows)

    parts: List[str] = []
    bare = tag.strip().strip("*")
    if orders or descriptions or reports or report_texts:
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
    if reports and not report_texts:
        parts.append("Reports listed: " + "; ".join(reports) + ".")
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
        reports_read="; ".join(reports),
        engine=ENGINE,
        updated=datetime.now().replace(microsecond=0).isoformat(sep=" "),
        detail="; ".join(details),
    )


def collect_open_reports(session, folder: Path, budget: ReportBudget) -> None:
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
        if name in budget.names:
            continue
        saved = _download_row(session, grid, index, folder, name)
        grid = gos._ensure_attachment_grid(session, grid)
        if saved is None:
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
        budget.files += 1
        budget.bytes += size
        budget.names.append(name)
        text = iw22_scenario.extract_pdf_text(saved, max_pages=6)
        if text:
            budget.texts.append(text)


def _download_row(session, grid, index: int, folder: Path, name: str) -> Optional[Path]:
    folder.mkdir(parents=True, exist_ok=True)
    watch = gos._watch_dirs(folder)
    before = {item: gos._snapshot_files(item) for item in watch}
    before[folder] = gos._snapshot_files(folder)
    if not gos._export_or_open(session, grid, index, folder, safe_tag(name), index + 1, name):
        return None
    saved = gos._wait_for_new_file_any(before, timeout_s=20.0)
    if saved is None:
        return None
    target = folder / _safe_filename(name)
    if saved.resolve() != target.resolve():
        if target.exists():
            target.unlink()
        try:
            shutil.move(str(saved), str(target))
        except OSError:
            return saved if saved.is_file() else None
    return target if target.is_file() else None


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
