"""Canonical data-file locations, with fallbacks for older flat layouts."""

from __future__ import annotations

from pathlib import Path

from .config import PROJECT_ROOT

DATA = PROJECT_ROOT / "data"

IW22_CLEANUP_LIST = DATA / "iw22" / "cleanup_notifications.txt"
IW22_CLEANUP_LIST_LEGACY = DATA / "iw22_cleanup_notifications.txt"
IW22_CLEANUP_CORRECTIONS = DATA / "iw22" / "cleanup_corrections.csv"
IW22_PRIORITY_LIST = DATA / "iw22" / "priority_codes.csv"
IW22_PRIORITY_LIST_LEGACY = DATA / "iw22_priority_codes.csv"
ITEM_CLASS_CORRECTIONS = DATA / "item_class" / "corrections.csv"
ITEM_CLASS_CORRECTIONS_LEGACY = DATA / "item_class_corrections.csv"


def first_existing(*candidates: Path) -> Path:
    """Return the first existing file, else the preferred (first) path."""
    if not candidates:
        raise ValueError("first_existing() needs at least one path")
    for path in candidates:
        if path.is_file():
            return path
    return candidates[0]
