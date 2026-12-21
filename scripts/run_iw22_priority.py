"""Standalone IW22 VIQMEL-QMCOD priority runner.

Drop this into the project and run without updating cli.py:

  python scripts\\run_iw22_priority.py --dry-run
  python scripts\\run_iw22_priority.py --limit 3
  python scripts\\run_iw22_priority.py
"""

from __future__ import annotations

import argparse
import importlib.util
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
MODULE_FILE = SRC / "iw29_export" / "iw22_priority.py"

if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))


def _load_iw22_priority():
    if not MODULE_FILE.is_file():
        raise SystemExit(
            "Missing file:\n"
            f"  {MODULE_FILE}\n\n"
            "Copy iw22_priority.py into:\n"
            f"  {MODULE_FILE}\n"
            "then run this command again."
        )
    try:
        from iw29_export import iw22_priority as mod

        return mod
    except ImportError:
        pass

    spec = importlib.util.spec_from_file_location(
        "iw29_export.iw22_priority", MODULE_FILE
    )
    if spec is None or spec.loader is None:
        raise SystemExit(f"Could not load {MODULE_FILE}")
    mod = importlib.util.module_from_spec(spec)
    sys.modules["iw29_export.iw22_priority"] = mod
    spec.loader.exec_module(mod)
    return mod


iw22_priority = _load_iw22_priority()

from iw29_export.config import Config  # noqa: E402
from iw29_export.errors import Iw29Error  # noqa: E402
from iw29_export import logging_setup  # noqa: E402


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="IW22 priority: set VIQMEL-QMCOD from Notification + 000N list."
    )
    parser.add_argument(
        "-c",
        "--config",
        type=Path,
        default=ROOT / "config.toml",
        help="path to config.toml",
    )
    parser.add_argument(
        "--list",
        type=Path,
        dest="list_path",
        default=None,
        help="priority .csv/.xlsx (default: data/iw22_priority_codes.csv)",
    )
    parser.add_argument("--out", type=Path, default=None, help="audit CSV path or folder")
    parser.add_argument("--dry-run", action="store_true", help="preview without saving")
    parser.add_argument("--mock", action="store_true", help="generated data, never touch SAP")
    parser.add_argument("--limit", type=int, default=0, help="stop after N notifications (0=all)")
    parser.add_argument("--sheet", default="", help="worksheet name for .xlsx lists")
    parser.add_argument("-q", "--quiet", action="store_true", help="no console summary")
    parser.add_argument(
        "--log-level",
        choices=("DEBUG", "INFO", "WARNING", "ERROR"),
        default=None,
    )
    args = parser.parse_args(argv)

    try:
        config = Config.load(args.config)
    except Iw29Error as exc:
        print(f"Configuration problem: {exc}", file=sys.stderr)
        return getattr(exc, "exit_code", 2)

    if args.mock:
        from dataclasses import replace

        config = replace(config, runtime=replace(config.runtime, mock=True))
    if args.log_level:
        from dataclasses import replace

        config = replace(config, runtime=replace(config.runtime, log_level=args.log_level))

    logging_setup.configure(
        config.log_folder, config.runtime.log_level, console=not args.quiet
    )

    list_path = args.list_path or iw22_priority.DEFAULT_LIST
    out_path = iw22_priority.resolve_output_path(config, args.out)

    try:
        rows = iw22_priority.run(
            config,
            list_path,
            out_path,
            dry_run=args.dry_run,
            limit=args.limit,
            sheet=args.sheet,
        )
    except Iw29Error as exc:
        print(f"IW22 priority failed: {exc}", file=sys.stderr)
        return getattr(exc, "exit_code", 7)
    except KeyboardInterrupt:
        print("Interrupted.", file=sys.stderr)
        return 130

    counts = {
        "updated": sum(1 for row in rows if row.status == "updated"),
        "unchanged": sum(1 for row in rows if row.status == "unchanged"),
        "dry-run": sum(1 for row in rows if row.status == "dry-run"),
        "skipped": sum(1 for row in rows if row.status == "skipped"),
        "failed": sum(1 for row in rows if row.status == "failed"),
    }
    if not args.quiet:
        print(
            f"IW22 priority: {counts['updated']} updated, {counts['unchanged']} unchanged, "
            f"{counts['dry-run']} dry-run, {counts['skipped']} skipped, "
            f"{counts['failed']} failed -> {out_path}"
        )
        for row in rows:
            detail = f" ({row.detail})" if row.detail else ""
            sap_msg = f" [{row.sap_status}]" if row.sap_status else ""
            print(
                f"  [{row.status}] {row.notification}: "
                f"{row.previous_code!r} -> {row.new_code!r}"
                f"{sap_msg} ({row.seconds}s){detail}"
            )
    return 1 if counts["failed"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
