"""Which SAP interfaces this machine can actually use.

The harvest commands stay on SAP GUI Scripting. That is a desktop session, not a
headless interface: SAP Logon has to be running on an interactive Windows
desktop, and the script drives the transaction screens.

pyrfc and the NetWeaver RFC SDK are checked because they would be the supported
programmatic alternative. The RFC controls shipped with SAP GUI
(``SAP.Functions``) load, but on an SNC single-sign-on landscape their silent
logon does not complete without a dialog, and no remote function module in this
project reproduces a saved variant, an ALV export, or a GOS download.
"""

from __future__ import annotations

import importlib.util
import os
from pathlib import Path
from typing import Dict, Mapping, Tuple

# Command, transaction. These are the operations that open SAP.
GUI_HARVESTS: Tuple[Tuple[str, str], ...] = (
    ("run", "IW29"),
    ("iw38", "IW39"),
    ("ip10", "IP10"),
    ("ip10-middle", "IP10"),
    ("ip10-called", "IP10 and IW38"),
    ("ip10-wo", "IP10"),
    ("ip10-internal", "IP02"),
    ("ip02", "IP02"),
    ("ih06", "IH06"),
    ("ih06-report", "IH06, IP02, and IW33"),
    ("iw22-attachments", "IW22"),
    ("inspect", "the configured transaction"),
)

_SDK_CANDIDATES = (
    Path(r"C:\nwrfcsdk\lib\sapnwrfc.dll"),
    Path(r"C:\Program Files\SAP\nwrfcsdk\lib\sapnwrfc.dll"),
    Path(r"C:\Program Files (x86)\SAP\nwrfcsdk\lib\sapnwrfc.dll"),
)


def probe() -> Dict[str, bool]:
    """Look for headless SAP libraries. Does not log on and does not open a transaction."""
    return {
        "pyrfc": importlib.util.find_spec("pyrfc") is not None,
        "nwrfc_sdk": _nwrfc_sdk_present(),
        "rfc_com": _rfc_com_loads(),
    }


def headless_detail(found: Mapping[str, bool]) -> str:
    gaps = []
    if not found.get("pyrfc"):
        gaps.append("pyrfc is not installed")
    if not found.get("nwrfc_sdk"):
        gaps.append("the NetWeaver RFC SDK is not installed")
    if found.get("rfc_com"):
        gaps.append(
            "the SAP GUI RFC controls load, but silent logon on this SNC "
            "single-sign-on system does not finish without a dialog"
        )
    else:
        gaps.append("the SAP GUI RFC controls are not available")
    commands = ", ".join(f"{command} ({transaction})" for command, transaction in GUI_HARVESTS)
    return (
        "; ".join(gaps)
        + ". No remote function module here reproduces those variant, ALV, or "
        "GOS extracts, so "
        + commands
        + " stay on SAP GUI Scripting and need an interactive desktop."
    )


def _nwrfc_sdk_present() -> bool:
    home = os.environ.get("SAPNWRFC_HOME", "").strip()
    if home and Path(home).exists():
        return True
    return any(path.is_file() for path in _SDK_CANDIDATES)


def _rfc_com_loads() -> bool:
    try:
        import win32com.client  # noqa: PLC0415 - optional, Windows only
    except ImportError:
        return False
    try:
        win32com.client.Dispatch("SAP.Functions")
    except Exception:
        return False
    return True
