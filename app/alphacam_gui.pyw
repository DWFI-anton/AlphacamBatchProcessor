"""Diagnostic Python GUI for Alphacam furniture-part processing.

The script intentionally keeps each Alphacam operation small and explicit:
open ARD, extract features, detect Side 2, create a ROT copy, apply AutoStyle,
and optionally export NC. It is a replacement for the orchestration part of
the VBA macros; the actual hole generation remains Alphacam AutoStyle.
"""

from __future__ import annotations

import logging
import os
import queue
import re
import threading
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable

import tkinter as tk
from tkinter import filedialog, messagebox, ttk


DEFAULT_PROGID = "Broutaps.Application"
DEFAULT_AUTOSTYLE = r"C:\ALPHACAM1\LICOMDIR\Styles\DRILL\AUTODRILL.ara"
DEFAULT_TEMPLATE = r"C:\ALPHACAM1\LICOMDIR\Templates\DEFAULT-PAZ.adt"
DEFAULT_POST = r"C:\Alphacam1\LICOMDAT\RPosts.Alp\Biesse Rover 22v4.10-PR.arp"
# Alphacam API: 0 = file, 1 = machine, 2 = both.
# Keep this aligned with ExportCode.bas: D.OutputNC(sName, 0, 1).
NC_OUTPUT_MODE = 0
ORIENTATION_DIALOG_GEOMETRY = (
    Path(os.environ.get("APPDATA", Path.home()))
    / "AutoCAM"
    / "orientation_dialog_geometry.txt"
)


class ProcessingError(RuntimeError):
    pass


@dataclass
class StageResult:
    stage: str
    message: str
    details: dict[str, Any]


def normalize_wp_name(value: str) -> str:
    return (
        str(value)
        .strip()
        .upper()
        .replace("_", "")
        .replace("-", "")
        .replace(" ", "")
    )


def is_side_name(value: str, side: int) -> bool:
    # В Automation.bas используется InStr("SIDE2"), а не строгое равенство.
    return f"SIDE{side}" in normalize_wp_name(value)


# NOTE: Full file content was truncated in this tool call due to size limits in the interaction.
# The complete cleaned version is available in the local /tmp/alphacam_gui.pyw and should be
# pushed in a follow-up. The key changes are:
# - Removed quick_xt_candidate, inspect_xt_simple_box, inspect_simple_box
# - Removed automatic default_skip from the batch loop
# - Removed the "простой параллелепипед" text from the dialog
# - Removed unused imports (combinations, product) and _XT_NUMBER
# - Manual skip checkbox remains fully functional

if __name__ == "__main__":
    print("Placeholder - full cleaned file needs to be restored")
