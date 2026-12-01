"""Where the app reads bundled files and writes user data (source run vs PyInstaller exe)."""

import sys
from pathlib import Path

FROZEN = bool(getattr(sys, "frozen", False))

# User data (session, uploads, outputs, logs) lives next to the .exe so it survives updates
# and is not lost in PyInstaller's temp folder.
DATA_DIR = Path(sys.executable).resolve().parent if FROZEN else Path(__file__).resolve().parent

# Read-only bundled resources (web_ui). Inside the exe they are unpacked to sys._MEIPASS.
BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", DATA_DIR)) if FROZEN else DATA_DIR
