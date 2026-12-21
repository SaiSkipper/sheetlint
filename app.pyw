"""Double-click to open the sheetlint window (or drop a workbook onto this file)."""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))

from sheetlint.app import main  # noqa: E402

main()
