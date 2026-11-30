#!/usr/bin/env python3
"""Top-level launcher for Dr. Farooq Hussain Shah — Digital Research Archive & Book Reader Studio."""

from pathlib import Path
import sys

# Ensure `src/` is on sys.path when running directly from a source checkout
_SRC_DIR = Path(__file__).resolve().parent / "src"
if _SRC_DIR.is_dir() and str(_SRC_DIR) not in sys.path:
    sys.path.insert(0, str(_SRC_DIR))

from dr_farooq_research_studio.app import main

if __name__ == "__main__":
    main()
