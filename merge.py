#!/usr/bin/env python3
"""Executable entry point: python merge.py --input DIR --output result.xlsx."""

from excel_merger.cli import main


if __name__ == "__main__":
    raise SystemExit(main())
