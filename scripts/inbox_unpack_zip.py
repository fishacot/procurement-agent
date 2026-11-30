"""Распаковка zip с путями ЭТП (кириллица, кавычки в именах) в inbox."""
from __future__ import annotations

import sys
from pathlib import Path

from agent.inbox_zip import extract_zip


def main() -> int:
    if len(sys.argv) != 3:
        print("Usage: inbox_unpack_zip.py <zip> <dest_dir>")
        return 2
    n = extract_zip(Path(sys.argv[1]), Path(sys.argv[2]))
    print(f"OK: {n} files -> {sys.argv[2]}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
