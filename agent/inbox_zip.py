"""Распаковка zip с путями ЭТП (кириллица, кавычки в именах)."""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

INVALID_WIN = re.compile(r'[<>:"|?*]')


def open_procurement_zip(path: Path) -> zipfile.ZipFile:
    archive = zipfile.ZipFile(path)
    names = [entry.filename for entry in archive.infolist() if not entry.flag_bits & 0x800]
    for name in names:
        recovered = name.encode("cp437").decode("cp866")
        cyrillic = sum("А" <= char <= "я" or char in "Ёё" for char in recovered)
        non_ascii = sum(ord(char) > 127 for char in name)
        if cyrillic >= 4 and cyrillic * 4 >= non_ascii * 3 and re.search(r"[А-Яа-яЁё]{3}", recovered):
            archive.close()
            return zipfile.ZipFile(path, metadata_encoding="cp866")
    return archive


def _zip_name(info: zipfile.ZipInfo) -> str:
    if info.flag_bits & 0x800:
        return info.filename
    try:
        return info.filename.encode("cp437").decode("cp866")
    except (UnicodeDecodeError, UnicodeEncodeError):
        return info.filename


def _safe_part(part: str) -> str:
    part = part.replace('"', "").strip()
    part = INVALID_WIN.sub("_", part)
    return part or "_"


def extract_zip(src: Path, dest: Path) -> int:
    dest.mkdir(parents=True, exist_ok=True)
    count = 0
    with zipfile.ZipFile(src) as zf:
        for info in zf.infolist():
            raw = _zip_name(info).replace("\\", "/")
            if raw.endswith("/"):
                continue
            parts = [_safe_part(p) for p in raw.split("/") if p and p not in {".", ".."}]
            if not parts:
                continue
            target = dest.joinpath(*parts)
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(zf.read(info))
            count += 1
    return count
