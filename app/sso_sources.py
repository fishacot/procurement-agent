from __future__ import annotations

import os
import re
import stat
from pathlib import Path

from agent.storage import InputError, normalize_procedure


def _plain_directory(path):
    return path.resolve(strict=True) == path and path.is_dir()


def _reject_path_error(error):
    raise error


def assigned_sources(data_path, owner, raw_procedure):
    """Resolve provisioned sources. The request never chooses a server path."""
    procedure = normalize_procedure(raw_procedure)
    if not re.fullmatch(r"[a-f0-9]{64}", owner):
        raise InputError("Процедура недоступна.")
    base = data_path / "staged" / owner / procedure
    roots = (base / "docs", base / "bids")
    try:
        for root in roots:
            if not _plain_directory(root):
                raise ValueError()
            for directory, dirs, files in os.walk(root, followlinks=False, onerror=_reject_path_error):
                for name in dirs + files:
                    item = Path(directory) / name
                    info = item.lstat()
                    if item.resolve(strict=True) != item or not (stat.S_ISDIR(info.st_mode) or (
                        stat.S_ISREG(info.st_mode) and info.st_nlink == 1
                    )):
                        raise ValueError()
    except (OSError, RuntimeError, ValueError):
        raise InputError("Процедура недоступна или её папки не подготовлены.") from None
    return procedure, *(str(root) for root in roots)
