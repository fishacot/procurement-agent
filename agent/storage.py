from __future__ import annotations

import os
import re
import shutil
import stat
import time
import zipfile
from pathlib import Path

from agent.archives import extract_with_7z
from agent.inbox_zip import open_procurement_zip
from app.config import DATA_ROOT as APP_DATA_ROOT

try:
    import rarfile
except ImportError:
    rarfile = None  # type: ignore[misc, assignment]


PROC_RE = re.compile(r"^COM\d{11,13}$", re.IGNORECASE)
URL_RE = re.compile(r"^[a-zA-Z][a-zA-Z0-9+.-]*://")

MAX_FILES = 8000
MAX_BYTES = 2 * 1024 * 1024 * 1024
MAX_ZIP_FILES = 4000
MAX_ZIP_BYTES = 1024 * 1024 * 1024

ROOT = Path(__file__).resolve().parent.parent
DATA_ROOT = APP_DATA_ROOT / "proc"


class InputError(Exception):
    """Ошибка в пути или номере, которую можно показать на форме."""


def normalize_procedure(value: str) -> str:
    text = (value or "").strip().upper().replace(" ", "")
    if not PROC_RE.fullmatch(text):
        raise InputError(
            "Номер процедуры указывается в формате COM и 11–13 цифр, например COM12345678901."
        )
    return text


def local_directory(value: str, label: str) -> Path:
    raw = (value or "").strip().strip('"').strip("'")
    if not raw:
        raise InputError(f"Укажите путь: {label}.")
    if URL_RE.match(raw) or raw.lower().startswith("www."):
        raise InputError(
            f"{label}: нужен локальный путь к папке на этом компьютере. "
            "Адрес площадки агент не открывает."
        )
    path = Path(raw).expanduser()
    if not path.exists():
        raise InputError(f"{label}: папка не найдена: {path}")
    if not path.is_dir():
        raise InputError(f"{label}: это не папка: {path}")
    return path.resolve()


def _looks_like_agent_project(path: Path) -> bool:
    return (path / "agent").is_dir() and (path / "run.py").is_file()


def ensure_distinct(docs: Path, bids: Path) -> None:
    if docs == bids:
        raise InputError("Папка документации и папка заявок должны быть разными.")
    if docs in bids.parents or bids in docs.parents:
        raise InputError("Одна из папок лежит внутри другой. Укажите две отдельные папки.")
    data = DATA_ROOT.resolve()
    for path in (docs, bids):
        if path == data or data in path.parents or path in data.parents:
            raise InputError("Нельзя указывать внутреннее хранилище агента как исходную папку.")
        if _looks_like_agent_project(path):
            raise InputError(
                f"Похоже, указана папка проекта агента ({path.name}), а не материалы закупки."
            )


def procedure_dir(procedure: str) -> Path:
    name = normalize_procedure(procedure)
    target = (DATA_ROOT / name).resolve()
    if DATA_ROOT.resolve() not in target.parents:
        raise InputError("Некорректный номер процедуры.")
    return target


def _quarantine_dir(path: Path) -> None:
    """Быстро освобождает слот docs/bids: переименовывает старую папку, не удаляя дерево."""
    if not path.exists():
        return
    stamp = time.strftime("%Y%m%d_%H%M%S")
    backup = path.with_name(f"_{path.name}_bak_{stamp}")
    counter = 0
    while backup.exists():
        counter += 1
        backup = path.with_name(f"_{path.name}_bak_{stamp}_{counter}")
    path.rename(backup)


def _remove_tree(path: Path) -> None:
    if not path.exists():
        return

    def _onerror(func, target: str, exc_info) -> None:
        del exc_info
        if not os.access(target, os.W_OK):
            os.chmod(target, stat.S_IWUSR)
            func(target)
            return
        raise

    shutil.rmtree(path, onerror=_onerror)


def prepare_procedure(procedure: str) -> dict[str, Path]:
    root = procedure_dir(procedure)
    paths = {
        "root": root,
        "docs": root / "docs",
        "bids": root / "bids",
        "output": root / "output",
        "log": root / "log",
    }
    for key in ("docs", "bids"):
        _quarantine_dir(paths[key])
    for path in paths.values():
        path.mkdir(parents=True, exist_ok=True)
    return paths


def _measure(src: Path) -> tuple[int, int]:
    files = 0
    total = 0
    for dirpath, dirnames, filenames in os.walk(src):
        dirnames[:] = [name for name in dirnames if name not in {".git", "__pycache__"}]
        for name in filenames:
            if name.startswith("~$") or name in {"Thumbs.db", "desktop.ini", ".DS_Store"}:
                continue
            files += 1
            total += (Path(dirpath) / name).stat().st_size
            if files > MAX_FILES or total > MAX_BYTES:
                return files, total
    return files, total


def copy_folder(src: Path, dst: Path) -> tuple[int, int]:
    files, total = _measure(src)
    if files == 0:
        raise InputError(f"В папке нет файлов: {src}")
    if files > MAX_FILES:
        raise InputError(f"В папке слишком много файлов (больше {MAX_FILES}): {src}")
    if total > MAX_BYTES:
        raise InputError(f"Папка больше 2 ГБ, агент её не копирует: {src}")
    if dst.exists():
        shutil.rmtree(dst)

    def _ignore(_directory: str, names: list[str]) -> set[str]:
        skipped = set()
        for name in names:
            if name.startswith("~$") or name in {"Thumbs.db", "desktop.ini", ".DS_Store"}:
                skipped.add(name)
        return skipped

    shutil.copytree(src, dst, ignore=_ignore, dirs_exist_ok=False)
    return files, total


def unpack_archives(root: Path) -> list[str]:
    notes: list[str] = []
    unpacked_root = root / "_unpacked"
    for path in list(root.rglob("*")):
        if not path.is_file():
            continue
        if path.suffix.lower() == ".7z" and "_unpacked" not in path.parts:
            dest = path.parent / "_unpacked" / path.stem
            try:
                extract_with_7z(path, dest)
                notes.append(f"Распакован 7z {path.name}")
            except Exception as exc:  # noqa: BLE001
                notes.append(f"Архив 7z {path.name} не распакован: {exc}")
            continue
        if path.suffix.lower() == ".rar":
            if rarfile is None:
                notes.append(f"Архив RAR не распакован (нет модуля rarfile): {path.name}")
                continue
            dest = path.parent / "_unpacked" / path.stem
            dest.mkdir(parents=True, exist_ok=True)
            try:
                _extract_rar(path, dest)
                notes.append(f"Распакован RAR {path.name}")
            except Exception as exc:
                notes.append(
                    f"Архив RAR {path.name} не распакован: {exc} "
                    "(нужен UnRAR/WinRAR в PATH для полной распаковки)"
                )
            continue
        if path.suffix.lower() != ".zip":
            continue
        if "_unpacked" in path.parts:
            continue
        dest = path.parent / "_unpacked" / path.stem
        dest.mkdir(parents=True, exist_ok=True)
        try:
            _extract_zip(path, dest)
            notes.append(f"Распакован архив {path.name}")
        except (zipfile.BadZipFile, OSError, InputError) as exc:
            notes.append(f"Архив {path.name} не распакован: {exc}")
    return notes


def _extract_rar(path: Path, dest: Path) -> None:
    if rarfile is None:
        raise InputError("rarfile не установлен")
    with rarfile.RarFile(path) as archive:
        infos = [info for info in archive.infolist() if not info.isdir()]
        if len(infos) > MAX_ZIP_FILES:
            raise InputError("слишком много файлов в архиве")
        total = 0
        for info in infos:
            total += info.file_size
            if total > MAX_ZIP_BYTES:
                raise InputError("архив слишком большой")
            target = (dest / info.filename).resolve()
            if dest.resolve() not in target.parents and target != dest.resolve():
                raise InputError("небезопасный путь внутри архива")
        archive.extractall(dest)


def _extract_zip(path: Path, dest: Path) -> None:
    with open_procurement_zip(path) as archive:
        infos = [info for info in archive.infolist() if not info.is_dir()]
        if len(infos) > MAX_ZIP_FILES:
            raise InputError("слишком много файлов в архиве")
        total = 0
        for info in infos:
            total += info.file_size
            if total > MAX_ZIP_BYTES:
                raise InputError("архив слишком большой")
            target = (dest / info.filename).resolve()
            if dest.resolve() not in target.parents and target != dest.resolve():
                raise InputError("небезопасный путь внутри архива")
        archive.extractall(dest)


def list_procedures() -> list[str]:
    if not DATA_ROOT.exists():
        return []
    names = []
    for path in DATA_ROOT.iterdir():
        if path.is_dir() and PROC_RE.fullmatch(path.name):
            names.append(path.name)
    return sorted(names, reverse=True)
