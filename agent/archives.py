"""Работа с архивами ЭТП: просмотр без распаковки, классификация, вложенные 7z/rar/zip."""
from __future__ import annotations

import re
import shutil
import subprocess
import zipfile
from pathlib import Path

from agent.inbox_zip import _safe_part, _zip_name, extract_zip

PARTICIPANT_RE = re.compile(r"^участник[\s_]*(\d+)", re.IGNORECASE)
DOCS_NAME_RE = re.compile(
    r"документаци|приложени|тех[_\s]*задани|\bтз\b|блок[-_\s]*фактор|договор|форма[_\s]*кп|формы[_\s]*к|переторжк",
    re.IGNORECASE,
)
NESTED_EXT = {".7z", ".rar", ".zip"}
SEVEN_ZIP_CANDIDATES = (
    r"C:\Program Files\7-Zip\7z.exe",
    r"C:\Program Files (x86)\7-Zip\7z.exe",
)
UNPACKED_DIR = "_unpacked"
NESTED_TIMEOUT_SEC = 120


def find_7z() -> str | None:
    for name in ("7z", "7z.exe", "7za"):
        found = shutil.which(name)
        if found:
            return found
    for candidate in SEVEN_ZIP_CANDIDATES:
        if Path(candidate).is_file():
            return candidate
    return None


def list_zip(path: Path) -> list[dict]:
    """Список файлов zip без распаковки (с починкой кириллицы cp866)."""
    entries: list[dict] = []
    with zipfile.ZipFile(path) as zf:
        for info in zf.infolist():
            name = _zip_name(info).replace("\\", "/")
            if name.endswith("/"):
                continue
            entries.append({"path": name, "size": info.file_size})
    return entries


def classify_entries(entries: list[dict]) -> dict:
    """Определить, что за архив: заявки участников или закупочная документация."""
    participants: dict[str, int] = {}
    docs_like: list[str] = []
    nested: list[str] = []
    for entry in entries:
        parts = [p for p in entry["path"].split("/") if p]
        for part in parts[:-1]:
            match = PARTICIPANT_RE.match(part)
            if match:
                participants[part] = int(match.group(1))
                break
        else:
            if parts and DOCS_NAME_RE.search(parts[-1]):
                docs_like.append(parts[-1])
        if parts and Path(parts[-1]).suffix.lower() in NESTED_EXT:
            nested.append(entry["path"])
    if participants and not docs_like:
        kind = "bids"
    elif participants and docs_like:
        kind = "mixed"
    elif docs_like:
        kind = "docs"
    else:
        kind = "unknown"
    return {
        "kind": kind,
        "participant_folders": sorted(participants),
        "participant_numbers": sorted(set(participants.values())),
        "docs_like_files": docs_like[:20],
        "nested_archives": nested,
    }


def extract_with_7z(path: Path, dest: Path) -> None:
    exe = find_7z()
    if exe is None:
        raise RuntimeError("7-Zip не найден (нужен для .7z/.rar)")
    dest.mkdir(parents=True, exist_ok=True)
    proc = subprocess.run(
        [exe, "x", "-y", f"-o{dest}", str(path)],
        capture_output=True,
        timeout=NESTED_TIMEOUT_SEC,
        check=False,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"7-Zip код {proc.returncode}")


def extract_nested(root: Path, max_rounds: int = 3) -> list[dict]:
    """Распаковать вложенные .7z/.rar/.zip рядом с ними в _unpacked/<имя>. Возвращает отчёт по каждому."""
    report: list[dict] = []
    done: set[Path] = set()
    for _ in range(max_rounds):
        pending = [
            p
            for p in root.rglob("*")
            if p.is_file()
            and p.suffix.lower() in NESTED_EXT
            and UNPACKED_DIR not in p.parts
            and p not in done
        ] + [
            p
            for p in root.rglob(f"{UNPACKED_DIR}/**/*")
            if p.is_file() and p.suffix.lower() in NESTED_EXT and p not in done
        ]
        if not pending:
            break
        for path in pending:
            done.add(path)
            dest = path.parent / UNPACKED_DIR / _safe_part(path.stem)
            item = {"archive": path.name, "dest": str(dest), "ok": False, "files": 0, "error": None}
            try:
                if path.suffix.lower() == ".zip":
                    item["files"] = extract_zip(path, dest)
                else:
                    extract_with_7z(path, dest)
                    item["files"] = sum(1 for f in dest.rglob("*") if f.is_file())
                item["ok"] = True
            except Exception as exc:  # noqa: BLE001 — отчёт агенту, не падаем
                item["error"] = f"{type(exc).__name__}: {exc}"
            report.append(item)
    return report


def reset_dir(dest: Path) -> None:
    """Очистить папку назначения: повторная распаковка не должна смешивать содержимое."""
    if dest.exists():
        shutil.rmtree(dest)
    dest.mkdir(parents=True, exist_ok=True)
