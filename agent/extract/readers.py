from __future__ import annotations

import json
import os
import re
import subprocess
from tempfile import TemporaryDirectory
from functools import lru_cache
from pathlib import Path

from agent.analyze.participants import ParsedFile, read_csv_table


MAX_FILE_BYTES = 80 * 1024 * 1024
MAX_TEXT = 200_000
MAX_PDF_PAGES = 40
MAX_OCR_PAGES = 40

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz  # Legacy import name used by older PyMuPDF releases.
    except ImportError:
        fitz = None

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    import pytesseract
    from PIL import Image
except ImportError:
    pytesseract = None
    Image = None

try:
    import docx
except ImportError:
    docx = None

try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    import xlrd
except ImportError:
    xlrd = None


TEXT_EXT = {".txt", ".md", ".csv", ".json", ".xml", ".html", ".htm", ".rtf"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}
SKIP_EXT = {".sig", ".p7s", ".sgn", ".sign", ".exe", ".dll", ".zip", ".rar", ".7z"}


def read_tree(root: Path) -> list[ParsedFile]:
    parsed: list[ParsedFile] = []
    if not root.exists():
        return parsed
    for path in sorted(root.rglob("*")):
        if not path.is_file():
            continue
        if path.name.startswith("~$"):
            continue
        if path.suffix.lower() in SKIP_EXT:
            continue
        try:
            size = path.stat().st_size
        except OSError:
            continue
        rel = str(path.relative_to(root))
        if size > MAX_FILE_BYTES:
            parsed.append(ParsedFile(path, rel, "", warnings=[f"{path.name}: файл больше 80 МБ, текст не читался"]))
            continue
        try:
            parsed.append(_read_one(path, rel))
        except Exception as exc:  # один битый файл не останавливает разбор
            parsed.append(ParsedFile(path, rel, "", warnings=[f"{path.name}: не прочитан ({exc})"]))
    return parsed


def document_text(path: Path) -> tuple[str, list[str]]:
    """Текст документа и предупреждения. У PDF без таблиц в текстовом слое таблицы добираются отдельно."""
    parsed = _read_one(path, path.name)
    warnings = list(parsed.warnings)
    tables = list(parsed.tables)
    has_pdf_text_layer = bool(parsed.text.split("[OCR, страница ", 1)[0].strip())
    if path.suffix.lower() == ".pdf" and has_pdf_text_layer and not tables and pdfplumber is not None:
        try:
            _, tables, _page_count, _sparse_pages = _pdf_plumber(path)
        except Exception as exc:
            warnings.append(f"{path.name}: таблицы PDF не прочитаны ({exc})")
            tables = []
        if tables:
            warnings.append("Таблицы PDF добавлены отдельно от текстового слоя.")
    lines = [parsed.text]
    if path.suffix.lower() == ".pdf":
        for table in tables[:12]:
            lines.append("Таблица:")
            for row in table[:40]:
                lines.append(" | ".join(cell or "" for cell in row))
    return "\n".join(lines), warnings


def _read_one(path: Path, rel: str) -> ParsedFile:
    ext = path.suffix.lower()
    if ext == ".pdf":
        return _read_pdf(path, rel)
    if ext == ".docx":
        return _read_docx(path, rel)
    if ext == ".xlsx":
        return _read_xlsx(path, rel)
    if ext == ".xls":
        return _read_xls(path, rel)
    if ext == ".csv":
        table = read_csv_table(path)
        text = "\n".join(" | ".join(row) for row in table)
        return ParsedFile(path, rel, text[:MAX_TEXT], tables=[table])
    if ext in IMAGE_EXT:
        return _read_image(path, rel)
    if ext == ".doc":
        return ParsedFile(path, rel, _ole_strings(path.read_bytes())[:MAX_TEXT])
    if ext == ".rtf":
        return ParsedFile(path, rel, _rtf_text(path.read_bytes())[:MAX_TEXT])
    if ext in TEXT_EXT or ext == "":
        return ParsedFile(path, rel, _plain(path)[:MAX_TEXT])
    return ParsedFile(path, rel, "", warnings=[f"{path.name}: формат {ext or 'без расширения'} оставлен как файл без текста"])


def _plain(path: Path) -> str:
    data = path.read_bytes()
    for encoding in ("utf-8-sig", "utf-8", "cp1251", "utf-16"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def _read_pdf(path: Path, rel: str) -> ParsedFile:
    warnings: list[str] = []
    if fitz is not None:
        text, tables, page_count, sparse_pages = _pdf_fitz(path)
    elif pdfplumber is not None:
        text, tables, page_count, sparse_pages = _pdf_plumber(path)
    else:
        return ParsedFile(
            path,
            rel,
            "",
            warnings=["PDF не прочитан: нет ни PyMuPDF, ни pdfplumber"],
        )
    if page_count > MAX_PDF_PAGES:
        warnings.append(f"{path.name}: PDF содержит {page_count} страниц; извлечены только первые {MAX_PDF_PAGES}")
    if sparse_pages:
        pages_for_ocr = [page for page in sparse_pages if page <= MAX_PDF_PAGES][:MAX_OCR_PAGES]
        ocr, ocr_pages = _ocr_pdf(path, pages_for_ocr)
        if ocr:
            text = (text + "\n" + ocr).strip()
        elif not ocr_capability()["pdf_ready"]:
            warnings.append(f"{path.name}: OCR недоступен ({ocr_capability()['reason']})")
        else:
            warnings.append(f"{path.name}: OCR не вернул текст со страниц {', '.join(map(str, pages_for_ocr))}; скан может быть пустым, нечитаемым или Tesseract настроен некорректно")
        missed_ocr_pages = sorted(set(pages_for_ocr) - set(ocr_pages))
        if missed_ocr_pages:
            warnings.append(f"{path.name}: OCR не смог обработать страницы {', '.join(map(str, missed_ocr_pages))}")
        remaining_sparse = [page for page in sparse_pages if page not in pages_for_ocr]
        if remaining_sparse:
            warnings.append(f"{path.name}: OCR не охватил страницы {', '.join(map(str, remaining_sparse))}")
    if len(text) > MAX_TEXT:
        warnings.append(f"{path.name}: текст ограничен первыми {MAX_TEXT} символами")
    return ParsedFile(path, rel, text[:MAX_TEXT], tables=tables, warnings=warnings)


def _pdf_fitz(path: Path) -> tuple[str, list[list[list[str]]], int, list[int]]:
    chunks: list[str] = []
    sparse_pages: list[int] = []
    with fitz.open(path) as document:
        for index, page in enumerate(document):
            if index >= MAX_PDF_PAGES:
                break
            page_text = page.get_text("text") or ""
            chunks.append(page_text)
            if len(page_text.strip()) < 40:
                sparse_pages.append(index + 1)
        page_count = len(document)
    return "\n".join(chunks), [], page_count, sparse_pages


def _pdf_plumber(path: Path) -> tuple[str, list[list[list[str]]], int, list[int]]:
    chunks: list[str] = []
    tables: list[list[list[str]]] = []
    sparse_pages: list[int] = []
    with pdfplumber.open(path) as document:
        for index, page in enumerate(document.pages):
            if index >= MAX_PDF_PAGES:
                break
            page_text = page.extract_text() or ""
            chunks.append(page_text)
            if len(page_text.strip()) < 40:
                sparse_pages.append(index + 1)
            if index < 8:
                for table in page.extract_tables() or []:
                    cleaned = [[(cell or "").strip() for cell in row] for row in table if row]
                    if cleaned:
                        tables.append(cleaned)
        page_count = len(document.pages)
    return "\n".join(chunks), tables, page_count, sparse_pages


def _ocr_pdf(path: Path, page_numbers: list[int]) -> tuple[str, list[int]]:
    if not ocr_capability()["pdf_ready"]:
        return "", []
    if _use_windows_ocr():
        return _ocr_windows_pdf(path, page_numbers)
    parts: list[str] = []
    pages_processed: list[int] = []
    selected = set(page_numbers)
    try:
        with fitz.open(path) as document:
            for index, page in enumerate(document):
                page_number = index + 1
                if page_number not in selected:
                    continue
                pix = page.get_pixmap(matrix=fitz.Matrix(1.6, 1.6), alpha=False)
                image = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                page_text = _ocr_image(image)
                pages_processed.append(page_number)
                if page_text.strip():
                    parts.append(f"[OCR, страница {page_number}]\n{page_text}")
    except Exception:
        return "", pages_processed
    return "\n".join(parts), pages_processed


def _use_windows_ocr() -> bool:
    return os.name == "nt" and os.environ.get("PROCUREMENT_WINDOWS_OCR") == "1"


def _windows_ocr(input_directory: Path | None = None):
    command = [
        "powershell.exe", "-NoProfile", "-NonInteractive",
        "-File", str(Path(__file__).with_name("windows_ocr.ps1")),
    ]
    if input_directory is not None:
        command.extend(["-InputDirectory", str(input_directory)])
    result = subprocess.run(
        command, check=True, capture_output=True, encoding="utf-8",
        timeout=120 if input_directory is not None else 10,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    return json.loads(result.stdout)


def _ocr_windows_pdf(path: Path, page_numbers: list[int]) -> tuple[str, list[int]]:
    try:
        with TemporaryDirectory(prefix="procurement-ocr-") as directory, fitz.open(path) as document:
            root = Path(directory)
            def render(number: int, rotation: int, output: Path) -> None:
                page = document[number - 1]
                scale = min(2.2, 2400 / max(page.rect.width, page.rect.height))
                matrix = fitz.Matrix(scale, scale).prerotate(rotation)
                page.get_pixmap(matrix=matrix, alpha=False).save(output)

            for number in page_numbers:
                render(number, 0, root / f"{number}.png")
            results = _windows_ocr(root)
            retry_pages = [number for number in page_numbers if _ocr_word_count(results.get(str(number), "")) < 7]
            if retry_pages:
                retry_directory = root / "rotated"
                retry_directory.mkdir()
                for number in retry_pages:
                    for rotation in (90, 180, 270):
                        render(number, rotation, retry_directory / f"{number}-{rotation}.png")
                for key, candidate in _windows_ocr(retry_directory).items():
                    number = key.split("-", 1)[0]
                    if _ocr_word_count(candidate) > _ocr_word_count(results.get(number, "")):
                        results[number] = candidate
    except (OSError, ValueError, RuntimeError, subprocess.SubprocessError):
        return "", []
    pages = [number for number in page_numbers if _ocr_word_count(results.get(str(number), "")) > 0]
    return "\n".join(f"[OCR, страница {number}]\n{results[str(number)]}" for number in pages), pages


def _ocr_word_count(text: str) -> int:
    return len(re.findall(r"[^\W\d_]{3,}", text, re.UNICODE))


def _read_docx(path: Path, rel: str) -> ParsedFile:
    if docx is None:
        return ParsedFile(path, rel, "", warnings=[f"{path.name}: python-docx не установлен"])
    document = docx.Document(str(path))
    paragraphs = [paragraph.text for paragraph in document.paragraphs if paragraph.text]
    tables: list[list[list[str]]] = []
    for table in document.tables:
        rows: list[list[str]] = []
        for row in table.rows:
            rows.append([cell.text.strip() for cell in row.cells])
        if rows:
            tables.append(rows)
    text = "\n".join(paragraphs)
    for table in tables:
        text += "\n" + "\n".join(" | ".join(row) for row in table)
    return ParsedFile(path, rel, text[:MAX_TEXT], tables=tables)


def _read_xlsx(path: Path, rel: str) -> ParsedFile:
    if openpyxl is None:
        return ParsedFile(path, rel, "", warnings=[f"{path.name}: openpyxl не установлен"])
    workbook = openpyxl.load_workbook(path, data_only=False, read_only=True)
    tables: list[list[list[str]]] = []
    chunks: list[str] = []
    try:
        for sheet in workbook.worksheets:
            rows: list[list[str]] = []
            for index, row in enumerate(sheet.iter_rows(values_only=True)):
                if index >= 400:
                    break
                values = ["" if cell is None else str(cell).strip() for cell in row]
                if any(values):
                    rows.append(values)
            if rows:
                tables.append(rows)
                chunks.append(sheet.title)
                chunks.extend(" | ".join(row) for row in rows[:200])
    finally:
        workbook.close()
    return ParsedFile(path, rel, "\n".join(chunks)[:MAX_TEXT], tables=tables)


def _read_xls(path: Path, rel: str) -> ParsedFile:
    if xlrd is None:
        return ParsedFile(
            path,
            rel,
            _ole_strings(path.read_bytes())[:MAX_TEXT],
            warnings=[f"{path.name}: xlrd не установлен, текст снят приблизительно"],
        )
    book = xlrd.open_workbook(str(path))
    tables: list[list[list[str]]] = []
    chunks: list[str] = []
    for sheet in book.sheets():
        rows: list[list[str]] = []
        for rindex in range(min(sheet.nrows, 400)):
            values = [str(sheet.cell_value(rindex, cindex)).strip() for cindex in range(sheet.ncols)]
            if any(values):
                rows.append(values)
        if rows:
            tables.append(rows)
            chunks.append(sheet.name)
            chunks.extend(" | ".join(row) for row in rows[:200])
    return ParsedFile(path, rel, "\n".join(chunks)[:MAX_TEXT], tables=tables)


def _read_image(path: Path, rel: str) -> ParsedFile:
    if not ocr_capability()["image_ready"]:
        return ParsedFile(path, rel, "", warnings=[f"{path.name}: OCR недоступен ({ocr_capability()['reason']}), файл учтён по имени"])
    try:
        with Image.open(path) as image:
            text = _ocr_image(image.convert("RGB"))
    except Exception as exc:
        return ParsedFile(path, rel, "", warnings=[f"{path.name}: OCR не выполнен ({exc})"])
    if not text.strip():
        return ParsedFile(path, rel, "", warnings=[f"{path.name}: OCR не вернул текст; изображение могло быть пустым или нечитаемым"])
    return ParsedFile(path, rel, text[:MAX_TEXT])


def _ocr_image(image: object) -> str:
    if _use_windows_ocr():
        with TemporaryDirectory(prefix="procurement-ocr-") as directory:
            root = Path(directory)
            image.thumbnail((2400, 2400))
            image.save(root / "image.png")
            return _windows_ocr(root).get("image", "")
    lang = _ocr_language_config()
    if pytesseract is None or not lang:
        return ""
    try:
        return pytesseract.image_to_string(image, lang=lang) or ""
    except Exception:
        return ""


@lru_cache(maxsize=1)
def _ocr_runtime() -> tuple[tuple[str, ...], str | None]:
    if _use_windows_ocr():
        try:
            tags = _windows_ocr()
        except (OSError, ValueError, subprocess.SubprocessError):
            return (), "системный Windows OCR не запускается"
        languages = tuple(lang for lang, tag in (("rus", "ru"), ("eng", "en")) if any(
            item.split("-")[0] == tag for item in tags
        ))
        return languages, None if "rus" in languages else "в Windows OCR отсутствует русский язык"
    if pytesseract is None or Image is None:
        return (), "не установлены Python-пакеты pytesseract и Pillow"
    try:
        pytesseract.get_tesseract_version()
        languages = tuple(sorted(set(pytesseract.get_languages(config=""))))
    except Exception:
        return (), "не найден или не запускается системный движок Tesseract"
    if "rus" not in languages:
        return languages, "в Tesseract отсутствуют языковые данные rus"
    return languages, None


def _ocr_language_config() -> str:
    languages, error = _ocr_runtime()
    if error:
        return ""
    return "+".join(language for language in ("rus", "eng") if language in languages)


def ocr_capability() -> dict[str, object]:
    """Report actual local OCR readiness without exposing system paths."""
    languages, error = _ocr_runtime()
    image_ready = error is None
    return {
        "image_ready": image_ready,
        "pdf_ready": bool(image_ready and fitz is not None),
        "languages": [language for language in ("rus", "eng") if language in languages],
        "reason": error or (None if fitz is not None else "не установлена библиотека PyMuPDF для рендеринга PDF"),
    }


def _rtf_text(data: bytes) -> str:
    text = data.decode("cp1251", errors="replace")
    text = re.sub(r"\\'[0-9a-fA-F]{2}", " ", text)
    text = re.sub(r"\\[a-zA-Z]+\d* ?", " ", text)
    text = text.replace("{", " ").replace("}", " ")
    return re.sub(r"\s+", " ", text)


def _ole_strings(data: bytes) -> str:
    try:
        decoded = data.decode("utf-16le", errors="ignore")
    except Exception:
        decoded = ""
    runs = re.findall(r"[А-Яа-яЁёA-Za-z0-9][А-Яа-яЁёA-Za-z0-9 \-«»\".,:;/()]{8,}", decoded)
    return "\n".join(runs[:4000])
