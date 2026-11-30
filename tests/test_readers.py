import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from agent.analyze.participants import ParsedFile
from agent.extract import readers
from app.operator.workbook_tools import read_text


class PdfExtractionCoverageTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        readers._ocr_runtime.cache_clear()
        self.addCleanup(readers._ocr_runtime.cache_clear)
        self.pdf = Path(self.tmp.name) / "source.pdf"
        self.pdf.write_bytes(b"test")

    def test_pdf_extraction_reports_pages_after_the_40_page_limit(self):
        with patch.object(readers, "fitz", object()), patch.object(
            readers, "_pdf_fitz", return_value=("Selectable text " * 10, [], 45, [])
        ), patch.object(readers, "_ocr_pdf") as ocr:
            parsed = readers._read_pdf(self.pdf, self.pdf.name)
        ocr.assert_not_called()
        self.assertTrue(any("45 страниц" in warning and "первые 40" in warning for warning in parsed.warnings))

    def test_pdf_reports_ocr_pages_that_were_not_processed(self):
        with patch.object(readers, "fitz", object()), patch.object(
            readers, "_pdf_fitz", return_value=("", [], 8, [1, 2, 3, 4, 5, 6, 7, 8])
        ), patch.object(readers, "_ocr_pdf", return_value=("распознанный текст", [1, 2, 3])):
            parsed = readers._read_pdf(self.pdf, self.pdf.name)
        self.assertIn("распознанный текст", parsed.text)
        self.assertTrue(any("OCR не смог обработать страницы 4, 5, 6, 7, 8" in warning for warning in parsed.warnings))

    def test_pdf_reports_unavailable_ocr_instead_of_implying_full_scan_read(self):
        with patch.object(readers, "fitz", object()), patch.object(
            readers, "_pdf_fitz", return_value=("", [], 2, [1, 2])
        ), patch.object(readers, "pytesseract", None), patch.object(readers, "_ocr_pdf", return_value=("", [])):
            parsed = readers._read_pdf(self.pdf, self.pdf.name)
        self.assertTrue(any("OCR недоступен" in warning for warning in parsed.warnings))

    def test_pdf_reports_when_extracted_text_hits_character_cap(self):
        long_text = "т" * (readers.MAX_TEXT + 1)
        with patch.object(readers, "fitz", object()), patch.object(
            readers, "_pdf_fitz", return_value=(long_text, [], 1, [])
        ):
            parsed = readers._read_pdf(self.pdf, self.pdf.name)
        self.assertEqual(len(parsed.text), readers.MAX_TEXT)
        self.assertTrue(any("текст ограничен" in warning for warning in parsed.warnings))

    def test_pdf_ocr_targets_sparse_pages_even_after_searchable_pages(self):
        extracted = ("Страница с текстом " * 8) + "\n" + ("\n" * 2)
        with patch.object(readers, "fitz", object()), patch.object(
            readers, "_pdf_fitz", return_value=(extracted, [], 5, [2, 5])
        ), patch.object(readers, "_ocr_pdf", return_value=("[OCR, страница 2]\nТаблица", [2, 5])) as ocr:
            parsed = readers._read_pdf(self.pdf, self.pdf.name)
        ocr.assert_called_once_with(self.pdf, [2, 5])
        self.assertIn("Таблица", parsed.text)
        self.assertFalse(any("OCR не охватил" in warning for warning in parsed.warnings))

    def test_read_text_supports_image_ocr_sources(self):
        image = Path(self.tmp.name) / "scan.png"
        image.write_bytes(b"image")
        with patch("app.operator.workbook_tools.READ_ROOTS", (Path(self.tmp.name),)), patch.object(
            readers, "_read_image", return_value=ParsedFile(image, image.name, "Распознанное условие")
        ), patch.object(readers, "_ocr_runtime", return_value=(("rus", "eng"), None)):
            result = read_text(str(image))
        self.assertIn("Распознанное условие", result["text"])
        self.assertFalse(result["warnings"])

    def test_pdf_ocr_runs_only_on_selected_sparse_pages_and_keeps_page_labels(self):
        class Page:
            def get_pixmap(self, **_kwargs):
                return type("Pixmap", (), {"width": 1, "height": 1, "samples": b"rgb"})()

        class Document:
            def __enter__(self):
                return self

            def __exit__(self, *_args):
                return False

            def __iter__(self):
                return iter([Page(), Page(), Page(), Page()])

        fake_fitz = type("Fitz", (), {"open": staticmethod(lambda _path: Document()), "Matrix": staticmethod(lambda *_args: object())})
        fake_image = type("Image", (), {"frombytes": staticmethod(lambda *_args: object())})
        fake_tesseract = type("Tesseract", (), {"image_to_string": staticmethod(lambda image, lang: next(responses))})
        responses = iter(["", "recognised"])
        with patch.object(readers, "fitz", fake_fitz), patch.object(readers, "pytesseract", fake_tesseract), patch.object(
            readers, "Image", fake_image
        ), patch.object(readers, "_ocr_runtime", return_value=(("rus", "eng"), None)):
            text, processed = readers._ocr_pdf(self.pdf, [2, 4])
        self.assertEqual(processed, [2, 4])
        self.assertEqual(text, "[OCR, страница 4]\nrecognised")

    def test_ocr_python_dependencies_are_in_requirements(self):
        requirements = (Path(__file__).resolve().parents[1] / "requirements.txt").read_text(encoding="utf-8").lower()
        self.assertIn("pymupdf>=", requirements)
        self.assertIn("pytesseract>=", requirements)

    def test_ocr_capability_refuses_to_run_without_russian_language_pack(self):
        fake_tesseract = type("Tesseract", (), {
            "get_tesseract_version": staticmethod(lambda: "5.5"),
            "get_languages": staticmethod(lambda **_kwargs: ["eng"]),
        })
        with patch.object(readers, "pytesseract", fake_tesseract), patch.object(readers, "Image", object()):
            status = readers.ocr_capability()
        self.assertFalse(status["image_ready"])
        self.assertIn("отсутствуют языковые данные rus", status["reason"])

    def test_ocr_capability_reports_missing_system_tesseract(self):
        def missing_engine():
            raise RuntimeError("Tesseract not installed")

        fake_tesseract = type("Tesseract", (), {"get_tesseract_version": staticmethod(missing_engine)})
        with patch.object(readers, "pytesseract", fake_tesseract), patch.object(readers, "Image", object()):
            status = readers.ocr_capability()
        self.assertFalse(status["image_ready"])
        self.assertIn("не найден", status["reason"])


if __name__ == "__main__":
    unittest.main()
