"""Checks for the current per-run reading cache and continuation windows."""
import json
import tempfile
import unittest
from pathlib import Path

from app.operator.harness.runner import RunReadCache


class ReadCacheTests(unittest.TestCase):
    def test_identical_read_is_cached_but_next_window_is_not(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "source.txt"
            path.write_text("first and second window", encoding="utf-8")
            cache = RunReadCache()
            first = {"path": str(path), "start_char": 0}
            next_window = {"path": str(path), "start_char": 8}
            value = json.dumps({"text": "first", "truncated": True, "next_start": 8})
            cache.put("read_text", first, value)
            self.assertEqual(cache.get("read_text", first), value)
            self.assertIsNone(cache.get("read_text", next_window))

    def test_changed_file_and_errors_are_not_reused(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "source.txt"
            path.write_text("old", encoding="utf-8")
            cache = RunReadCache()
            args = {"path": str(path)}
            cache.put("read_text", args, json.dumps({"error": "not readable"}))
            self.assertIsNone(cache.get("read_text", args))
            cache.put("read_text", args, json.dumps({"text": "old"}))
            path.write_text("new content with different length", encoding="utf-8")
            self.assertIsNone(cache.get("read_text", args))

    def test_write_is_not_cached(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "book.xlsx"
            path.write_bytes(b"original")
            cache = RunReadCache()
            args = {"path": str(path)}
            cache.put("write_xlsx", args, json.dumps({"path": str(path)}))
            self.assertIsNone(cache.get("write_xlsx", args))


if __name__ == "__main__":
    unittest.main()
