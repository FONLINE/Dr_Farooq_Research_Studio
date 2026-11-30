"""Cross-platform unit tests for Dr. Farooq Research Studio."""

from __future__ import annotations

import os
from pathlib import Path
import sys
import tempfile
import unittest

# Ensure src/ is importable when running unittest from repository root
REPO_ROOT = Path(__file__).resolve().parents[1]
SRC_DIR = REPO_ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from dr_farooq_research_studio import paths


class TestCrossPlatformPaths(unittest.TestCase):
    def test_data_dir_override_creates_writable_directory(self):
        with tempfile.TemporaryDirectory() as tmp:
            custom_dir = Path(tmp) / "studio_data"
            prev = os.environ.get("DRFAROOQ_DATA_DIR")
            os.environ["DRFAROOQ_DATA_DIR"] = str(custom_dir)
            try:
                resolved = paths.get_data_dir()
                self.assertEqual(resolved, custom_dir.resolve())
                self.assertTrue(resolved.is_dir())
                probe = resolved / "write_test.txt"
                probe.write_text("ok", encoding="utf-8")
                self.assertEqual(probe.read_text(encoding="utf-8"), "ok")
            finally:
                if prev is None:
                    os.environ.pop("DRFAROOQ_DATA_DIR", None)
                else:
                    os.environ["DRFAROOQ_DATA_DIR"] = prev

    def test_path_to_file_uri_handles_spaces_and_unicode(self):
        with tempfile.TemporaryDirectory() as tmp:
            sample = Path(tmp) / "کتاب research #1.pdf"
            sample.write_bytes(b"%PDF-1.4")
            uri = paths.path_to_file_uri(sample)
            self.assertTrue(uri.startswith("file:///"))
            self.assertNotIn(" ", uri)
            self.assertNotIn("#", uri)

    def test_get_all_drives_returns_non_empty_list(self):
        drives = paths.get_all_drives()
        self.assertIsInstance(drives, list)
        self.assertGreater(len(drives), 0)
        for d in drives:
            self.assertTrue(Path(d).exists())

    def test_get_drive_label_returns_string(self):
        label = paths.get_drive_label(Path.home())
        self.assertIsInstance(label, str)
        self.assertTrue(len(label) > 0)

    def test_is_path_online_for_existing_path(self):
        drives = paths.get_all_drives()
        self.assertTrue(paths.is_path_online(Path.home(), drives))

    def test_get_ui_fonts_returns_pair(self):
        sans, mono = paths.get_ui_fonts()
        self.assertTrue(isinstance(sans, str) and sans)
        self.assertTrue(isinstance(mono, str) and mono)

    def test_bundled_assets_exist(self):
        self.assertTrue(paths.get_resource_path("assets", "app_icon.ico").is_file())
        self.assertTrue(paths.get_resource_path("assets", "app_icon.png").is_file())
        self.assertTrue(paths.get_resource_path("assets", "author_photo.jpg").is_file())
        self.assertTrue(paths.get_resource_path("docs", "User_Guide.html").is_file())


class TestAppCoreFunctions(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self._prev_data_dir = os.environ.get("DRFAROOQ_DATA_DIR")
        os.environ["DRFAROOQ_DATA_DIR"] = self._tmp.name
        from dr_farooq_research_studio import app

        self.app = app

    def tearDown(self):
        if self._prev_data_dir is None:
            os.environ.pop("DRFAROOQ_DATA_DIR", None)
        else:
            os.environ["DRFAROOQ_DATA_DIR"] = self._prev_data_dir
        self._tmp.cleanup()

    def test_atomic_database_save_and_load(self):
        db_file = Path(self._tmp.name) / "test_db.json"
        payload = {"/books/sample.pdf": {"title": "اردو کتاب", "pages": 12}}
        self.app.save_database(payload, db_file)
        loaded = self.app.load_database(db_file)
        self.assertEqual(loaded, payload)

    def test_file_hash_is_sha256_hex(self):
        sample = Path(self._tmp.name) / "note.txt"
        sample.write_text("Research notes on philosophy", encoding="utf-8")
        digest = self.app.get_file_hash(sample)
        self.assertIsNotNone(digest)
        self.assertEqual(len(digest), 64)

    def test_extract_context_windows(self):
        text = "In this chapter Hegel discusses dialectics and history in detail."
        snips = self.app.extract_context_windows(text, "Hegel", window=20)
        self.assertEqual(len(snips), 1)
        self.assertIn("Hegel", snips[0])


if __name__ == "__main__":
    unittest.main()
