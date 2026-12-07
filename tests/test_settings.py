import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from pinginator import settings


class FolderTests(unittest.TestCase):
    def test_from_source_uses_project_folder(self):
        project = Path(settings.__file__).resolve().parent.parent
        self.assertFalse(settings.is_frozen())
        self.assertEqual(settings.settings_path(), project / "settings.json")
        self.assertEqual(settings.reports_dir(), project / "reports")
        self.assertEqual(settings.user_dir(), project)

    def test_exe_uses_appdata_and_documents(self):
        with tempfile.TemporaryDirectory() as tmp, \
                mock.patch.object(sys, "frozen", True, create=True), \
                mock.patch.dict(os.environ, {"APPDATA": tmp}), \
                mock.patch.object(settings, "documents_dir", return_value=Path(tmp) / "Docs"):
            self.assertTrue(settings.is_frozen())
            self.assertEqual(settings.settings_path(), Path(tmp) / "Pinginator" / "settings.json")
            self.assertEqual(settings.reports_dir(), Path(tmp) / "Docs" / "Pinginator Reports")
            self.assertEqual(settings.user_dir(), Path(tmp) / "Docs")

            # Saving creates %APPDATA%\Pinginator and the values load back.
            data = dict(settings.DEFAULTS, delay_seconds=7)
            settings.save_settings(data)
            self.assertTrue((Path(tmp) / "Pinginator" / "settings.json").is_file())
            self.assertEqual(settings.load_settings()["delay_seconds"], 7)

    def test_documents_dir_exists(self):
        self.assertTrue(settings.documents_dir().is_dir())


if __name__ == "__main__":
    unittest.main()
