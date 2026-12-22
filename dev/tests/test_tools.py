"""打包清单与 WorkBuddy 技能包完整性测试。"""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock
from zipfile import ZipFile

DEV_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(DEV_ROOT))
import tools  # noqa: E402

EXPECTED_FILES = {
    "SKILL.md",
    "assets/demo.docx",
    "references/demo.json",
    "references/format-guide.md",
    "scripts/docx_reader.py",
    "scripts/rules.py",
    "scripts/report.py",
}


class TestToolsPack(unittest.TestCase):
    def test_files_manifest_exact(self):
        self.assertEqual(set(tools.FILES), EXPECTED_FILES)
        self.assertEqual(len(tools.FILES), 7)

    def test_pack_aborts_when_tests_fail(self):
        with tempfile.TemporaryDirectory() as tmp:
            fake_root = Path(tmp)
            fake_skill = fake_root / "haut-report-assistant"
            fake_skill.mkdir()
            target_zip = fake_root / "dist" / "haut-report-assistant.zip"
            with mock.patch.object(tools, "ROOT", fake_root), \
                 mock.patch.object(tools, "SKILL", fake_skill), \
                 mock.patch.object(tools, "test", side_effect=SystemExit(1)):
                with self.assertRaises(SystemExit) as ctx:
                    tools.pack()
            self.assertEqual(ctx.exception.code, 1)
            self.assertFalse(target_zip.exists())

    def test_pack_detects_missing_or_corrupt_entries(self):
        with tempfile.TemporaryDirectory() as tmp:
            fake_root = Path(tmp)
            fake_dist = fake_root / "dist"
            fake_dist.mkdir()
            fake_zip = fake_dist / "haut-report-assistant.zip"

            class IncompleteZip:
                def __init__(self, path, mode="r", *args, **kwargs):
                    self.mode = mode
                    self.real = ZipFile(path, mode, *args, **kwargs)

                def __enter__(self):
                    return self

                def __exit__(self, *exc):
                    self.real.close()

                def write(self, filename, arcname=None):
                    if arcname == "scripts/rules.py":
                        return
                    self.real.write(filename, arcname)

                def testzip(self):
                    return self.real.testzip()

                def namelist(self):
                    return self.real.namelist()

            with mock.patch.object(tools, "ROOT", fake_root), \
                 mock.patch.object(tools, "test", return_value=None), \
                 mock.patch.object(tools, "ZipFile", IncompleteZip):
                with self.assertRaises(ValueError):
                    tools.pack()
            self.assertTrue(fake_zip.exists())

    def test_pack_excludes_dev_artifacts_and_runs_standalone(self):
        with tempfile.TemporaryDirectory() as tmp:
            fake_root = Path(tmp)
            with mock.patch.object(tools, "ROOT", fake_root), \
                 mock.patch.object(tools, "test", return_value=None):
                tools.pack()
            pkg = fake_root / "dist" / "haut-report-assistant.zip"
            self.assertTrue(pkg.is_file())
            with ZipFile(pkg) as z:
                self.assertIsNone(z.testzip())
                names = set(z.namelist())
                self.assertEqual(names, EXPECTED_FILES)
                for forbidden in ("PROGRESS.md", "dev/out/", "__pycache__", ".pyc"):
                    self.assertFalse(any(forbidden in n for n in names), f"不应包含: {forbidden}")
                extract_dir = fake_root / "extracted"
                z.extractall(extract_dir)

            # Verify standalone report.py check runs cleanly from extracted zip without dev/.
            proc = subprocess.run(
                [
                    sys.executable,
                    str(extract_dir / "scripts" / "report.py"),
                    "check",
                    str(extract_dir / "assets" / "demo.docx"),
                    "--rules",
                    str(extract_dir / "references" / "demo.json"),
                ],
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(proc.returncode, 0, proc.stderr)
            payload = json.loads(proc.stdout)
            self.assertIn("revision", payload)
            self.assertIn("paragraphs", payload)

    def test_pack_calls_test_before_writing_zip(self):
        order = []
        with tempfile.TemporaryDirectory() as tmp:
            fake_root = Path(tmp)

            def fake_test():
                order.append("test")

            real_zipfile = ZipFile

            class TrackingZip:
                def __init__(self, path, mode="r", *args, **kwargs):
                    if mode == "w":
                        order.append("write_zip")
                    self.real = real_zipfile(path, mode, *args, **kwargs)

                def __enter__(self):
                    return self

                def __exit__(self, *exc):
                    self.real.close()

                def write(self, filename, arcname=None):
                    self.real.write(filename, arcname)

                def testzip(self):
                    order.append("crc_check")
                    return self.real.testzip()

                def namelist(self):
                    return self.real.namelist()

            with mock.patch.object(tools, "ROOT", fake_root), \
                 mock.patch.object(tools, "test", side_effect=fake_test), \
                 mock.patch.object(tools, "ZipFile", TrackingZip):
                tools.pack()

            self.assertEqual(order, ["test", "write_zip", "crc_check"])


if __name__ == "__main__":
    unittest.main()
