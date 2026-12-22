"""打包清单与 WorkBuddy 技能包完整性测试。"""
import io
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock
from zipfile import ZipFile

DEV_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(DEV_ROOT))
import tools  # noqa: E402

EXPECTED_FILES = {
    "SKILL.md",
    "assets/demo.docx",
    "references/AGENTS.md",
    "references/demo.json",
    "references/format-guide.md",
    "references/format-template.json",
    "scripts/docx_reader.py",
    "scripts/read.py",
    "scripts/read_detail.py",
    "scripts/rules.py",
    "scripts/report.py",
}


class TestToolsPack(unittest.TestCase):
    def test_files_manifest_exact(self):
        self.assertEqual(set(tools.FILES), EXPECTED_FILES)
        self.assertEqual(len(tools.FILES), 11)
        self.assertIn("references/AGENTS.md", tools.FILES)
        self.assertIn("references/format-template.json", tools.FILES)
        self.assertNotIn("AGENTS.md", tools.FILES)

    def test_pack_aborts_when_tests_fail(self):
        with tempfile.TemporaryDirectory() as tmp:
            fake_root = Path(tmp)
            fake_skill = fake_root / "haut-report-assistant"
            fake_skill.mkdir()
            target_zip = fake_root / "dist" / "haut-report-assistant.zip"
            with mock.patch.object(tools, "ROOT", fake_root), \
                 mock.patch.object(tools, "SKILL", fake_skill), \
                 mock.patch.object(tools, "ZipFile") as spy_zip, \
                 mock.patch.object(tools, "test", side_effect=SystemExit(1)) as spy_test:
                with self.assertRaises(SystemExit) as ctx:
                    tools.pack()
            self.assertEqual(ctx.exception.code, 1)
            self.assertEqual(spy_test.call_count, 1)
            self.assertEqual(spy_zip.call_count, 0)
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

    def _pack_and_extract(self, tmp: str) -> tuple[Path, Path, Path]:
        fake_root = Path(tmp)
        with mock.patch.object(tools, "ROOT", fake_root), \
             mock.patch.object(tools, "test", return_value=None):
            tools.pack()
        pkg = fake_root / "dist" / "haut-report-assistant.zip"
        extract_dir = fake_root / "extracted"
        with ZipFile(pkg) as z:
            self.assertIsNone(z.testzip())
            z.extractall(extract_dir)
        other_cwd = fake_root / "other_cwd"
        other_cwd.mkdir()
        return pkg, extract_dir, other_cwd

    def test_compact(self):
        with tempfile.TemporaryDirectory() as tmp:
            _, extract_dir, other_cwd = self._pack_and_extract(tmp)
            proc = subprocess.run(
                [
                    sys.executable,
                    str(extract_dir / "scripts" / "read.py"),
                    str(extract_dir / "assets" / "demo.docx"),
                ],
                cwd=str(other_cwd),
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(proc.returncode, 0, proc.stderr)
            payload = json.loads(proc.stdout)
            self.assertEqual(payload["status"], "success")
            self.assertIn("formats", payload)
            self.assertIn("summary", payload)
            paragraphs = [o for o in payload["objects"] if o.get("type") == "paragraph"]
            self.assertTrue(paragraphs)
            self.assertTrue(all(o["id"].startswith("p:") for o in paragraphs))
            self.assertTrue(all("runs" not in o for o in paragraphs))

    def test_detail(self):
        with tempfile.TemporaryDirectory() as tmp:
            _, extract_dir, other_cwd = self._pack_and_extract(tmp)
            compact_proc = subprocess.run(
                [
                    sys.executable,
                    str(extract_dir / "scripts" / "read.py"),
                    str(extract_dir / "assets" / "demo.docx"),
                ],
                cwd=str(other_cwd),
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(compact_proc.returncode, 0, compact_proc.stderr)
            compact = json.loads(compact_proc.stdout)
            target_id = next(o["id"] for o in compact["objects"] if o.get("type") == "paragraph")

            detail_proc = subprocess.run(
                [
                    sys.executable,
                    str(extract_dir / "scripts" / "read_detail.py"),
                    str(extract_dir / "assets" / "demo.docx"),
                    "--ids",
                    target_id,
                ],
                cwd=str(other_cwd),
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(detail_proc.returncode, 0, detail_proc.stderr)
            detail = json.loads(detail_proc.stdout)
            self.assertEqual(detail["status"], "success")
            self.assertEqual(detail["sha256"], compact["sha256"])
            self.assertEqual(len(detail["objects"]), 1)
            obj = detail["objects"][0]
            self.assertEqual(obj["id"], target_id)
            self.assertTrue(obj["text"])
            self.assertTrue(obj["runs"])

    def test_invalid_detail(self):
        with tempfile.TemporaryDirectory() as tmp:
            _, extract_dir, other_cwd = self._pack_and_extract(tmp)
            demo_path = extract_dir / "assets" / "demo.docx"
            before_bytes = demo_path.read_bytes()
            before_files = sorted(
                str(p.relative_to(extract_dir))
                for p in extract_dir.rglob("*")
                if "__pycache__" not in p.parts
            )

            proc = subprocess.run(
                [
                    sys.executable,
                    str(extract_dir / "scripts" / "read_detail.py"),
                    str(demo_path),
                    "--ids",
                    "p:99999",
                ],
                cwd=str(other_cwd),
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertNotEqual(proc.returncode, 0)
            payload = json.loads(proc.stdout)
            self.assertEqual(payload["status"], "failed")
            self.assertEqual(demo_path.read_bytes(), before_bytes)
            after_files = sorted(
                str(p.relative_to(extract_dir))
                for p in extract_dir.rglob("*")
                if "__pycache__" not in p.parts
            )
            self.assertEqual(after_files, before_files)
            self.assertEqual(list(other_cwd.iterdir()), [])

    def test_legacy(self):
        with tempfile.TemporaryDirectory() as tmp:
            _, extract_dir, other_cwd = self._pack_and_extract(tmp)
            proc = subprocess.run(
                [
                    sys.executable,
                    str(extract_dir / "scripts" / "read.py"),
                    str(extract_dir / "assets" / "demo.docx"),
                    "--mode",
                    "spec",
                ],
                cwd=str(other_cwd),
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(proc.returncode, 0, proc.stderr)
            payload = json.loads(proc.stdout)
            self.assertEqual(payload["status"], "success")
            self.assertTrue(all(not o.get("truncated") for o in payload["objects"] if o.get("type") == "paragraph"))

            demo_proc = subprocess.run(
                [
                    sys.executable,
                    str(extract_dir / "scripts" / "report.py"),
                    "check",
                    str(extract_dir / "assets" / "demo.docx"),
                    "--rules",
                    str(extract_dir / "references" / "demo.json"),
                ],
                cwd=str(other_cwd),
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(demo_proc.returncode, 0, demo_proc.stderr)
            demo_payload = json.loads(demo_proc.stdout)
            self.assertIn("revision", demo_payload)
            self.assertIn("paragraphs", demo_payload)

            with mock.patch.object(tools, "ROOT", Path(tmp)), \
                 mock.patch("builtins.input", side_effect=[""]):
                tools.demo()

    def test_inventory(self):
        local_or_student_pattern = re.compile(
            r"(/Users/|/home/|[A-Za-z]:\\|vscode_dev|海岚居|优化前)"
        )
        with tempfile.TemporaryDirectory() as tmp:
            pkg, extract_dir, _ = self._pack_and_extract(tmp)
            with ZipFile(pkg) as z:
                self.assertIsNone(z.testzip())
                names = z.namelist()
                self.assertEqual(len(names), 11)
                self.assertEqual(set(names), EXPECTED_FILES)
            extracted = {
                p.relative_to(extract_dir).as_posix()
                for p in extract_dir.rglob("*")
                if p.is_file()
            }
            self.assertEqual(extracted, EXPECTED_FILES)
            for rel in sorted(extracted):
                self.assertIsNone(local_or_student_pattern.search(rel), f"非法路径名: {rel}")
                if not rel.endswith(".docx"):
                    text = (extract_dir / rel).read_text(encoding="utf-8")
                    self.assertIsNone(
                        local_or_student_pattern.search(text),
                        f"{rel} 含本机路径或学生样本信息",
                    )

    def test_standalone_filled_template_check_preserves_original_template(self):
        with tempfile.TemporaryDirectory() as tmp:
            _, extract_dir, other_cwd = self._pack_and_extract(tmp)
            orig_template = extract_dir / "references" / "format-template.json"
            before_bytes = orig_template.read_bytes()

            # 在独立任务目录复制空表并填写正文字号与定位证据
            filled_path = other_cwd / "course-rules.json"
            doc = json.loads(orig_template.read_text(encoding="utf-8"))
            doc["objects"]["body"]["format"]["size_pt"] = 12
            doc["evidences"].append(
                {
                    "id": "e1",
                    "object_id": "body",
                    "section": "format",
                    "key": "size_pt",
                    "value": 12,
                    "raw": "模板正文实测 12 磅",
                    "origin": "implicit",
                    "source": "教师模板.docx",
                    "locator": "p:2",
                    "overridden_by": None,
                }
            )
            filled_path.write_text(json.dumps(doc, ensure_ascii=False, indent=2), encoding="utf-8")

            proc = subprocess.run(
                [
                    sys.executable,
                    str(extract_dir / "scripts" / "report.py"),
                    "check",
                    str(extract_dir / "assets" / "demo.docx"),
                    "--rules",
                    str(filled_path),
                ],
                cwd=str(other_cwd),
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(proc.returncode, 0, proc.stderr)
            payload = json.loads(proc.stdout)
            self.assertTrue(payload["summary"]["has_effective_rules"])
            diff_issues = [i for i in payload["issues"] if i["key"] == "size_pt" and i["status"] == "different"]
            self.assertTrue(diff_issues, "填写正文字号后应对演示文档检出字号差异")
            self.assertEqual(diff_issues[0]["evidence"]["id"], "e1")
            self.assertEqual(diff_issues[0]["evidence"]["source"], "教师模板.docx")
            self.assertEqual(diff_issues[0]["evidence"]["locator"], "p:2")
            # 原始模板字节未变，且未在任务目录生成第二份规则文件
            self.assertEqual(orig_template.read_bytes(), before_bytes)
            self.assertEqual([p.name for p in other_cwd.iterdir()], ["course-rules.json"])

    def test_standalone_blank_template_and_missing_evidence_diagnostics(self):
        with tempfile.TemporaryDirectory() as tmp:
            _, extract_dir, other_cwd = self._pack_and_extract(tmp)
            orig_template = extract_dir / "references" / "format-template.json"

            # 1. 直接以未填空表执行检查：无默认格式差异，且不得报整篇通过
            proc_blank = subprocess.run(
                [
                    sys.executable,
                    str(extract_dir / "scripts" / "report.py"),
                    "check",
                    str(extract_dir / "assets" / "demo.docx"),
                    "--rules",
                    str(orig_template),
                ],
                cwd=str(other_cwd),
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(proc_blank.returncode, 0, proc_blank.stderr)
            blank_payload = json.loads(proc_blank.stdout)
            self.assertEqual(blank_payload["summary"]["different"], 0)
            self.assertEqual(blank_payload["summary"]["match"], 0)
            self.assertFalse(blank_payload["summary"]["has_effective_rules"])
            self.assertIn("无生效检查规则", blank_payload["scope"])

            # 2. 缺证字段单独提示且不生效
            no_ev_path = other_cwd / "no-evidence-rules.json"
            doc = json.loads(orig_template.read_text(encoding="utf-8"))
            doc["objects"]["body"]["format"]["size_pt"] = 12
            no_ev_path.write_text(json.dumps(doc, ensure_ascii=False, indent=2), encoding="utf-8")

            proc_no_ev = subprocess.run(
                [
                    sys.executable,
                    str(extract_dir / "scripts" / "report.py"),
                    "check",
                    str(extract_dir / "assets" / "demo.docx"),
                    "--rules",
                    str(no_ev_path),
                ],
                cwd=str(other_cwd),
                capture_output=True,
                text=True,
                encoding="utf-8",
                check=False,
            )
            self.assertEqual(proc_no_ev.returncode, 0, proc_no_ev.stderr)
            no_ev_payload = json.loads(proc_no_ev.stdout)
            self.assertFalse(no_ev_payload["summary"]["has_effective_rules"])
            self.assertEqual(no_ev_payload["summary"]["different"], 0)
            diag_by_path = {d["path"]: d for d in no_ev_payload["rule_diagnostics"]}
            self.assertIn("body.format.size_pt", diag_by_path)
            self.assertEqual(diag_by_path["body.format.size_pt"]["reason"], "missing_evidence")

    def test_pack_fails_on_missing_template_missing_agents_or_corrupt_zip(self):
        # 1. 缺失模板或填写说明均应失败且不报告成功
        for missing_rel in ("references/format-template.json", "references/AGENTS.md"):
            with self.subTest(missing=missing_rel):
                with tempfile.TemporaryDirectory() as tmp:
                    fake_root = Path(tmp)
                    fake_skill = fake_root / "haut-report-assistant"
                    shutil.copytree(tools.SKILL, fake_skill)
                    (fake_skill / missing_rel).unlink()
                    buf = io.StringIO()
                    with mock.patch.object(tools, "ROOT", fake_root), \
                         mock.patch.object(tools, "SKILL", fake_skill), \
                         mock.patch.object(tools, "test", return_value=None), \
                         redirect_stdout(buf):
                        with self.assertRaises(FileNotFoundError):
                            tools.pack()
                    self.assertEqual(buf.getvalue(), "")
                    self.assertFalse((fake_root / "dist" / "haut-report-assistant.zip").exists())

        # 2. 压缩包 CRC 损坏时应失败且不报告成功
        with tempfile.TemporaryDirectory() as tmp:
            fake_root = Path(tmp)
            real_zipfile = ZipFile

            class CorruptCrcZip:
                def __init__(self, path, mode="r", *args, **kwargs):
                    self.real = real_zipfile(path, mode, *args, **kwargs)

                def __enter__(self):
                    return self

                def __exit__(self, *exc):
                    self.real.close()

                def write(self, filename, arcname=None):
                    self.real.write(filename, arcname)

                def testzip(self):
                    return "references/format-template.json"

                def namelist(self):
                    return self.real.namelist()

            buf = io.StringIO()
            with mock.patch.object(tools, "ROOT", fake_root), \
                 mock.patch.object(tools, "test", return_value=None), \
                 mock.patch.object(tools, "ZipFile", CorruptCrcZip), \
                 redirect_stdout(buf):
                with self.assertRaises(ValueError):
                    tools.pack()
            self.assertEqual(buf.getvalue(), "")


if __name__ == "__main__":
    unittest.main()
