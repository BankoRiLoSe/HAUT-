"""Exercise the published commands from an isolated unpacked Skill, without a live agent."""
import json
import subprocess
import sys
import tempfile
import unittest
from contextlib import contextmanager
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from test_report_v2 import _make_docx, _make_rules
import read

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import tools


class PublishedFlow(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.skill = self.root / "安装目录"
        archive = self.root / "skill.zip"
        with ZipFile(archive, "w") as package:
            for name in tools.FILES:
                package.write(tools.SKILL / name, name)
        with ZipFile(archive) as package:
            package.extractall(self.skill)
        self.guide = (self.skill / "SKILL.md").read_text(encoding="utf8")
        self.original = _make_docx('<w:p><w:r><w:rPr><w:sz w:val="44"/></w:rPr>'
                                   '<w:t>示例正文</w:t></w:r></w:p>')
        (self.root / "原件.docx").write_bytes(self.original)
        rules = _make_rules({"size_pt": 12, "line_spacing": {"multiple": 1.5}})
        (self.root / "rules.json").write_text(json.dumps(rules), encoding="utf8")
        (self.root / "targets.json").write_text('{"p:1":"body"}', encoding="utf8")
        self.out = self.root / "副本.docx"

    def command(self, command, *args, reject=False):
        proc = subprocess.run([sys.executable, "-B", "-X", "utf8",
                               str(self.skill / "scripts/report.py"), command, "原件.docx",
                               "--rules", "rules.json", "--targets", "targets.json", *args],
                              cwd=self.root, capture_output=True, encoding="utf8", timeout=30)
        if reject:
            self.assertNotEqual(proc.returncode, 0)
            return
        self.assertEqual(proc.returncode, 0, proc.stderr)
        return json.loads(proc.stdout)

    def preview(self):
        review = self.command("review")
        rows = review["student"]["rows"]
        self.assertEqual({r["项目"] for r in rows}, {"字号", "行距"})
        item = next(r["编号"] for r in rows if r["项目"] == "字号")
        self.args = ["--revision", review["revision"], "--out", self.out.name]
        self.command("plan", *self.args, "--items", str(item), "--save-plan", "plan.json")
        self.assertFalse(self.out.exists())
        return json.loads((self.root / "plan.json").read_text(encoding="utf8"))

    def test_local_change(self):
        plan = self.preview()
        self.assertEqual(plan["summary"]["retained"][0]["项目"], "行距")
        result = self.command("apply", *self.args, "--plan", "plan.json",
                              "--confirm-plan", plan["plan_id"])
        self.assertTrue(result["verified"])
        self.assertEqual((self.root / "原件.docx").read_bytes(), self.original)
        with ZipFile(self.out) as z:
            xml = z.read("word/document.xml")
        self.assertIn(b'val="24"', xml)
        self.assertNotIn(b"w:spacing", xml)

    def test_stop_before_confirmation(self):
        self.command("review")
        self.assertFalse(self.out.exists())
        self.preview()
        self.assertFalse(self.out.exists())
        self.assertIn("取消", self.guide)

    def test_unsupported(self):
        self.assertIn("禁止自建", self.guide)
        self.assertIn("心得体会", self.guide)
        self.assertIn("手动", self.guide)
        self.assertFalse((self.skill / "scripts/fix_report.py").exists())

    def test_host_instructions(self):
        for token in ("编号", "等待", "修改一下", "逐处", "仅查看", "禁止代答"):
            self.assertIn(token, self.guide)
        self.assertNotIn(" --ids p:", self.guide)

    def test_confirmation_is_required(self):
        self.preview()
        self.command("apply", *self.args, "--plan", "plan.json", reject=True)
        self.command("apply", *self.args, "--plan", "plan.json", "--confirm-plan", "wrong", reject=True)
        self.assertFalse(self.out.exists())

    def test_doc_snapshot(self):
        src = self.root / "旧版.doc"
        src.write_bytes(b"old")
        snapshot = self.root / "转换底稿.docx"

        @contextmanager
        def converted(path):
            yield self.root / "原件.docx"

        with patch.object(read.docx_reader, "open_docx_path", converted), \
             patch.object(read.docx_reader, "emit_json", side_effect=lambda data: data["status"]):
            args = [str(src), "--snapshot", str(snapshot)]
            self.assertEqual(read.main(args), "success")
            self.assertEqual(snapshot.read_bytes(), self.original)
            snapshot.write_bytes(b"occupied")
            self.assertEqual(read.main(args), "failed")
            self.assertEqual(snapshot.read_bytes(), b"occupied")
            self.assertEqual(src.read_bytes(), b"old")
