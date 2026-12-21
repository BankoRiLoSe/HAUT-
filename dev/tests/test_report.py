import io
import itertools
import json
import sys
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1] / "haut-report-assistant"
sys.path.insert(0, str(ROOT / "scripts"))
import report

W = "{" + report.W + "}"


class TestReport(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.out = Path(tmp.name) / "选中段落 副本.docx"
        self.raw = (ROOT / "assets/demo.docx").read_bytes()
        self.rule = {"source": "单元测试", "size_pt": 12}
        self.rev = report.inspect(self.raw, self.rule)[2]["revision"]

    def test_all_selections(self):
        for flags in itertools.product([0, 1], repeat=3):
            ids = [i for i, flag in enumerate(flags, 2) if flag]
            target = self.out.with_name(str(flags) + ".docx")
            with self.subTest(ids=ids):
                if not ids:
                    with self.assertRaises(ValueError):
                        report.apply(self.raw, self.rule, self.rev, ids, target)
                    self.assertFalse(target.exists())
                    continue
                report.apply(self.raw, self.rule, self.rev, ids, target)
                with ZipFile(io.BytesIO(self.raw)) as src, ZipFile(target) as out:
                    self.assertEqual(src.namelist(), out.namelist())
                    for key in src.namelist():
                        if key != report.MAIN:
                            self.assertEqual(src.read(key), out.read(key))
                    old, new = [ET.fromstring(z.read(report.MAIN)).find(W+"body") for z in (src, out)]
                    for i, (a, b) in enumerate(zip(old, new, strict=True), 1):
                        if i in ids:
                            for run in a.findall(W+"r"):
                                props = run.find(W+"rPr")
                                if props is None:
                                    props = ET.Element(W+"rPr")
                                    run.insert(0, props)
                                sz = props.find(W+"sz")
                                if sz is None:
                                    sz = ET.SubElement(props, W+"sz")
                                sz.set(W+"val", "24")
                        self.assertEqual(ET.tostring(a), ET.tostring(b))

    def test_stale_rule_or_doc(self):
        with self.assertRaises(ValueError):
            report.apply(self.raw, dict(self.rule, size_pt=14), self.rev, [2], self.out)
        with self.assertRaises(ValueError):
            report.apply(self.raw, self.rule, "stale", [2], self.out)
        self.assertFalse(self.out.exists())

    def test_skip_title_and_caption(self):
        for ids in [[1], [5], [2, 99]]:
            with self.assertRaises(ValueError):
                report.apply(self.raw, self.rule, self.rev, ids, self.out)
        self.assertFalse(self.out.exists())

    def test_refuse_overwrite(self):
        self.out.write_bytes(b"original")
        with self.assertRaises(FileExistsError):
            report.apply(self.raw, self.rule, self.rev, [2], self.out)
        self.assertEqual(self.out.read_bytes(), b"original")

    def test_rule_and_manifest(self):
        rule = report.get_rules(ROOT / "references/demo.json")
        self.assertIn("size_pt", rule)
        bad = self.out.with_suffix(".json")
        bad.write_text(json.dumps(dict(rule, size_pt=12.3)), encoding="utf8")
        with self.assertRaises(ValueError):
            report.get_rules(bad)
        manifest = (ROOT / "SKILL.md").read_text(encoding="utf8")
        self.assertTrue(manifest.startswith("---\nname: " + ROOT.name + "\ndescription: "))
        self.assertIn("\n---\n", manifest)
