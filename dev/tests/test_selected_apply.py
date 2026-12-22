"""R5: re-evaluate plans before writing and constrain changes to selected properties."""
import contextlib
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from test_report_v2 import W, _make_docx, _make_rules, report
from test_selection_plan import scenario


class SelectedApply(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.out = Path(tmp.name) / "copy.docx"
        self.raw, self.rules, self.targets, self.rev, self.ids = scenario()
        self.document = report.plan(self.raw, self.rules, self.rev, [self.ids["size_pt"]],
                                    self.out, self.targets)

    def apply(self):
        return report.apply_plan(self.raw, self.rules, self.rev, self.document,
                                 self.document["plan_id"], self.out, self.targets)

    def test_one_attribute(self):
        original = self.raw
        result = self.apply()
        self.assertTrue(result["verified"])
        self.assertEqual(self.raw, original)
        with ZipFile(self.out) as z:
            doc = ET.fromstring(z.read("word/document.xml"))
        self.assertEqual(doc.find(".//" + W + "sz").get(W + "val"), "24")
        self.assertEqual(doc.find(".//" + W + "ind").get(W + "firstLine"), "420")
        self.assertEqual(doc.find(".//" + W + "t").text, "保留原文")
        self.assertIsNone(doc.find(".//" + W + "spacing"))

    def test_confirmation_and_mutual_exclusion(self):
        with self.assertRaises(ValueError):
            report.apply_plan(self.raw, self.rules, self.rev, self.document, "",
                              self.out, self.targets)
        with contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
            report.main(["apply", "in.docx", "--rules", "rule.json", "--revision", self.rev,
                         "--plan", "p.json", "--ids", "p:1", "--out", str(self.out)])
        self.assertFalse(self.out.exists())

    def test_reject_tamper_and_recheck_failure(self):
        self.document["actions"][0]["key"] = "line_spacing"
        with self.assertRaises(ValueError):
            self.apply()
        self.document["actions"][0]["key"] = "size_pt"
        with patch.object(report, "_apply_p0_attr"), self.assertRaises(ValueError):
            self.apply()
        self.assertFalse(self.out.exists())
        self.out.write_bytes(b"existing")
        with self.assertRaises(FileExistsError):
            self.apply()
        self.assertEqual(self.out.read_bytes(), b"existing")

    def test_blank_mapping_and_protected(self):
        self.raw = _make_docx('<w:p/><w:p/><w:p><w:pPr><w:sectPr/></w:pPr></w:p>'
                              '<w:p><w:r><w:t>后续</w:t></w:r></w:p>')
        self.rules = _make_rules({"size_pt": 12}, {"document": {"constraints": {"extra_blank_lines": True}}})
        self.targets = {"p:1": "body", "p:4": "body"}
        checked = report.review(self.raw, self.rules, self.targets)
        self.rev = checked["revision"]
        by_key = {(i["node_id"], i["key"]): i["item"] for i in checked["issues"]}
        delete = by_key["p:1", "consecutive_blank"]
        for ids in ([delete, by_key["p:1", "size_pt"]], [by_key["p:3", "protected_blank"]]):
            with self.assertRaises(ValueError):
                report.plan(self.raw, self.rules, self.rev, ids, self.out, self.targets)
        self.document = report.plan(self.raw, self.rules, self.rev,
                                    [delete, by_key["p:4", "size_pt"]], self.out, self.targets)
        summary = self.document["summary"]
        self.assertEqual(summary["retained"], [])
        self.assertEqual([r["编号"] for r in summary["随空段删除"]], [by_key["p:1", "size_pt"]])
        self.assertEqual([r["编号"] for r in summary["未直接修改，重新核对"]],
                         [by_key["p:2", "consecutive_blank"]])
        result = self.apply()
        self.assertEqual(result["deleted"], ["p:1"])
        for key in ("随空段删除", "未直接修改，重新核对"):
            self.assertEqual(result["student"][key], summary[key])
        self.assertEqual(result["student"]["保留"], [])

    def test_single_postcheck_before_publication(self):
        seen = []
        check = report.check_v2
        def observe(raw, *a, **kw):
            if raw != self.raw:
                self.assertFalse(self.out.exists())
                seen.append(raw)
            return check(raw, *a, **kw)
        with patch.object(report, "check_v2", side_effect=observe):
            self.apply()
        self.assertEqual(seen, [self.out.read_bytes()])
