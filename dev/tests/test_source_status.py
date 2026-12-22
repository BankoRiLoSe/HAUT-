"""R2: review must not silently promote an unconfirmed PDF requirement."""
import unittest
from unittest.mock import patch

from test_report_v2 import _make_docx, _make_rules, report


class SourceStatus(unittest.TestCase):
    def setUp(self):
        self.raw = _make_docx('<w:p><w:r><w:rPr><w:sz w:val="44"/></w:rPr><w:t>正文</w:t></w:r></w:p>')
        self.targets = {"p:1": "body"}
        self.rules = _make_rules({"size_pt": 12})
        self.ev = self.rules["evidences"][0]
        self.ev.update(source="字号.PDF", raw="小4号字")

    def review(self, sources=None):
        return report.review(self.raw, self.rules, self.targets, sources)

    def test_confirmed(self):
        version = self.review()["rules_revision"]
        row = self.review({"rules_revision": version, "ids": ["ev-1"]})["issues"][0]
        self.assertEqual((row["actual"], row["expected"]), (22, 12))
        self.assertTrue(row["selectable"])
        self.assertEqual(row["evidence"]["raw"], "小4号字")

    def test_preview(self):
        result = self.review()
        self.assertEqual(result["issues"][0]["status"], "pending_source")
        self.assertEqual(result["summary"]["different"], 0)
        self.assertFalse(result["issues"][0]["selectable"])

    def test_invalid_evidence(self):
        self.rules["evidences"].append(dict(self.ev, id="second", value=15, raw="小三"))
        self.assertEqual(self.review()["rule_diagnostics"][0]["reason"], "conflict")
        self.rules["evidences"].clear()
        result = self.review()
        self.assertTrue(result["rule_diagnostics"])
        self.assertFalse(result["issues"])

    def test_explicit_wins(self):
        self.ev.update(source="要求.docx")
        sample = dict(self.ev, id="sample", value=15, origin="implicit", source="模板.docx")
        self.rules["evidences"].insert(0, sample)
        self.assertEqual(self.review()["issues"][0]["evidence"]["id"], "ev-1")
        self.ev.update(origin="implicit", raw="实测12磅")
        self.rules["evidences"].remove(sample)
        self.assertEqual(self.review()["issues"][0]["evidence"]["value"], 12)

    def test_versions(self):
        with patch.object(report, "apply_v2") as write:
            preview = self.review()
            version = preview["rules_revision"]
            approved = self.review({"rules_revision": version, "ids": ["ev-1"]})
            self.assertNotEqual(preview["revision"], approved["revision"])
            for ids in (["ev-1", "ev-1"], ["unknown"]):
                with self.assertRaises(ValueError):
                    self.review({"rules_revision": version, "ids": ids})
            self.ev["locator"] = "其他来源"
            with self.assertRaises(ValueError):
                self.review({"rules_revision": version, "ids": ["ev-1"]})
            write.assert_not_called()
