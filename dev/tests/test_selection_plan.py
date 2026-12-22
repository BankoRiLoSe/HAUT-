"""R4: explicit, reproducible per-attribute plans."""
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from test_report_v2 import _make_docx, _make_rules, report


def scenario():
    raw = _make_docx('<w:p><w:pPr><w:ind w:firstLine="420"/></w:pPr>'
                     '<w:r><w:rPr><w:sz w:val="44"/></w:rPr><w:t>保留原文</w:t></w:r></w:p>')
    rules = _make_rules({"size_pt": 12, "line_spacing": {"type": "multiple", "value": 1.5},
                         "alignment": "left"})
    targets = {"p:1": "body"}
    result = report.review(raw, rules, targets)
    ids = {i["key"]: i["item"] for i in result["issues"]}
    return raw, rules, targets, result["revision"], ids


class SelectionPlan(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.out = Path(tmp.name) / "copy.docx"
        self.raw, self.rules, self.targets, self.rev, self.ids = scenario()

    def plan(self, items):
        return report.plan(self.raw, self.rules, self.rev, items, self.out, self.targets)

    def test_one_property(self):
        chosen = self.plan([self.ids["size_pt"]])
        self.assertEqual([a["key"] for a in chosen["actions"]], ["size_pt"])
        self.assertEqual([r["编号"] for r in chosen["summary"]["retained"]], [self.ids["line_spacing"]])
        self.assertFalse(self.out.exists())

    def test_empty_selection(self):
        self.assertEqual(self.plan([])["status"], "cancelled")
        self.assertFalse(self.out.exists())

    def test_reject_invalid(self):
        item = self.ids["size_pt"]
        with patch.object(report, "apply_v2") as write:
            for ids in ([item, item], [item, 999], [True], [self.ids["alignment"]]):
                with self.assertRaises(ValueError):
                    self.plan(ids)
            write.assert_not_called()

    def test_expanded_category(self):
        items = [self.ids["size_pt"], self.ids["line_spacing"]]
        self.assertEqual(self.plan(items), self.plan(items[::-1]))

    def test_changed_input(self):
        with patch.object(report, "apply_v2") as write:
            for raw, targets in ((self.raw, {}), (_make_docx("<w:p/>"), self.targets)):
                with self.assertRaises(ValueError):
                    report.plan(raw, self.rules, self.rev, [self.ids["size_pt"]], self.out, targets)
            write.assert_not_called()


    def test_protected_blank_without_blank_rule(self):
        raw = _make_docx('<w:p><w:pPr><w:rPr><w:sz w:val="44"/></w:rPr><w:sectPr/></w:pPr></w:p>')
        rules = _make_rules({"size_pt": 12})
        result = report.review(raw, rules, self.targets)
        self.assertFalse(result["issues"][0]["selectable"])
        with self.assertRaises(ValueError):
            report.plan(raw, rules, result["revision"], [result["issues"][0]["item"]],
                        self.out, self.targets)

    def test_unknown_actual_is_not_a_difference(self):
        raw = _make_docx('<w:p><w:pPr><w:pStyle w:val="missing"/></w:pPr>'
                         '<w:r><w:t>正文</w:t></w:r></w:p>')
        rules = _make_rules({"color": "FF0000", "line_spacing": {"type": "multiple", "value": 1.5}})
        result = report.review(raw, rules, self.targets)
        for issue in result["issues"]:
            self.assertEqual(issue["status"], "needs_confirm")
            self.assertFalse(issue["selectable"])
