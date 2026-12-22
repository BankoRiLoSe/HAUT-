"""R1: document format is measured independently of the expected values."""
import unittest
from unittest.mock import patch

import test_report_v2 as fixtures
from test_report_v2 import _make_docx, _make_rules, report


class EffectiveFormat(unittest.TestCase):
    def check(self, fmt, base="Normal", direct="", default=""):
        styles = fixtures.STYLES_XML.decode().replace('w:val="left"', 'w:val="both"')
        styles = styles.replace("<w:docDefaults>", "<w:docDefaults>" + default)
        heading = ('<w:style w:type="paragraph" w:styleId="Heading">'
                   f'<w:basedOn w:val="{base}"/></w:style>')
        with patch.object(fixtures, "STYLES_XML", styles.replace("</w:styles>", heading + "</w:styles>").encode()):
            raw = _make_docx(f'<w:p><w:pPr><w:pStyle w:val="Heading"/>{direct}</w:pPr>'
                             '<w:r><w:t>第1章</w:t></w:r></w:p>')
        rules = _make_rules({}, {"heading_1": {"format": fmt}})
        result = report.check_v2(raw, rules, {"p:1": "heading_1"})
        return {issue["key"]: issue for issue in result["issues"]}

    def test_based_on(self):
        issue = self.check({"alignment": "left"})["alignment"]
        self.assertEqual((issue["actual"], issue["status"]), ("both", "different"))

    def test_empty_template(self):
        self.assertFalse(self.check({}))

    def test_missing_or_cyclic_base(self):
        default = '<w:pPrDefault><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrDefault>'
        for base in ("Missing", "Heading"):
            with self.subTest(base=base):
                issue = self.check({"alignment": "left"}, base=base, default=default)["alignment"]
                self.assertEqual(issue["status"], "needs_confirm")
                self.assertEqual(issue["reason"], "unresolved_alignment")

    def test_incomparable_units(self):
        fmt = {"special_indent": {"type": "firstLine", "chars": 2}, "space_before": {"lines": .5}}
        issues = self.check(fmt, direct='<w:ind w:firstLine="420"/><w:spacing w:before="156"/>')
        for key in fmt:
            self.assertEqual(issues[key]["status"], "needs_confirm")
            self.assertEqual(issues[key]["reason"], "unit_mismatch")

    def test_direct_wins(self):
        with patch.object(report, "apply_v2") as write:
            issue = self.check({"alignment": "left"}, direct='<w:jc w:val="left"/>')["alignment"]
            self.assertEqual(issue["status"], "match")
            write.assert_not_called()

    def test_unsupported_alignment(self):
        issue = self.check({"alignment": "left"}, direct='<w:jc w:val="unknown"/>')["alignment"]
        self.assertEqual(issue["status"], "needs_confirm")
