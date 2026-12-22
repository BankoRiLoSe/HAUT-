"""Synthetic checks for student-facing results. No student files required."""
import json
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "haut-report-assistant/scripts"))
import report


def issue(n=1, **values):
    return dict({"node_id": f"p:{n}", "object_id": "body", "item": n,
                 "key": "size_pt", "status": "different", "selectable": True,
                 "preview": "示例", "actual": 22, "expected": 12,
                 "evidence": {"source": "规范.pdf", "locator": "第 1 页 正文",
                              "raw": "小4号字", "origin": "explicit"}}, **values)


def student(issues, blocks=(), targets=None):
    return report.student_view({"issues": issues}, blocks, targets)


class StudentReviewTest(unittest.TestCase):
    def test_evidence_and_anchor(self):
        view = student([issue()], [{"id": "p:0", "text": "第一章 引言"},
                                   {"id": "p:1", "text": "示例"}], {"p:0": "heading_1"})
        row = view["rows"][0]
        for part in ("第一章 引言", "示例", "规范.pdf", "第 1 页 正文", "小4号字", "22 磅", "小四"):
            self.assertIn(part, str(row))
        self.assertEqual(row["编号"], 1)

    def test_no_invented_page_or_evidence(self):
        row = student([issue(evidence=None)])["rows"][0]
        self.assertNotIn("页", row["位置"])
        self.assertIn("缺", row["依据"])

    def test_source_text(self):
        source = {"source": "教案.docx", "locator": "示范段", "origin": "explicit"}
        self.assertIn("原文缺失", student([issue(evidence=source)])["rows"][0]["依据"])
        source.update(origin="implicit", value=12)
        row = student([issue(evidence=source)])["rows"][0]
        self.assertIn("实测", row["依据"])
        self.assertNotIn("原文", row["依据"])

    def test_repeat_blank_and_table(self):
        blocks = [{"id": "p:1", "text": "重复"}, {"id": "p:2", "text": "重复"},
                  {"id": "p:3", "text": ""}, {"id": "p:4", "text": "目录"},
                  {"id": "t:2/r:1/c:3/p:1", "text": "价格",
                   "location": {"table_id": 2, "row": 1, "col": 3}}]
        rows = student([issue(n, node_id=b["id"], preview=b["text"])
                        for n, b in enumerate(blocks, 1)], blocks)["rows"]
        self.assertNotEqual(rows[0]["位置"], rows[1]["位置"])
        self.assertIn("目录", rows[2]["位置"])
        self.assertIn("第 1 行第 3 列", rows[4]["位置"])
        self.assertNotIn("表 2.", rows[4]["位置"])

    def test_count_and_plain_word_terms(self):
        items = [issue(), issue(2, node_id="p:1", key="font_en", actual="TNR", expected="黑体"),
                 issue(3, key="special_indent", actual={"type": "firstLine", "twips": 420},
                       expected={"type": "firstLine", "chars": 2},
                       status="needs_confirm", selectable=False, reason="unit_mismatch")]
        view = student(items)
        self.assertEqual(view["counts"]["差异位置"], 1)
        self.assertEqual(view["counts"]["差异项"], 2)
        self.assertEqual(view["counts"]["待确认"], 1)
        text = json.dumps(view, ensure_ascii=False)
        for term in ("21 磅", "首行缩进 2 字符", "Times New Roman"):
            self.assertIn(term, text)
        for term in ("p:1", "TNR", "firstLine", "缇", "twips", "special_indent"):
            self.assertNotIn(term, text)

    def test_groups_and_uncertainty(self):
        rows = [issue(), issue(2), issue(3, status="pending_source", selectable=False)]
        view = student(rows)
        self.assertEqual(view["groups"][0]["编号"], [1, 2])
        self.assertEqual(view["counts"]["差异类别"], 1)
        self.assertEqual(view["counts"]["待确认来源"], 1)
        self.assertNotIn("已通过", str(student([])))

    def test_word_spacing(self):
        for value, expected in [({"line": 240, "multiple": 1.0}, "单倍行距"),
                                ({"type": "exact", "pt": 18}, "固定值 18 磅"),
                                ({"multiple": 1.5}, "1.5 倍行距")]:
            self.assertEqual(report._word_value("line_spacing", value), expected)
        self.assertEqual(report._word_value("space_after", {"lines": 0.5}), "0.5 行")
        self.assertEqual(report._word_value("alignment", "both"), "两端对齐")

    def test_mixed_and_alternate_unit_fields(self):
        self.assertEqual(report._word_value("font_zh", "mixed"), "同段存在多种格式")
        self.assertEqual(report._word_value("left_indent", {"unit": "char", "value": 2}), "2 字符")
        self.assertEqual(report._word_value("space_before", {"unit": "twip", "value": 156}), "7.8 磅")
        self.assertIn("未设置", report._word_value("special_indent", None))
        self.assertEqual(report._word_value("font_en", "TNR"), "Times New Roman")
        self.assertIn("待确认来源", student([issue(status="needs_confirm", source_pending=True,
                                                selectable=False)])["rows"][0]["操作"])
