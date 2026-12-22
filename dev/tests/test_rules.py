import ast
import json
import re
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1] / "haut-report-assistant"
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))
import rules  # noqa: E402

EXPECTED_CORE = frozenset(
    {
        "heading_1",
        "heading_2",
        "heading_3",
        "heading_4",
        "body",
        "code",
        "figure",
        "figure_caption",
        "table",
        "table_caption",
        "table_text",
        "toc_title",
        "toc_body",
        "references_title",
        "references_body",
    }
)
EXPECTED_PROTECTED = frozenset({"header", "footer"})
EVIDENCE_KEYS = {
    "id",
    "object_id",
    "section",
    "key",
    "value",
    "raw",
    "origin",
    "source",
    "locator",
    "overridden_by",
}
CONFLICT_KEYS = {"id", "object_id", "section", "key", "reason", "candidates"}
CANDIDATE_KEYS = {"evidence_id", "value", "raw", "origin", "source", "locator"}


def _ev(
    ev_id: str,
    object_id: str,
    section: str,
    key: str,
    value,
    raw: str,
    origin: str = "explicit",
    source: str = "F10.docx",
    locator: str = "p:97",
    overridden_by=None,
    **extra,
) -> dict:
    item = {
        "id": ev_id,
        "object_id": object_id,
        "section": section,
        "key": key,
        "value": value,
        "raw": raw,
        "origin": origin,
        "source": source,
        "locator": locator,
        "overridden_by": overridden_by,
    }
    item.update(extra)
    return item


class TestRulesTask3(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = Path(tmp.name)

    def _write_json(self, name: str, payload, *, encoding: str = "utf-8") -> Path:
        path = self.tmp / name
        path.write_text(json.dumps(payload, ensure_ascii=False), encoding=encoding)
        return path

    def test_catalog_matches_format_guide_and_three_tier_partition(self):
        guide = (ROOT / "references" / "format-guide.md").read_text(encoding="utf-8")
        guide_ids = re.findall(r"^## \d{2} [^（]+（([^）]+)）", guide, re.M)
        self.assertEqual(len(guide_ids), 55)
        self.assertEqual(len(set(guide_ids)), 55)

        self.assertEqual(len(rules.OBJECT_CATALOG), 55)
        self.assertEqual(set(rules.OBJECT_CATALOG), set(guide_ids))
        for oid in rules.OBJECT_CATALOG:
            self.assertNotIn(".", oid)

        self.assertEqual(len(rules.CORE_OBJECTS), 15)
        self.assertEqual(set(rules.CORE_OBJECTS), EXPECTED_CORE)
        self.assertEqual(len(rules.PROTECTED_READONLY_OBJECTS), 2)
        self.assertEqual(set(rules.PROTECTED_READONLY_OBJECTS), EXPECTED_PROTECTED)
        self.assertEqual(len(rules.RECOGNIZE_ONLY_OBJECTS), 38)

        self.assertTrue(rules.CORE_OBJECTS.isdisjoint(rules.PROTECTED_READONLY_OBJECTS))
        self.assertTrue(rules.CORE_OBJECTS.isdisjoint(rules.RECOGNIZE_ONLY_OBJECTS))
        self.assertTrue(rules.PROTECTED_READONLY_OBJECTS.isdisjoint(rules.RECOGNIZE_ONLY_OBJECTS))
        self.assertEqual(
            rules.CORE_OBJECTS | rules.PROTECTED_READONLY_OBJECTS | rules.RECOGNIZE_ONLY_OBJECTS,
            rules.OBJECT_CATALOG,
        )

        self.assertEqual(rules.object_mode("body"), "core")
        self.assertEqual(rules.object_mode("header"), "protected_readonly")
        self.assertEqual(rules.object_mode("footer"), "protected_readonly")
        self.assertEqual(rules.object_mode("cover_title"), "recognize_only")
        with self.assertRaises(ValueError):
            rules.object_mode("body.text")
        with self.assertRaises(ValueError):
            rules.object_mode("nonexistent_object")

    def test_rules_module_uses_stdlib_only(self):
        source_path = SCRIPTS / "rules.py"
        tree = ast.parse(source_path.read_text(encoding="utf-8"), filename=str(source_path))
        imported = set()
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    imported.add(alias.name.split(".", 1)[0])
            elif isinstance(node, ast.ImportFrom) and node.module:
                imported.add(node.module.split(".", 1)[0])
        self.assertTrue(
            imported <= sys.stdlib_module_names,
            f"检测到非标准库导入: {sorted(imported - sys.stdlib_module_names)}",
        )

    def test_empty_and_three_state_resolution_and_minimal_contract(self):
        empty = rules.resolve_rules([])
        self.assertEqual(empty, {"objects": {}, "evidences": [], "conflicts": []})
        self.assertNotIn("pending", empty)

        evidences = [
            _ev("e1", "heading_3", "format", "bold", False, "不加粗", "explicit", "F10.docx", "p:148"),
            _ev(
                "e2",
                "heading_2",
                "format",
                "space_before",
                None,
                "—",
                "explicit",
                "F06.pdf",
                "第1页二级标题行",
                ambiguous=True,
            ),
            _ev(
                "e3",
                "heading_2",
                "format",
                "space_after",
                False,
                "—",
                "explicit",
                "F06.pdf",
                "第1页二级标题行",
            ),
            _ev(
                "e4",
                "heading_2",
                "format",
                "size_pt",
                0,
                "-",
                "explicit",
                "F06.pdf",
                "第1页二级标题行",
            ),
            _ev(
                "e5",
                "toc_title",
                "constraints",
                "blank_before",
                None,
                "–",
                "explicit",
                "F06.pdf",
                "第1页",
            ),
        ]
        res = rules.resolve_rules(evidences)
        self.assertEqual(set(res.keys()), {"objects", "evidences", "conflicts"})
        self.assertNotIn("pending", res)

        # 未规定键不出现；明确关闭 False 严格保留
        self.assertIs(res["objects"]["heading_3"]["format"]["bold"], False)
        self.assertNotIn("size_pt", res["objects"]["heading_3"]["format"])
        self.assertNotIn("heading_2", res["objects"])
        self.assertNotIn("toc_title", res["objects"])

        # 四条歧义均进入 conflicts，不得转为 false 或 0
        self.assertEqual(len(res["conflicts"]), 4)
        conflict_by_key = {(c["object_id"], c["key"]): c for c in res["conflicts"]}
        for target_key, expected_raw in [
            (("heading_2", "space_before"), "—"),
            (("heading_2", "space_after"), "—"),
            (("heading_2", "size_pt"), "-"),
            (("toc_title", "blank_before"), "–"),
        ]:
            cf = conflict_by_key[target_key]
            self.assertEqual(set(cf.keys()), CONFLICT_KEYS)
            self.assertEqual(cf["reason"], "ambiguous_value")
            self.assertEqual(len(cf["candidates"]), 1)
            cand = cf["candidates"][0]
            self.assertEqual(set(cand.keys()), CANDIDATE_KEYS)
            self.assertEqual(cand["raw"], expected_raw)
            self.assertIsNone(cand["value"])

        # 顶层 evidences 严格遵守最小字段契约（无多余 ambiguous 键）
        self.assertEqual(len(res["evidences"]), 5)
        for item in res["evidences"]:
            self.assertEqual(set(item.keys()), EVIDENCE_KEYS)
        ev_map = {e["id"]: e for e in res["evidences"]}
        self.assertIsNone(ev_map["e3"]["value"])
        self.assertIsNone(ev_map["e4"]["value"])

    def test_explicit_priority_implicit_fallback_and_conflicts(self):
        evidences = [
            # Java 模板 ¶97：明文小三(15) 优先于 隐式自身(12)
            _ev("h1-exp", "heading_1", "format", "size_pt", 15, "小三", "explicit", "F10.docx", "p:97"),
            _ev("h1-imp", "heading_1", "format", "size_pt", 12, "自身12磅", "implicit", "F10.docx", "p:97"),
            # 明文 15 与 15.0 一致
            _ev("h1-exp2", "heading_1", "format", "size_pt", 15.0, "15磅", "explicit", "F06.pdf", "第1页"),
            # 显式 False 不被隐式 True 覆盖
            _ev("h3-exp", "heading_3", "format", "bold", False, "不加粗", "explicit", "F10.docx", "p:148"),
            _ev("h3-imp", "heading_3", "format", "bold", True, "加粗", "implicit", "F10.docx", "p:148"),
            # 仅有 implicit（且覆盖 inferred）
            _ev("b-imp", "body", "format", "font_zh", "宋体", "宋体", "implicit", "F10.docx", "p:94"),
            _ev("b-inf", "body", "format", "font_zh", "黑体", "推测黑体", "inferred", "F10.docx", "p:94"),
            # 跨材料 explicit 冲突：16 vs 15
            _ev("toc-16", "toc_title", "format", "size_pt", 16, "三号", "explicit", "F01.docx", "p:72"),
            _ev("toc-15", "toc_title", "format", "size_pt", 15, "小三", "explicit", "F07.pdf", "第1页"),
            # 仅有 inferred 未确认
            _ev("fig-inf", "figure", "constraints", "starts_new_page", True, "猜测另起页", "inferred", "F05.pdf", "第2页"),
            # 跨材料 implicit 冲突
            _ev("tab-imp1", "table_text", "format", "size_pt", 9, "9磅", "implicit", "F11.doc", "表1"),
            _ev("tab-imp2", "table_text", "format", "size_pt", 10.5, "五号", "implicit", "F14.doc", "表1"),
        ]
        res = rules.resolve_rules(evidences)

        self.assertEqual(res["objects"]["heading_1"]["format"]["size_pt"], 15)
        self.assertIs(res["objects"]["heading_3"]["format"]["bold"], False)
        self.assertEqual(res["objects"]["body"]["format"]["font_zh"], "宋体")
        self.assertNotIn("size_pt", res["objects"].get("toc_title", {}).get("format", {}))
        self.assertNotIn("starts_new_page", res["objects"].get("figure", {}).get("constraints", {}))
        self.assertNotIn("size_pt", res["objects"].get("table_text", {}).get("format", {}))

        ev_map = {e["id"]: e for e in res["evidences"]}
        self.assertEqual(ev_map["h1-imp"]["overridden_by"], "h1-exp")
        self.assertIsNone(ev_map["h1-exp"]["overridden_by"])
        self.assertEqual(ev_map["h3-imp"]["overridden_by"], "h3-exp")
        self.assertEqual(ev_map["b-inf"]["overridden_by"], "b-imp")

        cf_map = {(c["object_id"], c["key"]): c for c in res["conflicts"]}
        self.assertEqual(set(cf_map.keys()), {("toc_title", "size_pt"), ("figure", "starts_new_page"), ("table_text", "size_pt")})
        self.assertEqual(cf_map[("toc_title", "size_pt")]["reason"], "explicit_conflict")
        self.assertEqual(len(cf_map[("toc_title", "size_pt")]["candidates"]), 2)
        self.assertEqual(cf_map[("figure", "starts_new_page")]["reason"], "inferred_unconfirmed")
        self.assertEqual(cf_map[("table_text", "size_pt")]["reason"], "explicit_conflict")

    def test_validation_rejects_bad_values_and_loads_v1_and_v2(self):
        # v0.1 演示规则兼容读取
        demo_path = ROOT / "references" / "demo.json"
        demo_raw = json.loads(demo_path.read_text(encoding="utf-8-sig"))
        self.assertTrue(rules.is_v1_rule_dict(demo_raw))
        v1 = rules.load_rules(demo_path)
        self.assertEqual(set(v1.keys()), {"objects", "evidences", "conflicts"})
        self.assertEqual(v1["objects"]["body"]["format"]["size_pt"], 12)
        self.assertEqual(v1["conflicts"], [])
        self.assertEqual(len(v1["evidences"]), 1)
        self.assertEqual(v1["evidences"][0]["source"], demo_raw["source"])
        self.assertFalse(rules.is_v1_rule_dict(v1))

        # UTF-8-BOM 兼容读取
        bom_path = self._write_json("v1_bom.json", {"source": "BOM测试", "size_pt": 10.5}, encoding="utf-8-sig")
        self.assertEqual(rules.load_rules(bom_path)["objects"]["body"]["format"]["size_pt"], 10.5)

        # v0.2 JSON 往返校验
        v2_doc = rules.resolve_rules(
            [_ev("e1", "body", "format", "size_pt", 12, "小四", "explicit", "F06.pdf", "第1页")]
        )
        v2_path = self._write_json("v2.json", v2_doc)
        self.assertEqual(rules.load_rules(v2_path), v2_doc)

        # 拒绝含 pending 的 v0.2 JSON
        bad_pending = dict(v2_doc, pending=[])
        with self.assertRaises(ValueError):
            rules.load_rules(self._write_json("pending.json", bad_pending))

        # 非法 v0.1 JSON
        for idx, payload in enumerate(
            [
                {"source": "x", "size_pt": 12.3},
                {"source": "  ", "size_pt": 12},
                {"source": "x", "size_pt": True},
                {"source": "x", "size_pt": 0},
                {"source": "x", "size_pt": 1638.5},
                {"source": "x", "size_pt": 12, "extra": 1},
            ]
        ):
            with self.subTest(v1_bad=payload):
                with self.assertRaises(ValueError):
                    rules.load_rules(self._write_json(f"bad_v1_{idx}.json", payload))

        # 非法 size_pt 与非法字段拒绝
        for bad_size in [0, 0.5, 1638.5, 12.3, True, False, "12", float("nan"), float("inf")]:
            with self.subTest(bad_size=bad_size):
                with self.assertRaises(ValueError):
                    rules.resolve_rules([_ev("s1", "body", "format", "size_pt", bad_size, "bad")])

        bad_evidences = [
            _ev("u1", "unknown_obj", "format", "size_pt", 12, "12"),
            _ev("u2", "body.sub", "format", "size_pt", 12, "12"),
            _ev("u3", "body", "format", "no_such_key", 12, "12"),
            _ev("u4", "body", "constraints", "size_pt", 12, "12"),
            _ev("u5", "body", "format", "starts_new_page", True, "另起页"),
            _ev("u6", "body", "other_sec", "size_pt", 12, "12"),
            _ev("u7", "body", "format", "size_pt", 12, "12", origin="guess"),
            _ev("u8", "body", "format", "size_pt", 12, "12", source=""),
            _ev("u9", "body", "format", "size_pt", 12, "12", locator=""),
            _ev("", "body", "format", "size_pt", 12, "12"),
            _ev("u10", "body", "format", "size_pt", 12, 123),
        ]
        for bad in bad_evidences:
            with self.subTest(bad_ev=bad):
                with self.assertRaises(ValueError):
                    rules.resolve_rules([bad])

        # 重复证据 id
        with self.assertRaises(ValueError):
            rules.resolve_rules(
                [
                    _ev("dup", "body", "format", "size_pt", 12, "12"),
                    _ev("dup", "heading_1", "format", "size_pt", 15, "15"),
                ]
            )

        # bool 与 int 严格区分（False != 0, True != 1）
        conflict_bool_int = rules.resolve_rules(
            [
                _ev("bi1", "heading_1", "format", "bold", False, "否"),
                _ev("bi2", "heading_1", "format", "bold", 0, "0"),
            ]
        )
        self.assertEqual(len(conflict_bool_int["conflicts"]), 1)
        self.assertEqual(conflict_bool_int["conflicts"][0]["reason"], "explicit_conflict")
        self.assertNotIn("bold", conflict_bool_int["objects"].get("heading_1", {}).get("format", {}))
