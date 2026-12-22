import ast
import copy
import json
import re
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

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

    def test_load_full_blank_template_preserves_bytes_and_roundtrip(self):
        template_path = ROOT / "references" / "format-template.json"
        before_bytes = template_path.read_bytes()
        loaded = rules.load_rules(template_path)
        self.assertEqual(set(loaded.keys()), {"objects", "evidences", "conflicts"})
        self.assertEqual(len(loaded["objects"]), 55)
        self.assertEqual(loaded["evidences"], [])
        self.assertEqual(loaded["conflicts"], [])
        self.assertIsNone(loaded["objects"]["body"]["format"]["size_pt"])
        self.assertEqual(rules._validate_v2_doc(loaded), loaded)
        self.assertEqual(template_path.read_bytes(), before_bytes)

    def test_validate_v2_doc_accepts_blanks_zeros_false_and_extensions(self):
        doc = {
            "objects": {
                "body": {
                    "format": {
                        "size_pt": 12,
                        "bold": False,
                        "space_before": 0,
                        "font_zh": None,
                        "size_ppt": 14,
                    },
                    "constraints": {},
                },
                "heading_1": {},
                "custom_callout": {
                    "format": {"border_style": "dashed", "padding_px": None},
                    "constraints": {"custom_rule": True},
                },
            },
            "evidences": [
                _ev("e1", "body", "format", "size_pt", 12, "小四"),
                _ev("e2", "body", "format", "size_ppt", 14, "扩展字段"),
                _ev("e3", "custom_callout", "format", "border_style", "dashed", "虚线框"),
            ],
            "conflicts": [],
        }
        validated = rules._validate_v2_doc(doc)
        self.assertEqual(validated, doc)
        self.assertIs(validated["objects"]["body"]["format"]["bold"], False)
        self.assertEqual(validated["objects"]["body"]["format"]["space_before"], 0)
        self.assertIsNot(validated["objects"]["body"]["format"]["space_before"], False)
        self.assertIsNone(validated["objects"]["body"]["format"]["font_zh"])
        self.assertEqual(validated["objects"]["body"]["format"]["size_ppt"], 14)
        self.assertEqual(validated["objects"]["body"]["format"]["size_pt"], 12)
        self.assertEqual(validated["objects"]["heading_1"], {})
        self.assertEqual(validated["objects"]["custom_callout"]["format"]["border_style"], "dashed")
        # 严格执行词表与 resolve_rules 保护未被放宽
        self.assertEqual(len(rules.OBJECT_CATALOG), 55)
        self.assertNotIn("custom_callout", rules.OBJECT_CATALOG)
        self.assertNotIn("size_ppt", rules.FORMAT_KEYS)
        with self.assertRaises(ValueError):
            rules.resolve_rules([_ev("x1", "custom_callout", "format", "border_style", "dashed", "x")])

    def test_load_rules_rejects_invalid_known_values_with_path_and_accepts_boundary_sizes(self):
        # 合法边界字号：1、10.5、1638
        for valid_size in (1, 10.5, 1638):
            with self.subTest(valid_size=valid_size):
                p = self._write_json(
                    f"valid_sz_{valid_size}.json",
                    {
                        "objects": {"body": {"format": {"size_pt": valid_size}}},
                        "evidences": [_ev("e1", "body", "format", "size_pt", valid_size, str(valid_size))],
                        "conflicts": [],
                    },
                )
                loaded = rules.load_rules(p)
                self.assertEqual(loaded["objects"]["body"]["format"]["size_pt"], valid_size)

        # 非法字号、字符串加粗与非法分组必须抛 ValueError 且带字段路径
        bad_cases = [
            (
                {"objects": {"body": {"format": {"size_pt": 0}}}, "evidences": [], "conflicts": []},
                "objects.body.format.size_pt",
            ),
            (
                {"objects": {"body": {"format": {"size_pt": 1638.5}}}, "evidences": [], "conflicts": []},
                "objects.body.format.size_pt",
            ),
            (
                {"objects": {"body": {"format": {"size_pt": 12.25}}}, "evidences": [], "conflicts": []},
                "objects.body.format.size_pt",
            ),
            (
                {"objects": {"body": {"format": {"bold": "false"}}}, "evidences": [], "conflicts": []},
                "objects.body.format.bold",
            ),
            (
                {"objects": {"body": {"extra_group": {"size_pt": 12}}}, "evidences": [], "conflicts": []},
                "objects.body",
            ),
        ]
        for idx, (payload, expected_path) in enumerate(bad_cases):
            with self.subTest(bad_case=expected_path, idx=idx):
                p = self._write_json(f"bad_v2_{idx}.json", payload)
                with self.assertRaises(ValueError) as ctx:
                    rules.load_rules(p)
                self.assertIn(expected_path, str(ctx.exception))

    def test_load_rules_single_read_routing_and_duplicate_or_dangling_refs(self):
        demo_path = ROOT / "references" / "demo.json"
        v2_path = self._write_json(
            "v2_single_read.json",
            {
                "objects": {"body": {"format": {"size_pt": 12}}},
                "evidences": [_ev("e1", "body", "format", "size_pt", 12, "小四")],
                "conflicts": [],
            },
        )

        # 旧演示路径：读文件 1 次，调用 _validate_v2_doc 0 次
        real_read_text = Path.read_text
        with mock.patch.object(Path, "read_text", autospec=True, wraps=real_read_text) as spy_read, \
             mock.patch.object(rules, "_validate_v2_doc", wraps=rules._validate_v2_doc) as spy_val:
            res_v1 = rules.load_rules(demo_path)
            self.assertEqual(spy_read.call_count, 1)
            self.assertEqual(spy_val.call_count, 0)
            self.assertEqual(res_v1["objects"]["body"]["format"]["size_pt"], 12)

        # 标准三段式路径：读文件 1 次，调用 _validate_v2_doc 1 次
        with mock.patch.object(Path, "read_text", autospec=True, wraps=real_read_text) as spy_read, \
             mock.patch.object(rules, "_validate_v2_doc", wraps=rules._validate_v2_doc) as spy_val:
            res_v2 = rules.load_rules(v2_path)
            self.assertEqual(spy_read.call_count, 1)
            self.assertEqual(spy_val.call_count, 1)
            self.assertEqual(res_v2["objects"]["body"]["format"]["size_pt"], 12)

        # 重复证据 ID、自引用、悬空 overridden_by 与悬空 conflict evidence_id 均拒绝加载
        ref_bad_docs = [
            {
                "objects": {},
                "evidences": [
                    _ev("dup", "body", "format", "size_pt", 12, "12"),
                    _ev("dup", "heading_1", "format", "size_pt", 15, "15"),
                ],
                "conflicts": [],
            },
            {
                "objects": {},
                "evidences": [_ev("e1", "body", "format", "size_pt", 12, "12", overridden_by="e1")],
                "conflicts": [],
            },
            {
                "objects": {},
                "evidences": [_ev("e1", "body", "format", "size_pt", 12, "12", overridden_by="missing")],
                "conflicts": [],
            },
            {
                "objects": {},
                "evidences": [_ev("e1", "body", "format", "size_pt", 12, "12")],
                "conflicts": [
                    {
                        "id": "cf-1",
                        "object_id": "body",
                        "section": "format",
                        "key": "size_pt",
                        "reason": "explicit_conflict",
                        "candidates": [
                            {
                                "evidence_id": "missing_ev",
                                "value": 10.5,
                                "raw": "五号",
                                "origin": "explicit",
                                "source": "F1.docx",
                                "locator": "p:1",
                            }
                        ],
                    }
                ],
            },
        ]
        for idx, payload in enumerate(ref_bad_docs):
            with self.subTest(ref_bad=idx):
                p = self._write_json(f"ref_bad_{idx}.json", payload)
                with self.assertRaises(ValueError):
                    rules.load_rules(p)

    def test_prepare_rules_explicit_priority_implicit_fallback_and_unit_equivalence(self):
        doc = {
            "objects": {
                "heading_1": {"format": {"size_pt": 15}},
                "body": {
                    "format": {
                        "font_zh": "宋体",
                        "space_before": 0,
                        "left_indent": {"cm": 2},
                        "line_spacing": {"exact_pt": 20},
                    }
                },
            },
            "evidences": [
                _ev("h1-exp", "heading_1", "format", "size_pt", 15, "小三", "explicit", "F10.docx", "p:97"),
                _ev("h1-imp", "heading_1", "format", "size_pt", 12, "自身12磅", "implicit", "F10.docx", "p:97"),
                _ev("b-font-imp", "body", "format", "font_zh", "宋体", "实测宋体", "implicit", "F10.docx", "p:94"),
                _ev("b-sb-exp", "body", "format", "space_before", {"pt": 0}, "段前0磅", "explicit", "F06.pdf", "第1页"),
                _ev(
                    "b-li-exp",
                    "body",
                    "format",
                    "left_indent",
                    {"unit": "cm", "value": 2.0},
                    "左缩进2厘米",
                    "explicit",
                    "F06.pdf",
                    "第1页",
                ),
                _ev(
                    "b-ls-exp",
                    "body",
                    "format",
                    "line_spacing",
                    {"type": "exact", "pt": 20.0},
                    "固定值20磅",
                    "explicit",
                    "F06.pdf",
                    "第1页",
                ),
            ],
            "conflicts": [],
        }

        res = rules.prepare_rules(doc)
        self.assertEqual(set(res.keys()), {"effective", "raw", "diagnostics", "skipped"})
        self.assertEqual(res["diagnostics"], [])
        self.assertEqual(res["skipped"], [])
        self.assertEqual(res["effective"]["conflicts"], [])

        # 完整生效字段集合断言：说明 15 磅覆盖实测 12 磅；仅实测生效；单位等价通过
        self.assertEqual(
            res["effective"]["objects"],
            {
                "heading_1": {"format": {"size_pt": 15}},
                "body": {
                    "format": {
                        "font_zh": "宋体",
                        "space_before": 0,
                        "left_indent": {"cm": 2},
                        "line_spacing": {"exact_pt": 20},
                    }
                },
            },
        )

        # 保留两项证据及原始定位信息，并写入正确 overridden_by
        ev_map = {e["id"]: e for e in res["effective"]["evidences"]}
        self.assertEqual(set(ev_map.keys()), {"h1-exp", "h1-imp", "b-font-imp", "b-sb-exp", "b-li-exp", "b-ls-exp"})
        self.assertIsNone(ev_map["h1-exp"]["overridden_by"])
        self.assertEqual(ev_map["h1-imp"]["overridden_by"], "h1-exp")
        self.assertEqual(ev_map["h1-imp"]["source"], "F10.docx")
        self.assertEqual(ev_map["h1-imp"]["locator"], "p:97")
        self.assertEqual(ev_map["h1-imp"]["raw"], "自身12磅")
        self.assertIsNone(ev_map["b-font-imp"]["overridden_by"])

        # 原始表与生效文档相互独立
        raw_ev_map = {e["id"]: e for e in res["raw"]["evidences"]}
        self.assertIsNone(raw_ev_map["h1-imp"]["overridden_by"])
        self.assertIsNot(res["raw"], res["effective"])

    def test_prepare_rules_rejects_missing_evidence_locator_mismatch_cross_object_and_bool_zero(self):
        doc = {
            "objects": {
                "heading_1": {
                    "format": {
                        "size_pt": 15,
                        "font_zh": "黑体",
                    }
                },
                "heading_2": {
                    "format": {
                        "size_pt": 14,
                        "font_zh": "黑体",
                        "alignment": "left",
                    }
                },
                "heading_3": {
                    "format": {
                        "bold": False,
                    }
                },
                "body": {
                    "format": {
                        "size_pt": 12,
                        "font_zh": "黑体",
                        "bold": False,
                        "space_before": 0,
                    }
                },
            },
            "evidences": [
                # 有据有效字段
                _ev("e-h1-sz", "heading_1", "format", "size_pt", 15, "小三", "explicit", "F10.docx", "p:97"),
                _ev("e-h1-fz", "heading_1", "format", "font_zh", "黑体", "黑体", "explicit", "F10.docx", "p:97"),
                _ev("e-h3-bold", "heading_3", "format", "bold", False, "不加粗", "explicit", "F10.docx", "p:148"),
                _ev("e-b-sb", "body", "format", "space_before", 0, "段前0", "explicit", "F10.docx", "p:94"),
                # 缺定位（空字符串 locator）与缺来源（None source）
                _ev("e-h2-fz", "heading_2", "format", "font_zh", "黑体", "黑体", "explicit", "F10.docx", ""),
                _ev("e-h2-align", "heading_2", "format", "alignment", "left", "左对齐", "explicit", None, "p:102"),
                # 填值不符：objects 填 12 磅，唯一证据为 10.5 磅
                _ev("e-b-sz", "body", "format", "size_pt", 10.5, "五号", "explicit", "F06.pdf", "第1页"),
                # 布尔 false 对数值 0：严禁互相作证
                _ev("e-b-bold-zero", "body", "format", "bold", 0, "0", "explicit", "F06.pdf", "第1页"),
            ],
            "conflicts": [],
        }

        res = rules.prepare_rules(doc)

        # 仅有完整有效证据且值严格一致的字段保留生效
        self.assertEqual(
            res["effective"]["objects"],
            {
                "heading_1": {"format": {"size_pt": 15, "font_zh": "黑体"}},
                "heading_3": {"format": {"bold": False}},
                "body": {"format": {"space_before": 0}},
            },
        )
        self.assertIs(res["effective"]["objects"]["heading_3"]["format"]["bold"], False)
        self.assertIsNot(res["effective"]["objects"]["body"]["format"]["space_before"], False)
        self.assertEqual(res["skipped"], [])

        diag_by_path = {item["path"]: item for item in res["diagnostics"]}
        self.assertEqual(
            set(diag_by_path.keys()),
            {
                "heading_2.format.size_pt",
                "heading_2.format.font_zh",
                "heading_2.format.alignment",
                "body.format.size_pt",
                "body.format.font_zh",
                "body.format.bold",
            },
        )
        # 缺证与跨对象借证均报 missing_evidence
        self.assertEqual(diag_by_path["heading_2.format.size_pt"]["reason"], "missing_evidence")
        self.assertEqual(diag_by_path["body.format.font_zh"]["reason"], "missing_evidence")
        # 缺 locator / 缺 source 均报 missing_source_or_locator
        self.assertEqual(diag_by_path["heading_2.format.font_zh"]["reason"], "missing_source_or_locator")
        self.assertEqual(diag_by_path["heading_2.format.alignment"]["reason"], "missing_source_or_locator")
        # 填值不符与 false 对 0 均报 evidence_value_mismatch
        self.assertEqual(diag_by_path["body.format.size_pt"]["reason"], "evidence_value_mismatch")
        self.assertEqual(diag_by_path["body.format.size_pt"]["expected"], 12)
        self.assertEqual(diag_by_path["body.format.size_pt"]["resolved"], 10.5)
        self.assertEqual(diag_by_path["body.format.bold"]["reason"], "evidence_value_mismatch")
        self.assertIs(diag_by_path["body.format.bold"]["expected"], False)
        self.assertEqual(diag_by_path["body.format.bold"]["resolved"], 0)
        self.assertIs(type(diag_by_path["body.format.bold"]["resolved"]), int)

    def test_prepare_rules_preserves_conflicts_and_blocks_object_override(self):
        doc = {
            "objects": {
                "table_text": {"format": {"size_pt": 12}},
                "toc_title": {"format": {"size_pt": 16}},
                "heading_1": {"format": {"font_zh": "黑体"}},
                "body": {"format": {"size_pt": 12}},
            },
            "evidences": [
                # 两处同级实测 12 和 10.5
                _ev("tab-imp-1", "table_text", "format", "size_pt", 12, "小四", "implicit", "F11.doc", "表1"),
                _ev("tab-imp-2", "table_text", "format", "size_pt", 10.5, "五号", "implicit", "F14.doc", "表2"),
                # 同级明文矛盾 16 和 15
                _ev("toc-exp-1", "toc_title", "format", "size_pt", 16, "三号", "explicit", "F01.docx", "p:72"),
                _ev("toc-exp-2", "toc_title", "format", "size_pt", 15, "小三", "explicit", "F07.pdf", "第1页"),
                # 原始 conflicts 已存在同键冲突，即使 objects 手填值与单条证据一致也不得覆盖
                _ev("h1-font-1", "heading_1", "format", "font_zh", "黑体", "黑体", "explicit", "F01.docx", "p:10"),
                _ev("h1-font-2", "heading_1", "format", "font_zh", "宋体", "宋体", "implicit", "F02.docx", "p:12"),
                # 无关有效字段保持生效
                _ev("body-sz", "body", "format", "size_pt", 12, "小四", "explicit", "F06.pdf", "第1页"),
            ],
            "conflicts": [
                {
                    "id": "cf-manual-h1-font",
                    "object_id": "heading_1",
                    "section": "format",
                    "key": "font_zh",
                    "reason": "explicit_conflict",
                    "candidates": [
                        {
                            "evidence_id": "h1-font-1",
                            "value": "黑体",
                            "raw": "黑体",
                            "origin": "explicit",
                            "source": "F01.docx",
                            "locator": "p:10",
                        },
                        {
                            "evidence_id": "h1-font-2",
                            "value": "宋体",
                            "raw": "宋体",
                            "origin": "implicit",
                            "source": "F02.docx",
                            "locator": "p:12",
                        },
                    ],
                }
            ],
        }

        res = rules.prepare_rules(doc)

        # 冲突字段均不生效，只有无关有效字段 body.format.size_pt 生效
        self.assertEqual(res["effective"]["objects"], {"body": {"format": {"size_pt": 12}}})

        cf_by_key = {(c["object_id"], c["section"], c["key"]): c for c in res["effective"]["conflicts"]}
        self.assertEqual(
            set(cf_by_key.keys()),
            {
                ("table_text", "format", "size_pt"),
                ("toc_title", "format", "size_pt"),
                ("heading_1", "format", "font_zh"),
            },
        )
        # 保留候选来源与定位
        tab_cands = {(c["evidence_id"], c["source"], c["locator"], c["raw"]) for c in cf_by_key[("table_text", "format", "size_pt")]["candidates"]}
        self.assertEqual(
            tab_cands,
            {
                ("tab-imp-1", "F11.doc", "表1", "小四"),
                ("tab-imp-2", "F14.doc", "表2", "五号"),
            },
        )
        toc_cands = {(c["evidence_id"], c["source"], c["locator"], c["raw"]) for c in cf_by_key[("toc_title", "format", "size_pt")]["candidates"]}
        self.assertEqual(
            toc_cands,
            {
                ("toc-exp-1", "F01.docx", "p:72", "三号"),
                ("toc-exp-2", "F07.pdf", "第1页", "小三"),
            },
        )
        self.assertEqual(cf_by_key[("heading_1", "format", "font_zh")]["id"], "cf-manual-h1-font")

        diag_by_path = {item["path"]: item for item in res["diagnostics"]}
        self.assertEqual(
            set(diag_by_path.keys()),
            {"table_text.format.size_pt", "toc_title.format.size_pt", "heading_1.format.font_zh"},
        )
        for path in ("table_text.format.size_pt", "toc_title.format.size_pt", "heading_1.format.font_zh"):
            self.assertEqual(diag_by_path[path]["reason"], "conflict")
            self.assertEqual(diag_by_path[path]["conflict_reason"], "explicit_conflict")
        self.assertEqual(diag_by_path["heading_1.format.font_zh"]["conflict_id"], "cf-manual-h1-font")

    def test_prepare_rules_handles_ambiguous_inferred_blanks_and_unknown_extensions(self):
        doc = {
            "objects": {
                "heading_2": {
                    "format": {
                        "space_before": 0,
                        "space_after": 0,
                    }
                },
                "figure": {
                    "constraints": {
                        "starts_new_page": True,
                    }
                },
                "body": {
                    "format": {
                        "size_pt": 12,
                        "font_en": None,
                        "size_ppt": 14,
                    }
                },
                "custom_box": {
                    "format": {
                        "border_style": "dashed",
                        "padding_px": None,
                    }
                },
            },
            "evidences": [
                # 歧义：raw 为 "—" 或 value 为 None
                _ev("amb-dash", "heading_2", "format", "space_before", None, "—", "explicit", "F06.pdf", "第1页"),
                _ev("amb-none", "heading_2", "format", "space_after", None, "待确认", "explicit", "F06.pdf", "第1页"),
                # 未确认推断
                _ev("inf-fig", "figure", "constraints", "starts_new_page", True, "推测另起页", "inferred", "F05.pdf", "第2页"),
                # 删除键（heading_4 不在 objects）与置 null（body.format.font_en=None）保留证据，不得重新激活
                _ev("del-h4", "heading_4", "format", "size_pt", 12, "小四", "explicit", "F10.docx", "p:160"),
                _ev("null-en", "body", "format", "font_en", "Times New Roman", "新罗马", "explicit", "F10.docx", "p:94"),
                # 有效字段与扩展证据
                _ev("ok-body-sz", "body", "format", "size_pt", 12, "小四", "explicit", "F10.docx", "p:94"),
                _ev("ext-key", "body", "format", "size_ppt", 14, "扩展字号", "explicit", "F99.docx", "p:1"),
                _ev("ext-obj", "custom_box", "format", "border_style", "dashed", "虚线框", "explicit", "F99.docx", "p:2"),
            ],
            "conflicts": [],
        }

        res = rules.prepare_rules(doc)

        # 仅有 body.format.size_pt 生效；歧义、推断、删除键、null 键、未知扩展均不生效
        self.assertEqual(res["effective"]["objects"], {"body": {"format": {"size_pt": 12}}})
        self.assertNotIn("heading_4", res["effective"]["objects"])
        self.assertNotIn("font_en", res["effective"]["objects"]["body"]["format"])
        self.assertNotIn("size_ppt", res["effective"]["objects"]["body"]["format"])
        self.assertNotIn("custom_box", res["effective"]["objects"])

        # 歧义与未确认推断均保留冲突
        cf_by_key = {(c["object_id"], c["section"], c["key"]): c for c in res["effective"]["conflicts"]}
        self.assertEqual(
            set(cf_by_key.keys()),
            {
                ("heading_2", "format", "space_before"),
                ("heading_2", "format", "space_after"),
                ("figure", "constraints", "starts_new_page"),
            },
        )
        self.assertEqual(cf_by_key[("heading_2", "format", "space_before")]["reason"], "ambiguous_value")
        self.assertEqual(cf_by_key[("heading_2", "format", "space_after")]["reason"], "ambiguous_value")
        self.assertEqual(cf_by_key[("figure", "constraints", "starts_new_page")]["reason"], "inferred_unconfirmed")

        # 未知对象与未知属性（仅非空项）出现在 skipped 与 diagnostics 中
        skipped_by_path = {item["path"]: item for item in res["skipped"]}
        self.assertEqual(set(skipped_by_path.keys()), {"custom_box.format.border_style", "body.format.size_ppt"})
        self.assertEqual(skipped_by_path["custom_box.format.border_style"]["reason"], "unknown_object")
        self.assertEqual(skipped_by_path["custom_box.format.border_style"]["value"], "dashed")
        self.assertEqual(skipped_by_path["body.format.size_ppt"]["reason"], "unknown_key")
        self.assertEqual(skipped_by_path["body.format.size_ppt"]["value"], 14)

        diag_by_path = {item["path"]: item for item in res["diagnostics"]}
        self.assertEqual(
            set(diag_by_path.keys()),
            {
                "heading_2.format.space_before",
                "heading_2.format.space_after",
                "figure.constraints.starts_new_page",
                "custom_box.format.border_style",
                "body.format.size_ppt",
            },
        )
        self.assertEqual(diag_by_path["custom_box.format.border_style"]["reason"], "unknown_object")
        self.assertEqual(diag_by_path["body.format.size_ppt"]["reason"], "unknown_key")
        self.assertEqual(diag_by_path["figure.constraints.starts_new_page"]["conflict_reason"], "inferred_unconfirmed")

        # 原始文档完整保留扩展与 null
        self.assertEqual(res["raw"]["objects"]["custom_box"]["format"]["border_style"], "dashed")
        self.assertEqual(res["raw"]["objects"]["body"]["format"]["size_ppt"], 14)
        self.assertIsNone(res["raw"]["objects"]["body"]["format"]["font_en"])

    def test_prepare_rules_batches_resolve_rules_once_filters_unknowns_and_is_idempotent(self):
        doc = {
            "objects": {
                "heading_1": {"format": {"size_pt": 15}},
                "table_text": {"format": {"size_pt": 12}},
                "body": {"format": {"size_pt": 12, "size_ppt": 14}},
                "custom_box": {"format": {"border_style": "dashed"}},
            },
            "evidences": [
                _ev("h1-exp", "heading_1", "format", "size_pt", 15, "小三", "explicit", "F10.docx", "p:97"),
                _ev("h1-imp", "heading_1", "format", "size_pt", 12, "12磅", "implicit", "F10.docx", "p:97"),
                _ev("tab-1", "table_text", "format", "size_pt", 12, "小四", "implicit", "F11.doc", "表1"),
                _ev("tab-2", "table_text", "format", "size_pt", 10.5, "五号", "implicit", "F14.doc", "表2"),
                # 缺定位证据与未知扩展证据均不得传入 resolve_rules
                _ev("body-noloc", "body", "format", "size_pt", 12, "小四", "explicit", "F10.docx", ""),
                _ev("ext-key", "body", "format", "size_ppt", 14, "扩展键", "explicit", "F99.docx", "p:1"),
                _ev("ext-obj", "custom_box", "format", "border_style", "dashed", "虚线框", "explicit", "F99.docx", "p:2"),
            ],
            "conflicts": [
                {
                    "id": "cf-existing-tab",
                    "object_id": "table_text",
                    "section": "format",
                    "key": "size_pt",
                    "reason": "explicit_conflict",
                    "candidates": [
                        {
                            "evidence_id": "tab-1",
                            "value": 12,
                            "raw": "小四",
                            "origin": "implicit",
                            "source": "F11.doc",
                            "locator": "表1",
                        }
                    ],
                }
            ],
        }
        snapshot = copy.deepcopy(doc)

        with mock.patch.object(rules, "resolve_rules", wraps=rules.resolve_rules) as spy_resolve:
            res1 = rules.prepare_rules(doc)
            self.assertEqual(spy_resolve.call_count, 1)
            passed = spy_resolve.call_args[0][0]
            passed_ids = [item["id"] for item in passed]
            self.assertEqual(passed_ids, ["h1-exp", "h1-imp", "tab-1", "tab-2"])
            for item in passed:
                self.assertIn(item["object_id"], rules.OBJECT_CATALOG)
                allowed = rules.FORMAT_KEYS if item["section"] == "format" else rules.CONSTRAINT_KEYS
                self.assertIn(item["key"], allowed)

        # 重复调用不改变原始输入 doc，且不重复追加同一冲突或候选
        self.assertEqual(doc, snapshot)
        res2 = rules.prepare_rules(doc)
        self.assertEqual(doc, snapshot)
        self.assertEqual(res2, res1)
        self.assertEqual(len(res1["effective"]["conflicts"]), 1)
        self.assertEqual(len(res1["effective"]["conflicts"][0]["candidates"]), 2)

        # 对输出 effective 再次调用 prepare_rules 也不重复追加冲突
        res3 = rules.prepare_rules(res1["effective"])
        self.assertEqual(res3["effective"]["conflicts"], res1["effective"]["conflicts"])
        self.assertEqual(res3["effective"]["objects"], res1["effective"]["objects"])

        # 无任何可归并证据时，不调用 resolve_rules
        only_unknown_doc = {
            "objects": {"custom_box": {"format": {"border_style": "dashed"}}},
            "evidences": [
                _ev("ext-only", "custom_box", "format", "border_style", "dashed", "虚线框", "explicit", "F99.docx", "p:2"),
            ],
            "conflicts": [],
        }
        with mock.patch.object(rules, "resolve_rules", wraps=rules.resolve_rules) as spy_zero:
            res_zero = rules.prepare_rules(only_unknown_doc)
            self.assertEqual(spy_zero.call_count, 0)
            self.assertEqual(res_zero["effective"]["objects"], {})
            self.assertEqual(len(res_zero["skipped"]), 1)

    def test_number_pattern_dict_gap_bool_count_and_ambiguous_evidence_sync(self):
        # number_pattern 支持字典形式 regex / pattern
        for pat_obj in ({"regex": r"^\d+\s+\S+"}, {"pattern": r"^第\d+章\s+\S+"}):
            with self.subTest(pat_obj=pat_obj):
                doc = {
                    "objects": {"heading_1": {"constraints": {"number_pattern": pat_obj}}},
                    "evidences": [_ev("np1", "heading_1", "constraints", "number_pattern", pat_obj, "编号正则")],
                    "conflicts": [],
                }
                prep = rules.prepare_rules(doc)
                self.assertEqual(prep["effective"]["objects"]["heading_1"]["constraints"]["number_pattern"], pat_obj)

        # number_title_gap 字典 count 为布尔 False 必须拒绝，不按 0 放行
        bad_gap_doc = {
            "objects": {"heading_1": {"constraints": {"number_title_gap": {"type": "space", "count": False}}}},
            "evidences": [],
            "conflicts": [],
        }
        with self.assertRaises(ValueError):
            rules._validate_v2_doc(bad_gap_doc)

        # 歧义证据规范化后的 None 同步回 effective["evidences"]
        amb_doc = {
            "objects": {"heading_2": {"format": {"space_before": 0}}},
            "evidences": [_ev("amb-sync", "heading_2", "format", "space_before", 0, "—")],
            "conflicts": [],
        }
        prep_amb = rules.prepare_rules(amb_doc)
        self.assertNotIn("heading_2", prep_amb["effective"]["objects"])
        ev_map = {e["id"]: e for e in prep_amb["effective"]["evidences"]}
        self.assertIsNone(ev_map["amb-sync"]["value"])
