"""格式空白模板与填写说明校验测试。"""
import copy
import json
import re
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1] / "haut-report-assistant"
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))
import rules  # noqa: E402

TEMPLATE_PATH = ROOT / "references" / "format-template.json"
AGENTS_DOC_PATH = ROOT / "references" / "AGENTS.md"
GUIDE_PATH = ROOT / "references" / "format-guide.md"
SKILL_PATH = ROOT / "SKILL.md"

# 经核对的 55 类对象逐对象适用字段集合（依据 references/format-guide.md 与技术设计）
APPROVED_OBJECT_FIELDS: dict[str, dict[str, set[str]]] = {
    "heading_1": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "color", "char_spacing",
            "alignment", "left_indent", "right_indent", "special_indent",
            "line_spacing", "space_before", "space_after", "paragraph_style",
            "outline_level", "page_break_before", "keep_with_next", "keep_together",
        },
        "constraints": {
            "number_pattern", "numbering_mode", "numbering_continuous",
            "number_title_gap", "ending_punctuation", "starts_new_page",
            "no_orphan_heading", "heading_on_one_page", "toc_entry",
        },
    },
    "heading_2": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "alignment", "left_indent",
            "right_indent", "special_indent", "line_spacing", "space_before",
            "space_after", "paragraph_style", "outline_level",
        },
        "constraints": {
            "parent_number", "restart_per_parent", "number_pattern",
            "number_title_gap", "toc_entry",
        },
    },
    "heading_3": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "line_spacing",
            "alignment", "special_indent", "space_before", "space_after",
            "outline_level",
        },
        "constraints": {"parent_number", "level_allowed", "toc_entry"},
    },
    "heading_4": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "alignment", "line_spacing",
            "special_indent", "space_before", "space_after", "outline_level",
        },
        "constraints": {"level_allowed", "parent_number", "number_pattern", "toc_entry"},
    },
    "body": {
        "format": {
            "font_zh", "font_en", "size_pt", "color", "bold", "alignment",
            "special_indent", "left_indent", "right_indent", "line_spacing",
            "space_before", "space_after", "paragraph_style",
        },
        "constraints": {"min_description_lines", "parallel_punctuation"},
    },
    "code": {
        "format": {
            "font_zh", "font_en", "size_pt", "line_spacing", "left_indent",
            "tab_stops", "paragraph_style", "border", "container",
        },
        "constraints": {
            "border_per_block", "preserve_whitespace", "continuous_pages",
            "overall_share",
        },
    },
    "numbered_list": {
        "format": {
            "number_format", "list_level", "start_at", "marker_font",
            "marker_suffix", "left_indent", "special_indent", "line_spacing",
            "space_before", "space_after",
        },
        "constraints": {
            "numbering_mode", "numbering_continuous", "restart_scope",
            "continuation_alignment",
        },
    },
    "bulleted_list": {
        "format": {
            "bullet_symbol", "marker_font", "list_level", "tab_stops",
            "left_indent", "special_indent", "line_spacing",
        },
        "constraints": {
            "marker_consistency", "continuation_alignment", "preserve_items",
        },
    },
    "figure": {
        "format": {
            "alignment", "width", "height", "border", "wrap", "anchor",
            "crop", "lock_aspect",
        },
        "constraints": {
            "max_width_ratio", "max_blank_lines", "keep_title_bar",
            "caption_required", "cited_in_text",
        },
    },
    "figure_caption": {
        "format": {
            "font_zh", "font_en", "size_pt", "alignment", "special_indent",
            "line_spacing", "paragraph_style",
        },
        "constraints": {
            "caption_position", "has_number", "has_name", "number_scope",
            "reference_match", "keep_on_page",
        },
    },
    "table": {
        "format": {
            "alignment", "width", "border", "padding", "column_widths",
            "row_height", "layout", "allow_row_split", "repeat_header",
        },
        "constraints": {
            "caption_required", "column_set", "fit_width", "preserve_grid",
        },
    },
    "table_caption": {
        "format": {
            "font_zh", "font_en", "size_pt", "alignment", "special_indent",
            "line_spacing", "keep_with_next",
        },
        "constraints": {
            "caption_position", "has_number", "has_name", "number_scope",
            "number_pattern", "reference_match", "keep_on_page",
        },
    },
    "table_text": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "alignment",
            "vertical_alignment", "special_indent", "line_spacing",
            "space_before", "space_after",
        },
        "constraints": {"no_clipping", "cell_scope", "preserve_values"},
    },
    "equation": {
        "format": {
            "math_font", "size_pt", "vertical_position", "alignment",
            "tab_stops", "space_before", "space_after",
        },
        "constraints": {
            "equation_mode", "number_pattern", "number_position",
            "reference_match", "preserve_math",
        },
    },
    "cover_title": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "alignment",
            "line_spacing", "char_spacing", "space_after",
        },
        "constraints": {"title_lines", "fixed_text", "preserve_logo", "fit_page"},
    },
    "cover_topic": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "underline",
            "alignment", "line_spacing", "tab_stops", "border",
        },
        "constraints": {"match_task_topic", "placeholder", "fit_field"},
    },
    "cover_info": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "underline", "alignment",
            "vertical_alignment", "line_spacing", "tab_stops",
        },
        "constraints": {
            "required_fields", "field_alignment", "identity_match",
            "date_range", "role_match",
        },
    },
    "task_title": {
        "format": {
            "font_zh", "size_pt", "bold", "underline", "alignment",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {"title_fields", "preserve_segments", "keep_on_page"},
    },
    "task_content": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "color", "alignment",
            "vertical_alignment", "left_indent", "special_indent",
            "line_spacing", "space_before", "space_after", "tab_stops",
        },
        "constraints": {
            "editable_range", "paragraph_role", "sequence_scope",
            "match_cover", "fit_one_page",
        },
    },
    "toc_title": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "char_spacing",
            "alignment", "line_spacing",
        },
        "constraints": {
            "starts_new_page", "blank_before", "blank_after", "blank_format",
        },
    },
    "toc_body": {
        "format": {
            "font_zh", "font_en", "size_pt", "line_spacing", "left_indent",
            "special_indent", "tab_stops", "leader", "paragraph_style",
        },
        "constraints": {
            "toc_depth", "generation_mode", "toc_entry", "page_alignment",
            "include_sections",
        },
    },
    "abstract_title": {
        "format": {
            "font_zh", "size_pt", "bold", "char_spacing", "alignment",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {
            "starts_new_page", "blank_before", "blank_after", "toc_entry",
            "heading_text",
        },
    },
    "abstract_body": {
        "format": {
            "font_zh", "font_en", "size_pt", "alignment", "special_indent",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {"paragraph_count", "length_range", "keyword_boundary"},
    },
    "keywords": {
        "format": {
            "label_format", "term_format", "font_zh", "font_en", "size_pt",
            "bold", "alignment", "special_indent", "line_spacing",
        },
        "constraints": {
            "label_text", "label_separator", "term_separator", "term_count",
            "trailing_separator",
        },
    },
    "abstract_en_title": {
        "format": {
            "font_en", "size_pt", "bold", "alignment", "char_spacing",
            "line_spacing",
        },
        "constraints": {
            "letter_case", "starts_new_page", "blank_before", "blank_after",
            "toc_entry",
        },
    },
    "abstract_en_body": {
        "format": {
            "font_en", "size_pt", "alignment", "special_indent",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {"paragraph_count", "word_count", "language_pair"},
    },
    "keywords_en": {
        "format": {
            "label_format", "term_format", "font_en", "size_pt", "bold",
            "italic", "line_spacing", "special_indent",
        },
        "constraints": {
            "label_text", "letter_case", "term_count", "term_separator",
            "trailing_separator",
        },
    },
    "conclusion_title": {
        "format": {
            "font_zh", "size_pt", "bold", "alignment", "line_spacing",
            "space_before", "space_after",
        },
        "constraints": {
            "number_pattern", "starts_new_page", "blank_before", "blank_after",
            "toc_entry",
        },
    },
    "conclusion_body": {
        "format": {
            "font_zh", "font_en", "size_pt", "special_indent", "alignment",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {"section_boundary", "paragraph_count"},
    },
    "summary_title": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "alignment",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {
            "number_pattern", "combined_section", "starts_new_page", "toc_entry",
        },
    },
    "summary_body": {
        "format": {
            "font_zh", "font_en", "size_pt", "special_indent", "alignment",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {"section_boundary", "combined_section", "coverage_hint"},
    },
    "reflection_title": {
        "format": {
            "font_zh", "size_pt", "bold", "alignment", "char_spacing",
            "line_spacing",
        },
        "constraints": {
            "starts_new_page", "blank_before", "blank_after", "blank_format",
            "number_pattern", "toc_entry",
        },
    },
    "reflection_body": {
        "format": {
            "font_zh", "font_en", "size_pt", "special_indent", "alignment",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {"section_boundary", "coverage_hint"},
    },
    "references_title": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "alignment",
            "char_spacing", "line_spacing",
        },
        "constraints": {
            "starts_new_page", "blank_before", "blank_after", "blank_format",
            "section_order", "toc_entry",
        },
    },
    "references_body": {
        "format": {
            "font_zh", "font_en", "size_pt", "alignment", "left_indent",
            "special_indent", "line_spacing", "tab_stops",
        },
        "constraints": {
            "numbering_mode", "numbering_continuous", "entry_boundary",
            "source_type_marker",
        },
    },
    "acknowledgement_title": {
        "format": {
            "font_zh", "size_pt", "bold", "alignment", "char_spacing",
            "line_spacing",
        },
        "constraints": {
            "starts_new_page", "blank_before", "blank_after", "toc_entry",
        },
    },
    "acknowledgement_body": {
        "format": {
            "font_zh", "font_en", "size_pt", "alignment", "special_indent",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {"section_boundary", "signature_position"},
    },
    "appendix_title": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "alignment",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {
            "optional_section", "numbering_continuous", "number_title_gap",
            "starts_new_page", "toc_entry",
        },
    },
    "appendix_body": {
        "format": {
            "font_zh", "font_en", "size_pt", "alignment", "special_indent",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {"section_boundary", "number_scope"},
    },
    "header": {
        "format": {
            "font_zh", "font_en", "size_pt", "alignment", "border",
            "tab_stops", "header_distance",
        },
        "constraints": {
            "section_scope", "link_previous", "different_first",
            "different_even_odd", "preserve_fields",
        },
    },
    "footer": {
        "format": {
            "alignment", "border", "tab_stops", "line_spacing", "footer_distance",
        },
        "constraints": {
            "section_scope", "link_previous", "different_first",
            "different_even_odd", "preserve_fields", "footer_content",
        },
    },
    "page_number": {
        "format": {
            "number_format", "start_at", "prefix", "suffix", "font_en",
            "size_pt", "alignment",
        },
        "constraints": {
            "restart", "visible_sections", "page_sequence", "dynamic_field",
            "toc_match",
        },
    },
    "page": {
        "format": {
            "paper_size", "orientation", "margin_top", "margin_bottom",
            "margin_left", "margin_right", "gutter", "columns", "grid",
            "header_distance", "footer_distance",
        },
        "constraints": {
            "section_scope", "section_break_type", "usable_width", "fit_page",
        },
    },
    "document": {
        "format": {"color", "font_en"},
        "constraints": {
            "font_scope", "language_scope", "section_order", "extra_blank_lines",
            "protected_ranges", "instruction_cleanup", "print_scope", "duplex",
            "binding", "deliverables",
        },
    },
    "cover_label": {
        "format": {
            "font_zh", "size_pt", "bold", "char_spacing", "alignment",
            "tab_stops", "line_spacing",
        },
        "constraints": {"label_text", "colon_alignment", "field_boundary"},
    },
    "task_form": {
        "format": {
            "width", "column_widths", "row_height", "border", "padding",
            "vertical_alignment", "layout", "allow_row_split",
        },
        "constraints": {
            "fit_one_page", "preserve_grid", "placement", "approval_required",
        },
    },
    "task_label": {
        "format": {
            "font_zh", "size_pt", "bold", "alignment", "vertical_alignment",
            "line_spacing", "space_before", "space_after",
        },
        "constraints": {
            "preserve_labels", "label_value_boundary", "keep_on_page",
        },
    },
    "approval": {
        "format": {
            "alignment", "special_indent", "line_spacing", "size_pt",
            "width", "height", "anchor",
        },
        "constraints": {
            "protected_ranges", "no_overlap", "signature_integrity",
            "keep_on_page",
        },
    },
    "blank_line": {
        "format": {
            "font_zh", "size_pt", "line_spacing", "space_before", "space_after",
        },
        "constraints": {
            "blank_before", "blank_after", "blank_format", "protected_break",
        },
    },
    "cross_reference": {
        "format": {
            "font_zh", "font_en", "size_pt", "color", "underline",
            "vertical_position",
        },
        "constraints": {
            "field_type", "target_exists", "reference_match", "cited_in_text",
            "preserve_fields",
        },
    },
    "template_note": {
        "format": {"color", "shading", "bold", "underline", "paragraph_style"},
        "constraints": {
            "note_kind", "action_by_role", "scope_boundary", "print_exclusion",
            "protect_original",
        },
    },
    "table_header": {
        "format": {
            "font_zh", "font_en", "size_pt", "bold", "alignment",
            "vertical_alignment", "shading", "line_spacing", "repeat_header",
        },
        "constraints": {"column_set", "merge_structure", "repeat_on_split"},
    },
    "figure_text": {
        "format": {"font_zh", "font_en", "size_pt", "color", "alignment"},
        "constraints": {"editable_text", "legibility", "scope_boundary"},
    },
    "figure_note": {
        "format": {
            "font_zh", "font_en", "size_pt", "alignment", "special_indent",
            "line_spacing",
        },
        "constraints": {"note_position", "target_exists", "keep_on_page"},
    },
    "table_note": {
        "format": {
            "font_zh", "font_en", "size_pt", "alignment", "special_indent",
            "line_spacing",
        },
        "constraints": {"note_position", "target_exists", "keep_on_page"},
    },
}


def _parse_json_no_duplicate_keys(raw_text: str):
    def _pairs_hook(pairs):
        result = {}
        for k, v in pairs:
            if k in result:
                raise ValueError(f"JSON 包含重复键: {k!r}")
            result[k] = v
        return result

    return json.loads(raw_text, object_pairs_hook=_pairs_hook)


def _guide_object_order() -> list[str]:
    guide = GUIDE_PATH.read_text(encoding="utf-8")
    return re.findall(r"^## \d{2} [^（]+（([^）]+)）", guide, re.M)


def validate_release_template_text(raw_text: str) -> dict:
    """对发布空表执行静态校验：无重复键、55 对象顺序完整、无非法字段、全 null。"""
    doc = _parse_json_no_duplicate_keys(raw_text)
    if not isinstance(doc, dict) or set(doc.keys()) != rules.TOP_LEVEL_KEYS:
        raise ValueError("顶层必须且只能包含 objects、evidences、conflicts")
    if doc["evidences"] != [] or doc["conflicts"] != []:
        raise ValueError("发布空表的 evidences 与 conflicts 必须为空数组")
    objects = doc["objects"]
    if not isinstance(objects, dict):
        raise ValueError("objects 必须是对象")

    expected_order = _guide_object_order()
    if list(objects.keys()) != expected_order:
        raise ValueError("发布空表对象列表与指南 55 类顺序或集合不一致")
    if set(objects.keys()) != set(rules.OBJECT_CATALOG):
        raise ValueError("发布空表对象集合与 rules.OBJECT_CATALOG 不一致")

    for oid, sections in objects.items():
        if not isinstance(sections, dict) or set(sections.keys()) != {"format", "constraints"}:
            raise ValueError(f"{oid} 必须包含 format 与 constraints 两个分组")
        approved = APPROVED_OBJECT_FIELDS[oid]
        for sec_name, allowed_vocab in (
            ("format", rules.FORMAT_KEYS),
            ("constraints", rules.CONSTRAINT_KEYS),
        ):
            props = sections[sec_name]
            if not isinstance(props, dict):
                raise ValueError(f"{oid}.{sec_name} 必须是对象")
            keys = set(props.keys())
            illegal = keys - allowed_vocab
            if illegal:
                raise ValueError(f"{oid}.{sec_name} 含非法词表字段: {sorted(illegal)}")
            if keys != approved[sec_name]:
                raise ValueError(
                    f"{oid}.{sec_name} 字段集合与审核清单不一致: "
                    f"缺={sorted(approved[sec_name] - keys)} 多={sorted(keys - approved[sec_name])}"
                )
            for k, v in props.items():
                if v is not None:
                    raise ValueError(f"发布空表不得预填值: {oid}.{sec_name}.{k}={v!r}")
    return doc


class TestFormatTemplate(unittest.TestCase):
    def test_release_template_matches_guide_vocab_and_all_null(self):
        raw_text = TEMPLATE_PATH.read_text(encoding="utf-8")
        doc = validate_release_template_text(raw_text)

        self.assertEqual(len(doc["objects"]), 55)
        self.assertEqual(doc["evidences"], [])
        self.assertEqual(doc["conflicts"], [])

        # 关键字段对照
        self.assertIn("size_pt", doc["objects"]["body"]["format"])
        self.assertIsNone(doc["objects"]["body"]["format"]["size_pt"])
        self.assertIn("toc_entry", doc["objects"]["toc_body"]["constraints"])
        self.assertIsNone(doc["objects"]["toc_body"]["constraints"]["toc_entry"])
        self.assertNotIn("entry_match", doc["objects"]["toc_body"]["constraints"])
        self.assertIn("extra_blank_lines", doc["objects"]["document"]["constraints"])
        self.assertIsNone(doc["objects"]["document"]["constraints"]["extra_blank_lines"])

    def test_static_template_checker_rejects_defects_but_user_extensions_allowed(self):
        raw_text = TEMPLATE_PATH.read_text(encoding="utf-8")
        base = json.loads(raw_text)

        # 1. 缺失对象
        missing_obj = copy.deepcopy(base)
        del missing_obj["objects"]["body"]
        with self.assertRaises(ValueError):
            validate_release_template_text(json.dumps(missing_obj, ensure_ascii=False))

        # 2. 重复键
        dup_text = raw_text.replace(
            '"size_pt": null,',
            '"size_pt": null,\n        "size_pt": null,',
            1,
        )
        with self.assertRaises(ValueError):
            validate_release_template_text(dup_text)

        # 3. 非法字段
        illegal_key = copy.deepcopy(base)
        illegal_key["objects"]["body"]["format"]["unknown_prop"] = None
        with self.assertRaises(ValueError):
            validate_release_template_text(json.dumps(illegal_key, ensure_ascii=False))

        # 4. 预填课程值
        prefilled = copy.deepcopy(base)
        prefilled["objects"]["body"]["format"]["size_pt"] = 12
        with self.assertRaises(ValueError):
            validate_release_template_text(json.dumps(prefilled, ensure_ascii=False))

        # 5. 预填证据
        with_ev = copy.deepcopy(base)
        with_ev["evidences"].append({"id": "e1"})
        with self.assertRaises(ValueError):
            validate_release_template_text(json.dumps(with_ev, ensure_ascii=False))

        # 用户填写的扩展副本不套用发布空表的精确集合断言
        user_copy = copy.deepcopy(base)
        user_copy["objects"]["custom_box"] = {"format": {"custom_width": "10cm"}}
        user_copy["objects"]["body"]["format"]["size_ppt"] = 12
        self.assertIn("custom_box", user_copy["objects"])
        self.assertEqual(user_copy["objects"]["body"]["format"]["size_ppt"], 12)
        # 原始空表文件未受影响
        self.assertEqual(TEMPLATE_PATH.read_text(encoding="utf-8"), raw_text)

    def test_agents_guide_example_and_skill_entry_links(self):
        before_bytes = TEMPLATE_PATH.read_bytes()
        agents_text = AGENTS_DOC_PATH.read_text(encoding="utf-8")
        skill_text = SKILL_PATH.read_text(encoding="utf-8")

        # 填写说明覆盖复制、证据、冲突、扩展、旧配置补证与直接使用
        for keyword in ("复制", "证据", "冲突", "扩展", "旧配置", "--rules"):
            self.assertIn(keyword, agents_text, f"references/AGENTS.md 缺少关键主题: {keyword}")

        # 解析填写说明中的合成 JSON 示例
        json_blocks = re.findall(r"```json\s*(\{.*?\})\s*```", agents_text, re.S)
        self.assertTrue(json_blocks, "references/AGENTS.md 应提供合成 JSON 示例")
        example = json.loads(json_blocks[0])
        self.assertEqual(set(example.keys()), rules.TOP_LEVEL_KEYS)
        self.assertTrue(example["evidences"], "合成示例应包含证据记录")
        ev = example["evidences"][0]
        self.assertEqual(set(ev.keys()), rules.EVIDENCE_FIELDS)
        self.assertTrue(ev["source"].strip())
        self.assertTrue(ev["locator"].strip())
        self.assertIn(ev["origin"], rules.ALLOWED_ORIGINS)

        # 证据示例仅在说明中出现，未填回空表
        template_doc = json.loads(TEMPLATE_PATH.read_text(encoding="utf-8"))
        self.assertEqual(template_doc["evidences"], [])
        self.assertIsNone(template_doc["objects"]["body"]["format"]["size_pt"])
        self.assertEqual(TEMPLATE_PATH.read_bytes(), before_bytes)

        # SKILL.md 明确引用两份新增资源并保持原指南按需读取
        self.assertIn("references/AGENTS.md", skill_text)
        self.assertIn("references/format-template.json", skill_text)
        self.assertIn("references/format-guide.md", skill_text)
        self.assertIn("按需", skill_text)


if __name__ == "__main__":
    unittest.main()
