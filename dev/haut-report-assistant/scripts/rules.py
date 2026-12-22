"""55 对象规则字典、三态校验、显式优先证据归并与冲突聚合（仅依赖标准库）。"""

from __future__ import annotations

import copy
import json
import math
import re
from pathlib import Path
from typing import Any

# 与 references/format-guide.md 全部 55 个 "## NN 中文名（object_id）" 标题严格一致的平级独立对象集合
OBJECT_CATALOG: frozenset[str] = frozenset(
    {
        "heading_1",
        "heading_2",
        "heading_3",
        "heading_4",
        "body",
        "code",
        "numbered_list",
        "bulleted_list",
        "figure",
        "figure_caption",
        "table",
        "table_caption",
        "table_text",
        "equation",
        "cover_title",
        "cover_topic",
        "cover_info",
        "task_title",
        "task_content",
        "toc_title",
        "toc_body",
        "abstract_title",
        "abstract_body",
        "keywords",
        "abstract_en_title",
        "abstract_en_body",
        "keywords_en",
        "conclusion_title",
        "conclusion_body",
        "summary_title",
        "summary_body",
        "reflection_title",
        "reflection_body",
        "references_title",
        "references_body",
        "acknowledgement_title",
        "acknowledgement_body",
        "appendix_title",
        "appendix_body",
        "header",
        "footer",
        "page_number",
        "page",
        "document",
        "cover_label",
        "task_form",
        "task_label",
        "approval",
        "blank_line",
        "cross_reference",
        "template_note",
        "table_header",
        "figure_text",
        "figure_note",
        "table_note",
    }
)

# 15 个可检查且可局部修改的核心对象
CORE_OBJECTS: frozenset[str] = frozenset(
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

# 2 个只读防误改保护对象，本版严禁自动修改
PROTECTED_READONLY_OBJECTS: frozenset[str] = frozenset({"header", "footer"})

# 其余 38 个仅做识别标注、暂未接入自动检查修改的对象
RECOGNIZE_ONLY_OBJECTS: frozenset[str] = (
    OBJECT_CATALOG - CORE_OBJECTS - PROTECTED_READONLY_OBJECTS
)

ALLOWED_SECTIONS: frozenset[str] = frozenset({"format", "constraints"})
ALLOWED_ORIGINS: frozenset[str] = frozenset({"explicit", "implicit", "inferred"})
CONFLICT_REASONS: frozenset[str] = frozenset(
    {"ambiguous_value", "explicit_conflict", "inferred_unconfirmed"}
)
AMBIGUOUS_RAW_VALUES: frozenset[str] = frozenset({"—", "-", "–"})

TOP_LEVEL_KEYS: frozenset[str] = frozenset({"objects", "evidences", "conflicts"})
EVIDENCE_FIELDS: frozenset[str] = frozenset(
    {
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
)
CONFLICT_FIELDS: frozenset[str] = frozenset(
    {"id", "object_id", "section", "key", "reason", "candidates"}
)
CANDIDATE_FIELDS: frozenset[str] = frozenset(
    {"evidence_id", "value", "raw", "origin", "source", "locator"}
)

# 源自 references/format-guide.md 第 45-56 行及各对象格式属性字段
FORMAT_KEYS: frozenset[str] = frozenset(
    {
        "font_zh",
        "font_en",
        "font_number",
        "math_font",
        "size_pt",
        "bold",
        "italic",
        "underline",
        "color",
        "shading",
        "char_spacing",
        "char_scale",
        "vertical_position",
        "alignment",
        "left_indent",
        "right_indent",
        "special_indent",
        "line_spacing",
        "space_before",
        "space_after",
        "paragraph_style",
        "outline_level",
        "tab_stops",
        "leader",
        "page_break_before",
        "keep_with_next",
        "keep_together",
        "widow_control",
        "border",
        "width",
        "height",
        "padding",
        "vertical_alignment",
        "container",
        "wrap",
        "anchor",
        "crop",
        "lock_aspect",
        "column_widths",
        "row_height",
        "layout",
        "allow_row_split",
        "repeat_header",
        "number_format",
        "list_level",
        "start_at",
        "marker_font",
        "marker_suffix",
        "bullet_symbol",
        "paper_size",
        "orientation",
        "margin_top",
        "margin_bottom",
        "margin_left",
        "margin_right",
        "gutter",
        "columns",
        "grid",
        "header_distance",
        "footer_distance",
        "prefix",
        "suffix",
        "label_format",
        "term_format",
    }
)

# 源自 references/format-guide.md 第 55-56、98-108 行及各对象字段对照中的约束字段
CONSTRAINT_KEYS: frozenset[str] = frozenset(
    {
        "numbering_mode",
        "number_pattern",
        "numbering_continuous",
        "number_title_gap",
        "blank_before",
        "blank_after",
        "starts_new_page",
        "keep_on_page",
        "no_orphan_heading",
        "heading_on_one_page",
        "toc_entry",
        "ending_punctuation",
        "caption_position",
        "parent_number",
        "restart_per_parent",
        "level_allowed",
        "min_description_lines",
        "parallel_punctuation",
        "border_per_block",
        "preserve_whitespace",
        "continuous_pages",
        "overall_share",
        "restart_scope",
        "continuation_alignment",
        "marker_consistency",
        "preserve_items",
        "max_width_ratio",
        "max_blank_lines",
        "keep_title_bar",
        "caption_required",
        "cited_in_text",
        "has_number",
        "has_name",
        "number_scope",
        "reference_match",
        "column_set",
        "fit_width",
        "preserve_grid",
        "no_clipping",
        "cell_scope",
        "preserve_values",
        "equation_mode",
        "number_position",
        "preserve_math",
        "title_lines",
        "fixed_text",
        "preserve_logo",
        "match_task_topic",
        "placeholder",
        "fit_field",
        "required_fields",
        "field_alignment",
        "identity_match",
        "date_range",
        "role_match",
        "title_fields",
        "preserve_segments",
        "editable_range",
        "paragraph_role",
        "sequence_scope",
        "match_cover",
        "fit_one_page",
        "blank_format",
        "toc_depth",
        "generation_mode",
        "entry_match",
        "page_alignment",
        "include_sections",
        "heading_text",
        "paragraph_count",
        "length_range",
        "keyword_boundary",
        "label_text",
        "label_separator",
        "term_separator",
        "term_count",
        "trailing_separator",
        "letter_case",
        "word_count",
        "language_pair",
        "section_boundary",
        "combined_section",
        "coverage_hint",
        "section_order",
        "entry_boundary",
        "source_type_marker",
        "signature_position",
        "optional_section",
        "section_scope",
        "link_previous",
        "different_first",
        "different_even_odd",
        "preserve_fields",
        "footer_content",
        "restart",
        "visible_sections",
        "page_sequence",
        "dynamic_field",
        "toc_match",
        "section_break_type",
        "usable_width",
        "fit_page",
        "font_scope",
        "language_scope",
        "extra_blank_lines",
        "protected_ranges",
        "instruction_cleanup",
        "print_scope",
        "duplex",
        "binding",
        "deliverables",
        "colon_alignment",
        "field_boundary",
        "placement",
        "approval_required",
        "preserve_labels",
        "label_value_boundary",
        "no_overlap",
        "signature_integrity",
        "protected_break",
        "field_type",
        "target_exists",
        "note_kind",
        "action_by_role",
        "scope_boundary",
        "print_exclusion",
        "protect_original",
        "merge_structure",
        "repeat_on_split",
        "editable_text",
        "legibility",
        "note_position",
    }
)


def object_mode(object_id: str) -> str:
    """返回对象的启用分类：core、protected_readonly 或 recognize_only。"""
    if not isinstance(object_id, str) or object_id not in OBJECT_CATALOG:
        raise ValueError(f"未知对象标识: {object_id!r}")
    if object_id in CORE_OBJECTS:
        return "core"
    if object_id in PROTECTED_READONLY_OBJECTS:
        return "protected_readonly"
    return "recognize_only"


def is_v1_rule_dict(data: Any) -> bool:
    """判断输入字典是否为 v0.1 的仅含 source 与 size_pt 的演示规则格式。"""
    return isinstance(data, dict) and set(data.keys()) == {"source", "size_pt"}


def validate_size_pt(value: Any) -> int | float:
    """校验字号为 [1, 1638] 之间的整数或半磅小数，严格拒绝布尔值与非有限数。"""
    if isinstance(value, bool) or type(value) not in (int, float):
        raise ValueError(f"size_pt 应为 1 至 1638 之间的整数或半磅数值，收到: {value!r}")
    if not math.isfinite(value) or not (1 <= value <= 1638) or (value * 2) % 1 != 0:
        raise ValueError(f"size_pt 应为 1 至 1638 之间的整数或半磅数值，收到: {value!r}")
    return value


def _require_non_empty_str(value: Any, field: str) -> str:
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"字段 {field} 必须是非空字符串，收到: {value!r}")
    return value


def _validate_target(object_id: Any, section: Any, key: Any) -> None:
    if not isinstance(object_id, str) or object_id not in OBJECT_CATALOG:
        raise ValueError(f"未知对象标识 object_id: {object_id!r}")
    if not isinstance(section, str) or section not in ALLOWED_SECTIONS:
        raise ValueError(f"非法规则分组 section: {section!r}（仅允许 format 或 constraints）")
    allowed = FORMAT_KEYS if section == "format" else CONSTRAINT_KEYS
    if not isinstance(key, str) or key not in allowed:
        raise ValueError(f"分组 {section} 下不支持的字段 key: {key!r}")


# 已知严格类型校验键集合（仅用于校验已知字段，不放宽 OBJECT_CATALOG / FORMAT_KEYS / CONSTRAINT_KEYS）
_STRICT_BOOL_FORMAT_KEYS: frozenset[str] = frozenset(
    {
        "bold",
        "italic",
        "page_break_before",
        "keep_with_next",
        "keep_together",
        "widow_control",
        "lock_aspect",
        "allow_row_split",
        "repeat_header",
    }
)
_STRICT_STR_FORMAT_KEYS: frozenset[str] = frozenset(
    {
        "font_zh",
        "font_en",
        "font_number",
        "math_font",
        "color",
        "alignment",
        "paragraph_style",
    }
)
_LENGTH_FORMAT_KEYS: frozenset[str] = frozenset({"left_indent", "right_indent"})
_SPACE_FORMAT_KEYS: frozenset[str] = frozenset({"space_before", "space_after"})
_STRICT_BOOL_CONSTRAINT_KEYS: frozenset[str] = frozenset(
    {
        "toc_entry",
        "extra_blank_lines",
        "starts_new_page",
        "no_orphan_heading",
        "heading_on_one_page",
        "keep_on_page",
    }
)
_VALID_ALIGNMENTS: frozenset[str] = frozenset(
    {"left", "start", "center", "right", "end", "both", "justify", "distribute"}
)
_VALID_SPECIAL_INDENT_TYPES: frozenset[str] = frozenset(
    {"firstline", "first_line", "hanging", "none"}
)
_VALID_CAPTION_POSITIONS: frozenset[str] = frozenset(
    {
        "below",
        "after",
        "bottom",
        "下",
        "下方",
        "图下",
        "表下",
        "图后",
        "表后",
        "above",
        "before",
        "top",
        "上",
        "上方",
        "图上",
        "表上",
        "图前",
        "表前",
    }
)
_VALID_GAP_STRINGS: frozenset[str] = frozenset(
    {
        "none",
        "0",
        "无",
        "tab",
        "制表符",
        "\t",
        "space",
        "single_space",
        "one_space",
        "half_width_space",
        "空格",
        "1空格",
        "单空格",
        " ",
        "  ",
        "two_spaces",
        "double_space",
        "双空格",
        "2空格",
        "whitespace",
        "any_space",
        "空白",
    }
)


def _is_real_number(val: Any) -> bool:
    return (
        not isinstance(val, bool)
        and isinstance(val, (int, float))
        and math.isfinite(val)
    )


def _validate_length_value(val: Any, path: str) -> None:
    if _is_real_number(val):
        if val == 0:
            return
        raise ValueError(f"{path} 非零值必须明确指定单位（cm/twips/chars/chars_100），收到: {val!r}")
    if not isinstance(val, dict):
        raise ValueError(f"{path} 长度格式非法，收到: {val!r}")
    if "chars" in val:
        if not _is_real_number(val["chars"]):
            raise ValueError(f"{path}.chars 必须是有限数值，收到: {val['chars']!r}")
        return
    if "chars_100" in val:
        if not _is_real_number(val["chars_100"]):
            raise ValueError(f"{path}.chars_100 必须是有限数值，收到: {val['chars_100']!r}")
        return
    if "twips" in val:
        if isinstance(val["twips"], bool) or not isinstance(val["twips"], int):
            raise ValueError(f"{path}.twips 必须是整数，收到: {val['twips']!r}")
        return
    if "cm" in val:
        if not _is_real_number(val["cm"]):
            raise ValueError(f"{path}.cm 必须是有限数值，收到: {val['cm']!r}")
        return
    if "unit" in val and "value" in val:
        unit = str(val["unit"]).strip().lower()
        num = val["value"]
        if unit in ("char", "chars", "cm"):
            if not _is_real_number(num):
                raise ValueError(f"{path}.value 必须是有限数值，收到: {num!r}")
            return
        if unit in ("twip", "twips"):
            if isinstance(num, bool) or not isinstance(num, int):
                raise ValueError(f"{path}.value 必须是整数 twips，收到: {num!r}")
            return
    raise ValueError(f"{path} 缺少有效长度单位字段，收到: {val!r}")


def _validate_special_indent_value(val: Any, path: str) -> None:
    if val is False or (isinstance(val, str) and val.strip().lower() == "none"):
        return
    if not isinstance(val, dict):
        raise ValueError(f"{path} 特殊缩进格式非法，收到: {val!r}")
    raw_type = val.get("type") or val.get("mode") or val.get("kind")
    if not isinstance(raw_type, str) or raw_type.strip().lower() not in _VALID_SPECIAL_INDENT_TYPES:
        raise ValueError(f"{path} 不支持的特殊缩进类型: {raw_type!r}")
    if raw_type.strip().lower() == "none":
        return
    _validate_length_value(val, path)


def _validate_line_spacing_value(val: Any, path: str) -> None:
    if isinstance(val, str):
        if val.strip().lower() in ("single", "oneandhalf", "one_and_half", "1.5", "double"):
            return
        raise ValueError(f"{path} 不支持的行距字符串: {val!r}")
    if not isinstance(val, dict):
        raise ValueError(f"{path} 行距格式非法，收到: {val!r}")
    mode_raw = val.get("type") or val.get("line_rule") or val.get("mode") or val.get("rule")
    if isinstance(mode_raw, str):
        ml = mode_raw.strip().lower()
        if ml in ("single", "double"):
            return
        if ml in ("auto", "multiple"):
            num = val["multiple"] if "multiple" in val else val.get("value")
            if not _is_real_number(num) or num <= 0:
                raise ValueError(f"{path} 行距倍数必须是正数，收到: {val!r}")
            return
        if ml in ("exact", "atleast", "at_least"):
            num = val["pt"] if "pt" in val else val.get("value")
            if not _is_real_number(num) or num <= 0:
                raise ValueError(f"{path} 行距磅值必须是正数，收到: {val!r}")
            return
        raise ValueError(f"{path} 不支持的行距模式: {mode_raw!r}")
    if "multiple" in val and _is_real_number(val["multiple"]) and val["multiple"] > 0:
        return
    if "exact_pt" in val and _is_real_number(val["exact_pt"]) and val["exact_pt"] > 0:
        return
    if "at_least_pt" in val and _is_real_number(val["at_least_pt"]) and val["at_least_pt"] > 0:
        return
    raise ValueError(f"{path} 行距缺少有效模式与正数值，收到: {val!r}")


def _validate_space_value(val: Any, path: str) -> None:
    if _is_real_number(val):
        if val == 0:
            return
        raise ValueError(f"{path} 非零值必须明确指定单位（pt/twips/lines/lines_100），收到: {val!r}")
    if not isinstance(val, dict):
        raise ValueError(f"{path} 段距格式非法，收到: {val!r}")
    if "lines" in val:
        if not _is_real_number(val["lines"]):
            raise ValueError(f"{path}.lines 必须是有限数值，收到: {val['lines']!r}")
        return
    if "lines_100" in val:
        if not _is_real_number(val["lines_100"]):
            raise ValueError(f"{path}.lines_100 必须是有限数值，收到: {val['lines_100']!r}")
        return
    if "twips" in val:
        if isinstance(val["twips"], bool) or not isinstance(val["twips"], int):
            raise ValueError(f"{path}.twips 必须是整数，收到: {val['twips']!r}")
        return
    if "pt" in val:
        if not _is_real_number(val["pt"]):
            raise ValueError(f"{path}.pt 必须是有限数值，收到: {val['pt']!r}")
        return
    if "unit" in val and "value" in val:
        unit = str(val["unit"]).strip().lower()
        num = val["value"]
        if not _is_real_number(num):
            raise ValueError(f"{path}.value 必须是有限数值，收到: {num!r}")
        if unit in ("line", "lines", "pt"):
            return
        if unit in ("twip", "twips"):
            if isinstance(num, bool) or not isinstance(num, int):
                raise ValueError(f"{path}.value 必须是整数 twips，收到: {num!r}")
            return
    raise ValueError(f"{path} 缺少有效段距单位字段，收到: {val!r}")


def _validate_gap_value(val: Any, path: str) -> None:
    if isinstance(val, bool):
        return
    if isinstance(val, int):
        if val < 0:
            raise ValueError(f"{path} 不能为负数，收到: {val!r}")
        return
    if isinstance(val, str):
        low = val.strip().lower() if val not in (" ", "  ", "\t") else val
        if low in _VALID_GAP_STRINGS or val.strip().lower() in _VALID_GAP_STRINGS:
            return
        raise ValueError(f"{path} 不支持的间隔值: {val!r}")
    if isinstance(val, dict):
        gtype = str(val.get("type") or val.get("kind") or val.get("mode") or "space").strip().lower()
        count = val.get("count") if "count" in val else val.get("spaces")
        if count is not None and (isinstance(count, bool) or not isinstance(count, int) or count < 0):
            raise ValueError(f"{path} 数量必须是非负整数，收到: {val!r}")
        if gtype in ("none", "无") or count == 0:
            return
        if gtype in ("tab", "制表符", "whitespace", "any_space", "空白", "space"):
            return
    raise ValueError(f"{path} 间隔格式非法，收到: {val!r}")


def _validate_known_field_value(section: str, key: str, value: Any, path: str) -> Any:
    """对已知字段校验类型与单位，区分布尔与数字，报错携带字段路径。"""
    if section == "format":
        if key == "size_pt":
            try:
                return validate_size_pt(value)
            except ValueError as exc:
                raise ValueError(f"{path}: {exc}") from exc
        if key in _STRICT_BOOL_FORMAT_KEYS:
            if type(value) is not bool:
                raise ValueError(f"{path} 必须是布尔值，收到: {value!r}")
            return value
        if key in _STRICT_STR_FORMAT_KEYS:
            if not isinstance(value, str) or not value.strip():
                raise ValueError(f"{path} 必须是非空字符串，收到: {value!r}")
            if key == "alignment" and value.strip().lower() not in _VALID_ALIGNMENTS:
                raise ValueError(f"{path} 不支持的对齐方式: {value!r}")
            return value
        if key in _LENGTH_FORMAT_KEYS:
            _validate_length_value(value, path)
            return copy.deepcopy(value)
        if key == "special_indent":
            _validate_special_indent_value(value, path)
            return copy.deepcopy(value)
        if key == "line_spacing":
            _validate_line_spacing_value(value, path)
            return copy.deepcopy(value)
        if key in _SPACE_FORMAT_KEYS:
            _validate_space_value(value, path)
            return copy.deepcopy(value)
        return copy.deepcopy(value)

    if section == "constraints":
        if key in _STRICT_BOOL_CONSTRAINT_KEYS:
            if type(value) is not bool:
                raise ValueError(f"{path} 必须是布尔值，收到: {value!r}")
            return value
        if key == "caption_position":
            if type(value) is bool:
                return value
            if isinstance(value, str) and value.strip().lower() in _VALID_CAPTION_POSITIONS:
                return value
            raise ValueError(f"{path} 不支持的题名位置值: {value!r}")
        if key == "number_title_gap":
            _validate_gap_value(value, path)
            return copy.deepcopy(value)
        if key == "number_pattern":
            if value is False:
                return False
            if isinstance(value, str):
                pat_str = value
            elif isinstance(value, dict) and isinstance(value.get("regex") or value.get("pattern"), str):
                pat_str = value.get("regex") or value.get("pattern")
            else:
                raise ValueError(f"{path} 必须是非空正则字符串、含 regex/pattern 的字典或 false，收到: {value!r}")
            if not pat_str:
                raise ValueError(f"{path} 正则表达式不能为空，收到: {value!r}")
            try:
                re.compile(pat_str)
            except re.error as exc:
                raise ValueError(f"{path} 正则表达式非法: {exc}") from exc
            return copy.deepcopy(value)
        return copy.deepcopy(value)

    return copy.deepcopy(value)


def _validate_value_for_key(section: str, key: str, value: Any) -> Any:
    if section == "format" and key == "size_pt":
        return validate_size_pt(value)
    return value


def _canonical_value(value: Any) -> Any:
    """生成严格区分布尔值与整数的规范化可哈希表示，用于冲突比对。"""
    if type(value) is bool:
        return ("bool", value)
    if isinstance(value, (int, float)):
        return ("num", float(value))
    if value is None:
        return ("none", None)
    if isinstance(value, str):
        return ("str", value)
    if isinstance(value, list):
        return ("list", tuple(_canonical_value(item) for item in value))
    if isinstance(value, dict):
        return (
            "dict",
            tuple(sorted((k, _canonical_value(v)) for k, v in value.items())),
        )
    return (type(value).__name__, value)


def _make_candidate(ev: dict[str, Any]) -> dict[str, Any]:
    return {
        "evidence_id": ev["id"],
        "value": ev["value"],
        "raw": ev["raw"],
        "origin": ev["origin"],
        "source": ev["source"],
        "locator": ev["locator"],
    }


def _normalize_input_evidence(raw_ev: Any, seen_ids: set[str]) -> tuple[dict[str, Any], bool]:
    if not isinstance(raw_ev, dict):
        raise ValueError(f"证据条目必须是字典，收到: {type(raw_ev).__name__}")
    if "pending" in raw_ev:
        raise ValueError("规则契约禁止包含 pending 字段")
    required = EVIDENCE_FIELDS - {"overridden_by"}
    missing = required - set(raw_ev.keys())
    if missing:
        raise ValueError(f"证据条目缺少必要字段: {sorted(missing)}")
    extra = set(raw_ev.keys()) - EVIDENCE_FIELDS - {"ambiguous"}
    if extra:
        raise ValueError(f"证据条目包含未定义字段: {sorted(extra)}")

    ev_id = _require_non_empty_str(raw_ev["id"], "id")
    if ev_id in seen_ids:
        raise ValueError(f"证据 id 重复: {ev_id!r}")
    seen_ids.add(ev_id)

    object_id = raw_ev["object_id"]
    section = raw_ev["section"]
    key = raw_ev["key"]
    _validate_target(object_id, section, key)

    origin = raw_ev["origin"]
    if not isinstance(origin, str) or origin not in ALLOWED_ORIGINS:
        raise ValueError(f"非法证据来源类型 origin: {origin!r}")

    raw_text = raw_ev["raw"]
    if not isinstance(raw_text, str):
        raise ValueError(f"证据原文 raw 必须是字符串，收到: {type(raw_text).__name__}")

    source = _require_non_empty_str(raw_ev["source"], "source")
    locator = _require_non_empty_str(raw_ev["locator"], "locator")

    overridden_by = raw_ev.get("overridden_by")
    if overridden_by is not None:
        _require_non_empty_str(overridden_by, "overridden_by")

    ambiguous_flag = raw_ev.get("ambiguous", False)
    if not isinstance(ambiguous_flag, bool):
        raise ValueError(f"ambiguous 标记必须是布尔值，收到: {ambiguous_flag!r}")

    value = raw_ev["value"]
    is_ambiguous = (
        ambiguous_flag or value is None or raw_text.strip() in AMBIGUOUS_RAW_VALUES
    )
    if is_ambiguous:
        # 歧义证据绝不保留 0 或 false 作为规范化值，强制归一化为 None
        normalized_value = None
    else:
        normalized_value = _validate_value_for_key(section, key, value)

    record = {
        "id": ev_id,
        "object_id": object_id,
        "section": section,
        "key": key,
        "value": normalized_value,
        "raw": raw_text,
        "origin": origin,
        "source": source,
        "locator": locator,
        "overridden_by": None,
    }
    return record, is_ambiguous


def _all_agree(items: list[dict[str, Any]]) -> bool:
    first = _canonical_value(items[0]["value"])
    return all(_canonical_value(item["value"]) == first for item in items[1:])


def _set_effective(
    objects: dict[str, dict[str, dict[str, Any]]],
    object_id: str,
    section: str,
    key: str,
    value: Any,
) -> None:
    obj_entry = objects.setdefault(object_id, {})
    sec_entry = obj_entry.setdefault(section, {})
    sec_entry[key] = value


def resolve_rules(evidences: list[dict[str, Any]]) -> dict[str, Any]:
    """按显式优先、三态保留和冲突聚合规则归并证据列表。"""
    if not isinstance(evidences, list):
        raise ValueError("evidences 必须是列表")
    if not evidences:
        return {"objects": {}, "evidences": [], "conflicts": []}

    normalized: list[dict[str, Any]] = []
    ambiguous_ids: set[str] = set()
    seen_ids: set[str] = set()
    groups: dict[tuple[str, str, str], list[dict[str, Any]]] = {}

    for raw_ev in evidences:
        record, is_ambiguous = _normalize_input_evidence(raw_ev, seen_ids)
        normalized.append(record)
        if is_ambiguous:
            ambiguous_ids.add(record["id"])
        group_key = (record["object_id"], record["section"], record["key"])
        groups.setdefault(group_key, []).append(record)

    objects: dict[str, dict[str, dict[str, Any]]] = {}
    conflicts: list[dict[str, Any]] = []

    def add_conflict(
        object_id: str,
        section: str,
        key: str,
        reason: str,
        candidates_src: list[dict[str, Any]],
    ) -> None:
        idx = len(conflicts) + 1
        conflicts.append(
            {
                "id": f"cf-{idx:03d}-{object_id}-{section}-{key}",
                "object_id": object_id,
                "section": section,
                "key": key,
                "reason": reason,
                "candidates": [_make_candidate(item) for item in candidates_src],
            }
        )

    for (object_id, section, key), items in groups.items():
        if any(item["id"] in ambiguous_ids for item in items):
            add_conflict(object_id, section, key, "ambiguous_value", items)
            continue

        explicit_items = [item for item in items if item["origin"] == "explicit"]
        implicit_items = [item for item in items if item["origin"] == "implicit"]
        inferred_items = [item for item in items if item["origin"] == "inferred"]

        if explicit_items:
            if _all_agree(explicit_items):
                winner = explicit_items[0]
                _set_effective(objects, object_id, section, key, winner["value"])
                for lower in (*implicit_items, *inferred_items):
                    lower["overridden_by"] = winner["id"]
            else:
                add_conflict(object_id, section, key, "explicit_conflict", explicit_items)
        elif implicit_items:
            if _all_agree(implicit_items):
                winner = implicit_items[0]
                _set_effective(objects, object_id, section, key, winner["value"])
                for lower in inferred_items:
                    lower["overridden_by"] = winner["id"]
            else:
                add_conflict(object_id, section, key, "explicit_conflict", implicit_items)
        elif inferred_items:
            add_conflict(object_id, section, key, "inferred_unconfirmed", inferred_items)

    return {"objects": objects, "evidences": normalized, "conflicts": conflicts}


def _validate_v2_doc(data: dict[str, Any]) -> dict[str, Any]:
    if not isinstance(data, dict):
        raise ValueError("规则文档顶层必须是字典")
    if "pending" in data:
        raise ValueError("规则文档禁止包含 pending 字段，歧义项须统一归入 conflicts")
    if set(data.keys()) != TOP_LEVEL_KEYS:
        raise ValueError(
            f"v0.2 规则文档顶层字段必须且只能包含 {sorted(TOP_LEVEL_KEYS)}，收到: {sorted(data.keys())}"
        )

    raw_objects = data["objects"]
    raw_evidences = data["evidences"]
    raw_conflicts = data["conflicts"]
    if not isinstance(raw_objects, dict):
        raise ValueError("objects 必须是字典")
    if not isinstance(raw_evidences, list):
        raise ValueError("evidences 必须是列表")
    if not isinstance(raw_conflicts, list):
        raise ValueError("conflicts 必须是列表")

    objects: dict[str, dict[str, dict[str, Any]]] = {}
    for object_id, sections in raw_objects.items():
        if not isinstance(object_id, str) or not object_id.strip():
            raise ValueError(f"objects 包含非法对象标识: {object_id!r}")
        obj_path = f"objects.{object_id}"
        if not isinstance(sections, dict):
            raise ValueError(f"{obj_path} 必须是字典")
        if "pending" in sections:
            raise ValueError(f"{obj_path} 禁止包含 pending 字段")
        extra_sections = set(sections.keys()) - ALLOWED_SECTIONS
        if extra_sections:
            raise ValueError(
                f"{obj_path} 存在非法分组: {sorted(extra_sections)}（仅允许 format 或 constraints）"
            )
        clean_sections: dict[str, dict[str, Any]] = {}
        for section, props in sections.items():
            sec_path = f"{obj_path}.{section}"
            if not isinstance(props, dict):
                raise ValueError(f"{sec_path} 必须是字典")
            if "pending" in props:
                raise ValueError(f"{sec_path} 禁止包含 pending 字段")
            allowed_keys = FORMAT_KEYS if section == "format" else CONSTRAINT_KEYS
            clean_props: dict[str, Any] = {}
            for key, value in props.items():
                if not isinstance(key, str) or not key.strip():
                    raise ValueError(f"{sec_path} 包含非法字段名: {key!r}")
                field_path = f"{sec_path}.{key}"
                if value is None:
                    clean_props[key] = None
                elif key in allowed_keys:
                    clean_props[key] = _validate_known_field_value(section, key, value, field_path)
                else:
                    # 未知扩展字段原样保留，不改名、不放宽可执行词表
                    clean_props[key] = copy.deepcopy(value)
            clean_sections[section] = clean_props
        objects[object_id] = clean_sections

    evidences: list[dict[str, Any]] = []
    seen_ev_ids: set[str] = set()
    for idx, raw_ev in enumerate(raw_evidences):
        ev_path = f"evidences[{idx}]"
        if not isinstance(raw_ev, dict):
            raise ValueError(f"{ev_path} 必须是字典")
        if "pending" in raw_ev:
            raise ValueError(f"{ev_path} 禁止包含 pending 字段")
        if set(raw_ev.keys()) != EVIDENCE_FIELDS:
            raise ValueError(
                f"{ev_path} 字段必须严格等于 {sorted(EVIDENCE_FIELDS)}，收到: {sorted(raw_ev.keys())}"
            )
        ev_id = _require_non_empty_str(raw_ev["id"], f"{ev_path}.id")
        if ev_id in seen_ev_ids:
            raise ValueError(f"{ev_path}.id 重复: {ev_id!r}")
        seen_ev_ids.add(ev_id)

        object_id = _require_non_empty_str(raw_ev["object_id"], f"{ev_path}.object_id")
        section = raw_ev["section"]
        if not isinstance(section, str) or section not in ALLOWED_SECTIONS:
            raise ValueError(f"{ev_path}.section 非法: {section!r}（仅允许 format 或 constraints）")
        key = _require_non_empty_str(raw_ev["key"], f"{ev_path}.key")

        origin = raw_ev["origin"]
        if not isinstance(origin, str) or origin not in ALLOWED_ORIGINS:
            raise ValueError(f"{ev_path}.origin 非法: {origin!r}")
        if not isinstance(raw_ev["raw"], str):
            raise ValueError(f"{ev_path}.raw 必须是字符串")

        # source 与 locator 缺失（空串或 None）允许通过加载，由 prepare_rules 单独停用该字段；
        # 非字符串/None 类型仍视为结构损坏直接拒绝。
        source = raw_ev["source"]
        if source is not None and not isinstance(source, str):
            raise ValueError(f"{ev_path}.source 必须是字符串或 null，收到: {source!r}")
        locator = raw_ev["locator"]
        if locator is not None and not isinstance(locator, str):
            raise ValueError(f"{ev_path}.locator 必须是字符串或 null，收到: {locator!r}")

        overridden_by = raw_ev["overridden_by"]
        if overridden_by is not None:
            _require_non_empty_str(overridden_by, f"{ev_path}.overridden_by")

        if raw_ev["value"] is not None and section == "format" and key == "size_pt":
            try:
                validate_size_pt(raw_ev["value"])
            except ValueError as exc:
                raise ValueError(f"{ev_path}.value: {exc}") from exc

        evidences.append(copy.deepcopy(raw_ev))

    # 校验 evidences.overridden_by 引用完整性（禁止自引用与悬空引用）
    for idx, ev in enumerate(evidences):
        overridden_by = ev["overridden_by"]
        if overridden_by is not None:
            if overridden_by == ev["id"]:
                raise ValueError(f"evidences[{idx}].overridden_by 不能指向自身: {overridden_by!r}")
            if overridden_by not in seen_ev_ids:
                raise ValueError(f"evidences[{idx}].overridden_by 指向不存在的证据 id: {overridden_by!r}")

    conflicts: list[dict[str, Any]] = []
    seen_cf_ids: set[str] = set()
    for idx, raw_cf in enumerate(raw_conflicts):
        cf_path = f"conflicts[{idx}]"
        if not isinstance(raw_cf, dict):
            raise ValueError(f"{cf_path} 必须是字典")
        if "pending" in raw_cf:
            raise ValueError(f"{cf_path} 禁止包含 pending 字段")
        if set(raw_cf.keys()) != CONFLICT_FIELDS:
            raise ValueError(
                f"{cf_path} 字段必须严格等于 {sorted(CONFLICT_FIELDS)}，收到: {sorted(raw_cf.keys())}"
            )
        cf_id = _require_non_empty_str(raw_cf["id"], f"{cf_path}.id")
        if cf_id in seen_cf_ids:
            raise ValueError(f"{cf_path}.id 重复: {cf_id!r}")
        seen_cf_ids.add(cf_id)
        _require_non_empty_str(raw_cf["object_id"], f"{cf_path}.object_id")
        cf_section = raw_cf["section"]
        if not isinstance(cf_section, str) or cf_section not in ALLOWED_SECTIONS:
            raise ValueError(f"{cf_path}.section 非法: {cf_section!r}（仅允许 format 或 constraints）")
        _require_non_empty_str(raw_cf["key"], f"{cf_path}.key")
        if raw_cf["reason"] not in CONFLICT_REASONS:
            raise ValueError(f"{cf_path}.reason 非法: {raw_cf['reason']!r}")
        raw_candidates = raw_cf["candidates"]
        if not isinstance(raw_candidates, list) or not raw_candidates:
            raise ValueError(f"{cf_path}.candidates 必须是非空列表")
        candidates: list[dict[str, Any]] = []
        for cidx, cand in enumerate(raw_candidates):
            cand_path = f"{cf_path}.candidates[{cidx}]"
            if not isinstance(cand, dict) or set(cand.keys()) != CANDIDATE_FIELDS:
                raise ValueError(
                    f"{cand_path} 字段必须严格等于 {sorted(CANDIDATE_FIELDS)}"
                )
            ref_id = _require_non_empty_str(cand["evidence_id"], f"{cand_path}.evidence_id")
            if ref_id not in seen_ev_ids:
                raise ValueError(f"{cand_path}.evidence_id 指向不存在的证据 id: {ref_id!r}")
            if cand["origin"] not in ALLOWED_ORIGINS:
                raise ValueError(f"{cand_path}.origin 非法: {cand['origin']!r}")
            if not isinstance(cand["raw"], str):
                raise ValueError(f"{cand_path}.raw 必须是字符串")
            if cand["source"] is not None and not isinstance(cand["source"], str):
                raise ValueError(f"{cand_path}.source 必须是字符串或 null")
            if cand["locator"] is not None and not isinstance(cand["locator"], str):
                raise ValueError(f"{cand_path}.locator 必须是字符串或 null")
            candidates.append(copy.deepcopy(cand))
        conflicts.append(
            {
                "id": cf_id,
                "object_id": raw_cf["object_id"],
                "section": cf_section,
                "key": raw_cf["key"],
                "reason": raw_cf["reason"],
                "candidates": candidates,
            }
        )

    return {"objects": objects, "evidences": evidences, "conflicts": conflicts}


_MISSING = object()


def _is_known_target(object_id: str, section: str, key: str) -> bool:
    if object_id not in OBJECT_CATALOG or section not in ALLOWED_SECTIONS:
        return False
    allowed = FORMAT_KEYS if section == "format" else CONSTRAINT_KEYS
    return key in allowed


def _has_valid_source_and_locator(ev: dict[str, Any]) -> bool:
    source = ev.get("source")
    locator = ev.get("locator")
    return (
        isinstance(source, str)
        and bool(source.strip())
        and isinstance(locator, str)
        and bool(locator.strip())
    )


def _normalize_length_value(val: Any) -> tuple[str, float] | None:
    if _is_real_number(val):
        if val == 0:
            return ("zero", 0.0)
        return None
    if not isinstance(val, dict):
        return None
    keys = set(val.keys())
    if keys == {"chars"} and _is_real_number(val["chars"]):
        num = float(val["chars"])
        return ("zero", 0.0) if num == 0.0 else ("chars", num)
    if keys == {"chars_100"} and _is_real_number(val["chars_100"]):
        num = float(val["chars_100"]) / 100.0
        return ("zero", 0.0) if num == 0.0 else ("chars", num)
    if keys == {"twips"} and not isinstance(val["twips"], bool) and isinstance(val["twips"], int):
        num = float(val["twips"])
        return ("zero", 0.0) if num == 0.0 else ("twips", num)
    if keys == {"cm"} and _is_real_number(val["cm"]):
        num = float(val["cm"])
        return ("zero", 0.0) if num == 0.0 else ("cm", num)
    if keys == {"unit", "value"}:
        unit = str(val["unit"]).strip().lower()
        num_raw = val["value"]
        if unit in ("char", "chars") and _is_real_number(num_raw):
            num = float(num_raw)
            return ("zero", 0.0) if num == 0.0 else ("chars", num)
        if unit == "cm" and _is_real_number(num_raw):
            num = float(num_raw)
            return ("zero", 0.0) if num == 0.0 else ("cm", num)
        if unit in ("twip", "twips") and not isinstance(num_raw, bool) and isinstance(num_raw, int):
            num = float(num_raw)
            return ("zero", 0.0) if num == 0.0 else ("twips", num)
    return None


def _normalize_special_indent_value(val: Any) -> tuple[str, tuple[str, float] | None] | None:
    if isinstance(val, str) and val.strip().lower() == "none":
        return ("none", None)
    if not isinstance(val, dict):
        return None
    raw_type = val.get("type") or val.get("mode") or val.get("kind")
    if not isinstance(raw_type, str):
        return None
    tl = raw_type.strip().lower()
    if tl not in _VALID_SPECIAL_INDENT_TYPES:
        return None
    if tl == "none":
        return ("none", None)
    norm_type = "first_line" if tl in ("firstline", "first_line") else tl
    length_part = {k: v for k, v in val.items() if k not in ("type", "mode", "kind")}
    norm_len = _normalize_length_value(length_part)
    if norm_len is None:
        return None
    return (norm_type, norm_len)


def _normalize_space_value(val: Any) -> tuple[str, float] | None:
    if _is_real_number(val):
        if val == 0:
            return ("zero", 0.0)
        return None
    if not isinstance(val, dict):
        return None
    keys = set(val.keys())
    if keys == {"lines"} and _is_real_number(val["lines"]):
        num = float(val["lines"])
        return ("zero", 0.0) if num == 0.0 else ("lines", num)
    if keys == {"lines_100"} and _is_real_number(val["lines_100"]):
        num = float(val["lines_100"]) / 100.0
        return ("zero", 0.0) if num == 0.0 else ("lines", num)
    if keys == {"twips"} and not isinstance(val["twips"], bool) and isinstance(val["twips"], int):
        num = float(val["twips"])
        return ("zero", 0.0) if num == 0.0 else ("twips", num)
    if keys == {"pt"} and _is_real_number(val["pt"]):
        num = float(val["pt"])
        return ("zero", 0.0) if num == 0.0 else ("pt", num)
    if keys == {"unit", "value"}:
        unit = str(val["unit"]).strip().lower()
        num_raw = val["value"]
        if unit in ("line", "lines") and _is_real_number(num_raw):
            num = float(num_raw)
            return ("zero", 0.0) if num == 0.0 else ("lines", num)
        if unit == "pt" and _is_real_number(num_raw):
            num = float(num_raw)
            return ("zero", 0.0) if num == 0.0 else ("pt", num)
        if unit in ("twip", "twips") and not isinstance(num_raw, bool) and isinstance(num_raw, int):
            num = float(num_raw)
            return ("zero", 0.0) if num == 0.0 else ("twips", num)
    return None


def _normalize_line_spacing_value(val: Any) -> tuple[str, float] | None:
    if isinstance(val, str):
        sl = val.strip().lower()
        if sl == "single":
            return ("multiple", 1.0)
        if sl in ("oneandhalf", "one_and_half", "1.5"):
            return ("multiple", 1.5)
        if sl == "double":
            return ("multiple", 2.0)
        return None
    if not isinstance(val, dict):
        return None
    mode_raw = val.get("type") or val.get("line_rule") or val.get("mode") or val.get("rule")
    if isinstance(mode_raw, str):
        if not set(val.keys()) <= {"type", "line_rule", "mode", "rule", "multiple", "value", "pt"}:
            return None
        ml = mode_raw.strip().lower()
        if ml == "single":
            return ("multiple", 1.0)
        if ml == "double":
            return ("multiple", 2.0)
        if ml in ("auto", "multiple"):
            num = val["multiple"] if "multiple" in val else val.get("value")
            if _is_real_number(num) and num > 0:
                return ("multiple", float(num))
            return None
        if ml == "exact":
            num = val["pt"] if "pt" in val else val.get("value")
            if _is_real_number(num) and num > 0:
                return ("exact", float(num))
            return None
        if ml in ("atleast", "at_least"):
            num = val["pt"] if "pt" in val else val.get("value")
            if _is_real_number(num) and num > 0:
                return ("at_least", float(num))
            return None
        return None
    keys = set(val.keys())
    if keys == {"multiple"} and _is_real_number(val["multiple"]) and val["multiple"] > 0:
        return ("multiple", float(val["multiple"]))
    if keys == {"exact_pt"} and _is_real_number(val["exact_pt"]) and val["exact_pt"] > 0:
        return ("exact", float(val["exact_pt"]))
    if keys == {"at_least_pt"} and _is_real_number(val["at_least_pt"]) and val["at_least_pt"] > 0:
        return ("at_least", float(val["at_least_pt"]))
    return None


def _unit_tuple_equal(left: tuple[str, float], right: tuple[str, float]) -> bool:
    return left[0] == right[0] and math.isclose(left[1], right[1], rel_tol=1e-9, abs_tol=1e-9)


def _values_strictly_equal(
    section: str, key: str, target_value: Any, resolved_value: Any
) -> bool:
    """严格比较配置值与归并证据值：严格区分布尔与数字，并支持已知单位语义等价。"""
    if type(target_value) is bool or type(resolved_value) is bool:
        return (
            type(target_value) is bool
            and type(resolved_value) is bool
            and target_value is resolved_value
        )

    if section == "format":
        if key in _LENGTH_FORMAT_KEYS:
            left = _normalize_length_value(target_value)
            right = _normalize_length_value(resolved_value)
            if left is not None and right is not None:
                return _unit_tuple_equal(left, right)
            return _canonical_value(target_value) == _canonical_value(resolved_value)
        if key in _SPACE_FORMAT_KEYS:
            left = _normalize_space_value(target_value)
            right = _normalize_space_value(resolved_value)
            if left is not None and right is not None:
                return _unit_tuple_equal(left, right)
            return _canonical_value(target_value) == _canonical_value(resolved_value)
        if key == "line_spacing":
            left = _normalize_line_spacing_value(target_value)
            right = _normalize_line_spacing_value(resolved_value)
            if left is not None and right is not None:
                return _unit_tuple_equal(left, right)
            return _canonical_value(target_value) == _canonical_value(resolved_value)
        if key == "special_indent":
            left_si = _normalize_special_indent_value(target_value)
            right_si = _normalize_special_indent_value(resolved_value)
            if left_si is not None and right_si is not None:
                if left_si[0] != right_si[0]:
                    return False
                if left_si[1] is None or right_si[1] is None:
                    return left_si[1] is None and right_si[1] is None
                return _unit_tuple_equal(left_si[1], right_si[1])
            return _canonical_value(target_value) == _canonical_value(resolved_value)

    return _canonical_value(target_value) == _canonical_value(resolved_value)


def _candidate_dedup_key(cand: dict[str, Any]) -> tuple[Any, ...]:
    return (
        cand["evidence_id"],
        cand["origin"],
        cand["source"],
        cand["locator"],
        cand["raw"],
        _canonical_value(cand["value"]),
    )


def _merge_conflicts(
    raw_conflicts: list[dict[str, Any]],
    resolved_conflicts: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], dict[tuple[str, str, str], dict[str, Any]]]:
    merged: list[dict[str, Any]] = []
    conflict_by_key: dict[tuple[str, str, str], dict[str, Any]] = {}
    seen_cand_keys: dict[tuple[str, str, str], set[tuple[Any, ...]]] = {}
    used_ids: set[str] = set()

    for source_list in (raw_conflicts, resolved_conflicts):
        for cf in source_list:
            key_tuple = (cf["object_id"], cf["section"], cf["key"])
            if key_tuple not in conflict_by_key:
                cf_id = cf["id"]
                if cf_id in used_ids:
                    seq = len(merged) + 1
                    while (
                        f"cf-{seq:03d}-{cf['object_id']}-{cf['section']}-{cf['key']}"
                        in used_ids
                    ):
                        seq += 1
                    cf_id = f"cf-{seq:03d}-{cf['object_id']}-{cf['section']}-{cf['key']}"
                used_ids.add(cf_id)

                dedup_cands: list[dict[str, Any]] = []
                cand_set: set[tuple[Any, ...]] = set()
                for cand in cf["candidates"]:
                    dk = _candidate_dedup_key(cand)
                    if dk not in cand_set:
                        cand_set.add(dk)
                        dedup_cands.append(copy.deepcopy(cand))

                entry = {
                    "id": cf_id,
                    "object_id": cf["object_id"],
                    "section": cf["section"],
                    "key": cf["key"],
                    "reason": cf["reason"],
                    "candidates": dedup_cands,
                }
                merged.append(entry)
                conflict_by_key[key_tuple] = entry
                seen_cand_keys[key_tuple] = cand_set
            else:
                existing = conflict_by_key[key_tuple]
                cand_set = seen_cand_keys[key_tuple]
                for cand in cf["candidates"]:
                    dk = _candidate_dedup_key(cand)
                    if dk not in cand_set:
                        cand_set.add(dk)
                        existing["candidates"].append(copy.deepcopy(cand))

    return merged, conflict_by_key


def prepare_rules(doc: dict[str, Any]) -> dict[str, Any]:
    """按来源归并候选规则并逐字段执行严格证据校验，输出分离的生效规则与原始规则。"""
    raw_doc = _validate_v2_doc(doc)

    evidences_by_key: dict[tuple[str, str, str], list[dict[str, Any]]] = {}
    missing_loc_by_key: dict[tuple[str, str, str], list[dict[str, Any]]] = {}
    resolvable_evidences: list[dict[str, Any]] = []

    for ev in raw_doc["evidences"]:
        key_tuple = (ev["object_id"], ev["section"], ev["key"])
        evidences_by_key.setdefault(key_tuple, []).append(ev)
        if not _is_known_target(ev["object_id"], ev["section"], ev["key"]):
            continue
        if _has_valid_source_and_locator(ev):
            resolvable_evidences.append(copy.deepcopy(ev))
        else:
            missing_loc_by_key.setdefault(key_tuple, []).append(ev)

    if resolvable_evidences:
        resolved = resolve_rules(resolvable_evidences)
    else:
        resolved = {"objects": {}, "evidences": [], "conflicts": []}

    resolved_ev_by_id = {ev["id"]: ev for ev in resolved["evidences"]}
    resolved_evidences = copy.deepcopy(raw_doc["evidences"])
    for ev in resolved_evidences:
        if ev["id"] in resolved_ev_by_id:
            ev["overridden_by"] = resolved_ev_by_id[ev["id"]]["overridden_by"]
            ev["value"] = copy.deepcopy(resolved_ev_by_id[ev["id"]]["value"])

    merged_conflicts, conflict_by_key = _merge_conflicts(
        raw_doc["conflicts"], resolved["conflicts"]
    )

    effective_objects: dict[str, dict[str, dict[str, Any]]] = {}
    diagnostics: list[dict[str, Any]] = []
    skipped: list[dict[str, Any]] = []

    for object_id, sections in raw_doc["objects"].items():
        obj_known = object_id in OBJECT_CATALOG
        for section, props in sections.items():
            allowed_keys = FORMAT_KEYS if section == "format" else CONSTRAINT_KEYS
            for key, target_value in props.items():
                if target_value is None:
                    continue

                path = f"{object_id}.{section}.{key}"
                if not obj_known or key not in allowed_keys:
                    skip_reason = "unknown_object" if not obj_known else "unknown_key"
                    detail = (
                        f"未知扩展对象 {object_id} 的字段 {path} 暂不支持自动检查，已跳过"
                        if skip_reason == "unknown_object"
                        else f"对象 {object_id} 的未知扩展属性 {path} 暂不支持自动检查，已跳过"
                    )
                    skip_item = {
                        "path": path,
                        "object_id": object_id,
                        "section": section,
                        "key": key,
                        "value": copy.deepcopy(target_value),
                        "reason": skip_reason,
                        "detail": detail,
                    }
                    skipped.append(skip_item)
                    diagnostics.append(copy.deepcopy(skip_item))
                    continue

                key_tuple = (object_id, section, key)
                if key_tuple in conflict_by_key:
                    cf = conflict_by_key[key_tuple]
                    diagnostics.append(
                        {
                            "path": path,
                            "object_id": object_id,
                            "section": section,
                            "key": key,
                            "reason": "conflict",
                            "conflict_reason": cf["reason"],
                            "conflict_id": cf["id"],
                            "detail": (
                                f"字段 {path} 存在未消解冲突（{cf['reason']}，"
                                f"冲突编号 {cf['id']}），已禁止启用"
                            ),
                        }
                    )
                    continue

                key_evidences = evidences_by_key.get(key_tuple, [])
                if not key_evidences:
                    diagnostics.append(
                        {
                            "path": path,
                            "object_id": object_id,
                            "section": section,
                            "key": key,
                            "reason": "missing_evidence",
                            "detail": f"字段 {path} 缺少匹配的规则证据，已禁止启用",
                        }
                    )
                    continue

                resolved_sec = resolved["objects"].get(object_id, {}).get(section, {})
                resolved_val = resolved_sec.get(key, _MISSING)
                if resolved_val is _MISSING:
                    if missing_loc_by_key.get(key_tuple):
                        diagnostics.append(
                            {
                                "path": path,
                                "object_id": object_id,
                                "section": section,
                                "key": key,
                                "reason": "missing_source_or_locator",
                                "detail": (
                                    f"字段 {path} 的证据缺少有效的 source 或 locator 定位信息，已禁止启用"
                                ),
                            }
                        )
                    else:
                        diagnostics.append(
                            {
                                "path": path,
                                "object_id": object_id,
                                "section": section,
                                "key": key,
                                "reason": "missing_evidence",
                                "detail": f"字段 {path} 缺少有效可归并的规则证据，已禁止启用",
                            }
                        )
                    continue

                if not _values_strictly_equal(section, key, target_value, resolved_val):
                    diagnostics.append(
                        {
                            "path": path,
                            "object_id": object_id,
                            "section": section,
                            "key": key,
                            "reason": "evidence_value_mismatch",
                            "expected": copy.deepcopy(target_value),
                            "resolved": copy.deepcopy(resolved_val),
                            "detail": (
                                f"字段 {path} 的配置值 {target_value!r} 与归并证据值 "
                                f"{resolved_val!r} 不一致，已禁止启用"
                            ),
                        }
                    )
                    continue

                _set_effective(
                    effective_objects,
                    object_id,
                    section,
                    key,
                    copy.deepcopy(target_value),
                )

    return {
        "effective": {
            "objects": effective_objects,
            "evidences": resolved_evidences,
            "conflicts": merged_conflicts,
        },
        "raw": raw_doc,
        "diagnostics": diagnostics,
        "skipped": skipped,
    }


def load_rules(path: str | Path) -> dict[str, Any]:
    """读取并校验规则 JSON 文件，兼容 v0.1 演示规则并归一化为 v0.2 结构。"""
    target = Path(path)
    data = json.loads(target.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict):
        raise ValueError("规则文件顶层必须是 JSON 对象")

    if is_v1_rule_dict(data):
        source = _require_non_empty_str(data["source"], "source")
        size = validate_size_pt(data["size_pt"])
        return {
            "objects": {"body": {"format": {"size_pt": size}}},
            "evidences": [
                {
                    "id": "ev-v1-body-size_pt",
                    "object_id": "body",
                    "section": "format",
                    "key": "size_pt",
                    "value": size,
                    "raw": str(size),
                    "origin": "explicit",
                    "source": source,
                    "locator": "v0.1",
                    "overridden_by": None,
                }
            ],
            "conflicts": [],
        }

    return _validate_v2_doc(data)
