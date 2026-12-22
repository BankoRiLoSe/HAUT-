"""55 对象规则字典、三态校验、显式优先证据归并与冲突聚合（仅依赖标准库）。"""

from __future__ import annotations

import json
import math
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
        if not isinstance(object_id, str) or object_id not in OBJECT_CATALOG:
            raise ValueError(f"objects 中存在未知对象标识: {object_id!r}")
        if not isinstance(sections, dict):
            raise ValueError(f"objects[{object_id!r}] 必须是字典")
        if "pending" in sections:
            raise ValueError(f"objects[{object_id!r}] 禁止包含 pending 字段")
        extra_sections = set(sections.keys()) - ALLOWED_SECTIONS
        if extra_sections:
            raise ValueError(
                f"objects[{object_id!r}] 存在非法分组: {sorted(extra_sections)}"
            )
        clean_sections: dict[str, dict[str, Any]] = {}
        for section, props in sections.items():
            if not isinstance(props, dict):
                raise ValueError(f"objects[{object_id!r}][{section!r}] 必须是字典")
            if "pending" in props:
                raise ValueError(f"objects[{object_id!r}][{section!r}] 禁止包含 pending 字段")
            clean_props: dict[str, Any] = {}
            for key, value in props.items():
                _validate_target(object_id, section, key)
                if value is None:
                    raise ValueError(
                        f"生效字段 objects[{object_id!r}][{section!r}][{key!r}] 不能为 None"
                    )
                clean_props[key] = _validate_value_for_key(section, key, value)
            clean_sections[section] = clean_props
        objects[object_id] = clean_sections

    evidences: list[dict[str, Any]] = []
    seen_ev_ids: set[str] = set()
    for raw_ev in raw_evidences:
        if not isinstance(raw_ev, dict):
            raise ValueError("evidences 中的条目必须是字典")
        if set(raw_ev.keys()) != EVIDENCE_FIELDS:
            raise ValueError(
                f"证据条目字段必须严格等于 {sorted(EVIDENCE_FIELDS)}，收到: {sorted(raw_ev.keys())}"
            )
        ev_id = _require_non_empty_str(raw_ev["id"], "id")
        if ev_id in seen_ev_ids:
            raise ValueError(f"证据 id 重复: {ev_id!r}")
        seen_ev_ids.add(ev_id)
        _validate_target(raw_ev["object_id"], raw_ev["section"], raw_ev["key"])
        if raw_ev["origin"] not in ALLOWED_ORIGINS:
            raise ValueError(f"非法 origin: {raw_ev['origin']!r}")
        if not isinstance(raw_ev["raw"], str):
            raise ValueError("证据字段 raw 必须是字符串")
        _require_non_empty_str(raw_ev["source"], "source")
        _require_non_empty_str(raw_ev["locator"], "locator")
        overridden_by = raw_ev["overridden_by"]
        if overridden_by is not None:
            _require_non_empty_str(overridden_by, "overridden_by")
        if raw_ev["value"] is not None:
            _validate_value_for_key(raw_ev["section"], raw_ev["key"], raw_ev["value"])
        evidences.append(dict(raw_ev))

    conflicts: list[dict[str, Any]] = []
    for raw_cf in raw_conflicts:
        if not isinstance(raw_cf, dict):
            raise ValueError("conflicts 中的条目必须是字典")
        if set(raw_cf.keys()) != CONFLICT_FIELDS:
            raise ValueError(
                f"冲突条目字段必须严格等于 {sorted(CONFLICT_FIELDS)}，收到: {sorted(raw_cf.keys())}"
            )
        _require_non_empty_str(raw_cf["id"], "id")
        _validate_target(raw_cf["object_id"], raw_cf["section"], raw_cf["key"])
        if raw_cf["reason"] not in CONFLICT_REASONS:
            raise ValueError(f"非法冲突原因 reason: {raw_cf['reason']!r}")
        raw_candidates = raw_cf["candidates"]
        if not isinstance(raw_candidates, list) or not raw_candidates:
            raise ValueError("冲突条目 candidates 必须是非空列表")
        candidates: list[dict[str, Any]] = []
        for cand in raw_candidates:
            if not isinstance(cand, dict) or set(cand.keys()) != CANDIDATE_FIELDS:
                raise ValueError(
                    f"冲突候选字段必须严格等于 {sorted(CANDIDATE_FIELDS)}"
                )
            _require_non_empty_str(cand["evidence_id"], "evidence_id")
            if cand["origin"] not in ALLOWED_ORIGINS:
                raise ValueError(f"非法候选 origin: {cand['origin']!r}")
            if not isinstance(cand["raw"], str):
                raise ValueError("冲突候选 raw 必须是字符串")
            _require_non_empty_str(cand["source"], "source")
            _require_non_empty_str(cand["locator"], "locator")
            candidates.append(dict(cand))
        conflicts.append(
            {
                "id": raw_cf["id"],
                "object_id": raw_cf["object_id"],
                "section": raw_cf["section"],
                "key": raw_cf["key"],
                "reason": raw_cf["reason"],
                "candidates": candidates,
            }
        )

    return {"objects": objects, "evidences": evidences, "conflicts": conflicts}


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
