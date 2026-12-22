"""DOCX 正文字号演示。只写入用户明确选择的普通段落。"""
import argparse
import hashlib
import io
import json
import math
import re
import sys
import tempfile
from pathlib import Path
from typing import Any
from xml.dom import minidom
from zipfile import BadZipFile, ZipFile

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

import docx_reader
import rules as rules_mod

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MAIN = "word/document.xml"
LOCATOR_VERSION = "docx-locator-v2"

_PROTECTED_NODE_PREFIXES = (
    "hdr:",
    "ftr:",
    "fn:",
    "en:",
    "cmt:",
    "footnote:",
    "endnote:",
    "comment:",
)

TOL_CM = 0.02
TOL_CHARS = 0.05
TOL_PT = 0.05
TOL_MULT = 0.01

P0_KEYS = (
    "font_zh",
    "font_en",
    "size_pt",
    "bold",
    "color",
    "alignment",
    "left_indent",
    "right_indent",
    "special_indent",
    "line_spacing",
    "space_before",
    "space_after",
)

P1_PAGINATION_KEYS = (
    "page_break_before",
    "keep_with_next",
    "keep_together",
)

_PAGINATION_TAG_MAP = {
    "page_break_before": "pageBreakBefore",
    "keep_with_next": "keepNext",
    "keep_together": "keepLines",
}

PROTECTED_BLANK_TAGS = (
    "sectPr",
    "br",
    "drawing",
    "pict",
    "object",
    "fldChar",
    "instrText",
    "bookmarkStart",
    "bookmarkEnd",
    "commentRangeStart",
    "commentRangeEnd",
)

RENDER_REVIEW_CONSTRAINT_KEYS = (
    "starts_new_page",
    "no_orphan_heading",
    "heading_on_one_page",
    "keep_on_page",
)

_HEADING_OBJECT_IDS = ("heading_1", "heading_2", "heading_3", "heading_4")
_PROTECTED_BLANK_TAG_SET = frozenset(PROTECTED_BLANK_TAGS)
_SUPPORTED_CORE_FORMAT_KEYS = frozenset(P0_KEYS) | frozenset(P1_PAGINATION_KEYS)
_DISABLED_FALSE_CONSTRAINT_KEYS = (
    frozenset({"number_pattern", "caption_position", "toc_entry", "extra_blank_lines"})
    | frozenset(RENDER_REVIEW_CONSTRAINT_KEYS)
)
_NO_EFFECTIVE_RULES_SCOPE = "无生效检查规则（未配置、缺少依据、存在冲突或暂不支持自动检查）"
_NUMBER_TITLE_RES = (
    re.compile(r"^(?P<num>第[一二三四五六七八九十百零\d]+[章节篇部分])(?P<gap>[\s\u3000]*)(?P<title>\S.*)$"),
    re.compile(r"^(?P<num>\d+(?:\.\d+)*\.?)(?P<gap>[\s\u3000]*)(?P<title>[^\d.\s\u3000].*)$"),
    re.compile(r"^(?P<num>[（(]?[一二三四五六七八九十\d]+[）)、.．])(?P<gap>[\s\u3000]*)(?P<title>\S.*)$"),
)
_TOC_PAGE_NUM_RE = re.compile(r"^(?:[IVXLCDMivxlcdm]+|\d+)$")
_TOC_LEADER_PAGE_RE = re.compile(r"(?:[.．·…]{2,}|\s{2,})\s*(?:[IVXLCDMivxlcdm]+|\d+)\s*$")

PPR_ORDER = (
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
    "pPrChange",
)

RPR_ORDER = (
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "oMath",
    "rPrChange",
)

_TOLERANCES = {
    "margin_cm": TOL_CM,
    "length_cm": TOL_CM,
    "indent_chars": TOL_CHARS,
    "line_pt": TOL_PT,
    "space_pt": TOL_PT,
    "line_mult": TOL_MULT,
}

_ALIGNMENT_ALIASES = {
    "left": "left",
    "start": "left",
    "center": "center",
    "right": "right",
    "end": "right",
    "both": "both",
    "justify": "both",
    "distribute": "distribute",
}

_SPECIAL_INDENT_ALIASES = {
    "firstline": "firstLine",
    "first_line": "firstLine",
    "hanging": "hanging",
    "none": "none",
}

_EPS = 1e-9


def children(node, tag):
    return [c for c in getattr(node, "childNodes", ())
            if c.namespaceURI == W and c.localName == tag]


def child(node, tag):
    return next(iter(children(node, tag)), None)


def attr(node, key="val"):
    return node.getAttributeNS(W, key) if node else ""


def parse_xml(raw):
    if b"<!DOCTYPE" in raw.upper():
        raise ValueError("不支持带有 DTD 的 XML")
    return minidom.parseString(raw).documentElement


def _validate_v1_rule(rule: Any) -> dict[str, Any]:
    if not isinstance(rule, dict) or set(rule) != {"source", "size_pt"}:
        raise ValueError("本版规则只接受 source 和 size_pt 两个字段")
    size = rule.get("size_pt")
    if not isinstance(rule.get("source"), str) or not rule["source"].strip():
        raise ValueError("规则需要提供 source 来源")
    if type(size) not in (int, float) or not 1 <= size <= 1638 or size * 2 % 1:
        raise ValueError("size_pt 应为 1 至 1638 之间的整数或半磅数值")
    return rule


def get_rules(path):
    rule = json.loads(path.read_text(encoding="utf-8-sig"))
    return _validate_v1_rule(rule)


def inherited_size(style):
    """先读正文样式，再向上找基样式和文档默认值。单位为半磅。"""
    index = {attr(s, "styleId"): s for s in children(style, "style")}
    default = next((k for k, s in index.items()
                    if attr(s, "type") == "paragraph" and attr(s, "default") in ("1", "true")), "Normal")
    fallback = child(child(child(style, "docDefaults"), "rPrDefault"), "rPr")

    def resolve(key):
        seen = set()
        while key:
            if key not in index or key in seen:
                return None
            seen.add(key)
            props = child(index[key], "rPr")
            size = child(props, "sz")
            if size:
                return attr(size)
            key = attr(child(index[key], "basedOn"))
        return attr(child(fallback, "sz"))
    return default, resolve(default)


def inspect_paragraph(p, number, default, base, target):
    text = "".join(t.firstChild.data for t in p.getElementsByTagNameNS(W, "t") if t.firstChild)
    row = {"id": number, "preview": text.strip()[:48]}
    props = child(p, "pPr")
    style_id = attr(child(props, "pStyle")) or default

    def skip(reason):
        return dict(row, status="skip", reason=reason)

    if not text.strip():
        return skip("空段落或非文字对象")
    if style_id != default or child(props, "outlineLvl") or child(props, "numPr"):
        return skip("非默认正文样式、标题或编号")
    if any(x.tagName not in ("w:pPr", "w:r") for x in p.childNodes if x.nodeType == x.ELEMENT_NODE):
        return skip("含链接、域、修订或嵌入对象")
    sizes = set()
    for run in children(p, "r"):
        rpr = child(run, "rPr")
        if (not child(run, "t") or child(rpr, "rStyle") or child(rpr, "vertAlign")
                or any(x.tagName not in ("w:rPr", "w:t") for x in run.childNodes
                       if x.nodeType == x.ELEMENT_NODE)):
            return skip("复杂文字或字符样式")
        direct = child(rpr, "sz")
        val = attr(direct) if direct else base
        if not val or not val.isdecimal():
            return skip("无法确认字号")
        sizes.add(int(val) / 2)
    if len(sizes) != 1:
        return skip("同段混合字号")
    actual = sizes.pop()
    return dict(row, size_pt=actual, status="match" if actual == target else "different")


def inspect(raw, rule):
    with ZipFile(io.BytesIO(raw)) as z:
        names = z.namelist()
        if len(set(names)) != len(names) or any(n.startswith("_xmlsignatures/") for n in names):
            raise ValueError("不处理重复部件或已签名的文档")
        doc = parse_xml(z.read(MAIN))
        style = parse_xml(z.read("word/styles.xml"))
    if doc.getAttribute("xmlns:w") != W:
        raise ValueError("本版仅支持使用 w 前缀的常规 Word 文档")
    default, base = inherited_size(style)
    if default != "Normal" and not any(
        attr(s, "styleId") == default and attr(child(s, "name")).lower() in ("normal", "正文")
        for s in children(style, "style")
    ):
        raise ValueError("无法确定默认样式是正文，请人工复核")
    paragraphs = children(child(doc, "body"), "p")
    rows = [inspect_paragraph(p, i, default, base, rule["size_pt"])
            for i, p in enumerate(paragraphs, 1)]
    digest = hashlib.sha256(raw + json.dumps(rule, sort_keys=True).encode()).hexdigest()
    report = {"revision": digest, "rule": rule, "paragraphs": rows,
              "scope": "仅主文档简单正文候选，不含表格、页眉、页脚和文本框"}
    return doc, paragraphs, report


def change_size(p, points):
    for run in children(p, "r"):
        props = child(run, "rPr")
        if not props:
            props = p.ownerDocument.createElementNS(W, "w:rPr")
            run.insertBefore(props, run.firstChild)
        size = child(props, "sz")
        if not size:
            size = p.ownerDocument.createElementNS(W, "w:sz")
            later = "szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange".split()
            anchor = next((c for c in props.childNodes if c.localName in later), None)
            props.insertBefore(size, anchor)
        size.setAttributeNS(W, "w:val", str(int(points * 2)))


def apply(raw, rule, revision, ids, out):
    doc, paragraphs, before = inspect(raw, rule)
    if revision != before["revision"]:
        raise ValueError("文档或规则已变化，请重新检查并确认")
    eligible = {r["id"] for r in before["paragraphs"] if r["status"] == "different"}
    chosen = set(ids)
    if not chosen or not chosen <= eligible:
        raise ValueError("只能选择检查结果中存在差异的段号")
    if out.suffix.lower() != ".docx":
        raise ValueError("输出文件必须是 DOCX")

    for i in chosen:
        change_size(paragraphs[i - 1], rule["size_pt"])
    xml = doc.ownerDocument.toxml(encoding="UTF-8", standalone=True)
    buf = io.BytesIO()
    with ZipFile(io.BytesIO(raw)) as src, ZipFile(buf, "w") as dest:
        for part in src.infolist():
            dest.writestr(part, xml if part.filename == MAIN else src.read(part))
    saved_doc, _, after = inspect(buf.getvalue(), rule)
    if saved_doc.toxml() != doc.toxml():
        raise ValueError("写入时发生了意外的文档结构变化")
    for old, new in zip(before["paragraphs"], after["paragraphs"], strict=True):
        expected = dict(old, status="match", size_pt=rule["size_pt"]) if old["id"] in chosen else old
        if new != expected:
            raise ValueError("副本复查失败，未输出")
    with out.open("xb") as file:
        file.write(buf.getvalue())
    if out.read_bytes() != buf.getvalue():
        raise ValueError("输出文件与复查内容不符")
    after.update(verified=True, changed=sorted(chosen), output=str(out.resolve()))
    return after


def _is_real_number(value: Any) -> bool:
    return not isinstance(value, bool) and type(value) in (int, float) and math.isfinite(value)


def values_match(unit_kind: str, actual: Any, expected: Any) -> bool:
    """按指定单位键名与容差比对实测值与目标值，不四舍五入覆盖原始测量值。"""
    if unit_kind == "size_pt":
        if not _is_real_number(actual) or not _is_real_number(expected):
            return False
        return actual == expected
    if unit_kind not in _TOLERANCES:
        raise ValueError(f"未知的比对单位类型: {unit_kind!r}")
    if not _is_real_number(actual) or not _is_real_number(expected):
        return False
    return abs(float(actual) - float(expected)) <= _TOLERANCES[unit_kind] + _EPS


def _read_docx_bytes(raw: bytes, mode: str = "spec") -> dict[str, Any]:
    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tf:
            tf.write(raw)
            tmp_path = Path(tf.name)
        return docx_reader.read_docx(tmp_path, mode=mode)
    finally:
        if tmp_path is not None and tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass


def _validate_targets(targets: Any) -> dict[str, str] | None:
    if targets is None:
        return None
    if not isinstance(targets, dict):
        raise ValueError("targets 必须是扁平映射对象 {node_id: object_id}")
    clean: dict[str, str] = {}
    for node_id, object_id in targets.items():
        if not isinstance(node_id, str) or not node_id.strip():
            raise ValueError(f"targets 节点标识必须是非空字符串，收到: {node_id!r}")
        if not isinstance(object_id, str) or object_id not in rules_mod.OBJECT_CATALOG:
            raise ValueError(f"未知对象标识 object_id: {object_id!r}")
        clean[node_id] = object_id
    return clean


def _is_protected_node_id(node_id: str) -> bool:
    return node_id.startswith(_PROTECTED_NODE_PREFIXES)


def _normalize_color_str(val: str) -> str:
    cleaned = val.strip().lstrip("#")
    if cleaned.lower() == "auto":
        return "auto"
    return cleaned.upper()


def _normalize_alignment(val: str) -> str:
    key = val.strip().lower()
    if key in _ALIGNMENT_ALIASES:
        return _ALIGNMENT_ALIASES[key]
    return key


def _parse_length_expected(exp: Any, label: str) -> tuple[str, float, int | None]:
    if _is_real_number(exp):
        if exp == 0:
            return ("cm", 0.0, 0)
        raise ValueError(f"{label} 非零值必须明确指定单位（cm/twips/chars/chars_100）")
    if not isinstance(exp, dict):
        raise ValueError(f"{label} 格式非法: {exp!r}")
    if "chars" in exp:
        if not _is_real_number(exp["chars"]):
            raise ValueError(f"{label}.chars 必须是数值: {exp['chars']!r}")
        return ("chars", float(exp["chars"]), None)
    if "chars_100" in exp:
        if not _is_real_number(exp["chars_100"]):
            raise ValueError(f"{label}.chars_100 必须是数值: {exp['chars_100']!r}")
        return ("chars", float(exp["chars_100"]) / 100.0, None)
    if "twips" in exp:
        if isinstance(exp["twips"], bool) or not isinstance(exp["twips"], int):
            raise ValueError(f"{label}.twips 必须是整数: {exp['twips']!r}")
        return ("cm", exp["twips"] * 2.54 / 1440.0, exp["twips"])
    if "cm" in exp:
        if not _is_real_number(exp["cm"]):
            raise ValueError(f"{label}.cm 必须是数值: {exp['cm']!r}")
        return ("cm", float(exp["cm"]), None)
    if "unit" in exp and "value" in exp:
        unit = str(exp["unit"]).strip().lower()
        val = exp["value"]
        if unit in ("char", "chars"):
            if not _is_real_number(val):
                raise ValueError(f"{label}.value 必须是数值: {val!r}")
            return ("chars", float(val), None)
        if unit == "cm":
            if not _is_real_number(val):
                raise ValueError(f"{label}.value 必须是数值: {val!r}")
            return ("cm", float(val), None)
        if unit in ("twip", "twips"):
            if isinstance(val, bool) or not isinstance(val, int):
                raise ValueError(f"{label}.value 必须是整数 twips: {val!r}")
            return ("cm", val * 2.54 / 1440.0, val)
    raise ValueError(f"{label} 缺少有效单位字段: {exp!r}")


def _parse_special_indent_expected(exp: Any) -> tuple[str, str | None, float | None, int | None]:
    if exp is False or (isinstance(exp, str) and exp.strip().lower() == "none"):
        return ("none", None, None, None)
    if not isinstance(exp, dict):
        raise ValueError(f"special_indent 格式非法: {exp!r}")
    raw_type = exp.get("type") or exp.get("mode") or exp.get("kind")
    if not isinstance(raw_type, str):
        raise ValueError(f"special_indent 缺少 type 字段: {exp!r}")
    norm_type = _SPECIAL_INDENT_ALIASES.get(raw_type.strip().lower())
    if norm_type is None:
        raise ValueError(f"不支持的 special_indent 类型: {raw_type!r}")
    if norm_type == "none":
        return ("none", None, None, None)
    unit, val, raw_twips = _parse_length_expected(exp, "special_indent")
    return (norm_type, unit, val, raw_twips)


def _parse_line_spacing_expected(exp: Any) -> tuple[str, float]:
    if isinstance(exp, str):
        key = exp.strip().lower()
        if key == "single":
            return ("multiple", 1.0)
        if key in ("oneandhalf", "one_and_half", "1.5"):
            return ("multiple", 1.5)
        if key == "double":
            return ("multiple", 2.0)
        raise ValueError(f"不支持的 line_spacing 字符串: {exp!r}")
    if not isinstance(exp, dict):
        raise ValueError(f"line_spacing 格式非法: {exp!r}")
    mode_raw = exp.get("type") or exp.get("line_rule") or exp.get("mode") or exp.get("rule")
    if isinstance(mode_raw, str):
        ml = mode_raw.strip().lower()
        if ml == "single":
            return ("multiple", 1.0)
        if ml == "double":
            return ("multiple", 2.0)
        if ml in ("auto", "multiple"):
            val = exp["multiple"] if "multiple" in exp else exp.get("value")
            if not _is_real_number(val) or val <= 0:
                raise ValueError(f"line_spacing 倍数必须是正数: {exp!r}")
            return ("multiple", float(val))
        if ml in ("exact", "atleast", "at_least"):
            norm = "exact" if ml == "exact" else "atLeast"
            val = exp["pt"] if "pt" in exp else exp.get("value")
            if not _is_real_number(val) or val <= 0:
                raise ValueError(f"line_spacing 磅值必须是正数: {exp!r}")
            return (norm, float(val))
        raise ValueError(f"不支持的 line_spacing 模式: {mode_raw!r}")
    if "multiple" in exp and _is_real_number(exp["multiple"]) and exp["multiple"] > 0:
        return ("multiple", float(exp["multiple"]))
    if "exact_pt" in exp and _is_real_number(exp["exact_pt"]) and exp["exact_pt"] > 0:
        return ("exact", float(exp["exact_pt"]))
    if "at_least_pt" in exp and _is_real_number(exp["at_least_pt"]) and exp["at_least_pt"] > 0:
        return ("atLeast", float(exp["at_least_pt"]))
    raise ValueError(f"line_spacing 缺少有效模式与数值: {exp!r}")


def _parse_space_expected(exp: Any, label: str) -> tuple[str, float, int | None]:
    if _is_real_number(exp):
        if exp == 0:
            return ("pt", 0.0, 0)
        raise ValueError(f"{label} 非零值必须明确指定单位（pt/twips/lines/lines_100）")
    if not isinstance(exp, dict):
        raise ValueError(f"{label} 格式非法: {exp!r}")
    if "lines" in exp:
        if not _is_real_number(exp["lines"]):
            raise ValueError(f"{label}.lines 必须是数值: {exp['lines']!r}")
        return ("lines", float(exp["lines"]), None)
    if "lines_100" in exp:
        if not _is_real_number(exp["lines_100"]):
            raise ValueError(f"{label}.lines_100 必须是数值: {exp['lines_100']!r}")
        return ("lines", float(exp["lines_100"]) / 100.0, None)
    if "twips" in exp:
        if isinstance(exp["twips"], bool) or not isinstance(exp["twips"], int):
            raise ValueError(f"{label}.twips 必须是整数: {exp['twips']!r}")
        return ("pt", exp["twips"] / 20.0, exp["twips"])
    if "pt" in exp:
        if not _is_real_number(exp["pt"]):
            raise ValueError(f"{label}.pt 必须是数值: {exp['pt']!r}")
        return ("pt", float(exp["pt"]), None)
    if "unit" in exp and "value" in exp:
        unit = str(exp["unit"]).strip().lower()
        val = exp["value"]
        if not _is_real_number(val):
            raise ValueError(f"{label}.value 必须是数值: {val!r}")
        if unit in ("line", "lines"):
            return ("lines", float(val), None)
        if unit == "pt":
            return ("pt", float(val), None)
        if unit in ("twip", "twips"):
            if isinstance(val, bool) or not isinstance(val, int):
                raise ValueError(f"{label}.value 必须是整数 twips: {val!r}")
            return ("pt", val / 20.0, val)
    raise ValueError(f"{label} 缺少有效单位字段: {exp!r}")


def _compare_length_value(
    actual: Any,
    exp_unit: str,
    exp_val: float,
) -> tuple[str, str | None]:
    if actual is None:
        return ("match", None) if exp_val == 0 else ("different", None)
    if not isinstance(actual, dict):
        return ("needs_confirm", "unexpected_actual")
    has_chars = "chars" in actual and _is_real_number(actual["chars"])
    has_cm = "cm" in actual and _is_real_number(actual["cm"])
    if exp_unit == "chars":
        if has_chars and (actual["chars"] != 0 or not (has_cm and actual["cm"] != 0)):
            return ("match" if values_match("indent_chars", actual["chars"], exp_val) else "different", None)
        if has_cm and actual["cm"] == 0 and exp_val == 0:
            return ("match", None)
        if has_cm:
            return ("needs_confirm", "unit_mismatch")
        return ("match", None) if exp_val == 0 else ("different", None)
    # exp_unit == "cm"
    if has_cm and (actual["cm"] != 0 or not (has_chars and actual["chars"] != 0)):
        return ("match" if values_match("length_cm", actual["cm"], exp_val) else "different", None)
    if has_chars and actual["chars"] == 0 and exp_val == 0:
        return ("match", None)
    if has_chars:
        return ("needs_confirm", "unit_mismatch")
    return ("match", None) if exp_val == 0 else ("different", None)


def _compare_p0_attr(key: str, actual: Any, expected: Any) -> tuple[str, str | None]:
    if key in ("font_zh", "font_en"):
        if not isinstance(expected, str) or not expected:
            raise ValueError(f"{key} 目标值必须是非空字符串: {expected!r}")
        if actual == "mixed":
            return ("different", "mixed_runs")
        return ("match", None) if actual == expected else ("different", None)

    if key == "size_pt":
        rules_mod.validate_size_pt(expected)
        if actual == "mixed":
            return ("different", "mixed_runs")
        return ("match", None) if values_match("size_pt", actual, expected) else ("different", None)

    if key == "bold":
        if not isinstance(expected, bool):
            raise ValueError(f"bold 目标值必须是布尔值: {expected!r}")
        if actual == "mixed":
            return ("different", "mixed_runs")
        eff_actual = False if actual is None else actual
        if type(eff_actual) is bool and eff_actual == expected:
            return ("match", None)
        return ("different", None)

    if key == "color":
        if not isinstance(expected, str) or not expected.strip():
            raise ValueError(f"color 目标值必须是非空字符串: {expected!r}")
        if actual == "mixed":
            return ("different", "mixed_runs")
        if not isinstance(actual, str):
            return ("different", None)
        if _normalize_color_str(actual) == _normalize_color_str(expected):
            return ("match", None)
        return ("different", None)

    if key == "alignment":
        if not isinstance(expected, str) or not expected.strip():
            raise ValueError(f"alignment 目标值必须是非空字符串: {expected!r}")
        if not isinstance(actual, str) or actual.strip().lower() not in _ALIGNMENT_ALIASES:
            return ("needs_confirm", "unresolved_alignment")
        if _normalize_alignment(actual) == _normalize_alignment(expected):
            return ("match", None)
        return ("different", None)

    if key in ("left_indent", "right_indent"):
        exp_unit, exp_val, _ = _parse_length_expected(expected, key)
        return _compare_length_value(actual, exp_unit, exp_val)

    if key == "special_indent":
        exp_type, exp_unit, exp_val, _ = _parse_special_indent_expected(expected)
        if exp_type == "none":
            if actual is None:
                return ("match", None)
            if not isinstance(actual, dict):
                return ("needs_confirm", "unexpected_actual")
            c_zero = "chars" not in actual or actual["chars"] == 0
            cm_zero = "cm" not in actual or actual["cm"] == 0
            return ("match", None) if (c_zero and cm_zero) else ("different", None)
        assert exp_unit is not None and exp_val is not None
        if actual is None:
            return ("match", None) if exp_val == 0 else ("different", None)
        if not isinstance(actual, dict):
            return ("needs_confirm", "unexpected_actual")
        act_type = actual.get("type")
        if act_type != exp_type:
            # 两者数值都为 0 时视为等效无缩进
            c_zero = "chars" not in actual or actual["chars"] == 0
            cm_zero = "cm" not in actual or actual["cm"] == 0
            if exp_val == 0 and c_zero and cm_zero:
                return ("match", None)
            return ("different", None)
        return _compare_length_value(actual, exp_unit, exp_val)

    if key == "line_spacing":
        exp_mode, exp_val = _parse_line_spacing_expected(expected)
        if actual is None or not isinstance(actual, dict):
            return ("different", None)
        act_rule = actual.get("line_rule") or "auto"
        act_mode = "multiple" if act_rule == "auto" else act_rule
        if act_mode != exp_mode:
            return ("different", None)
        if exp_mode == "multiple":
            return ("match", None) if values_match("line_mult", actual.get("multiple"), exp_val) else ("different", None)
        return ("match", None) if values_match("line_pt", actual.get("pt"), exp_val) else ("different", None)

    if key in ("space_before", "space_after"):
        exp_unit, exp_val, _ = _parse_space_expected(expected, key)
        if actual is None:
            return ("match", None) if exp_val == 0 else ("different", None)
        if not isinstance(actual, dict):
            return ("needs_confirm", "unexpected_actual")
        has_lines = "lines" in actual and _is_real_number(actual["lines"])
        has_pt = "pt" in actual and _is_real_number(actual["pt"])
        if exp_unit == "lines":
            if has_lines and (actual["lines"] != 0 or not (has_pt and actual["pt"] != 0)):
                return ("match" if values_match("line_mult", actual["lines"], exp_val) else "different", None)
            if has_pt and actual["pt"] == 0 and exp_val == 0:
                return ("match", None)
            if has_pt:
                return ("needs_confirm", "unit_mismatch")
            if "autospacing" in actual:
                return ("needs_confirm", "unit_mismatch")
            return ("match", None) if exp_val == 0 else ("different", None)
        # exp_unit == "pt"
        if has_pt and (actual["pt"] != 0 or not (has_lines and actual["lines"] != 0)):
            return ("match" if values_match("space_pt", actual["pt"], exp_val) else "different", None)
        if has_lines and actual["lines"] == 0 and exp_val == 0:
            return ("match", None)
        if has_lines:
            return ("needs_confirm", "unit_mismatch")
        if "autospacing" in actual:
            return ("needs_confirm", "unit_mismatch")
        return ("match", None) if exp_val == 0 else ("different", None)

    raise ValueError(f"不支持的 P0 属性: {key!r}")


def _find_evidence(
    evidences: list[dict[str, Any]],
    object_id: str,
    section: str,
    key: str,
) -> dict[str, Any] | None:
    rank = {"explicit": 0, "implicit": 1, "inferred": 2}
    matches = [
        ev for ev in evidences
        if ev.get("object_id") == object_id
        and ev.get("section") == section
        and ev.get("key") == key
        and ev.get("overridden_by") is None
        and isinstance(ev.get("source"), str)
        and ev["source"].strip()
        and isinstance(ev.get("locator"), str)
        and ev["locator"].strip()
    ]
    if not matches:
        return None
    matches.sort(key=lambda e: rank.get(e.get("origin", ""), 9))
    ev = matches[0]
    return {
        "id": ev["id"],
        "origin": ev["origin"],
        "source": ev["source"],
        "locator": ev["locator"],
    }


def _compute_v2_revision(
    raw: bytes,
    validated_rules: dict[str, Any],
    clean_targets: dict[str, str] | None,
) -> str:
    canon_rules = json.dumps(validated_rules, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    canon_targets = json.dumps(clean_targets, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(
        b"\x00".join(
            (
                LOCATOR_VERSION.encode("utf-8"),
                raw,
                canon_rules.encode("utf-8"),
                canon_targets.encode("utf-8"),
            )
        )
    ).hexdigest()


def _iter_all_descendants(node: Any):
    for c in getattr(node, "childNodes", ()):
        if c.nodeType == c.ELEMENT_NODE:
            yield c
            yield from _iter_all_descendants(c)


def _extract_paragraph_text_with_tabs(p_el: Any) -> str:
    parts: list[str] = []

    def _walk(node: Any) -> None:
        for c in docx_reader._iter_effective_children(node):
            if c.namespaceURI == W:
                if c.localName in ("pPr", "txbxContent"):
                    continue
                if c.localName == "t":
                    if c.firstChild and getattr(c.firstChild, "data", None):
                        parts.append(c.firstChild.data)
                    continue
                if c.localName == "tab":
                    parts.append("\t")
                    continue
            _walk(c)

    _walk(p_el)
    return "".join(parts)


def _paragraph_has_tab(p_el: Any) -> bool:
    return any(
        el.namespaceURI == W and el.localName == "tab"
        for el in _iter_all_descendants(p_el)
    )


def _paragraph_protected_blank_tags(p_el: Any) -> list[str]:
    found: set[str] = set()
    for el in _iter_all_descendants(p_el):
        if el.namespaceURI == W and el.localName in _PROTECTED_BLANK_TAG_SET:
            found.add(el.localName)
    return [tag for tag in PROTECTED_BLANK_TAGS if tag in found]


def _is_blank_paragraph_el(p_el: Any) -> bool:
    if _paragraph_has_tab(p_el):
        return False
    text = "".join(
        t.firstChild.data
        for t in p_el.getElementsByTagNameNS(W, "t")
        if t.firstChild and getattr(t.firstChild, "data", None)
    )
    return not text.strip()


def _resolve_pagination_props(
    styles_el: Any,
    node_map: dict[str, Any],
) -> dict[str, dict[str, bool]]:
    style_nodes: dict[str, Any] = {}
    default_ppr = None
    default_style_id = ""
    if styles_el is not None:
        style_nodes = {
            attr(s, "styleId"): s
            for s in children(styles_el, "style")
            if attr(s, "styleId")
        }
        default_ppr = child(child(child(styles_el, "docDefaults"), "pPrDefault"), "pPr")
        default_style_id = docx_reader._default_paragraph_style_id(styles_el, style_nodes)

    result: dict[str, dict[str, bool]] = {}
    for nid, p_el in node_map.items():
        ppr = child(p_el, "pPr")
        style_id = attr(child(ppr, "pStyle"), "val") or default_style_id
        props: dict[str, bool] = {}
        for key, tag in _PAGINATION_TAG_MAP.items():
            val: bool | None = None
            direct_el = child(ppr, tag)
            if direct_el is not None:
                val = docx_reader._parse_toggle(direct_el)
            if val is None:
                cur = style_id
                seen: set[str] = set()
                while cur and cur not in seen:
                    seen.add(cur)
                    s_node = style_nodes.get(cur)
                    if s_node is None:
                        break
                    s_el = child(child(s_node, "pPr"), tag)
                    if s_el is not None:
                        val = docx_reader._parse_toggle(s_el)
                        if val is not None:
                            break
                    cur = attr(child(s_node, "basedOn"), "val")
            if val is None and default_ppr is not None:
                d_el = child(default_ppr, tag)
                if d_el is not None:
                    val = docx_reader._parse_toggle(d_el)
            props[key] = bool(val) if val is not None else False
        result[nid] = props
    return result


def _parse_gap_expected(exp: Any) -> tuple[str, int | None]:
    if isinstance(exp, bool):
        return ("any_ws", None) if exp else ("none", 0)
    if isinstance(exp, int):
        if exp < 0:
            raise ValueError(f"number_title_gap 不能为负数: {exp!r}")
        return ("none", 0) if exp == 0 else ("space", exp)
    if isinstance(exp, str):
        low = exp if exp in (" ", "  ", "\t") else exp.strip().lower()
        if low in ("none", "0", "无"):
            return ("none", 0)
        if low in ("tab", "制表符", "\t"):
            return ("tab", 1)
        if low in ("space", "single_space", "one_space", "half_width_space", "空格", "1空格", "单空格"):
            return ("space", 1)
        if low in (" ", "  "):
            return ("space", len(low))
        if low in ("two_spaces", "double_space", "双空格", "2空格"):
            return ("space", 2)
        if low in ("whitespace", "any_space", "空白"):
            return ("any_ws", None)
        raise ValueError(f"不支持的 number_title_gap 值: {exp!r}")
    if isinstance(exp, dict):
        gtype = str(exp.get("type") or exp.get("kind") or exp.get("mode") or "space").strip().lower()
        count = exp.get("count") if "count" in exp else exp.get("spaces")
        if count is not None and (isinstance(count, bool) or not isinstance(count, int) or count < 0):
            raise ValueError(f"number_title_gap 数量必须是非负整数: {exp!r}")
        if gtype in ("none", "无") or count == 0:
            return ("none", 0)
        if gtype in ("tab", "制表符"):
            return ("tab", 1 if count is None else count)
        if gtype in ("whitespace", "any_space", "空白"):
            return ("any_ws", None)
        if count is None:
            return ("space", 1)
        return ("space", count)
    raise ValueError(f"number_title_gap 格式非法: {exp!r}")


def _extract_number_title_parts(text: str) -> tuple[str, str, str] | None:
    stripped = text.strip()
    for pat in _NUMBER_TITLE_RES:
        m = pat.match(stripped)
        if m:
            return m.group("num"), m.group("gap"), m.group("title")
    return None


def _normalize_toc_entry_text(raw_text: str) -> str:
    text = raw_text.strip()
    if "\t" in text:
        head, tail = text.rsplit("\t", 1)
        if _TOC_PAGE_NUM_RE.match(tail.strip()):
            text = head.rstrip()
    text = _TOC_LEADER_PAGE_RE.sub("", text).rstrip()
    text = text.rstrip(".．·…\t ")
    return re.sub(r"\s+", " ", text).strip()


def _normalize_heading_text(raw_text: str) -> str:
    return re.sub(r"\s+", " ", raw_text).strip()


def _normalize_caption_position_expected(exp: Any, default_pos: str) -> str:
    if exp is True or exp is None:
        return default_pos
    if isinstance(exp, str):
        low = exp.strip().lower()
        if low in ("below", "after", "bottom", "下", "下方", "图下", "表下", "图后", "表后"):
            return "below"
        if low in ("above", "before", "top", "上", "上方", "图上", "表上", "图前", "表前"):
            return "above"
    raise ValueError(f"不支持的 caption_position 目标值: {exp!r}")


def _paragraph_has_figure_media(p_el: Any) -> bool:
    for el in _iter_all_descendants(p_el):
        if el.namespaceURI == W and el.localName in ("drawing", "pict", "object"):
            return True
    return False


def _collect_body_sequence(doc_el: Any) -> list[dict[str, Any]]:
    seq: list[dict[str, Any]] = []
    for node in docx_reader.iter_document_nodes(doc_el):
        if node["location"].get("container") != "body":
            continue
        kind = node["type"]
        elem = node["element"]
        if kind == "paragraph":
            seq.append({
                "kind": "p",
                "id": node["id"],
                "el": elem,
                "is_blank": _is_blank_paragraph_el(elem),
                "has_media": _paragraph_has_figure_media(elem),
                "writable": node["writable"],
                "protection": node["protection"],
            })
        elif kind == "table":
            seq.append({
                "kind": "tbl",
                "id": node["id"],
                "el": elem,
                "is_blank": False,
                "has_media": False,
                "writable": False,
                "protection": node["protection"],
            })
    return seq


def _is_supported_rule(object_id: str, section: str, key: str) -> bool:
    if object_id == "document":
        return section == "constraints" and key == "extra_blank_lines"
    if object_id not in rules_mod.CORE_OBJECTS:
        return False
    if section == "format":
        return key in _SUPPORTED_CORE_FORMAT_KEYS
    if section == "constraints":
        if key == "caption_position":
            return object_id in ("figure_caption", "table_caption")
        if key == "toc_entry":
            return object_id == "toc_body" or object_id in _HEADING_OBJECT_IDS
        return key in ("number_pattern", "number_title_gap") or key in RENDER_REVIEW_CONSTRAINT_KEYS
    return False


def _is_rule_active(
    object_id: str,
    section: str,
    key: str,
    value: Any,
    toc_disabled: bool = False,
) -> bool:
    if not _is_supported_rule(object_id, section, key):
        return False
    if section == "constraints" and key in _DISABLED_FALSE_CONSTRAINT_KEYS and value is False:
        return False
    if section == "constraints" and key == "toc_entry" and toc_disabled:
        return False
    return True


def _check_blank_paragraphs(
    body_seq: list[dict[str, Any]],
    effective_targets: dict[str, str],
    evidence: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    blank_issues: list[dict[str, Any]] = []
    plain_run: list[dict[str, Any]] = []

    def _ev_copy() -> dict[str, Any] | None:
        return dict(evidence) if evidence is not None else None

    def _flush_plain_run() -> None:
        if len(plain_run) >= 2:
            run_ids = [item["id"] for item in plain_run]
            for pos, item in enumerate(plain_run, 1):
                nid = item["id"]
                blank_issues.append({
                    "node_id": nid,
                    "object_id": effective_targets.get(nid, "blank_line"),
                    "section": "constraints",
                    "key": "consecutive_blank",
                    "action": "delete_blank",
                    "actual": {
                        "run_length": len(plain_run),
                        "run_position": pos,
                        "run_ids": list(run_ids),
                    },
                    "expected": {"max_consecutive": 1},
                    "status": "different",
                    "reason": "consecutive_blank_paragraphs",
                    "preview": "",
                    "evidence": _ev_copy(),
                })
        plain_run.clear()

    for item in body_seq:
        if item["kind"] != "p":
            _flush_plain_run()
            continue
        p_el = item["el"]
        nid = item["id"]
        if not item["is_blank"]:
            _flush_plain_run()
            continue
        protected_tags = _paragraph_protected_blank_tags(p_el)
        if protected_tags:
            _flush_plain_run()
            blank_issues.append({
                "node_id": nid,
                "object_id": effective_targets.get(nid, "blank_line"),
                "section": "constraints",
                "key": "protected_blank",
                "action": None,
                "actual": {"protected_tags": protected_tags},
                "expected": None,
                "status": "protected_blank",
                "reason": "contains_protected_structure",
                "preview": "",
                "evidence": _ev_copy(),
            })
        elif not item.get("writable", True):
            _flush_plain_run()
        else:
            plain_run.append(item)
    _flush_plain_run()
    return blank_issues


def check_v2(
    raw: bytes,
    rules_doc: dict[str, Any],
    targets: dict[str, str] | None = None,
) -> dict[str, Any]:
    """按 v0.2 规则与节点映射执行 P0/P1 全属性检查与渲染复核标注（只读，不修改原件）。"""
    if not isinstance(rules_doc, dict):
        raise ValueError("rules_doc 必须是字典")
    prepared = rules_mod.prepare_rules(rules_doc)
    effective_rules = prepared["effective"]
    objects_cfg = effective_rules["objects"]
    evidences = effective_rules["evidences"]
    conflicts = effective_rules["conflicts"]
    rule_diagnostics = prepared["diagnostics"]

    clean_targets = _validate_targets(targets)
    parsed = _read_docx_bytes(raw, mode="spec")
    meta = parsed.get("meta") or {}
    meta_status = meta.get("status", "success")
    meta_warnings = list(meta.get("warnings") or [])
    blocks = parsed["blocks"]
    block_by_id: dict[str, dict[str, Any]] = {}
    for b in blocks:
        bid = b["id"]
        if bid in block_by_id:
            raise ValueError(f"文档存在重复节点定位编号：{bid}")
        block_by_id[bid] = b

    with ZipFile(io.BytesIO(raw)) as zf:
        doc_el = docx_reader.parse_xml(zf.read(MAIN), MAIN)
        styles_el = None
        if docx_reader.STYLES in zf.namelist():
            styles_el = docx_reader.parse_xml(zf.read(docx_reader.STYLES), docx_reader.STYLES)

    node_map = _map_document_paragraphs(doc_el)
    pagination_by_id = _resolve_pagination_props(styles_el, node_map)
    body_seq = _collect_body_sequence(doc_el)
    body_idx_by_id = {item["id"]: idx for idx, item in enumerate(body_seq)}

    issues: list[dict[str, Any]] = []
    skipped: list[dict[str, Any]] = []

    unchecked_rules: list[dict[str, Any]] = []
    seen_unchecked: set[tuple[str, str]] = set()
    for diag in rule_diagnostics:
        item = dict(diag)
        dedup_key = (item.get("path", ""), item.get("reason", ""))
        if dedup_key not in seen_unchecked:
            seen_unchecked.add(dedup_key)
            unchecked_rules.append(item)

    for object_id, sections in objects_cfg.items():
        for section, props in sections.items():
            for key in props:
                if _is_supported_rule(object_id, section, key):
                    continue
                path = f"{object_id}.{section}.{key}"
                if object_id in rules_mod.PROTECTED_READONLY_OBJECTS:
                    detail = f"只读保护对象 {object_id} 的字段 {path} 暂不支持自动检查与修改，已跳过"
                elif object_id in rules_mod.RECOGNIZE_ONLY_OBJECTS:
                    detail = f"仅识别对象 {object_id} 的字段 {path} 暂不支持自动检查与修改，已跳过"
                else:
                    detail = f"字段 {path} 暂未实现自动检查，已跳过"
                dedup_key = (path, "unsupported_check")
                if dedup_key not in seen_unchecked:
                    seen_unchecked.add(dedup_key)
                    unchecked_rules.append({
                        "path": path,
                        "object_id": object_id,
                        "section": section,
                        "key": key,
                        "reason": "unsupported_check",
                        "detail": detail,
                    })

    toc_cfg_val = ((objects_cfg.get("toc_body") or {}).get("constraints") or {}).get("toc_entry")
    toc_disabled = toc_cfg_val is False
    effective_rule_count = sum(
        1
        for object_id, sections in objects_cfg.items()
        for section, props in sections.items()
        for key, val in props.items()
        if _is_rule_active(object_id, section, key, val, toc_disabled=toc_disabled)
    )

    if clean_targets is not None:
        scope = "按 targets 映射检查指定节点"
        effective_targets = clean_targets
    else:
        body_cfg = objects_cfg.get("body") or {}
        has_body_rules = any(
            _is_rule_active("body", sec, k, v, toc_disabled=toc_disabled)
            for sec, props in body_cfg.items()
            for k, v in props.items()
        )
        effective_targets = {}
        if has_body_rules:
            scope = "未提供 targets，回退检查主文档默认样式非空正文段落"
            default_style_ids = {"", "Normal"}
            if styles_el is not None:
                st_idx, _, _ = docx_reader._build_style_index(styles_el)
                def_id = docx_reader._default_paragraph_style_id(styles_el, st_idx)
                if def_id:
                    default_style_ids = {def_id}
            for b in blocks:
                nid = b["id"]
                if not nid.startswith("p:"):
                    continue
                if b["flags"].get("is_blank"):
                    skipped.append({"node_id": nid, "reason": "空段落"})
                    continue
                st = b.get("style") or {}
                if (
                    st.get("style_id") not in default_style_ids
                    or st.get("outline_level") is not None
                    or st.get("num_info") is not None
                ):
                    skipped.append({"node_id": nid, "reason": "非默认正文样式、标题或编号"})
                    continue
                effective_targets[nid] = "body"
        else:
            scope = "未提供 targets，仅按已启用的文档级规则检查"

    toc_nodes: list[str] = []
    heading_nodes: list[str] = []
    emitted_keys: set[tuple[str, str]] = set()

    def _append_issue(entry: dict[str, Any]) -> None:
        issues.append(entry)
        if entry.get("key") is not None:
            emitted_keys.add((entry["node_id"], entry["key"]))

    for node_id, object_id in effective_targets.items():
        block = block_by_id.get(node_id)
        if _is_protected_node_id(node_id):
            preview = (block.get("text") or "").strip()[:48] if block is not None else ""
            _append_issue({
                "node_id": node_id,
                "object_id": object_id,
                "section": "format",
                "key": None,
                "actual": None,
                "expected": None,
                "status": "readonly_protected",
                "preview": preview,
                "evidence": None,
            })
            skipped.append({"node_id": node_id, "object_id": object_id, "reason": "readonly_protected"})
            continue
        if block is None:
            skipped.append({"node_id": node_id, "object_id": object_id, "reason": "node_not_found"})
            continue
        preview = (block.get("text") or "").strip()[:48]
        if object_id in rules_mod.PROTECTED_READONLY_OBJECTS:
            _append_issue({
                "node_id": node_id,
                "object_id": object_id,
                "section": "format",
                "key": None,
                "actual": None,
                "expected": None,
                "status": "readonly_protected",
                "preview": preview,
                "evidence": None,
            })
            skipped.append({"node_id": node_id, "object_id": object_id, "reason": "readonly_protected"})
            continue
        if object_id in rules_mod.RECOGNIZE_ONLY_OBJECTS:
            _append_issue({
                "node_id": node_id,
                "object_id": object_id,
                "section": "format",
                "key": None,
                "actual": None,
                "expected": None,
                "status": "recognize_only",
                "preview": preview,
                "evidence": None,
            })
            skipped.append({"node_id": node_id, "object_id": object_id, "reason": "recognize_only"})
            continue
        if not block.get("writable", True):
            prot_reason = block.get("protection") or "unwritable"
            _append_issue({
                "node_id": node_id,
                "object_id": object_id,
                "section": "format",
                "key": None,
                "actual": None,
                "expected": None,
                "status": "readonly_protected",
                "reason": prot_reason,
                "preview": preview,
                "evidence": None,
            })
            skipped.append({"node_id": node_id, "object_id": object_id, "reason": prot_reason})
            continue

        if object_id == "toc_body":
            toc_nodes.append(node_id)
        elif object_id in _HEADING_OBJECT_IDS:
            heading_nodes.append(node_id)

        obj_entry = objects_cfg.get(object_id) or {}
        fmt = obj_entry.get("format") or {}
        constraints = obj_entry.get("constraints") or {}
        effective = block.get("effective") or {}

        # P0 核心格式属性检查
        for key in P0_KEYS:
            if key not in fmt:
                continue
            actual = effective.get(key)
            expected = fmt[key]
            status, reason = _compare_p0_attr(key, actual, expected)
            entry: dict[str, Any] = {
                "node_id": node_id,
                "object_id": object_id,
                "section": "format",
                "key": key,
                "actual": actual,
                "expected": expected,
                "status": status,
                "preview": preview,
                "evidence": _find_evidence(evidences, object_id, "format", key),
            }
            if reason is not None:
                entry["reason"] = reason
            _append_issue(entry)

        # P1 分页开关检查（可读写）
        pag_props = pagination_by_id.get(node_id, {})
        for key in P1_PAGINATION_KEYS:
            if key not in fmt:
                continue
            expected = fmt[key]
            if not isinstance(expected, bool):
                raise ValueError(f"{key} 目标值必须是布尔值: {expected!r}")
            actual = bool(pag_props.get(key, False))
            status = "match" if actual == expected else "different"
            _append_issue({
                "node_id": node_id,
                "object_id": object_id,
                "section": "format",
                "key": key,
                "actual": actual,
                "expected": expected,
                "status": status,
                "preview": preview,
                "evidence": _find_evidence(evidences, object_id, "format", key),
            })

        # P1 编号形式核验（只读报告）
        p_el = node_map.get(node_id)
        text_with_tabs = _extract_paragraph_text_with_tabs(p_el) if p_el is not None else (block.get("text") or "")
        text_stripped = text_with_tabs.strip()
        has_auto_num = (block.get("style") or {}).get("num_info") is not None

        if "number_pattern" in constraints and constraints["number_pattern"] is not False:
            raw_pat = constraints["number_pattern"]
            if isinstance(raw_pat, str):
                pat_str = raw_pat
            elif isinstance(raw_pat, dict) and isinstance(raw_pat.get("regex") or raw_pat.get("pattern"), str):
                pat_str = raw_pat.get("regex") or raw_pat.get("pattern")
            else:
                raise ValueError(f"number_pattern 格式非法: {raw_pat!r}")
            try:
                compiled = re.compile(pat_str)
            except re.error as exc:
                raise ValueError(f"number_pattern 正则表达式无效: {pat_str!r}") from exc
            if compiled.search(text_stripped):
                np_status, np_reason = "match", None
            elif has_auto_num:
                np_status, np_reason = "needs_confirm", "auto_numbering"
            else:
                np_status, np_reason = "different", "number_pattern_mismatch"
            np_entry: dict[str, Any] = {
                "node_id": node_id,
                "object_id": object_id,
                "section": "constraints",
                "key": "number_pattern",
                "action": None,
                "actual": text_stripped,
                "expected": raw_pat,
                "status": np_status,
                "preview": preview,
                "evidence": _find_evidence(evidences, object_id, "constraints", "number_pattern"),
            }
            if np_reason is not None:
                np_entry["reason"] = np_reason
            _append_issue(np_entry)

        # P1 编号后间隔核验（只读报告）
        if "number_title_gap" in constraints:
            exp_gap = constraints["number_title_gap"]
            gap_kind, gap_count = _parse_gap_expected(exp_gap)
            parts = _extract_number_title_parts(text_with_tabs)
            if parts is None:
                nt_status = "needs_confirm"
                nt_reason = "auto_numbering" if has_auto_num else "no_leading_number"
                nt_actual: Any = {"text": text_stripped}
            else:
                num_part, gap_part, title_part = parts
                nt_actual = {"number": num_part, "gap": gap_part, "title": title_part}
                if gap_kind == "space":
                    assert gap_count is not None
                    if gap_part == (" " * gap_count):
                        nt_status, nt_reason = "match", None
                    elif gap_part == "":
                        nt_status, nt_reason = "different", "missing_number_title_gap"
                    else:
                        nt_status, nt_reason = "different", "wrong_number_title_gap"
                elif gap_kind == "tab":
                    exp_tabs = "\t" * (gap_count if gap_count is not None else 1)
                    if gap_part == exp_tabs:
                        nt_status, nt_reason = "match", None
                    elif gap_part == "":
                        nt_status, nt_reason = "different", "missing_number_title_gap"
                    else:
                        nt_status, nt_reason = "different", "wrong_number_title_gap"
                elif gap_kind == "any_ws":
                    if len(gap_part) >= 1 and gap_part.isspace():
                        nt_status, nt_reason = "match", None
                    else:
                        nt_status, nt_reason = "different", "missing_number_title_gap"
                else:  # none
                    if gap_part == "":
                        nt_status, nt_reason = "match", None
                    else:
                        nt_status, nt_reason = "different", "unexpected_number_title_gap"
            nt_entry: dict[str, Any] = {
                "node_id": node_id,
                "object_id": object_id,
                "section": "constraints",
                "key": "number_title_gap",
                "action": None,
                "actual": nt_actual,
                "expected": exp_gap,
                "status": nt_status,
                "preview": preview,
                "evidence": _find_evidence(evidences, object_id, "constraints", "number_title_gap"),
            }
            if nt_reason is not None:
                nt_entry["reason"] = nt_reason
            _append_issue(nt_entry)

        # P1 图题/表题相对顺序核验（只读报告，仅在显式配置 caption_position 时执行）
        if object_id in ("figure_caption", "table_caption") and "caption_position" in constraints:
            raw_cap_pos = constraints["caption_position"]
            if raw_cap_pos is not False and raw_cap_pos is not None:
                default_pos = "below" if object_id == "figure_caption" else "above"
                exp_pos = _normalize_caption_position_expected(raw_cap_pos, default_pos)
                b_idx = body_idx_by_id.get(node_id)
                cap_entry: dict[str, Any]
                if b_idx is None:
                    cap_entry = {
                        "node_id": node_id,
                        "object_id": object_id,
                        "section": "constraints",
                        "key": "caption_position",
                        "action": None,
                        "actual": None,
                        "expected": exp_pos,
                        "status": "needs_confirm",
                        "reason": "caption_not_in_main_body",
                        "preview": preview,
                        "evidence": _find_evidence(evidences, object_id, "constraints", "caption_position"),
                    }
                else:
                    def _is_non_blank_neighbor(item: dict[str, Any]) -> bool:
                        if item["kind"] != "p":
                            return True
                        if not item["is_blank"]:
                            return True
                        return bool(item["has_media"]) or effective_targets.get(item["id"]) == "figure"

                    prev_nb = next(
                        (body_seq[k] for k in range(b_idx - 1, -1, -1) if _is_non_blank_neighbor(body_seq[k])),
                        None,
                    )
                    next_nb = next(
                        (body_seq[k] for k in range(b_idx + 1, len(body_seq)) if _is_non_blank_neighbor(body_seq[k])),
                        None,
                    )
                    if object_id == "figure_caption":
                        def _is_fig(item: dict[str, Any] | None) -> bool:
                            if item is None or item["kind"] != "p":
                                return False
                            return effective_targets.get(item["id"]) == "figure" or bool(item["has_media"])

                        prev_match = _is_fig(prev_nb)
                        next_match = _is_fig(next_nb)
                        if exp_pos == "below":
                            if prev_match:
                                c_status, c_reason = "match", None
                                c_actual = {"position": "below", "figure_id": prev_nb["id"]}
                            elif next_match:
                                c_status, c_reason = "different", "figure_caption_above_figure"
                                c_actual = {"position": "above", "figure_id": next_nb["id"]}
                            else:
                                c_status, c_reason = "needs_confirm", "adjacent_figure_not_found"
                                c_actual = None
                        else:
                            if next_match:
                                c_status, c_reason = "match", None
                                c_actual = {"position": "above", "figure_id": next_nb["id"]}
                            elif prev_match:
                                c_status, c_reason = "different", "figure_caption_below_figure"
                                c_actual = {"position": "below", "figure_id": prev_nb["id"]}
                            else:
                                c_status, c_reason = "needs_confirm", "adjacent_figure_not_found"
                                c_actual = None
                    else:  # table_caption
                        prev_match = prev_nb is not None and prev_nb["kind"] == "tbl"
                        next_match = next_nb is not None and next_nb["kind"] == "tbl"
                        if exp_pos == "above":
                            if next_match:
                                c_status, c_reason = "match", None
                                c_actual = {"position": "above", "table_id": next_nb["id"]}
                            elif prev_match:
                                c_status, c_reason = "different", "table_caption_below_table"
                                c_actual = {"position": "below", "table_id": prev_nb["id"]}
                            else:
                                c_status, c_reason = "needs_confirm", "adjacent_table_not_found"
                                c_actual = None
                        else:
                            if prev_match:
                                c_status, c_reason = "match", None
                                c_actual = {"position": "below", "table_id": prev_nb["id"]}
                            elif next_match:
                                c_status, c_reason = "different", "table_caption_above_table"
                                c_actual = {"position": "above", "table_id": next_nb["id"]}
                            else:
                                c_status, c_reason = "needs_confirm", "adjacent_table_not_found"
                                c_actual = None
                    cap_entry = {
                        "node_id": node_id,
                        "object_id": object_id,
                        "section": "constraints",
                        "key": "caption_position",
                        "action": None,
                        "actual": c_actual,
                        "expected": exp_pos,
                        "status": c_status,
                        "preview": preview,
                        "evidence": _find_evidence(evidences, object_id, "constraints", "caption_position"),
                    }
                    if c_reason is not None:
                        cap_entry["reason"] = c_reason
                _append_issue(cap_entry)

        # 依赖真实渲染的版式约束：仅在显式设为 True 时标为 needs_render_review，严禁计入 match
        for key in RENDER_REVIEW_CONSTRAINT_KEYS:
            if constraints.get(key) is True:
                _append_issue({
                    "node_id": node_id,
                    "object_id": object_id,
                    "section": "constraints",
                    "key": key,
                    "action": None,
                    "actual": None,
                    "expected": True,
                    "status": "needs_render_review",
                    "reason": "requires_rendered_layout_review",
                    "preview": preview,
                    "evidence": _find_evidence(evidences, object_id, "constraints", key),
                })

        if (
            fmt.get("page_break_before") is True
            and constraints.get("starts_new_page") is not False
            and (node_id, "starts_new_page") not in emitted_keys
        ):
            _append_issue({
                "node_id": node_id,
                "object_id": object_id,
                "section": "constraints",
                "key": "starts_new_page",
                "action": None,
                "actual": None,
                "expected": True,
                "status": "needs_render_review",
                "reason": "requires_rendered_layout_review",
                "preview": preview,
                "evidence": _find_evidence(evidences, object_id, "format", "page_break_before"),
            })

    # P1 目录条目与正文标题文字对应核验（只读报告，显式配置驱动，绝不自动重建 TOC 域）
    if not toc_disabled:
        check_toc_entries = (toc_cfg_val is True) and bool(toc_nodes)
        enabled_heading_objs = {
            hid
            for hid in _HEADING_OBJECT_IDS
            if ((objects_cfg.get(hid) or {}).get("constraints") or {}).get("toc_entry") is True
        }
        check_headings_in_toc = bool(enabled_heading_objs) and bool(toc_nodes)
        if check_toc_entries or check_headings_in_toc:
            heading_norm_texts: list[str] = []
            heading_by_norm: dict[str, list[str]] = {}
            if check_toc_entries:
                for hid in heading_nodes:
                    h_el = node_map.get(hid)
                    h_raw = (
                        _extract_paragraph_text_with_tabs(h_el)
                        if h_el is not None
                        else (block_by_id[hid].get("text") or "")
                    )
                    h_norm = _normalize_heading_text(h_raw)
                    heading_norm_texts.append(h_norm)
                    heading_by_norm.setdefault(h_norm, []).append(hid)

            toc_norm_set: set[str] = set()
            for tid in toc_nodes:
                t_block = block_by_id[tid]
                t_el = node_map.get(tid)
                t_raw = (
                    _extract_paragraph_text_with_tabs(t_el)
                    if t_el is not None
                    else (t_block.get("text") or "")
                )
                t_norm = _normalize_toc_entry_text(t_raw)
                toc_preview = t_raw.strip()[:48]
                if not t_norm and (t_block.get("flags") or {}).get("has_field"):
                    if check_toc_entries:
                        _append_issue({
                            "node_id": tid,
                            "object_id": "toc_body",
                            "section": "constraints",
                            "key": "toc_entry",
                            "action": None,
                            "actual": t_raw.strip(),
                            "expected": heading_norm_texts,
                            "status": "needs_confirm",
                            "reason": "toc_field_not_updated",
                            "preview": toc_preview,
                            "evidence": _find_evidence(evidences, "toc_body", "constraints", "toc_entry"),
                        })
                    continue
                toc_norm_set.add(t_norm)
                if check_toc_entries:
                    if t_norm in heading_by_norm:
                        _append_issue({
                            "node_id": tid,
                            "object_id": "toc_body",
                            "section": "constraints",
                            "key": "toc_entry",
                            "action": None,
                            "actual": t_norm,
                            "expected": t_norm,
                            "status": "match",
                            "preview": toc_preview,
                            "evidence": _find_evidence(evidences, "toc_body", "constraints", "toc_entry"),
                        })
                    else:
                        _append_issue({
                            "node_id": tid,
                            "object_id": "toc_body",
                            "section": "constraints",
                            "key": "toc_entry",
                            "action": None,
                            "actual": t_norm,
                            "expected": heading_norm_texts,
                            "status": "different",
                            "reason": "toc_entry_mismatch",
                            "preview": toc_preview,
                            "evidence": _find_evidence(evidences, "toc_body", "constraints", "toc_entry"),
                        })

            if check_headings_in_toc:
                for hid in heading_nodes:
                    h_obj = effective_targets[hid]
                    if h_obj in enabled_heading_objs:
                        h_el = node_map.get(hid)
                        h_raw = (
                            _extract_paragraph_text_with_tabs(h_el)
                            if h_el is not None
                            else (block_by_id[hid].get("text") or "")
                        )
                        h_norm = _normalize_heading_text(h_raw)
                        if h_norm not in toc_norm_set and (hid, "toc_entry") not in emitted_keys:
                            _append_issue({
                                "node_id": hid,
                                "object_id": h_obj,
                                "section": "constraints",
                                "key": "toc_entry",
                                "action": None,
                                "actual": h_norm,
                                "expected": sorted(toc_norm_set),
                                "status": "different",
                                "reason": "heading_missing_in_toc",
                                "preview": h_raw.strip()[:48],
                                "evidence": _find_evidence(evidences, h_obj, "constraints", "toc_entry"),
                            })

    # 主文档连续空段与受保护空段检测（仅在显式启用 document.constraints.extra_blank_lines 时执行）
    extra_blank_enabled = (
        ((objects_cfg.get("document") or {}).get("constraints") or {}).get("extra_blank_lines")
        is True
    )
    if extra_blank_enabled:
        extra_blank_ev = _find_evidence(evidences, "document", "constraints", "extra_blank_lines")
        for blank_issue in _check_blank_paragraphs(
            body_seq, effective_targets, evidence=extra_blank_ev
        ):
            _append_issue(blank_issue)

    for u_item in unchecked_rules:
        skipped.append({
            "node_id": None,
            "path": u_item["path"],
            "object_id": u_item["object_id"],
            "section": u_item["section"],
            "key": u_item["key"],
            "reason": u_item["reason"],
            "detail": u_item["detail"],
        })

    if effective_rule_count == 0:
        scope = _NO_EFFECTIVE_RULES_SCOPE

    summary = {
        "total": len(issues),
        "match": sum(1 for i in issues if i["status"] == "match"),
        "different": sum(1 for i in issues if i["status"] == "different"),
        "needs_confirm": sum(1 for i in issues if i["status"] == "needs_confirm"),
        "needs_render_review": sum(1 for i in issues if i["status"] == "needs_render_review"),
        "protected_blank": sum(1 for i in issues if i["status"] == "protected_blank"),
        "readonly_protected": sum(1 for i in issues if i["status"] == "readonly_protected"),
        "recognize_only": sum(1 for i in issues if i["status"] == "recognize_only"),
        "skipped": len(skipped),
        "effective_rules": effective_rule_count,
        "has_effective_rules": effective_rule_count > 0,
        "unchecked_rules": len(unchecked_rules),
        "conflicts": len(conflicts),
    }
    digest = _compute_v2_revision(
        raw, {"raw": prepared["raw"], "effective": effective_rules}, clean_targets
    )
    return {
        "revision": digest,
        "status": meta_status,
        "warnings": meta_warnings,
        "issues": issues,
        "summary": summary,
        "skipped": skipped,
        "scope": scope,
        "rules": effective_rules,
        "rule_diagnostics": rule_diagnostics,
        "unchecked_rules": unchecked_rules,
    }


def _digest(value: Any) -> str:
    payload = json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def _action_key(issue: dict[str, Any]) -> tuple:
    return (issue["node_id"], issue["section"], issue["key"], issue.get("action"))


def _resolve_sources(rules_revision: str, pdf: dict, confirmed_sources: dict | None) -> set[str]:
    if confirmed_sources is None:
        return set()
    if (not isinstance(confirmed_sources, dict)
            or set(confirmed_sources) != {"rules_revision", "ids"}
            or confirmed_sources["rules_revision"] != rules_revision):
        raise ValueError("规则版本不匹配，请重新确认规范来源")
    ids = confirmed_sources["ids"]
    if (not isinstance(ids, list) or any(not isinstance(k, str) or k not in pdf for k in ids)
            or len(set(ids)) != len(ids)):
        raise ValueError("确认清单只能包含有效且不重复的 PDF 证据编号")
    return set(ids)



# Student view never exposes XML keys or internal document IDs as labels.
_WORD_LABELS = {
    "font_zh": "中文字体", "font_en": "英文字体", "size_pt": "字号", "bold": "加粗",
    "color": "字体颜色", "alignment": "对齐方式", "left_indent": "左缩进",
    "right_indent": "右缩进", "special_indent": "特殊缩进", "line_spacing": "行距",
    "space_before": "段前间距", "space_after": "段后间距", "page_break_before": "段前分页",
    "keep_with_next": "与下段同页", "keep_together": "段中不分页",
    "number_pattern": "编号格式", "number_title_gap": "编号与标题间隔",
    "caption_position": "题注位置", "toc_entry": "目录条目", "consecutive_blank": "连续空行",
    "protected_blank": "受保护空行", "starts_new_page": "另起一页",
    "no_orphan_heading": "标题不孤悬", "heading_on_one_page": "标题不跨页",
    "keep_on_page": "保持在同一页", "extra_blank_lines": "多余空行",
}
_WORD_OBJECTS = {
    "heading_1": "一级标题", "heading_2": "二级标题", "heading_3": "三级标题",
    "heading_4": "四级标题", "body": "正文", "code": "代码", "figure": "图片",
    "figure_caption": "图题", "table": "表格", "table_caption": "表题",
    "table_text": "表格文字", "toc_title": "目录标题", "toc_body": "目录条目",
    "references_title": "参考文献标题", "references_body": "参考文献条目",
    "header": "页眉", "footer": "页脚", "blank_line": "空行", "document": "全文",
}
_WORD_STATUS = {
    "match": "符合", "different": "有差异", "needs_confirm": "待确认",
    "pending_source": "待确认来源", "needs_render_review": "需人工复核",
    "protected_blank": "受保护", "readonly_protected": "受保护", "recognize_only": "仅识别",
}


def _word_value(key, value):
    if value == "mixed":
        return "同段存在多种格式"
    if value is None:
        if key in ("special_indent", "left_indent", "right_indent", "space_after", "space_before"):
            return "未设置"
        if key == "bold" or key in P1_PAGINATION_KEYS:
            return "未开启"
        return "未确定"
    if key == "special_indent" and (value is False or value == 0):
        return "无特殊缩进"
    if key == "number_title_gap":
        if isinstance(value, dict) and "gap" in value:
            gap = value["gap"]
            return gap.replace("\t", "制表符").replace(" ", "空格") or "无间隔"
        if isinstance(value, dict) and "text" in value:
            return "未识别编号"
        kind, count = _parse_gap_expected(value)
        if kind in ("none", "any_ws"):
            return "无间隔" if kind == "none" else "有空白间隔"
        return f"{count} 个" + ("制表符" if kind == "tab" else "空格")
    if isinstance(value, bool):
        return "是" if value else "否"
    if key == "size_pt" and _is_real_number(value):
        size = {9: "小五", 10.5: "五号", 12: "小四", 14: "四号", 15: "小三",
                16: "三号", 18: "小二", 22: "二号", 24: "小一", 26: "一号"}.get(value)
        return f"{size}（{value:g} 磅）" if size else f"{value:g} 磅"
    if key == "alignment":
        return {"left": "左对齐", "right": "右对齐", "center": "居中", "both": "两端对齐",
                "distribute": "分散对齐"}.get(_ALIGNMENT_ALIASES.get(str(value).lower()), "需核对")
    if key == "line_spacing":
        try:
            mode, number = _parse_line_spacing_expected(value)
        except ValueError:
            return "需在 Word 中核对"
        if mode == "multiple":
            return "单倍行距" if number == 1 else f"{number:g} 倍行距"
        return ("固定值" if mode == "exact" else "最小值") + f" {number:g} 磅"
    if key == "caption_position":
        pos = value.get("position") if isinstance(value, dict) else value
        return {"above": "上方", "below": "下方"}.get(str(pos), "需核对相邻图表")
    if isinstance(value, dict):
        if "max_consecutive" in value:
            return f"连续空行不超过 {value['max_consecutive']} 行"
        if "run_position" in value:
            return f"连续 {value['run_length']} 行中的第 {value['run_position']} 行"
        if "protected_tags" in value:
            return "含分页、分节或其他受保护结构"
        if value.get("autospacing"):
            return "自动"
        prefix = ""
        if key == "special_indent":
            kind = str(value.get("type") or value.get("mode") or value.get("kind")).lower()
            if kind == "none":
                return "无特殊缩进"
            prefix = "悬挂缩进 " if kind == "hanging" else "首行缩进 "
        if "unit" in value and "value" in value:
            unit = str(value["unit"]).lower()
            unit = {"char": "chars", "line": "lines", "twip": "twips"}.get(unit, unit)
            value = {unit: value["value"]}
        for name, scale, unit in (("chars_100", 100, "字符"), ("chars", 1, "字符"),
                                  ("lines_100", 100, "行"), ("lines", 1, "行"),
                                  ("twips", 20, "磅"), ("pt", 1, "磅"), ("cm", 1, "厘米")):
            if _is_real_number(value.get(name)):
                return f"{prefix}{value[name]/scale:g} {unit}"
        return "需核对"
    if isinstance(value, list):
        return "请与正文标题核对"
    if key == "number_pattern":
        return "请对照编号示例"
    if key == "color":
        return {"000000": "黑色", "FF0000": "红色", "AUTO": "自动"}.get(
            str(value).lstrip("#").upper(), str(value))
    return "Times New Roman" if value == "TNR" else str(value)


def _student_source(issue):
    evidence = issue.get("evidence") or {}
    source = re.split(r"[\\/]", str(evidence.get("source") or ""))[-1]
    if not source:
        return "缺少来源，请核对教师要求"
    where = evidence.get("locator") or "位置缺失"
    if re.search(r"\b(?:p|t|r|c):\d+", str(where)):
        where = "请对照来源原文定位"
    if evidence.get("origin") == "implicit":
        detail = "模板实测：" + _word_value(issue.get("key"), evidence.get("value", issue["expected"]))
    elif evidence.get("origin") == "inferred":
        detail = "推断，需核对依据"
    else:
        raw = evidence.get("raw")
        detail = f"原文「{raw.strip()}」" if isinstance(raw, str) and raw.strip() else "原文缺失"
    return f"《{source}》{where}，{detail}"


def _student_locations(blocks, targets):
    """Locate by text, surrounding heading or physical table order, never by guessed pages."""
    locations, captions, headings, repeats = {}, {}, {}, {}
    after, next_text = {}, ""
    for block in reversed(blocks):
        text = " ".join(block.get("text", "").split())[:48]
        if text:
            next_text = text
        else:
            after[block["id"]] = next_text
    previous, previous_type, previous_section = "", "", None
    for block in blocks:
        nid = block["id"]
        loc = block.get("location") or {}
        kind = targets.get(nid)
        text = " ".join(block.get("text", "").split())[:48]
        table = loc.get("table_id")
        section = loc.get("section", 1)
        if section != previous_section:
            headings.clear()
        if kind in _HEADING_OBJECT_IDS and text:
            level = _HEADING_OBJECT_IDS.index(kind)
            headings = {k: v for k, v in headings.items() if k < level}
            headings[level] = text
        context = headings[max(headings)] if headings else ""
        if context == text:
            context = ""
        if table is not None:
            if table not in captions:
                captions[table] = previous if previous_type == "table_caption" else ""
            title = captions[table] or f"文档第 {table} 个表格"
            label = f"{title} 第 {loc.get('row', '？')} 行第 {loc.get('col', '？')} 列"
        else:
            label = _WORD_OBJECTS.get(kind, "段落")
        if text:
            detail = f"「{text}」"
        elif after.get(nid):
            detail = f"「{after[nid]}」前的空段"
        elif previous:
            detail = f"「{previous}」后的空段"
        else:
            detail = "空段"
        anchor = " · ".join(filter(None, [context, label + detail]))
        repeats[anchor] = repeats.get(anchor, 0) + 1
        if repeats[anchor] > 1:
            anchor += f"（第 {repeats[anchor]} 处）"
        locations[nid] = anchor
        if text:
            previous, previous_type = text, kind
        previous_section = section
    return locations


def student_view(result, blocks, targets=None):
    """Keep presentation separate from the full evidence and executable selection."""
    kinds = {i["node_id"]: i["object_id"] for i in result["issues"]}
    locations = _student_locations(blocks, {**kinds, **(targets or {})})
    rows, groups, positions = [], {}, set()
    counts = dict.fromkeys(_WORD_STATUS.values(), 0)
    for issue in result["issues"]:
        nid, key = issue["node_id"], issue.get("key")
        status = _WORD_STATUS.get(issue["status"], "未检查")
        counts[status] = counts.get(status, 0) + 1
        label = _WORD_LABELS.get(key, "对象范围")
        kind = _WORD_OBJECTS.get(issue["object_id"], "文档对象")
        location = locations.get(nid) or kind + (issue.get("preview") or "")
        expected = _word_value(key, issue.get("expected"))
        action = {
            "待确认来源": "请先确认教师要求",
            "待确认": "请在 Word 中核对实际格式",
            "需人工复核": "请在 Word 或 PDF 中核对版面",
            "符合": "保留", "受保护": "保留受保护内容", "仅识别": "未自动检查",
        }.get(status, "请在 Word 中手动核对")
        if issue.get("selectable") and status == "有差异":
            action = "可单独选择删除空段" if issue.get("action") == "delete_blank" else "可选择修改"
        elif issue.get("reason") == "unit_mismatch" and status == "待确认":
            action = "单位不同，请在 Word 的段落设置中核对，不能直接换算"
        if issue.get("source_pending") and status != "待确认来源":
            action = "待确认来源，" + action
        row = {"编号": issue["item"], "位置": location, "项目": label,
               "当前": _word_value(key, issue.get("actual")), "要求": expected,
               "依据": _student_source(issue), "状态": status, "操作": action}
        rows.append(row)
        if status == "有差异":
            positions.add(nid)
        group_key = (status, issue["object_id"], key, expected)
        group = groups.setdefault(group_key, {"状态": status, "对象": kind, "项目": label,
                                              "要求": expected, "编号": []})
        group["编号"].append(issue["item"])
    counts.update({"差异位置": len(positions), "差异项": counts["有差异"],
                   "差异类别": sum(k[0] == "有差异" for k in groups)})
    notices = []
    for name, message in (("rule_diagnostics", "规则依据需要核对"),
                          ("unchecked_rules", "规则未自动检查"),
                          ("skipped", "部分位置或要求已跳过"),
                          ("warnings", "文档读取存在提示")):
        if result.get(name):
            notices.append(f"{message}（{len(result[name])} 条）")
    if not rows:
        notices.append("没有可展示的检查项，不能据此判断整篇合格。")
    return {"counts": counts, "groups": list(groups.values()), "rows": rows, "notices": notices}


def review(raw: bytes, rules_doc: dict[str, Any], targets: dict[str, str] | None = None,
           confirmed_sources: dict | None = None) -> dict[str, Any]:
    """在只读检查上建立稳定的选择编号和已确认来源边界。"""
    result = check_v2(raw, rules_doc, targets)
    rules_revision = _digest(rules_doc)
    issues = result["issues"]
    blocks = _read_docx_bytes(raw, mode="spec")["blocks"]
    order = {b["id"]: i for i, b in enumerate(blocks)}
    issues.sort(key=lambda i: (order.get(i["node_id"], len(order)), i["node_id"],
                               i["section"], i["key"] or "", i.get("action") or ""))
    evidence_index = {e["id"]: e for e in result["rules"]["evidences"]}
    pdf = {}
    for issue in issues:
        ev = issue.get("evidence")
        if ev:
            source = evidence_index[ev["id"]]
            ev.update(raw=source.get("raw"), value=source.get("value"))
            if ev["source"].strip().lower().endswith(".pdf"):
                pdf[ev["id"]] = source
    confirmed = _resolve_sources(rules_revision, pdf, confirmed_sources)
    editable = set(P0_KEYS) | set(P1_PAGINATION_KEYS)
    unique = {}
    protected = {i["node_id"] for i in issues if i["status"] in ("readonly_protected", "protected_blank")}
    # 即使未启用连续空段规则，也必须与 apply_v2 的结构保护检查一致。
    with ZipFile(io.BytesIO(raw)) as archive:
        root = docx_reader.parse_xml(archive.read(MAIN), MAIN)
    for nid, element in _map_document_paragraphs(root).items():
        if _is_blank_paragraph_el(element) and _paragraph_protected_blank_tags(element):
            protected.add(nid)
    for n, issue in enumerate(issues, 1):
        issue["item"] = n
        if (issue["status"] == "different" and issue.get("actual") is None
                and issue["key"] in {"font_zh", "font_en", "size_pt", "color", "line_spacing"}):
            issue.update(status="needs_confirm", reason="unknown_actual")
        ev = issue.get("evidence")
        if ev and ev["id"] in pdf and ev["id"] not in confirmed:
            issue["source_pending"] = True
            if issue["status"] in ("different", "match"):
                issue["status"] = "pending_source"
        issue["selectable"] = bool(
            ev and result["status"] != "failed" and issue["status"] == "different"
            and issue["node_id"] not in protected and not _is_protected_node_id(issue["node_id"])
            and (issue.get("action") == "delete_blank" or issue["key"] in editable)
        )
        key = _action_key(issue)
        if key in unique:
            issue["selectable"] = unique[key]["selectable"] = False
        unique[key] = issue

    for status in ("match", "different", "pending_source", "needs_confirm"):
        result["summary"][status] = sum(i["status"] == status for i in issues)
    result["summary"]["selectable"] = sum(i["selectable"] for i in issues)
    result["rules_revision"] = rules_revision
    result["pdf_sources"] = [dict(ev, confirmed=k in confirmed) for k, ev in pdf.items()]
    result["confirmed_sources"] = {"rules_revision": rules_revision, "ids": sorted(confirmed)}
    result["check_revision"] = result["revision"]
    result["revision"] = _digest([result["check_revision"], result["confirmed_sources"],
                                  [(_action_key(i), i["selectable"]) for i in issues]])
    result["student"] = student_view(result, blocks, targets)
    return result


def _new_path(path: str | Path, suffix: str) -> Path:
    requested = Path(path)
    if (requested.suffix.lower() != suffix or requested.is_symlink()
            or ":" in requested.name or not requested.parent.is_dir()):
        raise ValueError(f"请选择有效的新 {suffix} 文件路径")
    if requested.exists():
        raise FileExistsError(f"文件已存在，不能覆盖：{requested.name}")
    return requested.resolve()


def plan(raw: bytes, rules_doc: dict, revision: str, items: list[int], out: str | Path,
         targets: dict | None = None, confirmed_sources: dict | None = None) -> dict:
    """根据当前审查和明确选中的编号生成只读计划，不接受外部传入的修改值。"""
    if not isinstance(items, list) or any(type(n) is not int for n in items):
        raise ValueError("选择必须为整数编号列表")
    if not items:
        return {"status": "cancelled"}
    if len(set(items)) != len(items):
        raise ValueError("选择中存在重复编号")
    result = review(raw, rules_doc, targets, confirmed_sources)
    if result["revision"] != revision:
        raise ValueError("审查版本已变化，请重新检查和选择")
    output = _new_path(out, ".docx")
    chosen = set(items)
    rows = {r["编号"]: r for r in result["student"]["rows"]}
    summary = {"selected": [], "retained": [], "manual": [],
               "随空段删除": [], "未直接修改，重新核对": [],
               "output": output.name, "notices": result["student"]["notices"]}
    actions = []
    # 先确定整组删除影响，避免依赖属性和空段动作在明细中的先后顺序。
    deleted = {i["node_id"] for i in result["issues"]
               if i["item"] in chosen and i.get("action") == "delete_blank"}
    edited = set()
    for issue in result["issues"]:
        item = issue["item"]
        row = rows[item]
        if item in chosen:
            if not issue["selectable"]:
                raise ValueError(f"第 {item} 项不允许自动修改")
            actions.append({k: issue.get(k) for k in ("item", "node_id", "section", "key", "action")})
            summary["selected"].append({k: row[k] for k in ("编号", "位置", "项目", "当前", "要求")})
            if issue.get("action") != "delete_blank":
                edited.add(issue["node_id"])
        elif issue["node_id"] in deleted:
            summary["随空段删除"].append({k: row[k] for k in ("编号", "位置", "项目")})
        elif (issue.get("action") == "delete_blank"
              and deleted.intersection(issue["actual"]["run_ids"])):
            summary["未直接修改，重新核对"].append({k: row[k] for k in ("编号", "位置", "项目")})
        elif issue["selectable"]:
            summary["retained"].append({k: row[k] for k in ("编号", "位置", "项目")})
        elif issue["status"] != "match":
            summary["manual"].append({k: row[k] for k in ("编号", "位置", "项目", "状态", "操作")})
    if len(actions) != len(chosen):
        raise ValueError("选择中存在未知编号")
    if deleted & edited:
        raise ValueError("同一位置不能同时删除和修改")
    document = {"status": "planned", "revision": revision, "check_revision": result["check_revision"],
                "confirmed_sources": result["confirmed_sources"], "items": sorted(chosen),
                "actions": actions, "output": str(output), "summary": summary}
    document["plan_id"] = _digest(document)
    return document



def _ensure_ordered_child(parent: Any, local_name: str, order_tuple: tuple[str, ...]) -> Any:
    existing = child(parent, local_name)
    if existing is not None:
        return existing
    el = parent.ownerDocument.createElementNS(W, f"w:{local_name}")
    target_idx = order_tuple.index(local_name)
    anchor = None
    for c in parent.childNodes:
        if c.nodeType == c.ELEMENT_NODE and c.namespaceURI == W and c.localName in order_tuple:
            if order_tuple.index(c.localName) > target_idx:
                anchor = c
                break
    parent.insertBefore(el, anchor)
    return el


def _ensure_ppr(p: Any) -> Any:
    ppr = child(p, "pPr")
    if ppr is None:
        ppr = p.ownerDocument.createElementNS(W, "w:pPr")
        p.insertBefore(ppr, p.firstChild)
    return ppr


def _ensure_rpr(r: Any) -> Any:
    rpr = child(r, "rPr")
    if rpr is None:
        rpr = r.ownerDocument.createElementNS(W, "w:rPr")
        r.insertBefore(rpr, r.firstChild)
    return rpr


def _remove_w_attr(el: Any, local_name: str) -> None:
    if el.hasAttributeNS(W, local_name):
        el.removeAttributeNS(W, local_name)


def _iter_paragraph_text_runs(p: Any) -> list[Any]:
    runs: list[Any] = []

    def _walk(node: Any) -> None:
        for c in docx_reader._iter_effective_children(node):
            if c.namespaceURI == W:
                if c.localName in ("txbxContent", "pPr"):
                    continue
                if c.localName == "r":
                    if child(c, "t") is not None:
                        runs.append(c)
                    continue
                if c.localName == "sdt":
                    content = child(c, "sdtContent")
                    if content is not None:
                        _walk(content)
                    continue
                if c.localName in ("hyperlink", "fldSimple", "smartTag", "customXml", "sdtContent"):
                    _walk(c)

    _walk(p)
    return runs


def _apply_p0_attr(p: Any, key: str, expected: Any) -> None:
    if key == "alignment":
        ppr = _ensure_ppr(p)
        jc = _ensure_ordered_child(ppr, "jc", PPR_ORDER)
        jc.setAttributeNS(W, "w:val", _normalize_alignment(expected))
        return

    if key in ("left_indent", "right_indent"):
        ppr = _ensure_ppr(p)
        ind = _ensure_ordered_child(ppr, "ind", PPR_ORDER)
        exp_unit, exp_val, raw_twips = _parse_length_expected(expected, key)
        if key == "left_indent":
            if exp_unit == "chars":
                ind.setAttributeNS(W, "w:leftChars", str(round(exp_val * 100)))
                _remove_w_attr(ind, "left")
                _remove_w_attr(ind, "start")
                _remove_w_attr(ind, "startChars")
            else:
                twips = raw_twips if raw_twips is not None else round(exp_val * 1440.0 / 2.54)
                ind.setAttributeNS(W, "w:left", str(twips))
                _remove_w_attr(ind, "leftChars")
                _remove_w_attr(ind, "start")
                _remove_w_attr(ind, "startChars")
        else:
            if exp_unit == "chars":
                ind.setAttributeNS(W, "w:rightChars", str(round(exp_val * 100)))
                _remove_w_attr(ind, "right")
                _remove_w_attr(ind, "end")
                _remove_w_attr(ind, "endChars")
            else:
                twips = raw_twips if raw_twips is not None else round(exp_val * 1440.0 / 2.54)
                ind.setAttributeNS(W, "w:right", str(twips))
                _remove_w_attr(ind, "rightChars")
                _remove_w_attr(ind, "end")
                _remove_w_attr(ind, "endChars")
        return

    if key == "special_indent":
        ppr = _ensure_ppr(p)
        ind = _ensure_ordered_child(ppr, "ind", PPR_ORDER)
        for old_attr in ("firstLine", "firstLineChars", "hanging", "hangingChars"):
            _remove_w_attr(ind, old_attr)
        exp_type, exp_unit, exp_val, raw_twips = _parse_special_indent_expected(expected)
        if exp_type == "none":
            ind.setAttributeNS(W, "w:firstLine", "0")
            return
        assert exp_unit is not None and exp_val is not None
        if exp_type == "firstLine":
            if exp_unit == "chars":
                ind.setAttributeNS(W, "w:firstLineChars", str(round(exp_val * 100)))
            else:
                twips = raw_twips if raw_twips is not None else round(exp_val * 1440.0 / 2.54)
                ind.setAttributeNS(W, "w:firstLine", str(twips))
        else:
            if exp_unit == "chars":
                ind.setAttributeNS(W, "w:hangingChars", str(round(exp_val * 100)))
            else:
                twips = raw_twips if raw_twips is not None else round(exp_val * 1440.0 / 2.54)
                ind.setAttributeNS(W, "w:hanging", str(twips))
        return

    if key == "line_spacing":
        ppr = _ensure_ppr(p)
        spacing = _ensure_ordered_child(ppr, "spacing", PPR_ORDER)
        exp_mode, exp_val = _parse_line_spacing_expected(expected)
        if exp_mode == "multiple":
            spacing.setAttributeNS(W, "w:line", str(round(exp_val * 240)))
            spacing.setAttributeNS(W, "w:lineRule", "auto")
        else:
            spacing.setAttributeNS(W, "w:line", str(round(exp_val * 20)))
            spacing.setAttributeNS(W, "w:lineRule", exp_mode)
        return

    if key in ("space_before", "space_after"):
        ppr = _ensure_ppr(p)
        spacing = _ensure_ordered_child(ppr, "spacing", PPR_ORDER)
        exp_unit, exp_val, raw_twips = _parse_space_expected(expected, key)
        if key == "space_before":
            _remove_w_attr(spacing, "beforeAutospacing")
            if exp_unit == "lines":
                spacing.setAttributeNS(W, "w:beforeLines", str(round(exp_val * 100)))
                _remove_w_attr(spacing, "before")
            else:
                twips = raw_twips if raw_twips is not None else round(exp_val * 20)
                spacing.setAttributeNS(W, "w:before", str(twips))
                _remove_w_attr(spacing, "beforeLines")
        else:
            _remove_w_attr(spacing, "afterAutospacing")
            if exp_unit == "lines":
                spacing.setAttributeNS(W, "w:afterLines", str(round(exp_val * 100)))
                _remove_w_attr(spacing, "after")
            else:
                twips = raw_twips if raw_twips is not None else round(exp_val * 20)
                spacing.setAttributeNS(W, "w:after", str(twips))
                _remove_w_attr(spacing, "afterLines")
        return

    runs = _iter_paragraph_text_runs(p)
    if not runs:
        # 空段等无文本 Run 场景，回退写入 pPr/rPr
        ppr = _ensure_ppr(p)
        targets_rpr = [_ensure_ordered_child(ppr, "rPr", PPR_ORDER)]
    else:
        targets_rpr = [_ensure_rpr(r) for r in runs]

    for rpr in targets_rpr:
        if key == "font_zh":
            rfonts = _ensure_ordered_child(rpr, "rFonts", RPR_ORDER)
            rfonts.setAttributeNS(W, "w:eastAsia", expected)
            _remove_w_attr(rfonts, "eastAsiaTheme")
        elif key == "font_en":
            rfonts = _ensure_ordered_child(rpr, "rFonts", RPR_ORDER)
            rfonts.setAttributeNS(W, "w:ascii", expected)
            rfonts.setAttributeNS(W, "w:hAnsi", expected)
            _remove_w_attr(rfonts, "asciiTheme")
            _remove_w_attr(rfonts, "hAnsiTheme")
        elif key == "size_pt":
            sz = _ensure_ordered_child(rpr, "sz", RPR_ORDER)
            sz.setAttributeNS(W, "w:val", str(int(expected * 2)))
        elif key == "bold":
            b_el = _ensure_ordered_child(rpr, "b", RPR_ORDER)
            if expected:
                _remove_w_attr(b_el, "val")
            else:
                b_el.setAttributeNS(W, "w:val", "0")
        elif key == "color":
            color_el = _ensure_ordered_child(rpr, "color", RPR_ORDER)
            color_el.setAttributeNS(W, "w:val", _normalize_color_str(expected))
            _remove_w_attr(color_el, "themeColor")
            _remove_w_attr(color_el, "themeTint")
            _remove_w_attr(color_el, "themeShade")


def _map_document_paragraph_nodes(doc_el: Any) -> dict[str, dict[str, Any]]:
    """复用 docx_reader.iter_document_nodes 建立主文档段落 ID 到节点信息的唯一映射。"""
    mapping: dict[str, dict[str, Any]] = {}
    for node in docx_reader.iter_document_nodes(doc_el):
        if node["type"] != "paragraph":
            continue
        nid = node["id"]
        if nid in mapping:
            raise ValueError(f"主文档存在重复段落定位编号：{nid}")
        mapping[nid] = node
    return mapping


def _map_document_paragraphs(doc_el: Any) -> dict[str, Any]:
    """按与 docx_reader.iter_document_nodes 完全一致的编号规则建立主文档节点 ID 到 DOM w:p 的映射。"""
    return {nid: info["element"] for nid, info in _map_document_paragraph_nodes(doc_el).items()}


def _apply_p1_pagination_attr(p: Any, key: str, expected: bool) -> None:
    if not isinstance(expected, bool):
        raise ValueError(f"{key} 目标值必须是布尔值: {expected!r}")
    ppr = _ensure_ppr(p)
    tag = _PAGINATION_TAG_MAP[key]
    el = _ensure_ordered_child(ppr, tag, PPR_ORDER)
    if expected:
        _remove_w_attr(el, "val")
    else:
        el.setAttributeNS(W, "w:val", "0")


def _is_readonly_xml_part(name: str) -> bool:
    norm = name.replace("\\", "/")
    if norm == docx_reader.STYLES:
        return True
    if norm.startswith("word/header") and norm.endswith(".xml"):
        return True
    if norm.startswith("word/footer") and norm.endswith(".xml"):
        return True
    return False


def _copy_docx_parts(src_zip: ZipFile, dest_zip: ZipFile, main_xml_bytes: bytes) -> None:
    for part in src_zip.infolist():
        dest_zip.writestr(part, main_xml_bytes if part.filename == MAIN else src_zip.read(part))


def _verify_readonly_parts_unchanged(src_zip: ZipFile, dest_zip: ZipFile) -> None:
    """逐字节校验所有 word/header*.xml、word/footer*.xml 与 word/styles.xml 及其余非主文档部件未变。"""
    src_names = src_zip.namelist()
    dest_names = dest_zip.namelist()
    if src_names != dest_names:
        raise ValueError("输出压缩包部件列表发生变化，未输出")
    for name in src_names:
        if _is_readonly_xml_part(name):
            if src_zip.read(name) != dest_zip.read(name):
                raise ValueError(f"受保护只读部件 {name} 发生意外变化，未输出")
    for name in src_names:
        if name != MAIN and src_zip.read(name) != dest_zip.read(name):
            raise ValueError(f"受保护部件 {name} 发生意外变化，未输出")


def apply_plan(raw: bytes, rules_doc: dict, revision: str, document: dict,
               confirm_plan: str, out: str | Path, targets: dict | None = None,
               confirmed_sources: dict | None = None) -> dict:
    """重新生成整份计划，仅执行本次确认的动作，不信任外部文件中的目标值。"""
    if (not isinstance(document, dict) or not confirm_plan
            or document.get("plan_id") != confirm_plan or not document.get("items")):
        raise ValueError("缺少有效的计划确认，请重新选择并确认")
    fresh = plan(raw, rules_doc, revision, document["items"], out, targets, confirmed_sources)
    if _digest(fresh) != _digest(document):
        raise ValueError("确认范围、规则或目标路径发生变化，请重新检查")
    actions = {_action_key(a) for a in fresh["actions"]}
    nodes = {a[0] for a in actions}
    after = apply_v2(raw, rules_doc, fresh["check_revision"], nodes, fresh["output"],
                     targets, selected_actions=actions)
    summary = fresh["summary"]
    after["student"] = {"已改": summary["selected"], "保留": summary["retained"],
                        "随空段删除": summary["随空段删除"],
                        "未直接修改，重新核对": summary["未直接修改，重新核对"],
                        "未验证或需人工处理": summary["manual"], "跳过与提示": summary["notices"],
                        "副本": summary["output"]}
    return after


# 仅允许修改明确选中属性对应的 XML 字段。忽略新增的空格式容器，
# 保留正文、共享元素中的其他属性以及未参与本次规则检查的格式。
_EDIT_FIELDS = {
    "font_zh": ("rFonts", "eastAsia eastAsiaTheme"),
    "font_en": ("rFonts", "ascii hAnsi asciiTheme hAnsiTheme"),
    "size_pt": ("sz", "val"), "bold": ("b", "val"),
    "color": ("color", "val themeColor themeTint themeShade"),
    "alignment": ("jc", "val"),
    "left_indent": ("ind", "left start leftChars startChars"),
    "right_indent": ("ind", "right end rightChars endChars"),
    "special_indent": ("ind", "firstLine firstLineChars hanging hangingChars"),
    "line_spacing": ("spacing", "line lineRule"),
    "space_before": ("spacing", "before beforeLines beforeAutospacing"),
    "space_after": ("spacing", "after afterLines afterAutospacing"),
    **{k: (tag, "val") for k, tag in _PAGINATION_TAG_MAP.items()},
}


def _unselected_xml(paragraph: Any, edits: list[dict]) -> str:
    snapshot = paragraph.cloneNode(deep=True)
    for edit in edits:
        tag, attrs = _EDIT_FIELDS[edit["key"]]
        for node in list(snapshot.getElementsByTagNameNS(W, tag)):
            for name in attrs.split():
                _remove_w_attr(node, name)
            # 布尔项省略 val 也代表选中的开关本身。
            if not node.hasAttributes() and not node.hasChildNodes():
                node.parentNode.removeChild(node)
    for tag in ("rPr", "pPr"):
        for node in list(snapshot.getElementsByTagNameNS(W, tag)):
            if not node.hasAttributes() and not node.hasChildNodes():
                node.parentNode.removeChild(node)
    return snapshot.toxml()



def apply_v2(
    raw: bytes,
    rules_doc: dict[str, Any],
    revision: str,
    selected_ids: list[str] | tuple[str, ...] | set[str],
    out: str | Path,
    targets: dict[str, str] | None = None,
    *,
    selected_actions: set[tuple] | None = None,
) -> dict[str, Any]:
    """按选中节点 ID 局部修改 P0/P1 分页属性或移除普通连续空段，防误改页眉页脚与 styles.xml，执行唯一一次写后复查并独占写入。"""
    clean_targets = _validate_targets(targets)
    before = check_v2(raw, rules_doc, targets=clean_targets)
    if revision != before["revision"]:
        raise ValueError("文档、规则、targets 映射或定位版本已变化，请重新检查并确认")
    if before.get("status") == "failed":
        raise ValueError("文档解析失败，禁止写入副本")

    chosen_list = list(selected_ids) if selected_ids is not None else []
    if not chosen_list:
        raise ValueError("必须至少选择一个需要修改的节点 ID")
    chosen: set[str] = set()
    for nid in chosen_list:
        if not isinstance(nid, str) or not nid.strip():
            raise ValueError(f"节点 ID 必须是非空字符串，收到: {nid!r}")
        if _is_protected_node_id(nid):
            raise ValueError(f"受保护只读节点 {nid} 禁止修改")
        if clean_targets is not None and clean_targets.get(nid) in rules_mod.PROTECTED_READONLY_OBJECTS:
            raise ValueError(f"节点 {nid} 映射为只读受保护对象 {clean_targets[nid]}，禁止修改")
        chosen.add(nid)

    protected_blank_nodes = {
        issue["node_id"]: issue
        for issue in before["issues"]
        if issue["status"] == "protected_blank"
    }
    for nid in sorted(chosen):
        if nid in protected_blank_nodes:
            tags = (protected_blank_nodes[nid].get("actual") or {}).get("protected_tags") or []
            raise ValueError(f"空段 {nid} 包含受保护结构节点 {tags}，拒绝删除")

    with ZipFile(io.BytesIO(raw)) as src_z:
        doc_el = docx_reader.parse_xml(src_z.read(MAIN), MAIN)
    node_info_map = _map_document_paragraph_nodes(doc_el)

    # 无论是否开启 extra_blank_lines，写前均独立检查选中空段是否包含 11 类受保护结构标签
    for nid in sorted(chosen):
        info = node_info_map.get(nid)
        if info is not None:
            p_el = info["element"]
            if _is_blank_paragraph_el(p_el):
                protected_tags = _paragraph_protected_blank_tags(p_el)
                if protected_tags:
                    raise ValueError(f"空段 {nid} 包含受保护结构节点 {protected_tags}，拒绝删除")

    unwritable_reasons: dict[str, str] = {}
    for issue in before["issues"]:
        if issue["status"] == "readonly_protected":
            nid = issue["node_id"]
            if not _is_protected_node_id(nid) and (
                clean_targets is None or clean_targets.get(nid) not in rules_mod.PROTECTED_READONLY_OBJECTS
            ):
                unwritable_reasons[nid] = issue.get("reason") or "unwritable"
    for warn in before.get("warnings") or ():
        if warn.get("code") == "revision":
            continue
        wid = (warn.get("location") or {}).get("id")
        if isinstance(wid, str) and wid and wid not in unwritable_reasons:
            unwritable_reasons[wid] = warn.get("code") or "unwritable"

    editable_keys = set(P0_KEYS) | set(P1_PAGINATION_KEYS)
    actionable_by_node: dict[str, list[dict[str, Any]]] = {}
    for issue in before["issues"]:
        if issue["status"] != "different" or issue["node_id"] not in chosen:
            continue
        if selected_actions is not None and _action_key(issue) not in selected_actions:
            continue
        if issue.get("action") == "delete_blank" or issue.get("key") in editable_keys:
            actionable_by_node.setdefault(issue["node_id"], []).append(issue)

    safe_chosen: set[str] = set()
    skipped_selected: list[dict[str, Any]] = []
    for nid in sorted(chosen):
        if nid in unwritable_reasons:
            entry: dict[str, Any] = {"node_id": nid, "reason": unwritable_reasons[nid]}
            if clean_targets is not None and nid in clean_targets:
                entry["object_id"] = clean_targets[nid]
            skipped_selected.append(entry)
            continue
        if not actionable_by_node.get(nid):
            raise ValueError(f"节点 {nid} 不存在可修改的 P0/P1 差异项")
        safe_chosen.add(nid)

    if selected_actions is not None:
        actual_actions = {_action_key(i) for group in actionable_by_node.values() for i in group}
        if skipped_selected or actual_actions != selected_actions:
            raise ValueError("所选动作已无法完整执行，未输出副本")
    if not safe_chosen:
        reasons = ", ".join(f"{s['node_id']}({s['reason']})" for s in skipped_selected)
        raise ValueError(f"选中的目标均不可安全修改，未生成副本：{reasons}")

    delete_ids: set[str] = set()
    edit_ids: set[str] = set()
    for nid in sorted(safe_chosen):
        if any(i.get("action") == "delete_blank" for i in actionable_by_node[nid]):
            delete_ids.add(nid)
        else:
            edit_ids.add(nid)

    out_path = Path(out)
    if out_path.suffix.lower() != ".docx":
        raise ValueError("输出文件必须是 DOCX")

    missing = [nid for nid in sorted(safe_chosen) if nid not in node_info_map]
    if missing:
        raise ValueError(f"未在主文档中找到选中节点: {missing}")
    for nid in sorted(safe_chosen):
        if not node_info_map[nid]["writable"]:
            prot = node_info_map[nid]["protection"] or "unwritable"
            raise ValueError(f"节点 {nid} 受保护不可写入（{prot}），未输出")
    node_map = {nid: info["element"] for nid, info in node_info_map.items()}

    # 删除前二次校验：确保待删节点为主文档普通空段且不含任何受保护标签
    for nid in sorted(delete_ids):
        if not nid.startswith("p:"):
            raise ValueError(f"仅允许移除主文档直接空段，拒绝删除: {nid}")
        p_el = node_map[nid]
        protected_tags = _paragraph_protected_blank_tags(p_el)
        if protected_tags:
            raise ValueError(f"空段 {nid} 包含受保护结构节点 {protected_tags}，拒绝删除")
        if not _is_blank_paragraph_el(p_el):
            raise ValueError(f"节点 {nid} 包含文字或制表符，拒绝按空段删除")

    # 保存删除前的有序主文档段落序列与非正文节点快照
    before_body_seq = [
        (nid, el.toxml()) for nid, el in node_map.items() if nid.startswith("p:")
    ]
    before_non_body_by_id = {
        nid: el.toxml() for nid, el in node_map.items() if not nid.startswith("p:")
    }
    surviving_before_body = [
        (nid, xml) for nid, xml in before_body_seq if nid not in delete_ids
    ]
    old_to_new_id: dict[str, str] = {}
    for new_idx, (old_nid, _) in enumerate(surviving_before_body, 1):
        old_to_new_id[old_nid] = f"p:{new_idx}"
    for nid in before_non_body_by_id:
        old_to_new_id[nid] = nid

    protected_xml = {
        nid: _unselected_xml(node_map[nid], actionable_by_node[nid])
        for nid in edit_ids if selected_actions is not None
    }
    # 先执行属性编辑（此时 node_map 中的 DOM 引用与原节点 ID 完全对应）
    edited_keys: set[tuple[str, str]] = set()
    for nid in sorted(edit_ids):
        p_el = node_map[nid]
        for issue in actionable_by_node[nid]:
            key = issue["key"]
            if key in P0_KEYS:
                _apply_p0_attr(p_el, key, issue["expected"])
                edited_keys.add((nid, key))
            elif key in P1_PAGINATION_KEYS:
                _apply_p1_pagination_attr(p_el, key, issue["expected"])
                edited_keys.add((nid, key))

    # 再移除明确选中的普通连续空段（同时清除紧邻的前置纯空白缩进文本节点，避免相邻元素间缩进换行翻倍）
    for nid in sorted(delete_ids):
        p_el = node_map[nid]
        parent = p_el.parentNode
        if parent is None:
            raise ValueError(f"无法移除缺少父节点的空段: {nid}")
        prev_sibling = p_el.previousSibling
        if (
            prev_sibling is not None
            and prev_sibling.nodeType == prev_sibling.TEXT_NODE
            and not prev_sibling.data.strip()
        ):
            parent.removeChild(prev_sibling)
        parent.removeChild(p_el)

    xml_bytes = doc_el.ownerDocument.toxml(encoding="UTF-8", standalone=True)
    buf = io.BytesIO()
    with ZipFile(io.BytesIO(raw)) as src_z, ZipFile(buf, "w") as dest_z:
        _copy_docx_parts(src_z, dest_z, xml_bytes)
    out_bytes = buf.getvalue()

    # 逐字节校验所有页眉、页脚与 styles.xml（及其他非 document.xml 部件）未被篡改
    with ZipFile(io.BytesIO(raw)) as src_z, ZipFile(io.BytesIO(out_bytes)) as dst_z:
        _verify_readonly_parts_unchanged(src_z, dst_z)
        saved_doc_el = docx_reader.parse_xml(dst_z.read(MAIN), MAIN)

    if saved_doc_el.toxml() != doc_el.toxml():
        raise ValueError("写后主文档结构发生意外变化，未输出")

    # 基于存活序列的稳定写后 XML 复查（禁止对删除场景做等长下标 zip）
    saved_node_map = _map_document_paragraphs(saved_doc_el)
    for nid, expected_xml in protected_xml.items():
        saved = saved_node_map.get(old_to_new_id[nid])
        if saved is None or _unselected_xml(saved, actionable_by_node[nid]) != expected_xml:
            raise ValueError("选中位置的原文或未选格式发生意外变化，未输出副本")
    after_body_seq = [
        (nid, el.toxml()) for nid, el in saved_node_map.items() if nid.startswith("p:")
    ]
    after_non_body_by_id = {
        nid: el.toxml() for nid, el in saved_node_map.items() if not nid.startswith("p:")
    }
    if len(after_body_seq) != len(before_body_seq) - len(delete_ids):
        raise ValueError("写后主文档段落数量与预期存活数量不符，未输出")
    for (old_nid, old_xml), (new_nid, new_xml) in zip(
        surviving_before_body, after_body_seq, strict=True
    ):
        if new_nid != old_to_new_id[old_nid]:
            raise ValueError(
                f"写后存活节点顺序异常：预期 {old_to_new_id[old_nid]}，实际 {new_nid}"
            )
        if old_nid not in edit_ids and new_xml != old_xml:
            raise ValueError(f"未选中节点 {old_nid} XML 发生意外变化，未输出")

    if set(after_non_body_by_id.keys()) != set(before_non_body_by_id.keys()):
        raise ValueError("写后表格/文本框节点集合与修改前不一致，未输出")
    for nid, old_xml in before_non_body_by_id.items():
        if nid not in edit_ids and after_non_body_by_id[nid] != old_xml:
            raise ValueError(f"未选中节点 {nid} XML 发生意外变化，未输出")

    # 若发生空段删除导致主文档段号前移，仅在写后复查时同步重映射 targets
    if delete_ids and clean_targets is not None:
        recheck_targets: dict[str, str] | None = {
            old_to_new_id[old_nid]: obj_id
            for old_nid, obj_id in clean_targets.items()
            if old_nid not in delete_ids and old_nid in old_to_new_id
        }
    else:
        recheck_targets = clean_targets

    # 唯一一次写后复查
    after = check_v2(out_bytes, rules_doc, targets=recheck_targets)
    if after.get("status") == "failed":
        raise ValueError("写后副本解析失败，未输出")
    if before.get("status") == "success" and after.get("status") != "success":
        raise ValueError("写后副本解析状态发生降级，未输出")
    if not delete_ids:
        if after.get("warnings") != before.get("warnings"):
            raise ValueError("写后副本诊断信息发生意外变化，未输出")
    else:
        before_warn_sig = [
            (w.get("code"), (w.get("location") or {}).get("part"), (w.get("location") or {}).get("element"))
            for w in (before.get("warnings") or ())
        ]
        after_warn_sig = [
            (w.get("code"), (w.get("location") or {}).get("part"), (w.get("location") or {}).get("element"))
            for w in (after.get("warnings") or ())
        ]
        if after_warn_sig != before_warn_sig:
            raise ValueError("写后副本诊断信息与删除前不一致，未输出")

    before_issue_map = {(i["node_id"], i["key"]): i for i in before["issues"]}
    after_issue_map = {(i["node_id"], i["key"]): i for i in after["issues"]}

    if not delete_ids:
        if set(before_issue_map.keys()) != set(after_issue_map.keys()):
            raise ValueError("写后复查条目集合不一致，未输出")
        for pair in edited_keys:
            if after_issue_map[pair]["status"] != "match":
                raise ValueError(f"节点 {pair[0]} 属性 {pair[1]} 写后复查未匹配目标值，未输出")
        for pair, old_issue in before_issue_map.items():
            if pair not in edited_keys and after_issue_map[pair] != old_issue:
                raise ValueError(f"未修改项 {pair[0]}.{pair[1]} 在复查中发生意外变化，未输出")
    else:
        for old_nid, key in edited_keys:
            new_pair = (old_to_new_id[old_nid], key)
            if new_pair not in after_issue_map or after_issue_map[new_pair]["status"] != "match":
                raise ValueError(
                    f"节点 {old_nid}（现 {old_to_new_id[old_nid]}）属性 {key} 写后复查未匹配目标值，未输出"
                )
        for (old_nid, key), old_issue in before_issue_map.items():
            if old_nid in delete_ids or (old_nid, key) in edited_keys:
                continue
            if key == "consecutive_blank":
                continue
            new_nid = old_to_new_id.get(old_nid)
            if new_nid is None:
                continue
            new_pair = (new_nid, key)
            if new_pair not in after_issue_map:
                raise ValueError(f"存活未修改项 {old_nid}.{key}（现 {new_nid}.{key}）在复查中缺失，未输出")
            new_issue = after_issue_map[new_pair]
            if new_issue["status"] != old_issue["status"]:
                raise ValueError(f"存活未修改项 {old_nid}.{key} 复查状态发生变化，未输出")
            if key == "protected_blank" and new_issue["actual"] != old_issue["actual"]:
                raise ValueError(f"受保护空段 {old_nid} 复查结果发生变化，未输出")
            if key not in ("caption_position", "toc_entry"):
                if new_issue["actual"] != old_issue["actual"] or new_issue["expected"] != old_issue["expected"]:
                    raise ValueError(f"存活未修改项 {old_nid}.{key} 复查值发生变化，未输出")

    with out_path.open("xb") as file:
        file.write(out_bytes)
    if out_path.read_bytes() != out_bytes:
        raise ValueError("输出文件与复查内容不符")
    if skipped_selected:
        existing_skipped = list(after.get("skipped") or [])
        existing_ids = {s.get("node_id") for s in existing_skipped}
        for entry in skipped_selected:
            mapped_id = old_to_new_id.get(entry["node_id"], entry["node_id"])
            if mapped_id not in existing_ids and entry["node_id"] not in existing_ids:
                existing_skipped.append(entry)
                existing_ids.add(entry["node_id"])
        after["skipped"] = existing_skipped
    after.update(verified=True, changed=sorted(safe_chosen), output=str(out_path.resolve()))
    if delete_ids:
        after["deleted"] = sorted(delete_ids)
    return after


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="cmd", required=True)
    for cmd in ("check", "review", "plan", "apply"):
        action = sub.add_parser(cmd)
        action.add_argument("docx", type=Path)
        action.add_argument("--rules", type=Path, required=True)
        action.add_argument("--targets", type=Path, default=None)
        if cmd in ("review", "plan", "apply"):
            action.add_argument("--confirmed-sources", type=Path)
        if cmd in ("plan", "apply"):
            action.add_argument("--revision", required=True)
            action.add_argument("--out", type=Path, required=True)
        if cmd == "plan":
            action.add_argument("--items", nargs="*", type=int, required=True)
            action.add_argument("--save-plan", type=Path, required=True)
        if cmd == "apply":
            group = action.add_mutually_exclusive_group(required=True)
            group.add_argument("--ids", nargs="+")
            group.add_argument("--plan", type=Path)
            action.add_argument("--confirm-plan")
    args = parser.parse_args(argv)
    if args.docx.suffix.lower() != ".docx":
        raise ValueError("仅支持 DOCX 文件")
    raw = args.docx.read_bytes()
    if args.cmd == "apply" and args.ids and (args.confirm_plan is not None or args.confirmed_sources):
        raise ValueError("整段兼容接口不能与选择计划或确认参数混用")
    if args.cmd in ("review", "plan") or (args.cmd == "apply" and args.plan):
        rules_doc = rules_mod.load_rules(args.rules)
        targets = json.loads(args.targets.read_text(encoding="utf-8-sig")) if args.targets else None
        sources = json.loads(args.confirmed_sources.read_text(encoding="utf-8-sig")) if args.confirmed_sources else None
        if args.confirmed_sources and not isinstance(sources, dict):
            raise ValueError("确认清单必须为 JSON 对象")
        if args.cmd == "review":
            result = review(raw, rules_doc, targets, sources)
        elif args.cmd == "apply":
            document = json.loads(args.plan.read_text(encoding="utf-8-sig"))
            result = apply_plan(raw, rules_doc, args.revision, document, args.confirm_plan,
                                args.out, targets, sources)
        else:
            result = plan(raw, rules_doc, args.revision, args.items, args.out, targets, sources)
            if result["status"] == "planned":
                with _new_path(args.save_plan, ".json").open("x", encoding="utf-8") as dest:
                    json.dump(result, dest, ensure_ascii=False, indent=2)
    elif args.targets is not None:
        rules_doc = rules_mod.load_rules(args.rules)
        targets = json.loads(args.targets.read_text(encoding="utf-8-sig"))
        if args.cmd == "check":
            result = check_v2(raw, rules_doc, targets=targets)
        else:
            result = apply_v2(
                raw, rules_doc, args.revision, args.ids, args.out, targets=targets
            )
    else:
        rules_data = json.loads(args.rules.read_text(encoding="utf-8-sig"))
        if rules_mod.is_v1_rule_dict(rules_data):
            rule = _validate_v1_rule(rules_data)
            if args.cmd == "check":
                result = inspect(raw, rule)[2]
            else:
                try:
                    int_ids = [int(item) for item in args.ids]
                except ValueError as exc:
                    raise ValueError("v0.1 模式下 --ids 必须是整数段号") from exc
                result = apply(raw, rule, args.revision, int_ids, args.out)
        else:
            if not isinstance(rules_data, dict):
                raise ValueError("规则文件顶层必须是 JSON 对象")
            rules_doc = rules_mod._validate_v2_doc(rules_data)
            if args.cmd == "check":
                result = check_v2(raw, rules_doc, targets=None)
            else:
                result = apply_v2(
                    raw, rules_doc, args.revision, args.ids, args.out, targets=None
                )
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    try:
        main()
    except (OSError, BadZipFile, KeyError, ValueError) as error:
        sys.exit(str(error))
