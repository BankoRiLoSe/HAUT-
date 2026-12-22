"""只读 DOCX 多部件解析器。仅依赖 Python 3.10+ 标准库。"""
from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import posixpath
import shutil
import subprocess
import sys
import tempfile
from collections.abc import Callable, Iterator
from pathlib import Path
from typing import Any
from urllib.parse import unquote
from xml.dom import minidom
from xml.parsers import expat
from xml.parsers.expat import ExpatError
from zipfile import BadZipFile, ZipFile
from zlib import error as ZlibError

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
VML_NS = "urn:schemas-microsoft-com:vml"
CHOICE_NAMESPACES = {
    W, A_NS, WP_NS, VML_NS,
    "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
}

MAIN = "word/document.xml"
STYLES = "word/styles.xml"
NUMBERING = "word/numbering.xml"
COMMENTS = "word/comments.xml"
DOC_RELS = "word/_rels/document.xml.rels"

OLE_MAGIC_PREFIX = b"\xd0\xcf\x11\xe0"
ENCRYPTED_ENTRY_NAMES = {"encryptedpackage", "encryptioninfo"}

REPORT_TEXT_LIMIT = 400
PREVIEW_LIMIT = 100
CHUNK_MAX_CHARS = 20000
CHUNK_OVERLAP = 3
EXIT_CODES = {"success": 0, "partial": 2, "failed": 1}
READ_ERRORS = (BadZipFile, OSError, ValueError, RuntimeError, EOFError, ZlibError)

P0_PARAGRAPH_KEYS = (
    "alignment",
    "left_indent",
    "right_indent",
    "special_indent",
    "line_spacing",
    "space_before",
    "space_after",
)
P0_RUN_KEYS = (
    "font_zh",
    "font_en",
    "size_pt",
    "bold",
    "color",
)
P0_KEYS = P0_RUN_KEYS + P0_PARAGRAPH_KEYS


def children(node: Any, tag: str, ns: str = W) -> list[Any]:
    return [
        c for c in getattr(node, "childNodes", ())
        if c.nodeType == c.ELEMENT_NODE and c.namespaceURI == ns and c.localName == tag
    ]


def child(node: Any, tag: str, ns: str = W) -> Any | None:
    return next(iter(children(node, tag, ns)), None)


def attr(node: Any, key: str = "val", ns: str = W) -> str:
    if node is None:
        return ""
    if ns:
        return node.getAttributeNS(ns, key)
    return node.getAttribute(key)


def has_attr(node: Any, key: str = "val", ns: str = W) -> bool:
    if node is None:
        return False
    if ns:
        return node.hasAttributeNS(ns, key)
    return node.hasAttribute(key)


def parse_xml(raw: bytes, part_name: str = "") -> Any:
    label = f"（{part_name}）" if part_name else ""
    parser = expat.ParserCreate()
    parser.UseForeignDTD(False)

    def _reject_doctype(*_args: Any) -> None:
        raise ValueError(f"不支持带有 DTD 的 XML{label}")

    parser.StartDoctypeDeclHandler = _reject_doctype
    try:
        parser.Parse(raw, True)
    except ValueError:
        raise
    except ExpatError as exc:
        raise ValueError(f"XML 解析失败{label}: {exc}") from exc
    try:
        return minidom.parseString(raw).documentElement
    except ExpatError as exc:
        raise ValueError(f"XML 解析失败{label}: {exc}") from exc


def _parse_int(val: str) -> int | None:
    if not val:
        return None
    try:
        return int(val)
    except ValueError:
        return None


def _twips_to_cm(twips: int) -> float:
    return round(twips * 2.54 / 1440, 4)


def _twips_to_pt(twips: int) -> float:
    return round(twips / 20, 4)


def _half_points_to_pt(hp: int) -> int | float:
    return hp // 2 if hp % 2 == 0 else hp / 2


def _parse_toggle(el: Any) -> bool | None:
    if el is None:
        return None
    if not has_attr(el, "val"):
        return True
    val = attr(el, "val").strip().lower()
    if val in ("0", "false", "off", "none"):
        return False
    if val in ("1", "true", "on"):
        return True
    return None


def _normalize_color(val: str) -> str | None:
    if not val:
        return None
    if val.lower() == "auto":
        return "auto"
    return val.upper()


def _extract_p_props(ppr: Any) -> dict[str, Any]:
    props: dict[str, Any] = {}
    if ppr is None:
        return props

    jc = child(ppr, "jc")
    if jc is not None:
        val = attr(jc, "val")
        if val:
            props["alignment"] = val

    ind = child(ppr, "ind")
    if ind is not None:
        left_raw = attr(ind, "left") or attr(ind, "start")
        left_chars_raw = attr(ind, "leftChars") or attr(ind, "startChars")
        left_info: dict[str, Any] = {}
        left_twips = _parse_int(left_raw)
        if left_twips is not None:
            left_info["twips"] = left_twips
            left_info["cm"] = _twips_to_cm(left_twips)
        left_chars = _parse_int(left_chars_raw)
        if left_chars is not None:
            left_info["chars_100"] = left_chars
            left_info["chars"] = round(left_chars / 100, 4)
        if left_info:
            props["left_indent"] = left_info

        right_raw = attr(ind, "right") or attr(ind, "end")
        right_chars_raw = attr(ind, "rightChars") or attr(ind, "endChars")
        right_info: dict[str, Any] = {}
        right_twips = _parse_int(right_raw)
        if right_twips is not None:
            right_info["twips"] = right_twips
            right_info["cm"] = _twips_to_cm(right_twips)
        right_chars = _parse_int(right_chars_raw)
        if right_chars is not None:
            right_info["chars_100"] = right_chars
            right_info["chars"] = round(right_chars / 100, 4)
        if right_info:
            props["right_indent"] = right_info

        first_twips = _parse_int(attr(ind, "firstLine"))
        first_chars = _parse_int(attr(ind, "firstLineChars"))
        hang_twips = _parse_int(attr(ind, "hanging"))
        hang_chars = _parse_int(attr(ind, "hangingChars"))
        special: dict[str, Any] = {}
        if first_twips is not None or first_chars is not None:
            special["type"] = "firstLine"
            if first_twips is not None:
                special["twips"] = first_twips
                special["cm"] = _twips_to_cm(first_twips)
            if first_chars is not None:
                special["chars_100"] = first_chars
                special["chars"] = round(first_chars / 100, 4)
        elif hang_twips is not None or hang_chars is not None:
            special["type"] = "hanging"
            if hang_twips is not None:
                special["twips"] = hang_twips
                special["cm"] = _twips_to_cm(hang_twips)
            if hang_chars is not None:
                special["chars_100"] = hang_chars
                special["chars"] = round(hang_chars / 100, 4)
        if special:
            props["special_indent"] = special

    spacing = child(ppr, "spacing")
    if spacing is not None:
        line_raw = _parse_int(attr(spacing, "line"))
        line_rule = attr(spacing, "lineRule")
        if line_raw is not None or line_rule:
            ls_info: dict[str, Any] = {}
            if line_raw is not None:
                ls_info["line"] = line_raw
            if line_rule:
                ls_info["line_rule"] = line_rule
            if line_raw is not None:
                if line_rule in ("exact", "atLeast"):
                    ls_info["pt"] = _twips_to_pt(line_raw)
                else:
                    ls_info["multiple"] = round(line_raw / 240, 4)
            props["line_spacing"] = ls_info

        before_info: dict[str, Any] = {}
        before_twips = _parse_int(attr(spacing, "before"))
        if before_twips is not None:
            before_info["twips"] = before_twips
            before_info["pt"] = _twips_to_pt(before_twips)
        before_lines = _parse_int(attr(spacing, "beforeLines"))
        if before_lines is not None:
            before_info["lines_100"] = before_lines
            before_info["lines"] = round(before_lines / 100, 4)
        if has_attr(spacing, "beforeAutospacing"):
            before_info["autospacing"] = attr(spacing, "beforeAutospacing")
        if before_info:
            props["space_before"] = before_info

        after_info: dict[str, Any] = {}
        after_twips = _parse_int(attr(spacing, "after"))
        if after_twips is not None:
            after_info["twips"] = after_twips
            after_info["pt"] = _twips_to_pt(after_twips)
        after_lines = _parse_int(attr(spacing, "afterLines"))
        if after_lines is not None:
            after_info["lines_100"] = after_lines
            after_info["lines"] = round(after_lines / 100, 4)
        if has_attr(spacing, "afterAutospacing"):
            after_info["autospacing"] = attr(spacing, "afterAutospacing")
        if after_info:
            props["space_after"] = after_info

    return props


def _extract_r_props(rpr: Any) -> dict[str, Any]:
    props: dict[str, Any] = {}
    if rpr is None:
        return props

    rfonts = child(rpr, "rFonts")
    if rfonts is not None:
        zh = attr(rfonts, "eastAsia")
        if zh:
            props["font_zh"] = zh
        en = attr(rfonts, "ascii") or attr(rfonts, "hAnsi")
        if en:
            props["font_en"] = en

    sz = child(rpr, "sz")
    if sz is not None:
        hp = _parse_int(attr(sz, "val"))
        if hp is not None:
            props["size_pt"] = _half_points_to_pt(hp)

    b_el = child(rpr, "b")
    b_val = _parse_toggle(b_el)
    if b_val is not None:
        props["bold"] = b_val

    color_el = child(rpr, "color")
    if color_el is not None:
        c_val = _normalize_color(attr(color_el, "val"))
        if c_val is not None:
            props["color"] = c_val

    return props


def _extract_num_pr(ppr: Any) -> tuple[str, int] | None:
    if ppr is None:
        return None
    num_pr = child(ppr, "numPr")
    if num_pr is None:
        return None
    num_id = attr(child(num_pr, "numId"), "val")
    if not num_id:
        return None
    ilvl_raw = attr(child(num_pr, "ilvl"), "val")
    ilvl = _parse_int(ilvl_raw)
    return (num_id, 0 if ilvl is None else ilvl)


def _extract_outline_level(ppr: Any) -> int | None:
    if ppr is None:
        return None
    lvl_el = child(ppr, "outlineLvl")
    if lvl_el is None:
        return None
    return _parse_int(attr(lvl_el, "val"))


def _build_style_index(styles_el: Any) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any]]:
    if styles_el is None:
        return {}, {}, {}
    index = {
        attr(s, "styleId"): s
        for s in children(styles_el, "style")
        if attr(s, "styleId")
    }
    doc_defaults = child(styles_el, "docDefaults")
    default_ppr = _extract_p_props(child(child(doc_defaults, "pPrDefault"), "pPr"))
    default_rpr = _extract_r_props(child(child(doc_defaults, "rPrDefault"), "rPr"))
    return index, default_ppr, default_rpr


def _default_paragraph_style_id(styles_el: Any, index: dict[str, Any]) -> str:
    if styles_el is None:
        return ""
    for style_id, s in index.items():
        if attr(s, "type") == "paragraph" and attr(s, "default") in ("1", "true"):
            return style_id
    if "Normal" in index:
        return "Normal"
    return ""


def parse_style_chain(
    styles_el: Any,
    style_id: str | None,
    *,
    _index: dict[str, Any] | None = None,
    _defaults: tuple[dict[str, Any], dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """沿 basedOn 链解析样式属性（带环路检测），并在未命中项回退 docDefaults。"""
    if _index is None or _defaults is None:
        index, def_p, def_r = _build_style_index(styles_el)
    else:
        index = _index
        def_p, def_r = _defaults

    p_props: dict[str, Any] = {}
    r_props: dict[str, Any] = {}
    outline_level: int | None = None
    num_pr: tuple[str, int] | None = None
    style_name = ""
    style_type = ""
    chain: list[str] = []
    cycle_detected = False
    seen: set[str] = set()

    cur = style_id or ""
    while cur:
        if cur in seen:
            cycle_detected = True
            break
        style_node = index.get(cur)
        if style_node is None:
            break
        seen.add(cur)
        chain.append(cur)

        if len(chain) == 1:
            style_name = attr(child(style_node, "name"), "val")
            style_type = attr(style_node, "type")

        node_ppr = child(style_node, "pPr")
        for k, v in _extract_p_props(node_ppr).items():
            if k not in p_props:
                p_props[k] = v
        if outline_level is None:
            lvl = _extract_outline_level(node_ppr)
            if lvl is not None:
                outline_level = lvl
        if num_pr is None:
            np = _extract_num_pr(node_ppr)
            if np is not None:
                num_pr = np

        node_rpr = child(style_node, "rPr")
        for k, v in _extract_r_props(node_rpr).items():
            if k not in r_props:
                r_props[k] = v

        cur = attr(child(style_node, "basedOn"), "val")

    for k, v in def_p.items():
        if k not in p_props:
            p_props[k] = v
    for k, v in def_r.items():
        if k not in r_props:
            r_props[k] = v

    effective: dict[str, Any] = {}
    for k in P0_RUN_KEYS:
        effective[k] = r_props.get(k)
    for k in P0_PARAGRAPH_KEYS:
        effective[k] = p_props.get(k)

    return {
        "style_id": style_id or "",
        "style_name": style_name,
        "style_type": style_type,
        "chain": chain,
        "cycle_detected": cycle_detected,
        "outline_level": outline_level,
        "num_pr": num_pr,
        "p_props": p_props,
        "r_props": r_props,
        "effective": effective,
    }


def _parse_numbering(numbering_el: Any) -> dict[str, Any]:
    if numbering_el is None:
        return {"abstract": {}, "nums": {}}
    abstract: dict[str, dict[int, dict[str, Any]]] = {}
    for abs_el in children(numbering_el, "abstractNum"):
        abs_id = attr(abs_el, "abstractNumId")
        if not abs_id:
            continue
        levels: dict[int, dict[str, Any]] = {}
        for lvl_el in children(abs_el, "lvl"):
            ilvl = _parse_int(attr(lvl_el, "ilvl"))
            if ilvl is None:
                continue
            levels[ilvl] = {
                "num_fmt": attr(child(lvl_el, "numFmt"), "val") or None,
                "lvl_text": attr(child(lvl_el, "lvlText"), "val") or None,
                "start": _parse_int(attr(child(lvl_el, "start"), "val")),
            }
        abstract[abs_id] = levels

    nums: dict[str, dict[str, Any]] = {}
    for num_el in children(numbering_el, "num"):
        num_id = attr(num_el, "numId")
        if not num_id:
            continue
        abs_id = attr(child(num_el, "abstractNumId"), "val") or None
        overrides: dict[int, dict[str, Any]] = {}
        for ov in children(num_el, "lvlOverride"):
            ilvl = _parse_int(attr(ov, "ilvl"))
            lvl_el = child(ov, "lvl")
            if ilvl is not None and lvl_el is not None:
                overrides[ilvl] = {
                    "num_fmt": attr(child(lvl_el, "numFmt"), "val") or None,
                    "lvl_text": attr(child(lvl_el, "lvlText"), "val") or None,
                    "start": _parse_int(attr(lvl_el, "start"), "val"),
                }
        nums[num_id] = {"abstract_num_id": abs_id, "overrides": overrides}

    return {"abstract": abstract, "nums": nums}


def _resolve_num_info(num_pr: tuple[str, int] | None, numbering_data: dict[str, Any]) -> dict[str, Any] | None:
    if num_pr is None:
        return None
    num_id, ilvl = num_pr
    num_entry = numbering_data["nums"].get(num_id)
    if num_entry is None:
        return {
            "num_id": num_id,
            "ilvl": ilvl,
            "abstract_num_id": None,
            "num_fmt": None,
            "lvl_text": None,
            "start": None,
        }
    abs_id = num_entry["abstract_num_id"]
    lvl_info = num_entry["overrides"].get(ilvl)
    if lvl_info is None and abs_id is not None:
        lvl_info = numbering_data["abstract"].get(abs_id, {}).get(ilvl)
    return {
        "num_id": num_id,
        "ilvl": ilvl,
        "abstract_num_id": abs_id,
        "num_fmt": lvl_info["num_fmt"] if lvl_info else None,
        "lvl_text": lvl_info["lvl_text"] if lvl_info else None,
        "start": lvl_info["start"] if lvl_info else None,
    }


def _internal_target(source: str, rel: Any) -> str:
    """只返回包内 ZIP 键。先去掉包根斜线，避免 normpath 吞掉越界的 ..。"""
    if attr(rel, "TargetMode", "") not in ("", "Internal"):
        return ""
    target = unquote(attr(rel, "Target", ""))
    if (not target or target.startswith("//") or target.endswith("/")
            or any(c in "\\:?#" or ord(c) < 32 for c in target)):
        return ""
    base = "" if target.startswith("/") else posixpath.dirname(source)
    name = posixpath.normpath(posixpath.join(base, target.removeprefix("/")))
    return "" if name in (".", "..") or name.startswith("../") else name


def _parse_rels(rels_el: Any, source: str = MAIN) -> dict[str, tuple[str, str]]:
    mapping = {}
    for rel in children(rels_el, "Relationship", ns=REL_NS):
        rid = attr(rel, "Id", ns="")
        if not rid:
            continue
        rel_type = attr(rel, "Type", "")
        kind = rel_type.removeprefix(R_NS + "/") if rel_type.startswith(R_NS + "/") else ""
        if rid in mapping:
            raise ValueError(f"部件 {source} 的关系编号重复：{rid}")
        mapping[rid] = (kind, _internal_target(source, rel))
    return mapping


def _related_part(rels: dict[str, tuple[str, str]], kind: str, fallback: str = "") -> str:
    """仅缺少该类关系时兼容旧包；不能将失效或不唯一的关系回退到默认路径。"""
    targets = [name for rel_type, name in rels.values() if rel_type == kind]
    if not targets:
        return fallback
    return targets[0] if len(targets) == 1 else ""


def _parse_sect_pr(sect_el: Any, index: int) -> dict[str, Any]:
    type_el = child(sect_el, "type")
    sect_type = attr(type_el, "val") if type_el is not None else ""

    pg_sz = child(sect_el, "pgSz")
    page_size: dict[str, Any] = {}
    if pg_sz is not None:
        w_t = _parse_int(attr(pg_sz, "w"))
        h_t = _parse_int(attr(pg_sz, "h"))
        if w_t is not None:
            page_size["w_twips"] = w_t
            page_size["w_cm"] = _twips_to_cm(w_t)
        if h_t is not None:
            page_size["h_twips"] = h_t
            page_size["h_cm"] = _twips_to_cm(h_t)
        orient = attr(pg_sz, "orient")
        if orient:
            page_size["orient"] = orient

    pg_mar = child(sect_el, "pgMar")
    margins: dict[str, Any] = {}
    if pg_mar is not None:
        for side in ("top", "bottom", "left", "right", "header", "footer", "gutter"):
            t_val = _parse_int(attr(pg_mar, side))
            if t_val is not None:
                margins[side] = {"twips": t_val, "cm": _twips_to_cm(t_val)}

    def refs(kind):
        return [{"type": attr(ref, "type") or "default", "r_id": attr(ref, "id", R_NS)}
                for ref in children(sect_el, kind + "Reference")]

    return {
        "index": index,
        "type": sect_type,
        "page_size": page_size,
        "margins": margins,
        "title_page": bool(_parse_toggle(child(sect_el, "titlePg"))),
        "header_refs": refs("header"),
        "footer_refs": refs("footer"),
    }


def _section_parts(sections, rels, even_and_odd, warnings):
    """继承的是分类型的定义，不是上一节的启用状态。仅汇总实际启用的引用。"""
    parts = {}
    for kind in ("header", "footer"):
        definitions = {}
        for section in sections:
            index = section["index"]
            enabled = {"default": True, "first": section["title_page"], "even": even_and_odd}
            key = kind + "_refs"
            for ref in section[key]:
                variant, rid = ref["type"], ref["r_id"]
                rel_type, name = rels.get(rid, ("", ""))
                if rel_type != kind or not name or variant not in enabled:
                    warnings.append({"code": "lost_part", "reason": f"{kind} 关系无效或目标不安全",
                                     "location": {"part": MAIN, "section": index, **ref}})
                    name = ""
                definitions[variant] = {**ref, "part": name, "source_section": index}
            section[key] = []
            for variant, definition in definitions.items():
                ref = {**definition, "section": index, "inherited": definition["source_section"] != index,
                       "applicable": enabled.get(variant, False)}
                section[key].append(ref)
                if ref["part"] and ref["applicable"]:
                    parts.setdefault((kind, ref["part"]), []).append(ref)
    return parts


def _supports_choice(choice: Any) -> bool:
    prefixes = choice.getAttribute("Requires").split()
    for prefix in prefixes:
        scope = choice
        name = f"xmlns:{prefix}"
        while scope.nodeType == scope.ELEMENT_NODE and not scope.hasAttribute(name):
            scope = scope.parentNode
        if scope.nodeType != scope.ELEMENT_NODE or scope.getAttribute(name) not in CHOICE_NAMESPACES:
            return False
    return bool(prefixes)


def _iter_effective_children(node: Any, *, include_unhandled=False) -> list[Any]:
    """只展开首个完全支持的兼容分支，否则展开 Fallback。"""
    out: list[Any] = []
    for c in getattr(node, "childNodes", ()):
        if c.nodeType != c.ELEMENT_NODE:
            continue
        if c.namespaceURI == MC_NS and c.localName == "AlternateContent":
            chosen = next((choice for choice in children(c, "Choice", MC_NS)
                           if _supports_choice(choice)), child(c, "Fallback", MC_NS))
            if chosen is not None:
                out.extend(_iter_effective_children(chosen, include_unhandled=include_unhandled))
            elif include_unhandled:
                out.append(c)
            continue
        out.append(c)
    return out


def _drawing_objects(node: Any, geometry: dict[str, Any] | None = None) -> Iterator[tuple[Any, dict[str, Any]]]:
    """在文本框边界停止；框内的图片由框内段落分派。"""
    geometry = geometry or {}
    for c in _iter_effective_children(node):
        ns, tag = c.namespaceURI, c.localName
        if ns == W and tag in ("del", "moveFrom", "sdtPr", "pPr", "rPr"):
            continue
        if ns == W and tag == "txbxContent":
            yield c, geometry
        elif ns == WP_NS and tag in ("anchor", "inline"):
            extent = child(c, "extent", WP_NS)
            size = {key: _parse_int(attr(extent, key, "")) for key in ("cx", "cy")}
            yield from _drawing_objects(c, {"anchor": tag, **size})
        elif ns == VML_NS and tag == "shape":
            style = dict(pair.split(":", 1) for pair in c.getAttribute("style").split(";") if ":" in pair)
            yield from _drawing_objects(c, {"anchor": style.get("position"),
                                             "width": style.get("width"), "height": style.get("height")})
        elif (ns, tag) in ((A_NS, "blip"), (VML_NS, "imagedata")):
            rid = attr(c, "embed", R_NS) or attr(c, "link", R_NS) or attr(c, "id", R_NS)
            yield c, {**geometry, "r_id": rid}
        else:
            yield from _drawing_objects(c, geometry)


def _find_txbx_contents(node: Any) -> list[Any]:
    return [el for el, _ in _drawing_objects(node) if el.localName == "txbxContent"]


def _locked(sdt: Any) -> bool:
    lock = child(child(sdt, "sdtPr"), "lock")
    return lock is not None and attr(lock) != "unlocked"


def _walk_paragraph_nodes(
    node: Any,
    *,
    texts: list[str],
    runs: list[Any],
    field_codes: list[str],
    comment_ids: list[str],
    active_comments: list[str],
    ended_comments: list[str],
    flags: dict[str, Any],
    drawings: list[tuple[Any, dict[str, Any]]],
) -> None:
    for c in _iter_effective_children(node):
        if c.namespaceURI != W:
            flags["has_unknown"] = True
        if c.namespaceURI == W:
            local = c.localName
            if local == "txbxContent":
                flags["has_textbox"] = True
                drawings.append((c, {}))
                continue
            if local in ("pPr", "rPr"):
                if child(c, "sectPr") is not None:
                    flags["has_sect_pr"] = True
                if child(c, local + "Change") is not None:
                    flags["has_revision"] = True
                if local == "pPr" and any(child(child(c, "rPr"), key) is not None
                                          for key in ("ins", "del", "moveFrom", "moveTo", "rPrChange")):
                    flags["has_revision"] = True
                continue
            if local == "sdt":
                if _locked(c):
                    flags["has_lock"] = True
                c = child(c, "sdtContent")
                if c is None:
                    continue
            if local == "r":
                runs.append(c)
            if local == "t":
                if c.firstChild and getattr(c.firstChild, "data", None):
                    texts.append(c.firstChild.data)
                continue
            if local == "br":
                flags["has_break"] = True
                if attr(c, "type") == "page":
                    flags["has_page_break"] = True
                continue
            if local == "lastRenderedPageBreak":
                flags["has_last_rendered_page_break"] = True
                continue
            if local in ("drawing", "pict"):
                flags[f"has_{local}"] = True
                objects = list(_drawing_objects(c))
                if not objects and _iter_effective_children(c):
                    flags["has_unknown"] = True
                for element, info in objects:
                    if element.localName == "txbxContent":
                        flags["has_textbox"] = True
                    drawings.append((element, info))
                continue
            if local == "object":
                flags["has_object"] = True
                continue
            if local in ("fldChar", "fldSimple"):
                flags["has_field"] = True
                if local == "fldSimple":
                    instr = attr(c, "instr")
                    if instr.strip():
                        field_codes.append(instr.strip())
                else:
                    continue
            if local == "instrText":
                flags["has_field"] = True
                if c.firstChild and getattr(c.firstChild, "data", None):
                    code = c.firstChild.data.strip()
                    if code:
                        field_codes.append(code)
                continue
            if local in ("bookmarkStart", "bookmarkEnd"):
                flags["has_bookmark"] = True
                continue
            if local == "commentRangeStart":
                flags["has_comment_range"] = True
                cid = attr(c, "id")
                if cid:
                    if cid not in active_comments:
                        active_comments.append(cid)
                    if cid not in comment_ids:
                        comment_ids.append(cid)
                continue
            if local == "commentRangeEnd":
                flags["has_comment_range"] = True
                cid = attr(c, "id")
                if cid:
                    if cid not in comment_ids:
                        comment_ids.append(cid)
                    if cid not in ended_comments:
                        ended_comments.append(cid)
                continue
            if local == "commentReference":
                cid = attr(c, "id")
                if cid and cid not in comment_ids:
                    comment_ids.append(cid)
                continue
            if local in ("footnoteReference", "endnoteReference"):
                note_id = local.removesuffix("Reference") + ":" + attr(c, "id")
                ids = flags.setdefault("note_ids", [])
                if note_id not in ids:
                    ids.append(note_id)
                continue
            if local == "hyperlink":
                flags["has_hyperlink"] = True
            if local in ("ins", "del", "moveFrom", "moveTo", "delText", "delInstrText"):
                flags["has_revision"] = True
                if local not in ("ins", "moveTo"):
                    continue
            elif local not in ("r", "sdt", "sdtContent", "smartTag", "customXml", "hyperlink",
                               "fldSimple", "proofErr", "tab", "cr", "sym", "noBreakHyphen",
                               "softHyphen", "footnoteRef",
                               "endnoteRef", "annotationRef", "ptab", "fldData", "permStart", "permEnd",
                               "smartTagPr", "customXmlPr", "moveFromRangeStart", "moveFromRangeEnd",
                               "moveToRangeStart", "moveToRangeEnd"):
                flags["has_unknown"] = True
                if local in ("p", "tbl"):
                    continue
        _walk_paragraph_nodes(
            c,
            texts=texts,
            runs=runs,
            field_codes=field_codes,
            comment_ids=comment_ids,
            active_comments=active_comments,
            ended_comments=ended_comments,
            flags=flags,
            drawings=drawings,
        )


def _comparable(val: Any) -> Any:
    if isinstance(val, dict):
        return tuple(sorted(val.items()))
    return val


def _paragraph_content(p: Any, active_comments: list[str]) -> dict[str, Any]:
    texts: list[str] = []
    runs: list[Any] = []
    drawings: list[tuple[Any, dict[str, Any]]] = []
    field_codes: list[str] = []
    comment_ids = list(active_comments)
    ended_comments: list[str] = []
    flags: dict[str, Any] = {
        "is_blank": False,
        "has_sect_pr": False,
        "has_page_break": False,
        "has_last_rendered_page_break": False,
        "has_break": False,
        "has_drawing": False,
        "has_pict": False,
        "has_object": False,
        "has_field": False,
        "has_bookmark": False,
        "has_comment_range": False,
        "has_textbox": False,
        "has_hyperlink": False,
        "has_revision": False,
        "field_codes": field_codes,
    }

    _walk_paragraph_nodes(
        p,
        texts=texts,
        runs=runs,
        field_codes=field_codes,
        comment_ids=comment_ids,
        active_comments=active_comments,
        ended_comments=ended_comments,
        flags=flags,
        drawings=drawings,
    )
    for cid in ended_comments:
        if cid in active_comments:
            active_comments.remove(cid)

    text = "".join(texts)
    flags["is_blank"] = not text.strip()
    return {"text": text, "runs": runs, "flags": flags, "comment_ids": comment_ids, "drawings": drawings}


def _theme_values(root: Any, language: str) -> dict[str, str]:
    elements = child(root, "themeElements", A_NS)
    fonts = child(elements, "fontScheme", A_NS)
    values = {}
    for family in ("major", "minor"):
        font = child(fonts, family + "Font", A_NS)
        latin = attr(child(font, "latin", A_NS), "typeface", "")
        east = attr(child(font, "ea", A_NS), "typeface", "")
        if not east:
            script = {"zh-cn": "Hans", "zh-sg": "Hans", "zh-tw": "Hant", "zh-hk": "Hant",
                      "ja-jp": "Jpan", "ko-kr": "Hang"}.get(language.lower())
            east = next((attr(f, "typeface", "") for f in children(font, "font", A_NS)
                         if attr(f, "script", "") == script), "")
        if latin:
            values[family + "Ascii"] = values[family + "HAnsi"] = latin
        if east:
            values[family + "EastAsia"] = east
    colors = child(elements, "clrScheme", A_NS)
    for entry in _iter_effective_children(colors):
        rgb = attr(child(entry, "srgbClr", A_NS), "val", "")
        rgb = rgb or attr(child(entry, "sysClr", A_NS), "lastClr", "")
        if rgb:
            values[entry.localName] = rgb.upper()
    return values


def _raw_props(properties: Any) -> dict[str, dict[str, str]]:
    return {el.localName: {a.localName: a.value for a in el.attributes.values()}
            for el in _iter_effective_children(properties) if el.namespaceURI == W}


def _run_layer(rpr, origin, theme):
    values = _extract_r_props(rpr)
    sources = {k: {"origin": origin} for k in values}
    fonts, color = child(rpr, "rFonts"), child(rpr, "color")
    refs = {"font_en": attr(fonts, "asciiTheme") or attr(fonts, "hAnsiTheme"),
            "font_zh": attr(fonts, "eastAsiaTheme"), "color": attr(color, "themeColor")}
    for key, ref in refs.items():
        if not ref:
            continue
        source = sources[key] = {"origin": origin, "theme": ref}
        name = {"dark1": "dk1", "dark2": "dk2", "light1": "lt1", "light2": "lt2",
                "hyperlink": "hlink", "followedHyperlink": "folHlink"}.get(ref, ref)
        value = theme.get(name)
        if key == "color" and (attr(color, "themeTint") or attr(color, "themeShade")):
            # 变体不能直接使用基色，保留文档给出的回退色。
            value = None
        if value is None:
            source["unresolved"] = ref
            value = values.get(key)
        values[key] = value
    return values, sources


def _style_runs(ctx, chain, *, defaults):
    cache = ctx.setdefault("run_cache", {})
    key = (defaults, tuple(chain))
    if key not in cache:
        layers = [(ctx["default_rpr"], "docDefaults")] if defaults else []
        layers.extend((child(ctx["index"][sid], "rPr"), "style:" + sid) for sid in reversed(chain))
        props, sources = {}, {}
        for rpr, origin in layers:
            v, s = _run_layer(rpr, origin, ctx["theme"])
            props.update(v)
            sources.update(s)
        cache[key] = props, sources
    return cache[key]


def _revision_details(node):
    for el in _iter_effective_children(node):
        if el.namespaceURI != W or el.localName in ("txbxContent", "drawing", "pict"):
            continue
        if el.localName in ("ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange"):
            text = "".join(t.data for part in el.getElementsByTagNameNS(W, "*")
                           if part.localName in ("t", "delText") for t in part.childNodes
                           if t.nodeType == t.TEXT_NODE)
            yield {"type": el.localName, "id": attr(el, "id"), "text": text,
                   "previous": _raw_props(child(el, el.localName.removesuffix("Change")))}
        else:
            yield from _revision_details(el)


def _parse_paragraph(
    p: Any,
    node_id: str,
    location: dict[str, Any],
    *,
    style_ctx: dict[str, Any],
    content: dict[str, Any] | None = None,
) -> dict[str, Any]:
    styles_index = style_ctx["index"]
    defaults = style_ctx["defaults"]
    default_style_id = style_ctx["default_style_id"]
    numbering_data = style_ctx["numbering"]
    if content is None:
        content = _paragraph_content(p, [])
    text, runs, flags = content["text"], content["runs"], content["flags"]
    comment_ids = content["comment_ids"]

    ppr = child(p, "pPr")
    raw_style_id = attr(child(ppr, "pStyle"), "val")
    resolved_style_id = raw_style_id or default_style_id
    chain_info = parse_style_chain(
        None,
        resolved_style_id,
        _index=styles_index,
        _defaults=defaults,
    )

    direct_p = _extract_p_props(ppr)
    direct_keys: set[str] = set(direct_p.keys())

    effective: dict[str, Any] = dict(chain_info["effective"])
    for k, v in direct_p.items():
        effective[k] = v

    base_r_props, base_sources = _style_runs(style_ctx, chain_info["chain"], defaults=True)
    effective.update(base_r_props)
    details = []

    text_runs = [r for r in runs if child(r, "t") is not None]
    if text_runs:
        collected: dict[str, list[Any]] = {k: [] for k in P0_RUN_KEYS}
        for r in text_runs:
            rpr = child(r, "rPr")
            r_props = dict(base_r_props)
            sources = dict(base_sources)
            r_style_id = attr(child(rpr, "rStyle"), "val")
            if r_style_id:
                rc = parse_style_chain(
                    None,
                    r_style_id,
                    _index=styles_index,
                    _defaults=({}, {}),
                )
                style_values, style_sources = _style_runs(style_ctx, rc["chain"], defaults=False)
                r_props.update(style_values)
                sources.update(style_sources)
            r_direct, direct_sources = _run_layer(rpr, "direct", style_ctx["theme"])
            direct_keys.update(r_direct.keys())
            r_props.update(r_direct)
            sources.update(direct_sources)
            run_text = "".join(t.data for el in children(r, "t") for t in el.childNodes
                               if t.nodeType == t.TEXT_NODE)
            details.append({"text": run_text, "raw": _raw_props(rpr), "effective": r_props,
                            "direct_keys": sorted(r_direct), "sources": sources})
            for k in P0_RUN_KEYS:
                collected[k].append(r_props.get(k))

        for k in P0_RUN_KEYS:
            vals = collected[k]
            unique_non_none = {_comparable(v): v for v in vals if v is not None}
            has_none = any(v is None for v in vals)
            if not unique_non_none:
                effective[k] = None
            elif len(unique_non_none) == 1 and not has_none:
                effective[k] = next(iter(unique_non_none.values()))
            else:
                effective[k] = "mixed"
    else:
        p_rpr_direct, _ = _run_layer(child(ppr, "rPr"), "direct", style_ctx["theme"])
        for k, v in p_rpr_direct.items():
            direct_keys.add(k)
            effective[k] = v

    outline_level = _extract_outline_level(ppr)
    if outline_level is None:
        outline_level = chain_info["outline_level"]
    num_pr = _extract_num_pr(ppr)
    if num_pr is None:
        num_pr = chain_info["num_pr"]
    num_info = _resolve_num_info(num_pr, numbering_data)

    loc = dict(location)
    if comment_ids:
        loc["comment_ids"] = comment_ids

    return {
        "id": node_id,
        "text": text,
        "runs": details,
        "raw": _raw_props(ppr),
        "revisions": list(_revision_details(p)) if flags["has_revision"] else [],
        "location": loc,
        "style": {
            "chain": chain_info["chain"],
            "cycle_detected": chain_info["cycle_detected"],
            "style_id": resolved_style_id,
            "style_name": chain_info["style_name"],
            "outline_level": outline_level,
            "num_info": num_info,
        },
        "effective": effective,
        "direct_keys": sorted(direct_keys),
        "flags": flags,
    }


def _flow_children(node: Any, protection: str) -> Iterator[tuple[Any, str]]:
    """只穿过已知的透明包装；未知块不能当作普通正文重新编号。"""
    for el in _iter_effective_children(node):
        if el.namespaceURI != W:
            continue
        tag = el.localName
        if tag == "sdt":
            reason = protection or ("locked" if _locked(el) else "")
            yield from _flow_children(child(el, "sdtContent"), reason)
        elif tag in ("ins", "moveTo"):
            yield from _flow_children(el, protection or "revision")
        elif tag in ("sdtContent", "customXml", "smartTag"):
            yield from _flow_children(el, protection)
        elif tag in ("p", "tbl", "tr", "tc", "sectPr", "commentRangeStart", "commentRangeEnd"):
            yield el, protection


def _cell_grid_span(tc: Any) -> int:
    tcpr = child(tc, "tcPr")
    span_el = child(tcpr, "gridSpan")
    span = _parse_int(attr(span_el, "val"))
    return span if span is not None and span >= 1 else 1


def _table_grid(tbl: Any, protection: str) -> tuple[int, int, list[tuple[Any, str, dict[str, Any]]]]:
    """先核对相邻行相同列区间的纵向合并，不在这里读取单元格内容。"""
    cells = []
    rows = cols = 0
    previous = {}
    for tr, row_reason in _flow_children(tbl, protection):
        if tr.localName != "tr":
            continue
        props = child(tr, "trPr")
        if child(props, "del") is not None:
            continue
        if child(props, "ins") is not None or child(props, "trPrChange") is not None:
            row_reason = row_reason or "revision"
        rows += 1
        col = 1 + max(0, _parse_int(attr(child(props, "gridBefore"))) or 0)
        is_header = _parse_toggle(child(props, "tblHeader"))
        current = {}
        for tc, reason in _flow_children(tr, row_reason):
            if tc.localName != "tc":
                continue
            tcpr = child(tc, "tcPr")
            if child(tcpr, "cellDel") is not None:
                continue
            if any(child(tcpr, key) is not None for key in ("cellIns", "cellMerge", "tcPrChange")):
                reason = reason or "revision"
            span = _cell_grid_span(tc)
            merge = child(tcpr, "vMerge")
            value = (attr(merge) or "continue") if merge is not None else None
            loc = {"row": rows, "col": col, "grid_span": span, "row_span": 1,
                   "v_merge": value, "is_header": rows == 1 if is_header is None else is_header}
            key = (col, span)
            if value == "restart":
                current[key] = loc
            elif value == "continue" and key in previous:
                current[key] = previous[key]
                current[key]["row_span"] += 1
                loc["merge_start_row"] = current[key]["row"]
            elif merge is not None:
                reason = reason or "unknown_merge"
            cells.append((tc, reason, loc))
            col += span
        previous = current
        cols = max(cols, col - 1 + max(0, _parse_int(attr(child(props, "gridAfter"))) or 0))
    return rows, cols, cells


def iter_document_nodes(root: Any) -> Iterator[dict[str, Any]]:
    """按存储顺序返回原始 DOM 元素及稳定位置。仅 writable 的 paragraph 可供后续写回筛选。"""
    body = child(root, "body") if root.localName == "document" else root
    if body is None:
        raise ValueError("主文档缺少 w:body 节点")
    section = 1
    table_id = textbox_id = image_id = order = 0

    def record(kind, nid, element, location, reason, **extra):
        nonlocal order
        order += 1
        loc = {**location, "part": MAIN, "section": section, "order": order}
        return {"id": nid, "type": kind, "element": element, "location": loc,
                "writable": kind == "paragraph" and not reason, "protection": reason, **extra}

    def walk(parent, prefix, location, protection, comments):
        nonlocal section, table_id, textbox_id, image_id
        pi = 0
        for el, reason in _flow_children(parent, protection):
            tag = el.localName
            if tag in ("commentRangeStart", "commentRangeEnd"):
                cid = attr(el, "id")
                if tag == "commentRangeStart" and cid and cid not in comments:
                    comments.append(cid)
                elif tag == "commentRangeEnd" and cid in comments:
                    comments.remove(cid)
                continue
            if tag == "tbl":
                table_id += 1
                ti = table_id
                if child(child(el, "tblPr"), "tblPrChange") is not None:
                    reason = reason or "revision"
                rows, cols, cells = _table_grid(el, reason)
                table = {"table_id": ti, "rows": rows, "cols": cols}
                if "table_id" in location:
                    table["parent_table_id"] = location["table_id"]
                yield record("table", f"t:{ti}", el, location, reason, **table)
                for tc, cell_reason, cell in cells:
                    cell_prefix = f"t:{ti}/r:{cell['row']}/c:{cell['col']}/"
                    loc = {"container": "table", "table_id": ti, **cell}
                    if "parent_table_id" in table:
                        loc["parent_table_id"] = table["parent_table_id"]
                    yield from walk(tc, cell_prefix, loc, cell_reason, comments)
                continue
            if tag == "p":
                pi += 1
                nid = f"{prefix}p:{pi}"
                content = _paragraph_content(el, comments)
                flags = content["flags"]
                if reason == "revision":
                    flags["has_revision"] = True
                for flag, cause in (("has_lock", "locked"), ("has_revision", "revision"),
                                    ("has_unknown", "unknown"), ("has_object", "object")):
                    if flags.get(flag):
                        reason = reason or cause
                loc = dict(location)
                if content["comment_ids"]:
                    loc["comment_ids"] = content["comment_ids"]
                if "note_ids" in flags:
                    loc["note_ids"] = flags.pop("note_ids")
                    reason = reason or "note_reference"
                yield record("paragraph", nid, el, loc, reason, content=content)
                for drawing, info in content["drawings"]:
                    host = {**loc, "host_id": nid}
                    host.pop("note_ids", None)
                    host.pop("comment_ids", None)
                    if drawing.localName == "txbxContent":
                        textbox_id += 1
                        bid = f"tbx:{textbox_id}"
                        host.update(container="textbox", textbox_id=textbox_id)
                        yield record("textbox", bid, drawing, host, reason, **info)
                        yield from walk(drawing, bid + "/", host, reason, [])
                    else:
                        image_id += 1
                        yield record("image", f"img:{image_id}", drawing, host, reason, **info)
                sect = child(child(el, "pPr"), "sectPr")
            elif tag == "sectPr":
                sect = el
            else:
                continue
            if main and parent is body and sect is not None:
                yield record("section", f"sect:{section}", sect, location, reason)
                section += 1

    main = body.namespaceURI == W and body.localName == "body"
    yield from walk(body, "", {"container": "body"}, "" if main else "non_main", [])


def _apply_truncation(blocks: list[dict[str, Any]], mode: str) -> None:
    for block in blocks:
        full_text = block["text"]
        total_chars = len(full_text)
        if mode == "report" and total_chars > REPORT_TEXT_LIMIT:
            block["text"] = full_text[:REPORT_TEXT_LIMIT]
            block["truncated"] = True
            block["total_chars"] = total_chars
        else:
            block["truncated"] = False
            block["total_chars"] = total_chars


def _validate_zip_and_header(raw: bytes) -> None:
    if raw.startswith(OLE_MAGIC_PREFIX):
        raise ValueError("不支持加密或旧版复合文档（OLE/CFB）格式")


def _audit_story(root, emitted, origin, warnings):
    """独立走查可见 XML，按元素身份核对，不借用块分派器的包装白名单。"""
    main = origin is None
    source = origin or {"part": MAIN}
    has_body = bool(emitted)
    revised = False

    def visit(parent, host=None, in_graphic=False):
        nonlocal revised
        for index, el in enumerate(_iter_effective_children(parent, include_unhandled=True), 1):
            tag = el.localName if el.namespaceURI == W else None
            if tag in ("ins", "moveTo", "del", "moveFrom"):
                revised = True
            if tag in ("del", "moveFrom", "pPr", "rPr", "sdtPr", "sdtEndPr", "sectPr",
                       "tblPr", "tblGrid", "tcPr", "trPr", "tblPrEx", "customXmlPr", "smartTagPr"):
                continue
            if ((tag == "tr" and child(child(el, "trPr"), "del") is not None) or
                    (tag == "tc" and child(child(el, "tcPr"), "cellDel") is not None)):
                revised = True
                continue
            location = {**source, "element": el.tagName, "index": index}
            if host:
                location["id"] = host
            if tag in ("p", "tbl") and el not in emitted:
                code = "lost_body" if main and not has_body else "lost_block"
                warnings.append({"code": code, "location": location,
                                 "reason": "可见段落或表格未被读取，可能位于不支持的包装内"})
                continue
            if el.namespaceURI == MC_NS and el.localName == "AlternateContent":
                warnings.append({"code": "unsupported_branch", "location": location,
                                 "reason": "没有可读取的兼容分支"})
                continue
            if tag == "p":
                block = emitted[el]
                flags = block["flags"]
                if flags["has_revision"]:
                    revised = True
                if flags["has_object"] or flags.get("has_unknown"):
                    warnings.append({"code": "unsupported_object" if flags["has_object"] else "unknown_content",
                                     "location": {**location, "id": block["id"]},
                                     "reason": "段落含无法完整解读的嵌入对象或未知内容"})
                visit(el, block["id"])
                continue
            if not host and not in_graphic and tag not in (
                    "tbl", "tr", "tc", "sdt", "sdtContent", "ins", "moveTo", "customXml", "smartTag",
                    "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "proofErr",
                    "permStart", "permEnd", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart",
                    "moveToRangeEnd"):
                warnings.append({"code": "unknown_content", "location": location,
                                 "reason": "无法确认此结构的内容是否已完整读取"})
            visit(el, host, in_graphic or tag in ("drawing", "pict", "object"))

    visit(child(root, "body") if main else root)
    if revised or any(b.get("protection") == "revision" for b in emitted.values()):
        warnings.append({"code": "revision", "location": source,
                         "reason": "文档含修订，按修订后内容展示，未修改原件"})


def _audit_images(images, rels, load, package, warnings):
    by_part = {MAIN: rels}
    for image in images:
        part, rid = image["location"]["part"], image["r_id"]
        if part not in by_part:
            folder, filename = posixpath.split(part)
            name = posixpath.join(folder, "_rels", filename + ".rels")
            by_part[part] = _parse_rels(load(name, "Relationships", REL_NS), part)
        kind, target = by_part[part].get(rid, ("", ""))
        if kind != "image" or target not in package.NameToInfo or not package.getinfo(target).file_size:
            warnings.append({"code": "lost_image", "reason": "图片关系无效、目标不安全或包内图片缺失",
                             "location": {"part": part, "id": image["host_id"], "r_id": rid,
                                          "image_id": image["id"]}})


def _reading_status(blocks, warnings):
    by_id = {b["id"]: b for b in blocks}
    status = "success"
    for warning in warnings:
        code = warning["code"]
        if code == "revision":
            continue
        if code == "lost_body":
            status = "failed"
        elif status == "success":
            status = "partial"
        block = by_id.get(warning["location"].get("id"))
        if block is not None:
            block.update(writable=False, protection=block["protection"] or code)
    return status


def read_docx(path: str | Path, mode: str = "report") -> dict[str, Any]:
    """只读解析 DOCX 并返回含 blocks、tables、comments、sections、meta 的字典。"""
    if mode not in ("report", "spec"):
        raise ValueError(f"不支持的解析模式：{mode!r}，仅支持 'report' 或 'spec'")

    file_path = Path(path)
    raw = file_path.read_bytes()
    sha256 = hashlib.sha256(raw).hexdigest()
    _validate_zip_and_header(raw)

    parsed_parts: list[str] = []
    with ZipFile(io.BytesIO(raw), "r") as zf:
        names = zf.namelist()
        if len(set(names)) != len(names):
            raise ValueError("不处理重复部件的文档")
        if any(n.replace("\\", "/").lower().startswith("_xmlsignatures/") for n in names):
            raise ValueError("不处理已签名的文档（含 _xmlsignatures/）")
        if any(posixpath.basename(n).lower() in ENCRYPTED_ENTRY_NAMES for n in names):
            raise ValueError("不支持加密的 DOCX 文档")

        if MAIN not in names:
            raise ValueError(f"缺少主文档部件 {MAIN}")
        doc_el = parse_xml(zf.read(MAIN), MAIN)
        parsed_parts.append(MAIN)

        if (
            doc_el.getAttribute("xmlns:w") != W
            or doc_el.namespaceURI != W
            or doc_el.localName != "document"
        ):
            raise ValueError("本版仅支持使用标准 w 命名空间前缀的常规 Word 文档")

        roots = {MAIN: doc_el}

        def load(name, tag, ns=W):
            if not name or name not in zf.NameToInfo:
                return None
            if name not in roots:
                roots[name] = parse_xml(zf.read(name), name)
                parsed_parts.append(name)
            root = roots[name]
            return root if (root.namespaceURI, root.localName) == (ns, tag) else None

        warnings = []
        rels = _parse_rels(load(DOC_RELS, "Relationships", REL_NS))
        styles_el = load(STYLES, "styles")
        styles_index, def_p, def_r = _build_style_index(styles_el)
        style_ctx = {
            "index": styles_index,
            "defaults": (def_p, def_r),
            "default_style_id": _default_paragraph_style_id(styles_el, styles_index),
            "numbering": _parse_numbering(load(NUMBERING, "numbering")),
            "theme_root": load(_related_part(rels, "theme"), "theme", A_NS),
        }
        settings_part = _related_part(rels, "settings", "word/settings.xml")
        settings = load(settings_part, "settings")
        style_ctx["default_rpr"] = child(child(child(styles_el, "docDefaults"), "rPrDefault"), "rPr")
        language = attr(child(settings, "themeFontLang"), "eastAsia")
        style_ctx["theme"] = _theme_values(style_ctx["theme_root"], language)
        story = _parse_story(doc_el, style_ctx, warnings)
        if settings is None and any(kind == "settings" for kind, _ in rels.values()):
            warnings.append({"code": "lost_part", "location": {"part": MAIN, "type": "settings"},
                             "reason": "无法读取奇偶页设置"})
        even = bool(_parse_toggle(child(settings, "evenAndOddHeaders")))
        parts = _section_parts(story["sections"], rels, even, warnings)
        scopes = set()
        for (kind, name), refs in parts.items():
            tag = "hdr" if kind == "header" else "ftr"
            root = load(name, tag)
            if root is None:
                warnings.append({"code": "lost_part", "location": refs[0],
                                 "reason": f"{kind} 部件缺失或根节点不匹配"})
                continue
            section, variant = refs[0]["section"], refs[0]["type"]
            scope = f"{tag}:{section}/"
            # 保留旧版首个部件的编号；同节不同部件的内表、文本框也必须区分。
            if scope in scopes:
                scope += variant + "/"
            scopes.add(scope)
            origin = {"part": name, "section": section, "story": kind,
                      kind + "_type": variant, "references": refs}
            extra = _parse_story(root, style_ctx, warnings, scope, origin)
            for key in ("blocks", "tables", "images", "textboxes"):
                story[key].extend(extra[key])

        notes, comments = _read_annotations(story["blocks"], rels, load, style_ctx, warnings, mode)
        images = (image for part in (story, *notes, *comments) for image in part["images"])
        _audit_images(images, rels, load, zf, warnings)

    _apply_truncation(story["blocks"], mode)
    meta = {
        "filename": file_path.name,
        "sha256": sha256,
        "mode": mode,
        "parsed_parts": parsed_parts,
        "images": story.pop("images"),
        "textboxes": story.pop("textboxes"),
        "notes": notes,
        "status": _reading_status(story["blocks"], warnings),
        "warnings": warnings,
    }
    return {**story, "comments": comments, "meta": meta}


def _parse_story(root, style_ctx, warnings, scope="", origin=None):
    """正文、页眉页脚和单条附注共享段落、内表和绘图解析。"""

    blocks: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    sections: list[dict[str, Any]] = []
    images: list[dict[str, Any]] = []
    textboxes: list[dict[str, Any]] = []
    header_cells = {}
    table_headers = {}
    emitted = {}

    for node in iter_document_nodes(root):
        elem, loc = node["element"], node["location"]
        kind = node["type"]
        if origin:
            node["id"] = scope + node["id"]
            loc.pop("section", None)
            loc.update(origin)
            if loc["container"] == "body":
                loc["container"] = origin["story"]
            if "host_id" in loc:
                loc["host_id"] = scope + loc["host_id"]
            for obj in (node, loc):
                for key in ("table_id", "parent_table_id"):
                    if key in obj:
                        obj[key] = scope + "t:" + str(obj[key])
        if kind == "paragraph":
            block = _parse_paragraph(elem, node["id"], loc, style_ctx=style_ctx, content=node["content"])
            block.update(writable=node["writable"], protection=node["protection"])
            blocks.append(block)
            emitted[elem] = block
            if loc["container"] == "table" and loc["row"] == 1:
                key = (loc["table_id"], loc["col"])
                header_cells.setdefault(key, []).append(block["text"])
        elif kind == "section":
            sections.append(_parse_sect_pr(elem, loc["section"]))
        else:
            item = {k: v for k, v in node.items() if k != "element"}
            if kind == "table":
                item["headers"] = table_headers[item["table_id"]] = []
                tables.append(item)
                emitted[elem] = item
            else:
                item["host_id"] = loc["host_id"]
                (images if kind == "image" else textboxes).append(item)

    _audit_story(root, emitted, origin, warnings)
    # 表头只拼接当前格的直接段落，不混入内表或文本框文字。
    for block in blocks:
        loc = block["location"]
        if loc["container"] != "table":
            continue
        tid, col = loc["table_id"], loc["col"]
        headers = table_headers[tid]
        if loc["row"] == 1 and col > len(headers):
            headers.extend([""] * (col - 1 - len(headers)))
            headers.extend(["".join(header_cells[tid, col]).strip()] * loc["grid_span"])
        loc["header"] = headers[col - 1] if col <= len(headers) else ""

    return {"blocks": blocks, "tables": tables, "sections": sections,
            "images": images, "textboxes": textboxes}


def _read_annotations(blocks, rels, load, style_ctx, warnings, mode):
    references = {"footnote": {}, "endnote": {}, "comment": {}}

    def collect(paragraphs):
        for block in paragraphs:
            loc = block["location"]
            for cid in loc.get("comment_ids", ()):
                references["comment"].setdefault(cid, []).append(block["id"])
            for note_id in loc.get("note_ids", ()):
                kind, native_id = note_id.split(":", 1)
                references[kind].setdefault(native_id, []).append(block["id"])

    collect(blocks)
    notes, comments = [], []
    # 先读取脚注和尾注，附注中的批注范围也可以回查。
    for kind, refs in references.items():
        is_comment = kind == "comment"
        if not refs and not is_comment:
            continue
        name = _related_part(rels, kind + "s", COMMENTS if is_comment else "")
        root = load(name, kind + "s")
        seen = set()
        for entry in children(root, kind):
            native_id = attr(entry, "id")
            if not native_id or native_id in seen:
                continue
            if not is_comment and (native_id not in refs or attr(entry, "type") not in ("", "normal")):
                continue
            seen.add(native_id)
            object_id = f"{kind}:{native_id}"
            origin = {"part": name, "story": kind, "note_id": object_id}
            item = _parse_story(entry, style_ctx, warnings, object_id + "/", origin)
            item.pop("sections")
            item.update(id=object_id, type=kind, native_id=native_id, part=name,
                        reference_ids=refs.get(native_id, []))
            if is_comment:
                # 保留原生批注编号和正文，旧分块接口按原生编号筛选。
                item.update(id=native_id, object_id=object_id, author=attr(entry, "author"),
                            date=attr(entry, "date"), initials=attr(entry, "initials"),
                            text="\n".join(b["text"] for b in item["blocks"]))
                comments.append(item)
            else:
                collect(item["blocks"])
                notes.append(item)
            _apply_truncation(item["blocks"], mode)
        for native_id, ids in refs.items():
            if native_id not in seen:
                for block_id in ids:
                    warnings.append({"code": "lost_note", "reason": "附注关系失效或找不到对应内容",
                                     "location": {"id": block_id, "note_id": f"{kind}:{native_id}"}})
    return notes, comments


def _story_objects(story):
    items = [{"type": "paragraph", **b} for b in story["blocks"]]
    for key in ("tables", "images", "textboxes"):
        items.extend(story[key])
    # 每个部件有独立的阅读顺序。正文优先，其余部件保持首次引用顺序。
    parts = dict.fromkeys([MAIN, *(item["location"]["part"] for item in items)])
    rank = {name: i for i, name in enumerate(parts)}
    yield from sorted(items, key=lambda item: (rank[item["location"]["part"]], item["location"]["order"]))


def _objects(doc):
    meta = doc["meta"]
    yield from _story_objects({**doc, "images": meta["images"], "textboxes": meta["textboxes"]})
    for sec in doc["sections"]:
        yield {"type": "section", "id": "sect:" + str(sec["index"]), **sec,
               "location": {"part": MAIN, "section": sec["index"]}, "writable": False}
    for entry in meta["notes"] + doc["comments"]:
        nested = list(_story_objects(entry))
        yield {"type": entry["type"], "id": entry.get("object_id", entry["id"]),
               "location": {"part": entry["part"]}, "reference_ids": entry["reference_ids"],
               "children": [obj["id"] for obj in nested], "writable": False,
               **{key: entry[key] for key in ("author", "date", "initials") if key in entry}}
        yield from nested


def _view_meta(doc):
    meta = doc["meta"]
    return {"status": meta["status"], "warnings": meta["warnings"], "sha256": meta["sha256"]}


def _failure(exc, view, code="invalid_document"):
    warning = {"code": code, "location": {"part": MAIN}, "reason": str(exc) or type(exc).__name__}
    meta = {"status": "failed", "warnings": [warning], "sha256": None}
    if not view:
        return {"meta": meta, "blocks": [], "tables": [], "sections": [], "comments": []}
    result = {**meta, "objects": []}
    if view == "compact":
        result.update(summary={"counts": {}, "unique_formats": 0}, formats={})
    return result


def read(path: str | Path, mode: str = "report") -> dict[str, Any]:
    """按原生对象预览文档，格式统计使用完整段落。"""
    if mode not in ("spec", "report"):
        raise ValueError(f"不支持的解析模式：{mode!r}")
    try:
        doc = read_docx(path, mode="spec")
    except READ_ERRORS as exc:
        return _failure(exc, "compact")
    formats, format_ids, counts, objects = {}, {}, {}, []
    for obj in _objects(doc):
        kind = obj["type"]
        counts[kind] = counts.get(kind, 0) + 1
        if kind != "paragraph":
            objects.append({k: v for k, v in obj.items() if k != "headers"})
            continue
        effective = obj["effective"]
        key = json.dumps(effective, sort_keys=True, ensure_ascii=False)
        if key not in format_ids:
            fid = format_ids[key] = f"f{len(formats) + 1}"
            formats[fid] = {k: v for k, v in effective.items() if v is not None}
            formats[fid]["count"] = 0
        fid = format_ids[key]
        formats[fid]["count"] += 1
        text = obj["text"]
        preview = text[:PREVIEW_LIMIT] if mode == "report" else text
        location = dict(obj["location"])
        if mode == "report" and "header" in location:
            location["header"] = location["header"][:PREVIEW_LIMIT]
        item = {"id": obj["id"], "type": kind, "location": location, "format_id": fid,
                "text": preview, "truncated": preview != text, "total_chars": len(text),
                "style": {k: v for k, v in obj["style"].items() if v and k != "chain" or k == "outline_level" and v == 0},
                "flags": [k for k, v in obj["flags"].items() if v is True], "writable": obj["writable"]}
        if obj["protection"]:
            item["protection"] = obj["protection"]
        objects.append(item)
    return {**_view_meta(doc), "summary": {"counts": counts, "unique_formats": len(formats)},
            "formats": formats, "objects": objects}


def read_detail(path: str | Path, ids: list[str]) -> dict[str, Any]:
    """按请求顺序读取原文、格式来源和修订记录。"""
    if not ids or isinstance(ids, str) or any(not isinstance(i, str) or not i.strip() for i in ids):
        raise ValueError("请提供非空对象编号列表")
    requested = dict.fromkeys(ids)
    try:
        doc = read_docx(path, mode="spec")
    except READ_ERRORS as exc:
        return _failure(exc, "detail")
    found = {o["id"]: o for o in _objects(doc) if o["id"] in requested}
    missing = [i for i in requested if i not in found]
    if missing:
        raise ValueError("对象编号不存在：" + ", ".join(missing))
    return {**_view_meta(doc), "objects": [found[i] for i in requested]}


def _estimate_chars(obj: Any) -> int:
    return len(json.dumps(obj, ensure_ascii=False, separators=(",", ":")))


def _is_heading_block(block: dict[str, Any]) -> bool:
    style = block.get("style") or {}
    if isinstance(style.get("outline_level"), int):
        return True
    style_id = str(style.get("style_id") or "").lower()
    style_name = str(style.get("style_name") or "").lower()
    return (
        style_id.startswith("heading")
        or style_name.startswith("heading")
        or "标题" in style_name
    )


def _group_atomic_units(blocks: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """按表格跨度聚合原子单元，保证同一 table_id（含嵌套表）不被拆开。"""
    table_last: dict[Any, int] = {}
    for idx, b in enumerate(blocks):
        tid = (b.get("location") or {}).get("table_id")
        if tid is not None:
            table_last[tid] = idx

    units: list[dict[str, Any]] = []
    i = 0
    n = len(blocks)
    while i < n:
        tid = (blocks[i].get("location") or {}).get("table_id")
        if tid is not None:
            end = table_last[tid]
            j = i + 1
            while j <= end:
                nested_tid = (blocks[j].get("location") or {}).get("table_id")
                if nested_tid is not None and table_last[nested_tid] > end:
                    end = table_last[nested_tid]
                j += 1
            units.append({"blocks": blocks[i : end + 1], "is_heading": False})
            i = end + 1
        else:
            units.append({
                "blocks": [blocks[i]],
                "is_heading": _is_heading_block(blocks[i]),
            })
            i += 1
    return units


def chunk_document(
    doc: dict[str, Any],
    max_chars: int = CHUNK_MAX_CHARS,
    overlap: int = CHUNK_OVERLAP,
) -> list[dict[str, Any]]:
    """按章节标题或表格边界切分长文档，保证同一 table_id 完整且相邻块共享末尾重叠参考。"""
    if max_chars <= 0:
        raise ValueError(f"max_chars 必须为正整数，收到 {max_chars!r}")
    if overlap < 0:
        raise ValueError(f"overlap 不能为负数，收到 {overlap!r}")

    blocks: list[dict[str, Any]] = list(doc.get("blocks", []))
    if _estimate_chars(blocks) <= max_chars:
        return [doc]

    units = _group_atomic_units(blocks)
    chunks_primary: list[list[dict[str, Any]]] = []
    current: list[dict[str, Any]] = []
    current_chars = 0
    last_heading_split_idx: int | None = None

    for unit in units:
        u_blocks = unit["blocks"]
        u_chars = _estimate_chars(u_blocks)
        if current and current_chars + u_chars > max_chars:
            if last_heading_split_idx is not None and last_heading_split_idx > 0:
                prefix = current[:last_heading_split_idx]
                prefix_chars = _estimate_chars(prefix)
                if prefix_chars >= max_chars * 0.5:
                    chunks_primary.append(prefix)
                    current = current[last_heading_split_idx:]
                    current_chars = _estimate_chars(current)
                    last_heading_split_idx = None
                    if current and current_chars + u_chars > max_chars:
                        chunks_primary.append(current)
                        current = []
                        current_chars = 0
                else:
                    chunks_primary.append(current)
                    current = []
                    current_chars = 0
                    last_heading_split_idx = None
            else:
                chunks_primary.append(current)
                current = []
                current_chars = 0
                last_heading_split_idx = None

        if unit["is_heading"] and current:
            last_heading_split_idx = len(current)
        current.extend(u_blocks)
        current_chars += u_chars

    if current:
        chunks_primary.append(current)

    all_tables = doc.get("tables", [])
    all_comments = doc.get("comments", [])
    all_sections = doc.get("sections", [])
    base_meta = dict(doc.get("meta", {}))
    chunk_count = len(chunks_primary)

    result: list[dict[str, Any]] = []
    for idx, primary_blocks in enumerate(chunks_primary):
        if idx > 0 and overlap > 0:
            tail = chunks_primary[idx - 1][-overlap:]
            overlap_refs = [{**b, "overlap_from_prev": True} for b in tail]
            # 仅将非表格重叠段前置到 blocks，确保同一 table_id 不跨分块拆分
            non_table_overlap = [
                b for b in overlap_refs
                if (b.get("location") or {}).get("table_id") is None
            ]
            chunk_blocks = non_table_overlap + primary_blocks
        else:
            overlap_refs = []
            chunk_blocks = list(primary_blocks)

        primary_table_ids = {
            (b.get("location") or {}).get("table_id")
            for b in primary_blocks
            if (b.get("location") or {}).get("table_id") is not None
        }
        ref_blocks = overlap_refs + primary_blocks
        ref_comment_ids = {
            str(cid)
            for b in ref_blocks
            for cid in (b.get("location") or {}).get("comment_ids", ())
        }
        ref_sections = {
            (b.get("location") or {}).get("section")
            for b in ref_blocks
            if (b.get("location") or {}).get("section") is not None
        }

        chunk_tables = [t for t in all_tables if t.get("table_id") in primary_table_ids]
        chunk_comments = [c for c in all_comments if str(c.get("id", "")) in ref_comment_ids]
        chunk_sections = [s for s in all_sections if s.get("index") in ref_sections] or list(all_sections)
        chunk_meta = {
            **base_meta,
            "chunk_index": idx,
            "chunk_count": chunk_count,
            "overlap": overlap,
        }
        result.append({
            "blocks": chunk_blocks,
            "overlap_from_prev": overlap_refs,
            "tables": chunk_tables,
            "comments": chunk_comments,
            "sections": chunk_sections,
            "meta": chunk_meta,
        })

    return result


def _default_detect_word() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import winreg
    except ImportError:
        return False
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"):
            return True
    except OSError:
        return False


def _default_convert_doc_with_word(src: Path, dst: Path) -> None:
    ps_script = (
        "$ErrorActionPreference = 'Stop'; "
        "$word = $null; $doc = $null; "
        "try { "
        "$src = (Resolve-Path -LiteralPath $env:HAUT_DOC_SRC).Path; "
        "$dst = [System.IO.Path]::GetFullPath($env:HAUT_DOC_DST); "
        "$word = New-Object -ComObject Word.Application; "
        "$word.Visible = $false; "
        "$word.DisplayAlerts = 0; "
        "$word.AutomationSecurity = 3; "
        "$doc = $word.Documents.Open($src, $false, $true, $false); "
        "$doc.SaveAs2($dst, 16); "
        "} finally { "
        "if ($doc -ne $null) { try { $doc.Close($false) } catch {}; "
        "[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) }; "
        "if ($word -ne $null) { try { $word.Quit() } catch {}; "
        "[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) }; "
        "[GC]::Collect(); [GC]::WaitForPendingFinalizers() "
        "}"
    )
    env = os.environ.copy()
    env["HAUT_DOC_SRC"] = str(src)
    env["HAUT_DOC_DST"] = str(dst)
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
        check=False,
    )
    if proc.returncode != 0:
        detail = proc.stderr.strip() or proc.stdout.strip() or f"PowerShell 退出码 {proc.returncode}"
        raise RuntimeError(detail)


def cleanup_temp_docx(temp_docx: Path) -> None:
    """清理转换生成的临时 .docx 文件及其父级临时目录（仅限系统临时目录内）。"""
    tmp_root = Path(tempfile.gettempdir()).resolve()
    parent = temp_docx.parent.resolve()
    if parent != tmp_root and parent.is_relative_to(tmp_root) and parent.name.startswith("haut_doc_"):
        shutil.rmtree(parent, ignore_errors=True)
    elif temp_docx.exists() and temp_docx.resolve().is_relative_to(tmp_root):
        try:
            temp_docx.unlink()
        except OSError:
            pass


def convert_doc_to_temp_docx(
    path: str | Path,
    word_detector: Callable[[], bool] | None = None,
    converter: Callable[[Path, Path], Any] | None = None,
    cleanup: Callable[[], None] | None = None,
) -> Path:
    """在检测到 Microsoft Word 时将 .doc 静默另存为临时 .docx，绝不修改原文件。"""
    src = Path(path)
    if not src.exists():
        raise FileNotFoundError(f"未找到文件：{src}")
    if src.suffix.lower() != ".doc":
        raise ValueError(f"仅支持转换 .doc 文件，收到：{src.name}")

    is_available = bool(word_detector()) if word_detector is not None else _default_detect_word()
    if not is_available:
        raise RuntimeError(
            "当前环境未检测到可用的 Microsoft Word，无法自动转换 .doc 文件；"
            "请先手动将文件另存为 .docx 后再重试。"
        )

    temp_dir = Path(tempfile.mkdtemp(prefix="haut_doc_"))
    temp_docx = temp_dir / f"{src.stem}.docx"
    conv_fn = converter if converter is not None else _default_convert_doc_with_word
    conversion_ok = False
    try:
        conv_fn(src, temp_docx)
        if not temp_docx.exists():
            raise RuntimeError("转换后未生成临时 .docx 文件")
        conversion_ok = True
        return temp_docx
    except Exception as exc:
        raise RuntimeError(
            f"自动转换 .doc 失败，请手动将文件另存为 .docx 后再重试：{exc}"
        ) from exc
    finally:
        if cleanup is not None:
            try:
                cleanup()
            except Exception:
                pass
        if not conversion_ok:
            shutil.rmtree(temp_dir, ignore_errors=True)


def main(argv: list[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description="只读 DOCX/DOC 解析器")
    parser.add_argument("path", help="输入 .docx 或 .doc 文件路径")
    parser.add_argument("--view", choices=("compact", "detail"), help="对象预览或按编号精确读取")
    parser.add_argument("--ids", help="精确读取的对象编号，用逗号分隔")
    parser.add_argument(
        "--mode",
        choices=("spec", "report"),
        default="report",
        help="解析模式：spec（保留全文）或 report（超过 400 字截断）",
    )
    parser.add_argument(
        "--chunk",
        action="store_true",
        help="当估算字符数超过阈值时按章节或表格边界切块输出",
    )
    parser.add_argument(
        "--max-chars",
        type=int,
        default=CHUNK_MAX_CHARS,
        help=f"切块最大估算字符数（默认 {CHUNK_MAX_CHARS}）",
    )
    parser.add_argument(
        "--overlap",
        type=int,
        default=CHUNK_OVERLAP,
        help=f"相邻分块重叠参考段数（默认 {CHUNK_OVERLAP}）",
    )
    args = parser.parse_args(argv)
    if (args.view == "detail") != (args.ids is not None):
        parser.error("--view detail 与 --ids 必须一起使用")
    if args.chunk and args.view:
        parser.error("--chunk 只适用于旧版清单")
    if args.chunk and (args.max_chars <= 0 or args.overlap < 0):
        parser.error("--max-chars 必须为正整数，--overlap 不能为负数")
    ids = [i.strip() for i in args.ids.split(",")] if args.ids is not None else []
    if args.view == "detail" and not all(ids):
        parser.error("--ids 中的对象编号不能为空")
    input_path = Path(args.path)
    temp_docx: Path | None = None
    try:
        target_path = input_path
        if input_path.suffix.lower() == ".doc":
            temp_docx = convert_doc_to_temp_docx(input_path)
            target_path = temp_docx
        if args.view == "compact":
            output = read(target_path, args.mode)
        elif args.view == "detail":
            try:
                output = read_detail(target_path, ids)
            except ValueError as exc:
                output = _failure(exc, args.view, "invalid_id")
        else:
            output = read_docx(target_path, mode=args.mode)
            if temp_docx is not None:
                output["meta"].update(filename=input_path.name, converted_from_doc=True)
    except READ_ERRORS as exc:
        output = _failure(exc, args.view)
    finally:
        if temp_docx is not None:
            cleanup_temp_docx(temp_docx)
    status = output["status"] if args.view else output["meta"]["status"]
    if args.chunk:
        output = chunk_document(output, max_chars=args.max_chars, overlap=args.overlap)
    if args.view:
        print(json.dumps(output, ensure_ascii=False, separators=(",", ":")))
    else:
        print(json.dumps(output, ensure_ascii=False, indent=2))
    return EXIT_CODES[status]


if __name__ == "__main__":
    raise SystemExit(main())
