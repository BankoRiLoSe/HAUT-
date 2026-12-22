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
from collections.abc import Callable
from pathlib import Path
from typing import Any
from xml.dom import minidom
from xml.parsers import expat
from xml.parsers.expat import ExpatError
from zipfile import ZipFile

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"

MAIN = "word/document.xml"
STYLES = "word/styles.xml"
NUMBERING = "word/numbering.xml"
COMMENTS = "word/comments.xml"
DOC_RELS = "word/_rels/document.xml.rels"

OLE_MAGIC_PREFIX = b"\xd0\xcf\x11\xe0"
ENCRYPTED_ENTRY_NAMES = {"encryptedpackage", "encryptioninfo"}

REPORT_TEXT_LIMIT = 400
CHUNK_MAX_CHARS = 20000
CHUNK_OVERLAP = 3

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


def _extract_plain_text(node: Any) -> str:
    parts: list[str] = []
    for p_idx, p in enumerate(children(node, "p")):
        if p_idx > 0:
            parts.append("\n")
        for t in p.getElementsByTagNameNS(W, "t"):
            if t.firstChild and getattr(t.firstChild, "data", None):
                parts.append(t.firstChild.data)
    return "".join(parts)


def _parse_comments(comments_el: Any) -> list[dict[str, Any]]:
    if comments_el is None:
        return []
    result: list[dict[str, Any]] = []
    for c in children(comments_el, "comment"):
        result.append({
            "id": attr(c, "id"),
            "author": attr(c, "author"),
            "date": attr(c, "date"),
            "initials": attr(c, "initials"),
            "text": _extract_plain_text(c),
        })
    return result


def _parse_rels(rels_el: Any) -> dict[str, str]:
    if rels_el is None:
        return {}
    mapping: dict[str, str] = {}
    for rel in children(rels_el, "Relationship", ns=REL_NS):
        rid = attr(rel, "Id", ns="")
        target = attr(rel, "Target", ns="")
        if not rid or not target:
            continue
        if target.startswith("/"):
            norm = target.lstrip("/")
        else:
            norm = posixpath.normpath(posixpath.join("word", target))
        mapping[rid] = norm
    return mapping


def _parse_sect_pr(sect_el: Any, index: int, rels_map: dict[str, str]) -> dict[str, Any]:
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

    header_refs: list[dict[str, str]] = []
    for ref in children(sect_el, "headerReference"):
        rid = attr(ref, "id", ns=R_NS)
        header_refs.append({
            "type": attr(ref, "type") or "default",
            "r_id": rid,
            "part": rels_map.get(rid, ""),
        })

    footer_refs: list[dict[str, str]] = []
    for ref in children(sect_el, "footerReference"):
        rid = attr(ref, "id", ns=R_NS)
        footer_refs.append({
            "type": attr(ref, "type") or "default",
            "r_id": rid,
            "part": rels_map.get(rid, ""),
        })

    return {
        "index": index,
        "type": sect_type,
        "page_size": page_size,
        "margins": margins,
        "header_refs": header_refs,
        "footer_refs": footer_refs,
    }


def _iter_effective_children(node: Any) -> list[Any]:
    """遍历子节点；遇到 mc:AlternateContent 时优先选择 mc:Choice，避免重复解析 Fallback。"""
    out: list[Any] = []
    for c in getattr(node, "childNodes", ()):
        if c.nodeType != c.ELEMENT_NODE:
            continue
        if c.namespaceURI == MC_NS and c.localName == "AlternateContent":
            choice = child(c, "Choice", ns=MC_NS)
            chosen = choice if choice is not None else child(c, "Fallback", ns=MC_NS)
            if chosen is not None:
                out.extend(_iter_effective_children(chosen))
            continue
        out.append(c)
    return out


def _find_txbx_contents(node: Any) -> list[Any]:
    found: list[Any] = []
    for c in _iter_effective_children(node):
        if c.namespaceURI == W and c.localName == "txbxContent":
            found.append(c)
            continue
        found.extend(_find_txbx_contents(c))
    return found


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
) -> None:
    for c in _iter_effective_children(node):
        if c.namespaceURI == W:
            local = c.localName
            if local == "txbxContent":
                flags["has_textbox"] = True
                continue
            if local == "pPr":
                if child(c, "sectPr") is not None:
                    flags["has_sect_pr"] = True
                continue
            if local == "r":
                runs.append(c)
                _walk_paragraph_nodes(
                    c,
                    texts=texts,
                    runs=runs,
                    field_codes=field_codes,
                    comment_ids=comment_ids,
                    active_comments=active_comments,
                    ended_comments=ended_comments,
                    flags=flags,
                )
                continue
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
            if local == "drawing":
                flags["has_drawing"] = True
                if _find_txbx_contents(c):
                    flags["has_textbox"] = True
                continue
            if local == "pict":
                flags["has_pict"] = True
                # 文本框可能嵌套在 w:pict 内
                if _find_txbx_contents(c):
                    flags["has_textbox"] = True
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
                    _walk_paragraph_nodes(
                        c,
                        texts=texts,
                        runs=runs,
                        field_codes=field_codes,
                        comment_ids=comment_ids,
                        active_comments=active_comments,
                        ended_comments=ended_comments,
                        flags=flags,
                    )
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
            if local == "hyperlink":
                flags["has_hyperlink"] = True
            if local in ("ins", "del"):
                flags["has_revision"] = True
        _walk_paragraph_nodes(
            c,
            texts=texts,
            runs=runs,
            field_codes=field_codes,
            comment_ids=comment_ids,
            active_comments=active_comments,
            ended_comments=ended_comments,
            flags=flags,
        )


def _comparable(val: Any) -> Any:
    if isinstance(val, dict):
        return tuple(sorted(val.items()))
    return val


def _parse_paragraph(
    p: Any,
    node_id: str,
    location: dict[str, Any],
    *,
    style_ctx: dict[str, Any],
    active_comments: list[str] | None = None,
) -> dict[str, Any]:
    styles_index = style_ctx["index"]
    defaults = style_ctx["defaults"]
    default_style_id = style_ctx["default_style_id"]
    numbering_data = style_ctx["numbering"]

    texts: list[str] = []
    runs: list[Any] = []
    field_codes: list[str] = []
    comment_ids: list[str] = list(active_comments) if active_comments else []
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

    local_active = active_comments if active_comments is not None else []
    _walk_paragraph_nodes(
        p,
        texts=texts,
        runs=runs,
        field_codes=field_codes,
        comment_ids=comment_ids,
        active_comments=local_active,
        ended_comments=ended_comments,
        flags=flags,
    )
    if active_comments is not None:
        for cid in ended_comments:
            if cid in active_comments:
                active_comments.remove(cid)

    text = "".join(texts)
    flags["is_blank"] = not text.strip()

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

    p_rpr_direct = _extract_r_props(child(ppr, "rPr"))
    base_r_props = dict(chain_info["r_props"])

    text_runs = [r for r in runs if child(r, "t") is not None]
    if text_runs:
        collected: dict[str, list[Any]] = {k: [] for k in P0_RUN_KEYS}
        for r in text_runs:
            rpr = child(r, "rPr")
            r_props = dict(base_r_props)
            r_style_id = attr(child(rpr, "rStyle"), "val")
            if r_style_id:
                rc = parse_style_chain(
                    None,
                    r_style_id,
                    _index=styles_index,
                    _defaults=({}, {}),
                )
                r_props.update(rc["r_props"])
            r_direct = _extract_r_props(rpr)
            direct_keys.update(r_direct.keys())
            r_props.update(r_direct)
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
        "location": loc,
        "style": {
            "style_id": resolved_style_id,
            "style_name": chain_info["style_name"],
            "outline_level": outline_level,
            "num_info": num_info,
        },
        "effective": effective,
        "direct_keys": sorted(direct_keys),
        "flags": flags,
    }


def _parse_textboxes_for_node(
    node: Any,
    *,
    blocks: list[dict[str, Any]],
    counters: dict[str, int],
    sec_idx: int,
    style_ctx: dict[str, Any],
) -> None:
    for tbx in _find_txbx_contents(node):
        counters["tbx"] += 1
        bi = counters["tbx"]
        for pi, tp in enumerate(children(tbx, "p"), 1):
            blocks.append(
                _parse_paragraph(
                    tp,
                    f"tbx:{bi}/p:{pi}",
                    {"container": "textbox", "section": sec_idx, "textbox_id": bi},
                    style_ctx=style_ctx,
                )
            )


def _cell_grid_span(tc: Any) -> int:
    tcpr = child(tc, "tcPr")
    span_el = child(tcpr, "gridSpan")
    span = _parse_int(attr(span_el, "val"))
    return span if span is not None and span >= 1 else 1


def _parse_table(
    tbl: Any,
    *,
    blocks: list[dict[str, Any]],
    tables: list[dict[str, Any]],
    counters: dict[str, int],
    sec_idx: int,
    style_ctx: dict[str, Any],
    active_comments: list[str],
) -> None:
    counters["tbl"] += 1
    ti = counters["tbl"]
    rows = children(tbl, "tr")
    max_cols = 0
    headers: list[str] = []

    for ri, tr in enumerate(rows, 1):
        cells = children(tr, "tc")
        grid_col = 1
        for tc in cells:
            span = _cell_grid_span(tc)
            ci = grid_col
            cell_texts: list[str] = []
            cell_blocks: list[dict[str, Any]] = []
            header_text = ""
            if ri > 1 and 1 <= ci <= len(headers):
                header_text = headers[ci - 1]
            for pi, cp in enumerate(children(tc, "p"), 1):
                block = _parse_paragraph(
                    cp,
                    f"t:{ti}/r:{ri}/c:{ci}/p:{pi}",
                    {
                        "container": "table",
                        "section": sec_idx,
                        "table_id": ti,
                        "row": ri,
                        "col": ci,
                        "header": header_text,
                    },
                    style_ctx=style_ctx,
                    active_comments=active_comments,
                )
                blocks.append(block)
                cell_blocks.append(block)
                cell_texts.append(block["text"])
                _parse_textboxes_for_node(
                    cp,
                    blocks=blocks,
                    counters=counters,
                    sec_idx=sec_idx,
                    style_ctx=style_ctx,
                )
            if ri == 1:
                cell_header = "".join(cell_texts).strip()
                headers.extend([cell_header] * span)
                for cb in cell_blocks:
                    cb["location"]["header"] = cell_header
            for nested_tbl in children(tc, "tbl"):
                _parse_table(
                    nested_tbl,
                    blocks=blocks,
                    tables=tables,
                    counters=counters,
                    sec_idx=sec_idx,
                    style_ctx=style_ctx,
                    active_comments=active_comments,
                )
            grid_col += span
        if grid_col - 1 > max_cols:
            max_cols = grid_col - 1

    tables.append({
        "table_id": ti,
        "rows": len(rows),
        "cols": max_cols,
        "headers": headers,
    })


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

        styles_el = None
        if STYLES in names:
            styles_el = parse_xml(zf.read(STYLES), STYLES)
            parsed_parts.append(STYLES)

        numbering_el = None
        if NUMBERING in names:
            numbering_el = parse_xml(zf.read(NUMBERING), NUMBERING)
            parsed_parts.append(NUMBERING)

        comments_el = None
        if COMMENTS in names:
            comments_el = parse_xml(zf.read(COMMENTS), COMMENTS)
            parsed_parts.append(COMMENTS)

        rels_el = None
        if DOC_RELS in names:
            rels_el = parse_xml(zf.read(DOC_RELS), DOC_RELS)
            parsed_parts.append(DOC_RELS)

        header_names = sorted(
            n for n in names
            if n.startswith("word/header") and n.endswith(".xml")
        )
        footer_names = sorted(
            n for n in names
            if n.startswith("word/footer") and n.endswith(".xml")
        )
        header_els = {}
        for name in header_names:
            header_els[name] = parse_xml(zf.read(name), name)
            parsed_parts.append(name)
        footer_els = {}
        for name in footer_names:
            footer_els[name] = parse_xml(zf.read(name), name)
            parsed_parts.append(name)

    styles_index, def_p, def_r = _build_style_index(styles_el)
    style_ctx = {
        "index": styles_index,
        "defaults": (def_p, def_r),
        "default_style_id": _default_paragraph_style_id(styles_el, styles_index),
        "numbering": _parse_numbering(numbering_el),
    }

    comments = _parse_comments(comments_el)
    rels_map = _parse_rels(rels_el)

    body = child(doc_el, "body")
    if body is None:
        raise ValueError("主文档缺少 w:body 节点")

    blocks: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    sections: list[dict[str, Any]] = []
    counters = {"p": 0, "tbl": 0, "tbx": 0}
    active_comments: list[str] = []
    sec_idx = 1

    for elem in _iter_effective_children(body):
        if elem.namespaceURI != W:
            continue
        if elem.localName == "p":
            counters["p"] += 1
            block = _parse_paragraph(
                elem,
                f"p:{counters['p']}",
                {"container": "body", "section": sec_idx},
                style_ctx=style_ctx,
                active_comments=active_comments,
            )
            blocks.append(block)
            _parse_textboxes_for_node(
                elem,
                blocks=blocks,
                counters=counters,
                sec_idx=sec_idx,
                style_ctx=style_ctx,
            )
            ppr = child(elem, "pPr")
            sect_pr = child(ppr, "sectPr")
            if sect_pr is not None:
                sections.append(_parse_sect_pr(sect_pr, sec_idx, rels_map))
                sec_idx += 1
        elif elem.localName == "tbl":
            _parse_table(
                elem,
                blocks=blocks,
                tables=tables,
                counters=counters,
                sec_idx=sec_idx,
                style_ctx=style_ctx,
                active_comments=active_comments,
            )
        elif elem.localName == "sectPr":
            sections.append(_parse_sect_pr(elem, sec_idx, rels_map))

    # 解析页眉与页脚（hdr:<si>/p:<pi> 与 ftr:<si>/p:<pi>）
    hdr_part_to_sec: dict[str, tuple[int, str]] = {}
    ftr_part_to_sec: dict[str, tuple[int, str]] = {}
    for sec in sections:
        si = sec["index"]
        for ref in sec["header_refs"]:
            if ref["part"] and ref["part"] not in hdr_part_to_sec:
                hdr_part_to_sec[ref["part"]] = (si, ref["type"])
        for ref in sec["footer_refs"]:
            if ref["part"] and ref["part"] not in ftr_part_to_sec:
                ftr_part_to_sec[ref["part"]] = (si, ref["type"])

    next_hdr_sec = (max((s["index"] for s in sections), default=0)) + 1
    hdr_pi_by_sec: dict[int, int] = {}
    for part_name in header_names:
        if part_name in hdr_part_to_sec:
            si, h_type = hdr_part_to_sec[part_name]
        else:
            si, h_type = next_hdr_sec, "unreferenced"
            next_hdr_sec += 1
        el = header_els[part_name]
        for p in children(el, "p"):
            hdr_pi_by_sec[si] = hdr_pi_by_sec.get(si, 0) + 1
            pi = hdr_pi_by_sec[si]
            blocks.append(
                _parse_paragraph(
                    p,
                    f"hdr:{si}/p:{pi}",
                    {
                        "container": "header",
                        "section": si,
                        "part": part_name,
                        "header_type": h_type,
                    },
                    style_ctx=style_ctx,
                )
            )

    next_ftr_sec = (max((s["index"] for s in sections), default=0)) + 1
    ftr_pi_by_sec: dict[int, int] = {}
    for part_name in footer_names:
        if part_name in ftr_part_to_sec:
            si, f_type = ftr_part_to_sec[part_name]
        else:
            si, f_type = next_ftr_sec, "unreferenced"
            next_ftr_sec += 1
        el = footer_els[part_name]
        for p in children(el, "p"):
            ftr_pi_by_sec[si] = ftr_pi_by_sec.get(si, 0) + 1
            pi = ftr_pi_by_sec[si]
            blocks.append(
                _parse_paragraph(
                    p,
                    f"ftr:{si}/p:{pi}",
                    {
                        "container": "footer",
                        "section": si,
                        "part": part_name,
                        "footer_type": f_type,
                    },
                    style_ctx=style_ctx,
                )
            )

    _apply_truncation(blocks, mode)

    meta = {
        "filename": file_path.name,
        "sha256": sha256,
        "mode": mode,
        "parsed_parts": parsed_parts,
    }
    return {
        "blocks": blocks,
        "tables": tables,
        "comments": comments,
        "sections": sections,
        "meta": meta,
    }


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
    input_path = Path(args.path)
    temp_docx: Path | None = None
    try:
        target_path = input_path
        if input_path.suffix.lower() == ".doc":
            temp_docx = convert_doc_to_temp_docx(input_path)
            target_path = temp_docx
        doc = read_docx(target_path, mode=args.mode)
        if temp_docx is not None:
            doc["meta"]["filename"] = input_path.name
            doc["meta"]["converted_from_doc"] = True
        output: Any = (
            chunk_document(doc, max_chars=args.max_chars, overlap=args.overlap)
            if args.chunk
            else doc
        )
        json.dump(output, sys.stdout, ensure_ascii=False, indent=2)
        sys.stdout.write("\n")
        return 0
    finally:
        if temp_docx is not None:
            cleanup_temp_docx(temp_docx)


if __name__ == "__main__":
    raise SystemExit(main())
