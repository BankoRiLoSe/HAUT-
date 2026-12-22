"""只读 DOCX/DOC 简单读取工具：按原生对象输出去重格式表与精简预览。仅依赖 Python 3.10+ 标准库。"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

import docx_reader

PREVIEW_LIMIT = docx_reader.PREVIEW_LIMIT
_EMPTY_COMPACT = {"summary": {"counts": {}, "unique_formats": 0}, "formats": {}}


def _compact_location(loc: dict[str, Any], nid: str) -> dict[str, Any]:
    """省略主文档默认位置字段与已编码在对象编号中的重复坐标，保留全部非默认信息。"""
    is_main_cell = nid.startswith("t:") and "/r:" in nid and "/c:" in nid
    out: dict[str, Any] = {}
    for k, v in loc.items():
        if v is None or v == "" or v == [] or k == "order":
            continue
        if k == "part" and v == docx_reader.MAIN:
            continue
        if k == "section" and v == 1:
            continue
        if k == "container" and ((v == "body" and nid.startswith("p:")) or (v == "table" and is_main_cell)):
            continue
        if k in ("table_id", "row", "col") and is_main_cell:
            continue
        if k in ("grid_span", "row_span") and v == 1:
            continue
        if k == "is_header" and not v:
            continue
        out[k] = v
    return out


def read(path: str | Path, mode: str = "report") -> dict[str, Any]:
    """按原生对象预览文档，格式去重与统计始终基于完整段落。"""
    if mode not in ("spec", "report"):
        raise ValueError(f"不支持的解析模式：{mode!r}")
    try:
        doc = docx_reader.read_docx(path, mode="spec")
    except docx_reader.READ_ERRORS as exc:
        return docx_reader.build_failure(exc, extra=dict(_EMPTY_COMPACT))

    formats: dict[str, dict[str, Any]] = {}
    format_ids: dict[str, str] = {}
    counts: dict[str, int] = {}
    objects: list[dict[str, Any]] = []

    for obj in docx_reader.iter_parsed_objects(doc):
        kind = obj["type"]
        counts[kind] = counts.get(kind, 0) + 1
        loc = _compact_location(obj["location"], obj["id"])
        if kind != "paragraph":
            item = {k: v for k, v in obj.items() if k not in ("headers", "location", "writable")}
            if loc:
                item["location"] = loc
            objects.append(item)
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
        if mode == "report" and "header" in loc:
            loc["header"] = loc["header"][:PREVIEW_LIMIT]
        item = {
            "id": obj["id"],
            "type": kind,
            "format_id": fid,
            "text": preview,
        }
        if loc:
            item["location"] = loc
        if preview != text:
            item["truncated"] = True
            item["total_chars"] = len(text)
        style = {
            k: v
            for k, v in obj["style"].items()
            if (v and k != "chain") or (k == "outline_level" and v == 0)
        }
        if style.get("style_name") == style.get("style_id"):
            style.pop("style_name", None)
        if style:
            item["style"] = style
        flags = [k for k, v in obj["flags"].items() if v is True]
        if flags:
            item["flags"] = flags
        if not obj["writable"]:
            item["writable"] = False
        if obj["protection"]:
            item["protection"] = obj["protection"]
        objects.append(item)

    return {
        **docx_reader.build_view_meta(doc),
        "summary": {"counts": counts, "unique_formats": len(formats)},
        "formats": formats,
        "objects": objects,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="只读 DOCX/DOC 简单读取工具（精简对象视图与格式去重）")
    parser.add_argument("path", help="输入 .docx 或 .doc 文件路径")
    parser.add_argument(
        "--mode",
        choices=("spec", "report"),
        default="report",
        help=f"读取模式：report（每段最多预览 {PREVIEW_LIMIT} 字）或 spec（保留全文）",
    )
    parser.add_argument("--snapshot", type=Path, help="仅旧版报告：保存本次转换底稿至新的 .docx")
    args = parser.parse_args(argv)
    try:
        if args.snapshot is not None and (
            Path(args.path).suffix.lower() != ".doc" or args.snapshot.suffix.lower() != ".docx"
            or ":" in args.snapshot.name or args.snapshot.is_symlink()
        ):
            raise ValueError("工作底稿仅适用于旧版 .doc 输入，须指定新 .docx 路径")
        with docx_reader.open_docx_path(args.path) as target_path:
            output = read(target_path, args.mode)
            if args.snapshot is not None and output["status"] != "failed":
                data = target_path.read_bytes()
                with args.snapshot.open("xb") as dest:
                    dest.write(data)
                output["snapshot"] = str(args.snapshot.resolve())
    except docx_reader.READ_ERRORS as exc:
        output = docx_reader.build_failure(exc, extra=dict(_EMPTY_COMPACT))
    return docx_reader.emit_json(output)


if __name__ == "__main__":
    raise SystemExit(main())
