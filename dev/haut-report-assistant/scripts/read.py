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
        item: dict[str, Any] = {
            "id": obj["id"],
            "type": kind,
            "location": location,
            "format_id": fid,
            "text": preview,
            "truncated": preview != text,
            "total_chars": len(text),
            "style": {
                k: v
                for k, v in obj["style"].items()
                if (v and k != "chain") or (k == "outline_level" and v == 0)
            },
            "flags": [k for k, v in obj["flags"].items() if v is True],
            "writable": obj["writable"],
        }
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
    args = parser.parse_args(argv)
    try:
        with docx_reader.open_docx_path(args.path) as target_path:
            output = read(target_path, args.mode)
    except docx_reader.READ_ERRORS as exc:
        output = docx_reader.build_failure(exc, extra=dict(_EMPTY_COMPACT))
    return docx_reader.emit_json(output)


if __name__ == "__main__":
    raise SystemExit(main())
