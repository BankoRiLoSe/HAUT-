"""只读 DOCX/DOC 精确读取工具：按对象编号返回全文、文字片段格式来源与修订明细。仅依赖 Python 3.10+ 标准库。"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

import docx_reader


def read_detail(path: str | Path, ids: list[str]) -> dict[str, Any]:
    """按首次请求顺序返回去重后的完整对象、格式来源和修订记录。"""
    if not ids or isinstance(ids, str) or any(not isinstance(i, str) or not i.strip() for i in ids):
        raise ValueError("请提供非空对象编号列表")
    requested = dict.fromkeys(ids)
    try:
        doc = docx_reader.read_docx(path, mode="spec")
    except docx_reader.READ_ERRORS as exc:
        return docx_reader.build_failure(exc)

    found = {o["id"]: o for o in docx_reader.iter_parsed_objects(doc) if o["id"] in requested}
    missing = [i for i in requested if i not in found]
    if missing:
        raise ValueError("对象编号不存在：" + ", ".join(missing))
    return {**docx_reader.build_view_meta(doc), "objects": [found[i] for i in requested]}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="只读 DOCX/DOC 精确读取工具（按对象编号查询原文与格式来源）")
    parser.add_argument("path", help="输入 .docx 或 .doc 文件路径")
    parser.add_argument("--ids", required=True, help="待读取的对象编号，用逗号分隔（例如 p:1,t:1/r:1/c:1/p:1）")
    args = parser.parse_args(argv)
    ids = [i.strip() for i in args.ids.split(",")]
    if not all(ids):
        parser.error("--ids 中的对象编号不能为空")
    try:
        with docx_reader.open_docx_path(args.path) as target_path:
            try:
                output = read_detail(target_path, ids)
            except ValueError as exc:
                output = docx_reader.build_failure(exc, code="invalid_id")
    except docx_reader.READ_ERRORS as exc:
        output = docx_reader.build_failure(exc)
    return docx_reader.emit_json(output)


if __name__ == "__main__":
    raise SystemExit(main())
