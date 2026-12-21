"""DOCX 正文字号演示。只写入用户明确选择的普通段落。"""
import argparse
import hashlib
import io
import json
import sys
from pathlib import Path
from xml.dom import minidom
from zipfile import BadZipFile, ZipFile

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MAIN = "word/document.xml"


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


def get_rules(path):
    rule = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(rule, dict) or set(rule) != {"source", "size_pt"}:
        raise ValueError("本版规则只接受 source 和 size_pt 两个字段")
    size = rule.get("size_pt")
    if not isinstance(rule.get("source"), str) or not rule["source"].strip():
        raise ValueError("规则需要提供 source 来源")
    if type(size) not in (int, float) or not 1 <= size <= 1638 or size * 2 % 1:
        raise ValueError("size_pt 应为 1 至 1638 之间的整数或半磅数值")
    return rule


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


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="cmd", required=True)
    for cmd in ("check", "apply"):
        action = sub.add_parser(cmd)
        action.add_argument("docx", type=Path)
        action.add_argument("--rules", type=Path, required=True)
    action.add_argument("--revision", required=True)
    action.add_argument("--ids", type=int, nargs="+", required=True)
    action.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    if args.docx.suffix.lower() != ".docx":
        raise ValueError("仅支持 DOCX 文件")
    raw = args.docx.read_bytes()
    rule = get_rules(args.rules)
    if args.cmd == "check":
        result = inspect(raw, rule)[2]
    else:
        result = apply(raw, rule, args.revision, args.ids, args.out)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    try:
        main()
    except (OSError, BadZipFile, KeyError, ValueError) as error:
        sys.exit(str(error))
