"""Local, sample-only DOCX probe. Python 3.8+ standard library."""
import argparse
import json
from pathlib import Path
import platform
import secrets
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile

SAMPLE = Path(__file__).resolve().parents[1] / "assets" / "sample.docx"
DOC = "word/document.xml"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def read_values(xml):
    root = ET.fromstring(xml)
    p = root.find(W + "body").findall(W + "p")[2]
    halves = p.find("./" + W + "r/" + W + "rPr/" + W + "sz")
    indent = p.find("./" + W + "pPr/" + W + "ind")
    return {"preview": "".join(p.itertext())[:40],
            "size_pt": int(halves.get(W + "val")) / 2,
            "indent_chars": int(indent.get(W + "firstLineChars")) / 100}


def apply_copy(mode, folder, original):
    # Edit only two known unique attributes in the bundled fixture.
    # Keep all original namespaces, other OOXML parts and formatting intact.
    expected = dict(original)
    with ZipFile(SAMPLE) as src:
        xml = src.read(DOC)
        if mode in ("size", "both"):
            old = b'<w:sz w:val="21"'
            if xml.count(old) != 1:
                raise ValueError("unexpected sample size")
            xml = xml.replace(old, b'<w:sz w:val="24"')
            expected["size_pt"] = 12
        if mode in ("indent", "both"):
            old = b'w:firstLineChars="0"'
            if xml.count(old) != 1:
                raise ValueError("unexpected sample indent")
            xml = xml.replace(old, b'w:firstLineChars="200"')
            expected["indent_chars"] = 2
        if read_values(xml) != expected:
            raise ValueError("unexpected change before save")
        if not folder.is_dir():
            raise ValueError("choose an existing output folder")
        target = folder.resolve() / ("HAUT-demo-" + mode + "-" + secrets.token_hex(4) + ".docx")
        with ZipFile(target, "x") as dest:
            for item in src.infolist():
                dest.writestr(item, xml if item.filename == DOC else src.read(item))
    with ZipFile(target) as out, ZipFile(SAMPLE) as src:
        after = read_values(out.read(DOC))
        if (after != expected or out.testzip() or src.namelist() != out.namelist()
                or out.read(DOC) != xml
                or any(src.read(n) != out.read(n) for n in src.namelist() if n != DOC)):
            raise ValueError("output verification failed")
    return {"output": str(target), "after": after, "verified": True}


def main():
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="action", required=True)
    sub.add_parser("check")
    write = sub.add_parser("apply")
    write.add_argument("mode", choices=["size", "indent", "both"])
    write.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    with ZipFile(SAMPLE) as src:
        before = read_values(src.read(DOC))
    result = {"run_id": secrets.token_hex(4), "python": platform.python_version(),
              "before": before}
    if args.action == "apply":
        result.update(apply_copy(args.mode, args.out, before))
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    main()
