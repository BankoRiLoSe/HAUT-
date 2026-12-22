"""开发用的入口，不随技能分发。"""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from datetime import datetime
import sys
import unittest

ROOT = Path(__file__).resolve().parent
SKILL = ROOT / "haut-report-assistant"
sys.path.insert(0, str(SKILL / "scripts"))
import report

DOC = SKILL / "assets/demo.docx"
RULES = SKILL / "references/demo.json"
FILES = (
    "SKILL.md",
    "assets/demo.docx",
    "references/AGENTS.md",
    "references/demo.json",
    "references/format-guide.md",
    "references/format-template.json",
    "scripts/docx_reader.py",
    "scripts/read.py",
    "scripts/read_detail.py",
    "scripts/rules.py",
    "scripts/report.py",
)


def demo():
    rule = report.get_rules(RULES)
    check = report.inspect(DOC.read_bytes(), rule)[2]
    print(f"HAUT 开发演示  |  {rule['source']}  |  目标 {rule['size_pt']} 磅")
    for p in check["paragraphs"]:
        value = p.get("reason") or f"{p['size_pt']} 磅"
        print(f"第 {p['id']} 段  {p['preview']}  [{value}]")
    options = [p["id"] for p in check["paragraphs"] if p["status"] == "different"]
    if not options:
        print("没有可改项。")
        return
    reply = input(f"可改段号 {options}，用空格分隔。直接回车取消 > ").strip()
    if not reply:
        return
    ids = list(map(int, reply.split()))
    if not set(ids) <= set(options):
        raise ValueError("请选择列表中可改的段号")
    print(f"只改第 {sorted(set(ids))} 段，保留 {sorted(set(options)-set(ids))}。")
    if input("输入 y 生成副本，其他输入取消 > ").strip().lower() != "y":
        return
    folder = ROOT / "out"
    folder.mkdir(exist_ok=True)
    path = folder / datetime.now().strftime("demo-%Y%m%d-%H%M%S-%f.docx")
    result = report.apply(DOC.read_bytes(), report.get_rules(RULES), check["revision"], ids, path)
    for p in result["paragraphs"]:
        if p["id"] in options:
            print(f"复查第 {p['id']} 段  {p['size_pt']} 磅")
    print("已生成", result["output"])


def test():
    suite = unittest.defaultTestLoader.discover(str(ROOT / "tests"))
    if not suite.countTestCases() or not unittest.TextTestRunner(verbosity=2).run(suite).wasSuccessful():
        raise SystemExit(1)


def pack():
    test()
    missing = [name for name in FILES if not (SKILL / name).is_file()]
    if missing:
        raise FileNotFoundError(f"缺少打包资源: {', '.join(missing)}")
    path = ROOT / "dist" / (SKILL.name + ".zip")
    path.parent.mkdir(exist_ok=True)
    with ZipFile(path, "w", ZIP_DEFLATED) as z:
        for name in FILES:
            z.write(SKILL / name, name)
    with ZipFile(path) as z:
        if z.testzip() or set(z.namelist()) != set(FILES):
            raise ValueError("压缩包复查失败")
    print("可导入 WorkBuddy", path)


if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else "demo"
    actions = {"demo": demo, "test": test, "pack": pack}
    if cmd not in actions:
        sys.exit("run.cmd demo | test | pack")
    try:
        actions[cmd]()
    except (ValueError, OSError) as error:
        sys.exit(str(error))
