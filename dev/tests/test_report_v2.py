import hashlib
import io
import json
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1] / "haut-report-assistant"
sys.path.insert(0, str(ROOT / "scripts"))
import report  # noqa: E402

W_NS = report.W
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W = "{" + W_NS + "}"

STYLES_XML = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{W_NS}">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>
        <w:sz w:val="24"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:pPr>
      <w:spacing w:line="240" w:lineRule="auto"/>
      <w:jc w:val="left"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="微软雅黑"/>
      <w:sz w:val="21"/>
    </w:rPr>
  </w:style>
</w:styles>
""".encode("utf-8")

HEADER_XML = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="{W_NS}">
  <w:p>
    <w:r><w:t>数据库课程设计</w:t></w:r>
  </w:p>
</w:hdr>
""".encode("utf-8")

FOOTER_XML = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="{W_NS}">
  <w:p>
    <w:r><w:t>第 1 页</w:t></w:r>
  </w:p>
</w:ftr>
""".encode("utf-8")

RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>
""".encode("utf-8")


def _make_docx(body_inner: str) -> bytes:
    doc_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}">
  <w:body>
    {body_inner}
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId1"/>
      <w:footerReference w:type="default" r:id="rId2"/>
    </w:sectPr>
  </w:body>
</w:document>
""".encode("utf-8")
    buf = io.BytesIO()
    with ZipFile(buf, "w") as zf:
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/styles.xml", STYLES_XML)
        zf.writestr("word/header1.xml", HEADER_XML)
        zf.writestr("word/footer1.xml", FOOTER_XML)
        zf.writestr("word/_rels/document.xml.rels", RELS_XML)
    return buf.getvalue()


def _make_rules(body_fmt: dict, extra_objects: dict | None = None) -> dict:
    objects = {"body": {"format": body_fmt}}
    if extra_objects:
        objects.update(extra_objects)
    evidences = []
    idx = 1
    for oid, secs in objects.items():
        for sec, props in secs.items():
            for key, val in props.items():
                evidences.append(
                    {
                        "id": f"ev-{idx}",
                        "object_id": oid,
                        "section": sec,
                        "key": key,
                        "value": val,
                        "raw": str(val),
                        "origin": "explicit",
                        "source": "测试规范",
                        "locator": f"第{idx}条",
                        "overridden_by": None,
                    }
                )
                idx += 1
    return {"objects": objects, "evidences": evidences, "conflicts": []}


class TestReportV2(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = Path(tmp.name)

    def test_sdt_selection(self):
        para = """<w:p><w:r><w:rPr>
          <w:rFonts w:asciiTheme="minorAscii" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cs="Arial"/>
          <w:color w:val="FF0000" w:themeColor="accent1" w:themeTint="88"/>
        </w:rPr><w:t>同文</w:t></w:r></w:p>"""
        table = f"<w:tbl><w:tr><w:tc>{para}</w:tc></w:tr></w:tbl>"
        raw = _make_docx(f"{para}<w:sdt><w:sdtContent>{table}</w:sdtContent></w:sdt>{table}")
        rules = _make_rules({"font_zh": "宋体", "font_en": "Times New Roman", "color": "000000"})
        cell = "t:1/r:1/c:1/p:1"
        targets = {"p:1": "body", cell: "body", "t:2/r:1/c:1/p:1": "body"}
        before = report.check_v2(raw, rules, targets)
        out = self.tmp / "cell.docx"
        result = report.apply_v2(raw, rules, before["revision"], [cell], out, targets)
        self.assertEqual(result["changed"], [cell])
        with ZipFile(io.BytesIO(raw)) as src, ZipFile(out) as dst:
            old = list(ET.fromstring(src.read(report.MAIN)).iter(W + "p"))
            new = list(ET.fromstring(dst.read(report.MAIN)).iter(W + "p"))
            for i in (0, 2):
                self.assertEqual(ET.tostring(new[i]), ET.tostring(old[i]))
            self.assertEqual(dst.read("word/styles.xml"), STYLES_XML)
            self.assertEqual(new[1].find(".//" + W + "rFonts").attrib, {
                W + "eastAsia": "宋体", W + "ascii": "Times New Roman",
                W + "hAnsi": "Times New Roman", W + "cs": "Arial"})
            self.assertEqual(new[1].find(".//" + W + "color").attrib, {W + "val": "000000"})

    def test_failed_no_write(self):
        rules = _make_rules({"size_pt": 12})
        para = "<w:p><w:r><w:t>同文</w:t></w:r></w:p>"
        locked = f"""<w:sdt><w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr>
          <w:sdtContent>{para}</w:sdtContent></w:sdt>{para}"""
        for body, status in ((f"<w:unknown>{para}</w:unknown>", "failed"), (locked, "success"),
                             ("<w:p><w:r><w:t>正文</w:t><w:object/></w:r></w:p>", "partial")):
            with self.subTest(status=status):
                raw = _make_docx(body)
                targets = {"p:1": "body"}
                before = report.check_v2(raw, rules, targets)
                self.assertEqual(before["status"], status)
                with self.assertRaises(ValueError):
                    report.apply_v2(raw, rules, before["revision"], ["p:1"], self.tmp / "bad.docx", targets)
        self.assertEqual(list(self.tmp.iterdir()), [])

    def test_old_token(self):
        raw = _make_docx("<w:p><w:r><w:t>正文</w:t></w:r></w:p>")
        rules = _make_rules({"size_pt": 12})
        targets = {"p:1": "body"}
        before = report.check_v2(raw, rules, targets)
        legacy = hashlib.sha256(b"\0".join([raw] + [
            json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode()
            for value in (before["rules"], targets)
        ])).hexdigest()
        out = self.tmp / "old.docx"
        for token, mapping in ((legacy, targets), (before["revision"], {"p:1": "code"})):
            with self.assertRaisesRegex(ValueError, "重新检查"):
                report.apply_v2(raw, rules, token, ["p:1"], out, mapping)
            self.assertFalse(out.exists())

    def test_partial_selection(self):
        raw = _make_docx("""<w:p><w:r><w:t>可改</w:t></w:r></w:p>
          <w:p><w:r><w:t>嵌入</w:t><w:object/></w:r></w:p>
          <w:p><w:r><w:t>缺图</w:t><w:drawing>
            <a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="missing"/>
          </w:drawing></w:r></w:p><w:p><w:r><w:t>未选</w:t></w:r></w:p>""")
        rules = _make_rules({"size_pt": 12})
        targets = {f"p:{i}": "body" for i in range(1, 5)}
        before = report.check_v2(raw, rules, targets)
        self.assertEqual(before["status"], "partial")
        self.assertIn("lost_image", {w["code"] for w in before["warnings"]})
        out = self.tmp / "partial.docx"
        result = report.apply_v2(raw, rules, before["revision"], ["p:1", "p:2", "p:3"], out, targets)
        self.assertEqual(result["changed"], ["p:1"])
        self.assertEqual(result["status"], "partial")
        self.assertEqual(result["warnings"], before["warnings"])
        self.assertEqual({s["node_id"] for s in result["skipped"] if s["reason"]}, {"p:2", "p:3"})
        with ZipFile(io.BytesIO(raw)) as src, ZipFile(out) as dst:
            old = list(ET.fromstring(src.read(report.MAIN)).iter(W + "p"))
            new = list(ET.fromstring(dst.read(report.MAIN)).iter(W + "p"))
            self.assertEqual(new[0].find(".//" + W + "sz").get(W + "val"), "24")
            self.assertEqual(list(map(ET.tostring, new[1:])), list(map(ET.tostring, old[1:])))

    def test_survival(self):
        original = _make_docx("""<w:sdt><w:sdtContent><w:p><w:r><w:t>开头</w:t></w:r></w:p></w:sdtContent></w:sdt>
          <w:p/><w:p/><w:p><w:r><w:t>修改</w:t></w:r></w:p>
          <w:p><w:r><w:t>keep</w:t></w:r></w:p><w:opaque/>""")
        buf = io.BytesIO()
        with ZipFile(io.BytesIO(original)) as src, ZipFile(buf, "w") as dst:
            for name in src.namelist():
                dst.writestr(name.replace("footer1.xml", "custom.xml"),
                             src.read(name).replace(b"footer1.xml", b"custom.xml"))
            dst.writestr("unknown.bin", b"opaque")
        raw = buf.getvalue()
        rules = _make_rules({"size_pt": 12})
        targets = {"p:4": "body", "p:5": "body"}
        before = report.check_v2(raw, rules, targets)
        args = (raw, rules, before["revision"], ["p:2", "p:4"])
        out = self.tmp / "survival.docx"
        result = report.apply_v2(*args, out, targets)
        self.assertEqual(result["deleted"], ["p:2"])
        with ZipFile(out) as dst:
            ps = list(ET.fromstring(dst.read(report.MAIN)).iter(W + "p"))
            self.assertEqual(["".join(p.itertext()) for p in ps], ["开头", "", "修改", "keep"])
            self.assertEqual(ps[2].find(".//" + W + "sz").get(W + "val"), "24")
            self.assertEqual(dst.read("word/custom.xml"), FOOTER_XML)
            self.assertEqual(dst.read("unknown.bin"), b"opaque")
        for part, marker in (("word/custom.xml", b""), ("unknown.bin", b""),
                             (report.MAIN, b"keep"), (report.MAIN, b"<w:opaque/>")):
            with self.subTest(part=part, marker=marker):
                def tamper(src, dst, xml):
                    for name in src.namelist():
                        data = xml if name == report.MAIN else src.read(name)
                        if name == part:
                            data = data.replace(marker, b"") if marker else data + b"!"
                        dst.writestr(name, data)

                bad = self.tmp / "tampered.docx"
                with mock.patch.object(report, "_copy_docx_parts", side_effect=tamper):
                    with self.assertRaises(ValueError):
                        report.apply_v2(*args, bad, targets)
                self.assertFalse(bad.exists())

    def test_values_match_tolerances_and_unit_mismatch(self):
        self.assertTrue(report.values_match("margin_cm", 3.175, 3.18))
        self.assertTrue(report.values_match("length_cm", 1.01, 1.0))
        self.assertFalse(report.values_match("length_cm", 1.03, 1.0))
        self.assertFalse(report.values_match("indent_chars", 1.72, 2.0))
        self.assertTrue(report.values_match("indent_chars", 1.96, 2.0))
        self.assertFalse(report.values_match("size_pt", 10.5, 12))
        self.assertTrue(report.values_match("size_pt", 12.0, 12))
        self.assertFalse(report.values_match("size_pt", True, 1))
        self.assertFalse(report.values_match("size_pt", None, 12))
        self.assertTrue(report.values_match("line_pt", 20.04, 20.0))
        self.assertFalse(report.values_match("line_pt", 20.1, 20.0))
        self.assertTrue(report.values_match("space_pt", 5.96, 6.0))
        self.assertTrue(report.values_match("line_mult", 1.505, 1.5))
        self.assertTrue(report.values_match("line_mult", 1.51, 1.5))
        self.assertFalse(report.values_match("line_mult", 1.52, 1.5))
        with self.assertRaises(ValueError):
            report.values_match("unknown_unit", 1, 1)

        # 行单位段距（0.5 行）对照 6 磅目标 -> 标为 needs_confirm，不得估算换算
        raw = _make_docx(
            """
            <w:p>
              <w:pPr><w:spacing w:beforeLines="50" w:after="120"/></w:pPr>
              <w:r><w:t>单位不一致段落</w:t></w:r>
            </w:p>
            """
        )
        rules_doc = _make_rules(
            {
                "space_before": {"pt": 6},
                "space_after": {"pt": 6},
            }
        )
        result = report.check_v2(raw, rules_doc, targets={"p:1": "body"})
        by_key = {i["key"]: i for i in result["issues"]}
        self.assertEqual(by_key["space_before"]["status"], "needs_confirm")
        self.assertEqual(by_key["space_before"]["actual"]["lines_100"], 50)
        self.assertEqual(by_key["space_after"]["status"], "match")

    def test_selective_p0_multi_attr_edit_preserves_unselected_styles_and_inline_bold(self):
        raw = _make_docx(
            """
            <w:p>
              <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
              <w:r><w:t>第一章 绪论</w:t></w:r>
            </w:p>
            <w:p>
              <w:pPr>
                <w:spacing w:before="60" w:after="60" w:line="240" w:lineRule="auto"/>
                <w:ind w:firstLineChars="172"/>
                <w:jc w:val="left"/>
              </w:pPr>
              <w:r><w:t>第2段正文</w:t></w:r>
            </w:p>
            <w:p>
              <w:pPr>
                <w:spacing w:line="240" w:lineRule="auto"/>
                <w:ind w:firstLineChars="172"/>
              </w:pPr>
              <w:r><w:t>第3段不改</w:t></w:r>
            </w:p>
            <w:p>
              <w:pPr>
                <w:spacing w:before="100" w:after="100" w:line="300" w:lineRule="auto"/>
                <w:ind w:left="283" w:right="283" w:firstLineChars="100"/>
                <w:jc w:val="center"/>
              </w:pPr>
              <w:r><w:rPr><w:color w:val="FF0000"/><w:sz w:val="28"/></w:rPr><w:t>普通文字</w:t></w:r>
              <w:r><w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="28"/></w:rPr><w:t>加粗文字</w:t></w:r>
            </w:p>
            """
        )
        # 不设置 bold，验证 p:4 局部加粗保留
        rules_doc = _make_rules(
            {
                "font_zh": "宋体",
                "font_en": "Times New Roman",
                "size_pt": 12,
                "color": "000000",
                "alignment": "both",
                "left_indent": {"cm": 0.0},
                "right_indent": {"cm": 0.0},
                "special_indent": {"type": "firstLine", "chars": 2.0},
                "line_spacing": {"type": "multiple", "value": 1.5},
                "space_before": {"pt": 0},
                "space_after": {"pt": 0},
            }
        )
        targets = {"p:2": "body", "p:3": "body", "p:4": "body"}
        before = report.check_v2(raw, rules_doc, targets=targets)
        out = self.tmp / "edited_p2_p4.docx"
        after = report.apply_v2(
            raw, rules_doc, before["revision"], ["p:2", "p:4"], out, targets=targets
        )
        self.assertTrue(after["verified"])
        self.assertEqual(after["changed"], ["p:2", "p:4"])
        self.assertTrue(out.exists())

        with ZipFile(io.BytesIO(raw)) as src, ZipFile(out) as dst:
            self.assertEqual(src.read("word/styles.xml"), dst.read("word/styles.xml"))
            self.assertEqual(src.read("word/header1.xml"), dst.read("word/header1.xml"))
            self.assertEqual(src.read("word/footer1.xml"), dst.read("word/footer1.xml"))
            old_ps = ET.fromstring(src.read("word/document.xml")).find(W + "body").findall(W + "p")
            new_ps = ET.fromstring(dst.read("word/document.xml")).find(W + "body").findall(W + "p")
            # 第 3 段 XML 完全未变
            self.assertEqual(ET.tostring(old_ps[2]), ET.tostring(new_ps[2]))
            # 第 4 段第二个 Run 的局部加粗 w:b 保留，且 rPr 遵循 rFonts -> b -> color -> sz 顺序
            p4_runs = new_ps[3].findall(W + "r")
            bold_rpr = p4_runs[1].find(W + "rPr")
            tags = [el.tag.split("}")[-1] for el in bold_rpr]
            self.assertIn("b", tags)
            self.assertLess(tags.index("rFonts"), tags.index("b"))
            self.assertLess(tags.index("b"), tags.index("color"))
            self.assertLess(tags.index("color"), tags.index("sz"))

    def test_empty_selection_and_already_matching_rejected_without_writes(self):
        raw = _make_docx(
            """
            <w:p>
              <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>已匹配段落</w:t></w:r>
            </w:p>
            """
        )
        rules_doc = _make_rules({"size_pt": 12})
        targets = {"p:1": "body"}
        before = report.check_v2(raw, rules_doc, targets=targets)
        out = self.tmp / "should_not_exist.docx"

        with self.assertRaises(ValueError):
            report.apply_v2(raw, rules_doc, before["revision"], [], out, targets=targets)
        with self.assertRaises(ValueError):
            report.apply_v2(raw, rules_doc, before["revision"], ["p:1"], out, targets=targets)
        self.assertFalse(out.exists())

    def test_invalid_inputs_readonly_header_footer_and_existing_output(self):
        raw = _make_docx(
            """
            <w:p>
              <w:r><w:rPr><w:sz w:val="21"/></w:rPr><w:t>正文</w:t></w:r>
            </w:p>
            """
        )
        rules_doc = _make_rules({"size_pt": 12})
        out = self.tmp / "out.docx"

        # 未知 object_id
        with self.assertRaises(ValueError):
            report.check_v2(raw, rules_doc, targets={"p:1": "nonexistent_object"})

        # 过期 revision
        before = report.check_v2(raw, rules_doc, targets={"p:1": "body"})
        with self.assertRaises(ValueError):
            report.apply_v2(raw, rules_doc, "stale-rev", ["p:1"], out, targets={"p:1": "body"})

        # header/footer 在 targets 中被标为只读并拒写
        hf_targets = {"hdr:1/p:1": "header", "ftr:1/p:1": "footer", "p:1": "body"}
        hf_check = report.check_v2(raw, rules_doc, targets=hf_targets)
        statuses = {i["node_id"]: i["status"] for i in hf_check["issues"]}
        self.assertEqual(statuses["hdr:1/p:1"], "readonly_protected")
        self.assertEqual(statuses["ftr:1/p:1"], "readonly_protected")
        with self.assertRaises(ValueError):
            report.apply_v2(raw, rules_doc, hf_check["revision"], ["hdr:1/p:1"], out, targets=hf_targets)
        with self.assertRaises(ValueError):
            report.apply_v2(raw, rules_doc, hf_check["revision"], ["ftr:1/p:1"], out, targets=hf_targets)

        # 未提供 targets 时直接传入 hdr:1/p:1 或 ftr:1/p:1 也必须拒绝
        no_t_check = report.check_v2(raw, rules_doc)
        with self.assertRaises(ValueError):
            report.apply_v2(raw, rules_doc, no_t_check["revision"], ["hdr:1/p:1"], out)
        with self.assertRaises(ValueError):
            report.apply_v2(raw, rules_doc, no_t_check["revision"], ["ftr:1/p:1"], out)
        self.assertFalse(out.exists())

        # 输出文件已存在时抛 FileExistsError 且保留原内容
        out.write_bytes(b"keep-me")
        with self.assertRaises(FileExistsError):
            report.apply_v2(raw, rules_doc, before["revision"], ["p:1"], out, targets={"p:1": "body"})
        self.assertEqual(out.read_bytes(), b"keep-me")

    def test_reread_called_exact_once_and_cli_routing(self):
        raw = _make_docx(
            """
            <w:p>
              <w:r><w:rPr><w:sz w:val="21"/></w:rPr><w:t>第一段</w:t></w:r>
            </w:p>
            """
        )
        rules_doc = _make_rules({"size_pt": 12})
        targets = {"p:1": "body"}
        before = report.check_v2(raw, rules_doc, targets=targets)
        out = self.tmp / "verified.docx"

        # 统计 apply_v2 内对 check_v2 的调用：1 次修改前检查 + 1 次写后复查（=2 total，其中写后复查恰好 1 次）
        real_check = report.check_v2
        calls = []

        def spy_check(data, rdoc, targets=None):
            calls.append(data)
            return real_check(data, rdoc, targets=targets)

        with mock.patch.object(report, "check_v2", side_effect=spy_check):
            report.apply_v2(raw, rules_doc, before["revision"], ["p:1"], out, targets=targets)
        self.assertEqual(len(calls), 2)
        self.assertEqual(calls[0], raw)
        self.assertNotEqual(calls[1], raw)
        self.assertEqual(calls[1], out.read_bytes())

        # CLI 路由：v0.1 规则且无 --targets 走 v0.1；v0.2 或带 --targets 走 v0.2
        docx_path = self.tmp / "cli.docx"
        docx_path.write_bytes(raw)
        v1_rules_path = self.tmp / "v1_rules.json"
        v1_rules_path.write_text(json.dumps({"source": "演示", "size_pt": 12}), encoding="utf-8")
        v2_rules_path = self.tmp / "v2_rules.json"
        v2_rules_path.write_text(json.dumps(rules_doc, ensure_ascii=False), encoding="utf-8")
        targets_path = self.tmp / "targets.json"
        targets_path.write_text(json.dumps(targets), encoding="utf-8")

        buf_v1 = io.StringIO()
        with redirect_stdout(buf_v1):
            report.main(["check", str(docx_path), "--rules", str(v1_rules_path)])
        v1_out = json.loads(buf_v1.getvalue())
        self.assertIn("paragraphs", v1_out)

        buf_v2 = io.StringIO()
        with redirect_stdout(buf_v2):
            report.main(
                ["check", str(docx_path), "--rules", str(v2_rules_path), "--targets", str(targets_path)]
            )
        v2_out = json.loads(buf_v2.getvalue())
        self.assertIn("issues", v2_out)
        self.assertIn("summary", v2_out)

        # CLI v0.2 apply 接受字符串节点 ID（p:1）
        cli_out = self.tmp / "cli_v2_out.docx"
        buf_apply = io.StringIO()
        with redirect_stdout(buf_apply):
            report.main(
                [
                    "apply",
                    str(docx_path),
                    "--rules",
                    str(v2_rules_path),
                    "--targets",
                    str(targets_path),
                    "--revision",
                    v2_out["revision"],
                    "--ids",
                    "p:1",
                    "--out",
                    str(cli_out),
                ]
            )
        applied_out = json.loads(buf_apply.getvalue())
        self.assertTrue(applied_out["verified"])
        self.assertEqual(applied_out["changed"], ["p:1"])

    def test_p1_checks_detect_blanks_pagination_caption_numbering_and_toc(self):
        raw = _make_docx(
            """
            <w:p>
              <w:r><w:t>1 系统概述</w:t></w:r>
              <w:r><w:tab/></w:r>
              <w:r><w:t>1</w:t></w:r>
            </w:p>
            <w:p>
              <w:r><w:t>2 设计方案......5</w:t></w:r>
            </w:p>
            <w:p>
              <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
              <w:r><w:t>1需求分析</w:t></w:r>
            </w:p>
            <w:p/>
            <w:p><w:r><w:t xml:space="preserve">   </w:t></w:r></w:p>
            <w:p/>
            <w:p>
              <w:r><w:t>图 1-1 系统架构</w:t></w:r>
            </w:p>
            <w:p>
              <w:r><w:drawing/></w:r>
            </w:p>
            <w:tbl>
              <w:tr><w:tc><w:p><w:r><w:t>单元格</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            <w:p>
              <w:r><w:t>表 1-1 字段说明</w:t></w:r>
            </w:p>
            <w:p>
              <w:pPr><w:pageBreakBefore/><w:outlineLvl w:val="0"/></w:pPr>
              <w:r><w:t>2 设计方案</w:t></w:r>
            </w:p>
            """
        )
        rules_doc = _make_rules(
            {},
            extra_objects={
                "heading_1": {
                    "format": {
                        "page_break_before": True,
                    },
                    "constraints": {
                        "number_pattern": r"^\d+\s+\S+",
                        "number_title_gap": 1,
                        "toc_entry": True,
                    },
                },
                "toc_body": {
                    "constraints": {
                        "toc_entry": True,
                    }
                },
                "figure_caption": {
                    "constraints": {
                        "caption_position": "below",
                    }
                },
                "table_caption": {
                    "constraints": {
                        "caption_position": "above",
                    }
                },
            },
        )
        targets = {
            "p:1": "toc_body",
            "p:2": "toc_body",
            "p:3": "heading_1",
            "p:7": "figure_caption",
            "p:8": "figure",
            "p:9": "table_caption",
            "p:10": "heading_1",
        }
        result = report.check_v2(raw, rules_doc, targets=targets)
        by_pair = {(i["node_id"], i["key"]): i for i in result["issues"]}

        # 3 个连续普通空段（p:4, p:5, p:6）均被报告为可选移除 P1 差异项
        for blank_id in ("p:4", "p:5", "p:6"):
            issue = by_pair[(blank_id, "consecutive_blank")]
            self.assertEqual(issue["status"], "different")
            self.assertEqual(issue["action"], "delete_blank")
            self.assertEqual(issue["actual"]["run_length"], 3)

        # H1 p:3 未开启 page_break_before，且缺失编号与标题间空格
        self.assertEqual(by_pair[("p:3", "page_break_before")]["status"], "different")
        self.assertFalse(by_pair[("p:3", "page_break_before")]["actual"])
        self.assertEqual(by_pair[("p:3", "number_title_gap")]["status"], "different")
        self.assertEqual(by_pair[("p:3", "number_title_gap")]["reason"], "missing_number_title_gap")
        self.assertEqual(by_pair[("p:3", "number_pattern")]["status"], "different")

        # H1 p:10 已开启 page_break_before 且编号间隔符合要求
        self.assertEqual(by_pair[("p:10", "page_break_before")]["status"], "match")
        self.assertEqual(by_pair[("p:10", "number_title_gap")]["status"], "match")
        self.assertEqual(by_pair[("p:10", "number_pattern")]["status"], "match")

        # 图题位于图片上方 -> 违规；表题位于表格下方 -> 违规
        self.assertEqual(by_pair[("p:7", "caption_position")]["status"], "different")
        self.assertEqual(by_pair[("p:7", "caption_position")]["reason"], "figure_caption_above_figure")
        self.assertEqual(by_pair[("p:9", "caption_position")]["status"], "different")
        self.assertEqual(by_pair[("p:9", "caption_position")]["reason"], "table_caption_below_table")

        # 目录条目与正文标题文字对应核验
        self.assertEqual(by_pair[("p:1", "toc_entry")]["status"], "different")
        self.assertEqual(by_pair[("p:1", "toc_entry")]["reason"], "toc_entry_mismatch")
        self.assertEqual(by_pair[("p:2", "toc_entry")]["status"], "match")

    def test_render_layout_constraints_always_needs_render_review(self):
        raw = _make_docx(
            """
            <w:p>
              <w:pPr><w:pageBreakBefore/><w:keepNext/><w:keepLines/><w:outlineLvl w:val="0"/></w:pPr>
              <w:r><w:t>1 绪论</w:t></w:r>
            </w:p>
            """
        )
        rules_doc = _make_rules(
            {},
            extra_objects={
                "heading_1": {
                    "format": {
                        "page_break_before": True,
                        "keep_with_next": True,
                        "keep_together": True,
                    },
                    "constraints": {
                        "starts_new_page": True,
                        "no_orphan_heading": True,
                        "heading_on_one_page": True,
                        "keep_on_page": True,
                    },
                }
            },
        )
        result = report.check_v2(raw, rules_doc, targets={"p:1": "heading_1"})
        by_key = {i["key"]: i for i in result["issues"]}

        # 3 个 OOXML 开关本身匹配
        for key in ("page_break_before", "keep_with_next", "keep_together"):
            self.assertEqual(by_key[key]["status"], "match")

        # 4 个真实渲染约束一律标为 needs_render_review，绝不计入 match
        render_keys = ("starts_new_page", "no_orphan_heading", "heading_on_one_page", "keep_on_page")
        for key in render_keys:
            self.assertEqual(by_key[key]["status"], "needs_render_review")
        self.assertEqual(result["summary"]["needs_render_review"], 4)
        self.assertEqual(result["summary"]["match"], 3)

    def test_all_11_protected_blank_tags_flagged_and_refused(self):
        tag_snippets = {
            "sectPr": "<w:p><w:pPr><w:sectPr/></w:pPr></w:p>",
            "br": "<w:p><w:r><w:br/></w:r></w:p>",
            "drawing": "<w:p><w:r><w:drawing/></w:r></w:p>",
            "pict": "<w:p><w:r><w:pict/></w:r></w:p>",
            "object": "<w:p><w:r><w:object/></w:r></w:p>",
            "fldChar": '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>',
            "instrText": "<w:p><w:r><w:instrText> PAGE </w:instrText></w:r></w:p>",
            "bookmarkStart": '<w:p><w:bookmarkStart w:id="0" w:name="bm1"/></w:p>',
            "bookmarkEnd": '<w:p><w:bookmarkEnd w:id="0"/></w:p>',
            "commentRangeStart": '<w:p><w:commentRangeStart w:id="0"/></w:p>',
            "commentRangeEnd": '<w:p><w:commentRangeEnd w:id="0"/></w:p>',
        }
        self.assertEqual(tuple(tag_snippets.keys()), report.PROTECTED_BLANK_TAGS)
        rules_doc = _make_rules({})

        for tag, snippet in tag_snippets.items():
            with self.subTest(tag=tag):
                raw = _make_docx(
                    f"""
                    <w:p/>
                    {snippet}
                    <w:p/>
                    <w:p><w:r><w:t>正文</w:t></w:r></w:p>
                    """
                )
                result = report.check_v2(raw, rules_doc)
                p2_issues = [i for i in result["issues"] if i["node_id"] == "p:2"]
                self.assertEqual(len(p2_issues), 1)
                self.assertEqual(p2_issues[0]["status"], "protected_blank")
                self.assertIn(tag, p2_issues[0]["actual"]["protected_tags"])
                self.assertEqual(result["summary"]["protected_blank"], 1)

                out = self.tmp / f"refused_{tag}.docx"
                with self.assertRaises(ValueError):
                    report.apply_v2(raw, rules_doc, result["revision"], ["p:2"], out)
                self.assertFalse(out.exists())

    def test_header_footer_tamper_rejected_without_output(self):
        raw = _make_docx(
            """
            <w:p>
              <w:r><w:rPr><w:sz w:val="21"/></w:rPr><w:t>待改正文</w:t></w:r>
            </w:p>
            """
        )
        rules_doc = _make_rules({"size_pt": 12})
        targets = {"p:1": "body"}
        before = report.check_v2(raw, rules_doc, targets=targets)

        for tamper_part in ("word/header1.xml", "word/footer1.xml", "word/styles.xml"):
            with self.subTest(part=tamper_part):
                out = self.tmp / f"tamper_{Path(tamper_part).stem}.docx"

                def bad_copy(src_zip, dest_zip, main_xml_bytes, _target=tamper_part):
                    for part in src_zip.infolist():
                        if part.filename == report.MAIN:
                            dest_zip.writestr(part, main_xml_bytes)
                        elif part.filename == _target:
                            dest_zip.writestr(part, src_zip.read(part) + b"<!--tampered-->")
                        else:
                            dest_zip.writestr(part, src_zip.read(part))

                with mock.patch.object(report, "_copy_docx_parts", side_effect=bad_copy):
                    with self.assertRaises(ValueError):
                        report.apply_v2(
                            raw, rules_doc, before["revision"], ["p:1"], out, targets=targets
                        )
                self.assertFalse(out.exists())

    def test_selective_blank_delete_pagination_edit_and_code_whitespace_preserved(self):
        raw = _make_docx(
            """
            <w:p>
              <w:pPr><w:jc w:val="left"/><w:outlineLvl w:val="0"/></w:pPr>
              <w:r><w:t>1 绪论</w:t></w:r>
            </w:p>
            <w:p/>
            <w:p><w:r><w:t xml:space="preserve">  </w:t></w:r></w:p>
            <w:p/>
            <w:p>
              <w:r><w:t xml:space="preserve">    def foo():   return 1  </w:t></w:r>
            </w:p>
            <w:p>
              <w:r><w:t>正文保持不变</w:t></w:r>
            </w:p>
            """
        )
        rules_doc = _make_rules(
            {},
            extra_objects={
                "heading_1": {
                    "format": {
                        "page_break_before": True,
                        "keep_with_next": True,
                        "keep_together": True,
                    },
                    "constraints": {
                        "starts_new_page": True,
                    },
                }
            },
        )
        targets = {"p:1": "heading_1", "p:5": "code", "p:6": "body"}
        before = report.check_v2(raw, rules_doc, targets=targets)
        out = self.tmp / "p1_applied.docx"

        after = report.apply_v2(
            raw, rules_doc, before["revision"], ["p:1", "p:3"], out, targets=targets
        )
        self.assertTrue(after["verified"])
        self.assertEqual(after["deleted"], ["p:3"])
        self.assertTrue(out.exists())

        with ZipFile(io.BytesIO(raw)) as src, ZipFile(out) as dst:
            self.assertEqual(src.read("word/styles.xml"), dst.read("word/styles.xml"))
            self.assertEqual(src.read("word/header1.xml"), dst.read("word/header1.xml"))
            self.assertEqual(src.read("word/footer1.xml"), dst.read("word/footer1.xml"))
            old_ps = ET.fromstring(src.read("word/document.xml")).find(W + "body").findall(W + "p")
            new_ps = ET.fromstring(dst.read("word/document.xml")).find(W + "body").findall(W + "p")
            # 删除 1 个空段后，总数严格减 1
            self.assertEqual(len(new_ps), len(old_ps) - 1)
            # 剩余 2 个普通空段（old p:2 -> new p:2, old p:4 -> new p:3）XML 完全未变
            self.assertEqual(ET.tostring(old_ps[1]), ET.tostring(new_ps[1]))
            self.assertEqual(ET.tostring(old_ps[3]), ET.tostring(new_ps[2]))
            # code 段（old p:5 -> new p:4）内部缩进与尾随空格原样保留
            self.assertEqual(ET.tostring(old_ps[4]), ET.tostring(new_ps[3]))
            code_text = new_ps[3].find(W + "r").find(W + "t").text
            self.assertEqual(code_text, "    def foo():   return 1  ")
            # body 段（old p:6 -> new p:5）XML 完全未变
            self.assertEqual(ET.tostring(old_ps[5]), ET.tostring(new_ps[4]))
            # p:1 pPr 遵循 ECMA-376 顺序：keepNext -> keepLines -> pageBreakBefore -> jc -> outlineLvl
            tags = [el.tag.split("}")[-1] for el in new_ps[0].find(W + "pPr")]
            self.assertEqual(tags, ["keepNext", "keepLines", "pageBreakBefore", "jc", "outlineLvl"])

        # 复查中 starts_new_page 仍为 needs_render_review
        p1_render = [i for i in after["issues"] if i["node_id"] == "p:1" and i["key"] == "starts_new_page"]
        self.assertEqual(len(p1_render), 1)
        self.assertEqual(p1_render[0]["status"], "needs_render_review")

    def test_surviving_sequence_verification_after_delete_and_header_footer_exact(self):
        # 构造含多页眉/页脚部件、表格、受保护空段与连续普通空段的报告
        header2_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="{W_NS}"><w:p><w:r><w:t>第二页眉</w:t></w:r></w:p></w:hdr>
""".encode("utf-8")
        doc_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}">
  <w:body>
    <w:p><w:r><w:t>引导段</w:t></w:r></w:p>
    <w:p/>
    <w:p/>
    <w:p><w:pPr><w:sectPr/></w:pPr></w:p>
    <w:p><w:r><w:t xml:space="preserve">  x = 1  </w:t></w:r></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>表内文字</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:r><w:t>结尾正文</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId1"/>
      <w:footerReference w:type="default" r:id="rId2"/>
    </w:sectPr>
  </w:body>
</w:document>
""".encode("utf-8")
        buf = io.BytesIO()
        with ZipFile(buf, "w") as zf:
            zf.writestr("word/document.xml", doc_xml)
            zf.writestr("word/styles.xml", STYLES_XML)
            zf.writestr("word/header1.xml", HEADER_XML)
            zf.writestr("word/header2.xml", header2_xml)
            zf.writestr("word/footer1.xml", FOOTER_XML)
            zf.writestr("word/_rels/document.xml.rels", RELS_XML)
        raw = buf.getvalue()

        rules_doc = _make_rules({})
        targets = {"p:1": "body", "p:5": "code", "p:6": "body", "t:1/r:1/c:1/p:1": "table_text"}
        before = report.check_v2(raw, rules_doc, targets=targets)
        out = self.tmp / "surviving_verified.docx"

        real_check = report.check_v2
        calls = []

        def spy_check(data, rdoc, targets=None):
            calls.append((data, targets))
            return real_check(data, rdoc, targets=targets)

        with mock.patch.object(report, "check_v2", side_effect=spy_check):
            after = report.apply_v2(
                raw, rules_doc, before["revision"], ["p:2"], out, targets=targets
            )
        self.assertTrue(after["verified"])
        self.assertEqual(len(calls), 2)
        # 删除 p:2 后，写后复查传入重映射后的 targets（p:5 -> p:4, p:6 -> p:5）
        self.assertEqual(
            calls[1][1],
            {"p:1": "body", "p:4": "code", "p:5": "body", "t:1/r:1/c:1/p:1": "table_text"},
        )

        with ZipFile(io.BytesIO(raw)) as src, ZipFile(out) as dst:
            for name in src.namelist():
                if name.startswith(("word/header", "word/footer")) or name == "word/styles.xml":
                    self.assertEqual(src.read(name), dst.read(name))
            old_body = ET.fromstring(src.read("word/document.xml")).find(W + "body")
            new_body = ET.fromstring(dst.read("word/document.xml")).find(W + "body")
            old_ps = old_body.findall(W + "p")
            new_ps = new_body.findall(W + "p")
            # 存活序列逐项相等：删除索引 1（p:2）后的所有主文档段落 XML 严格不变
            surviving_old = [el for idx, el in enumerate(old_ps) if idx != 1]
            self.assertEqual(len(new_ps), len(old_ps) - 1)
            for old_el, new_el in zip(surviving_old, new_ps, strict=True):
                self.assertEqual(ET.tostring(old_el), ET.tostring(new_el))
            # 表格 XML 也严格不变
            self.assertEqual(ET.tostring(old_body.find(W + "tbl")), ET.tostring(new_body.find(W + "tbl")))


if __name__ == "__main__":
    unittest.main()
