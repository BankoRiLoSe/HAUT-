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
        rules = _make_rules(
            {"size_pt": 12},
            extra_objects={"document": {"constraints": {"extra_blank_lines": True}}},
        )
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
                "document": {
                    "constraints": {
                        "extra_blank_lines": True,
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
        rules_doc = _make_rules(
            {},
            extra_objects={"document": {"constraints": {"extra_blank_lines": True}}},
        )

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
                },
                "document": {
                    "constraints": {
                        "extra_blank_lines": True,
                    }
                },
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

        rules_doc = _make_rules(
            {},
            extra_objects={"document": {"constraints": {"extra_blank_lines": True}}},
        )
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

    def test_evidenced_zero_false_rules_and_disabled_toc_comparison(self):
        raw = _make_docx(
            """
            <w:p>
              <w:pPr><w:spacing w:before="120" w:after="60"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="21"/><w:b/></w:rPr><w:t>1 绪论......1</w:t></w:r>
            </w:p>
            <w:p>
              <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
              <w:r><w:t>1 系统概述</w:t></w:r>
            </w:p>
            <w:p>
              <w:pPr><w:spacing w:before="1" w:after="0"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>合规正文段</w:t></w:r>
            </w:p>
            <w:p>
              <w:pPr><w:spacing w:before="120"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="21"/><w:b/></w:rPr><w:t>不合规正文段</w:t></w:r>
            </w:p>
            """
        )
        targets = {"p:1": "toc_body", "p:2": "heading_1", "p:3": "body", "p:4": "body"}
        rules_zero = _make_rules(
            {"size_pt": 12, "bold": False, "space_before": 0},
            extra_objects={
                "toc_body": {
                    "format": {"bold": False, "space_before": 0},
                    "constraints": {"toc_entry": False},
                },
                "heading_1": {
                    "constraints": {"toc_entry": True},
                },
            },
        )
        rules_pt = _make_rules(
            {"size_pt": 12, "bold": False, "space_before": {"pt": 0}},
            extra_objects={
                "toc_body": {
                    "format": {"bold": False, "space_before": {"pt": 0}},
                    "constraints": {"toc_entry": False},
                },
                "heading_1": {
                    "constraints": {"toc_entry": True},
                },
            },
        )

        res_zero = report.check_v2(raw, rules_zero, targets=targets)
        res_pt = report.check_v2(raw, rules_pt, targets=targets)
        by_pair_zero = {(i["node_id"], i["key"]): i for i in res_zero["issues"]}
        by_pair_pt = {(i["node_id"], i["key"]): i for i in res_pt["issues"]}

        self.assertEqual(set(by_pair_zero.keys()), set(by_pair_pt.keys()))
        # 合规正文段：12 磅、不加粗、段前 0.05pt（在 TOL_PT=0.05 容差内）均匹配
        self.assertEqual(by_pair_zero[("p:3", "size_pt")]["status"], "match")
        self.assertEqual(by_pair_zero[("p:3", "size_pt")]["actual"], 12.0)
        self.assertEqual(by_pair_zero[("p:3", "bold")]["status"], "match")
        self.assertEqual(by_pair_zero[("p:3", "bold")]["expected"], False)
        self.assertEqual(by_pair_zero[("p:3", "space_before")]["status"], "match")
        self.assertEqual(by_pair_zero[("p:3", "space_before")]["actual"]["pt"], 0.05)
        self.assertEqual(by_pair_zero[("p:3", "space_before")]["expected"], 0)

        # 不合规正文段：10.5 磅、加粗、段前 6pt 均为 different，且与 {"pt": 0} 规则判定一致
        for key in ("size_pt", "bold", "space_before"):
            self.assertEqual(by_pair_zero[("p:4", key)]["status"], "different")
            self.assertEqual(by_pair_zero[("p:4", key)]["status"], by_pair_pt[("p:4", key)]["status"])
            self.assertEqual(by_pair_zero[("p:4", key)]["actual"], by_pair_pt[("p:4", key)]["actual"])
        self.assertEqual(by_pair_zero[("p:4", "size_pt")]["actual"], 10.5)
        self.assertIs(by_pair_zero[("p:4", "bold")]["actual"], True)
        self.assertEqual(by_pair_zero[("p:4", "space_before")]["actual"]["pt"], 6.0)

        # 显式关闭 toc_body.constraints.toc_entry=False：仍检查 toc_body 的 bold 和 space_before，但跳过目录比对
        self.assertEqual(by_pair_zero[("p:1", "bold")]["status"], "different")
        self.assertEqual(by_pair_zero[("p:1", "space_before")]["status"], "different")
        self.assertEqual([i for i in res_zero["issues"] if i["key"] == "toc_entry"], [])

        # 每个问题条目都能显示对应证据 id、source 与 locator
        self.assertTrue(res_zero["issues"])
        for issue in res_zero["issues"]:
            ev = issue["evidence"]
            self.assertIsInstance(ev, dict)
            self.assertTrue(ev["id"])
            self.assertEqual(ev["source"], "测试规范")
            self.assertTrue(ev["locator"])

    def test_empty_deleted_null_and_disabled_rules_trigger_no_defaults(self):
        raw = _make_docx(
            """
            <w:p><w:r><w:t>1 错误目录......1</w:t></w:r></w:p>
            <w:p>
              <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
              <w:r><w:t>1 真实标题</w:t></w:r>
            </w:p>
            <w:p/>
            <w:p/>
            <w:p><w:r><w:t>图 1-1 错误位置图题</w:t></w:r></w:p>
            <w:p><w:r><w:drawing/></w:r></w:p>
            <w:tbl><w:tr><w:tc><w:p><w:r><w:t>单元格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            <w:p><w:r><w:t>表 1-1 错误位置表题</w:t></w:r></w:p>
            """
        )
        targets = {
            "p:1": "toc_body",
            "p:2": "heading_1",
            "p:5": "figure_caption",
            "p:6": "figure",
            "p:7": "table_caption",
        }
        old_full = _make_rules(
            {},
            extra_objects={
                "figure_caption": {"constraints": {"caption_position": "below"}},
                "table_caption": {"constraints": {"caption_position": "above"}},
                "toc_body": {"constraints": {"toc_entry": True}},
                "heading_1": {
                    "constraints": {
                        "toc_entry": True,
                        "starts_new_page": True,
                        "no_orphan_heading": True,
                        "number_pattern": r"^\d+\s+\S+",
                    }
                },
                "document": {"constraints": {"extra_blank_lines": True}},
            },
        )
        residual_evidences = old_full["evidences"]

        cases = {
            "empty": {"objects": {}, "evidences": [], "conflicts": []},
            "deleted_with_residual_evidences": {
                "objects": {},
                "evidences": residual_evidences,
                "conflicts": [],
            },
            "null_with_residual_evidences": {
                "objects": {
                    "figure_caption": {"constraints": {"caption_position": None}},
                    "table_caption": {"constraints": {"caption_position": None}},
                    "toc_body": {"constraints": {"toc_entry": None}},
                    "heading_1": {
                        "constraints": {
                            "toc_entry": None,
                            "starts_new_page": None,
                            "no_orphan_heading": None,
                            "number_pattern": None,
                        }
                    },
                    "document": {"constraints": {"extra_blank_lines": None}},
                },
                "evidences": residual_evidences,
                "conflicts": [],
            },
            "explicitly_disabled": _make_rules(
                {},
                extra_objects={
                    "figure_caption": {"constraints": {"caption_position": False}},
                    "table_caption": {"constraints": {"caption_position": False}},
                    "toc_body": {"constraints": {"toc_entry": False}},
                    "heading_1": {
                        "constraints": {
                            "toc_entry": False,
                            "starts_new_page": False,
                            "no_orphan_heading": False,
                            "number_pattern": False,
                        }
                    },
                    "document": {"constraints": {"extra_blank_lines": False}},
                },
            ),
        }

        for name, rules_doc in cases.items():
            with self.subTest(case=name):
                res = report.check_v2(raw, rules_doc, targets=targets)
                self.assertEqual(res["issues"], [])
                self.assertEqual(
                    [i for i in res["issues"] if i.get("action") == "delete_blank"], []
                )
                self.assertEqual(res["summary"]["needs_render_review"], 0)
                self.assertIs(res["summary"]["has_effective_rules"], False)
                self.assertEqual(res["summary"]["effective_rules"], 0)
                self.assertEqual(res["summary"]["match"], 0)
                self.assertIn("无生效检查规则", res["scope"])

        # page_break_before=True 同时显式关闭 starts_new_page=False 时，不补发 needs_render_review
        rules_no_render = _make_rules(
            {},
            extra_objects={
                "heading_1": {
                    "format": {"page_break_before": True},
                    "constraints": {"starts_new_page": False, "no_orphan_heading": False},
                }
            },
        )
        res_no_render = report.check_v2(raw, rules_no_render, targets=targets)
        self.assertEqual(res_no_render["summary"]["needs_render_review"], 0)
        self.assertEqual(
            [i["key"] for i in res_no_render["issues"]], ["page_break_before"]
        )

    def test_explicit_toggle_isolation_and_empty_blank_counterexample(self):
        raw = _make_docx(
            """
            <w:p><w:r><w:t>1 错误目录......1</w:t></w:r></w:p>
            <w:p>
              <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
              <w:r><w:t>1 真实标题</w:t></w:r>
            </w:p>
            <w:p/>
            <w:p/>
            <w:p><w:r><w:t>图 1-1 错误位置图题</w:t></w:r></w:p>
            <w:p><w:r><w:drawing/></w:r></w:p>
            <w:tbl><w:tr><w:tc><w:p><w:r><w:t>单元格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
            <w:p><w:r><w:t>表 1-1 错误位置表题</w:t></w:r></w:p>
            """
        )
        targets = {
            "p:1": "toc_body",
            "p:2": "heading_1",
            "p:5": "figure_caption",
            "p:6": "figure",
            "p:7": "table_caption",
        }

        # 仅开启 caption_position
        cap_rules = _make_rules(
            {},
            extra_objects={
                "figure_caption": {"constraints": {"caption_position": "below"}},
                "table_caption": {"constraints": {"caption_position": "above"}},
            },
        )
        cap_res = report.check_v2(raw, cap_rules, targets=targets)
        self.assertEqual({i["key"] for i in cap_res["issues"]}, {"caption_position"})
        self.assertEqual({i["node_id"] for i in cap_res["issues"]}, {"p:5", "p:7"})

        # 仅开启 toc_entry
        toc_rules = _make_rules(
            {},
            extra_objects={"toc_body": {"constraints": {"toc_entry": True}}},
        )
        toc_res = report.check_v2(raw, toc_rules, targets=targets)
        self.assertEqual({i["key"] for i in toc_res["issues"]}, {"toc_entry"})
        self.assertEqual({i["node_id"] for i in toc_res["issues"]}, {"p:1"})

        # 仅开启 document.constraints.extra_blank_lines
        blank_rules = _make_rules(
            {},
            extra_objects={"document": {"constraints": {"extra_blank_lines": True}}},
        )
        blank_res = report.check_v2(raw, blank_rules, targets=targets)
        self.assertEqual(
            {i["key"] for i in blank_res["issues"]},
            {"consecutive_blank", "protected_blank"},
        )
        self.assertEqual(
            {i["node_id"] for i in blank_res["issues"] if i.get("action") == "delete_blank"},
            {"p:3", "p:4"},
        )
        for issue in blank_res["issues"]:
            self.assertIsNotNone(issue["evidence"])
            self.assertEqual(issue["evidence"]["source"], "测试规范")

        # 空表反例：未开启空段检测时无空段问题，且直接指定空段 ID 给 apply_v2 拒写且不生成副本
        empty_rules = {"objects": {}, "evidences": [], "conflicts": []}
        empty_res = report.check_v2(raw, empty_rules, targets=targets)
        self.assertEqual(empty_res["issues"], [])
        self.assertIs(empty_res["summary"]["has_effective_rules"], False)
        out = self.tmp / "empty_blank_refused.docx"
        with self.assertRaises(ValueError):
            report.apply_v2(raw, empty_rules, empty_res["revision"], ["p:3"], out, targets=targets)
        self.assertFalse(out.exists())

    def test_diagnostics_unchecked_extensions_readonly_recognize_only_and_unknown_targets(self):
        raw = _make_docx(
            """
            <w:p>
              <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>正文段落</w:t></w:r>
            </w:p>
            <w:p>
              <w:r><w:rPr><w:sz w:val="44"/></w:rPr><w:t>课程设计报告封面标题</w:t></w:r>
            </w:p>
            """
        )
        rules_doc = {
            "objects": {
                "body": {
                    "format": {
                        "font_zh": "宋体",       # 缺证
                        "size_pt": 12,          # 冲突
                        "size_ppt": 12,         # 未知扩展属性
                    }
                },
                "custom_epigraph": {
                    "format": {
                        "size_pt": 11,          # 未知扩展对象
                    }
                },
                "header": {
                    "format": {
                        "size_pt": 10.5,        # 只读保护对象
                    }
                },
                "footer": {
                    "format": {
                        "size_pt": 10.5,        # 只读保护对象
                    }
                },
                "cover_title": {
                    "format": {
                        "size_pt": 22,          # 仅识别对象
                    }
                },
            },
            "evidences": [
                {
                    "id": "ev-cf-1",
                    "object_id": "body",
                    "section": "format",
                    "key": "size_pt",
                    "value": 12,
                    "raw": "小四",
                    "origin": "explicit",
                    "source": "规范A",
                    "locator": "第1条",
                    "overridden_by": None,
                },
                {
                    "id": "ev-cf-2",
                    "object_id": "body",
                    "section": "format",
                    "key": "size_pt",
                    "value": 10.5,
                    "raw": "五号",
                    "origin": "explicit",
                    "source": "规范B",
                    "locator": "第2条",
                    "overridden_by": None,
                },
                {
                    "id": "ev-hdr",
                    "object_id": "header",
                    "section": "format",
                    "key": "size_pt",
                    "value": 10.5,
                    "raw": "五号",
                    "origin": "explicit",
                    "source": "规范A",
                    "locator": "第3条",
                    "overridden_by": None,
                },
                {
                    "id": "ev-ftr",
                    "object_id": "footer",
                    "section": "format",
                    "key": "size_pt",
                    "value": 10.5,
                    "raw": "五号",
                    "origin": "explicit",
                    "source": "规范A",
                    "locator": "第4条",
                    "overridden_by": None,
                },
                {
                    "id": "ev-cover",
                    "object_id": "cover_title",
                    "section": "format",
                    "key": "size_pt",
                    "value": 22,
                    "raw": "二号",
                    "origin": "explicit",
                    "source": "规范A",
                    "locator": "第5条",
                    "overridden_by": None,
                },
            ],
            "conflicts": [],
        }
        targets = {
            "p:1": "body",
            "p:2": "cover_title",
            "hdr:1/p:1": "header",
            "ftr:1/p:1": "footer",
        }
        res = report.check_v2(raw, rules_doc, targets=targets)

        # 上述项目均不得计作 match，且无可执行生效规则
        self.assertEqual(res["summary"]["match"], 0)
        self.assertIs(res["summary"]["has_effective_rules"], False)
        self.assertEqual(res["summary"]["effective_rules"], 0)
        self.assertEqual(res["summary"]["conflicts"], 1)
        self.assertEqual(res["summary"]["unchecked_rules"], len(res["unchecked_rules"]))
        self.assertIn("无生效检查规则", res["scope"])

        diag_pairs = {(d["path"], d["reason"]) for d in res["rule_diagnostics"]}
        self.assertEqual(
            diag_pairs,
            {
                ("body.format.font_zh", "missing_evidence"),
                ("body.format.size_pt", "conflict"),
                ("body.format.size_ppt", "unknown_key"),
                ("custom_epigraph.format.size_pt", "unknown_object"),
            },
        )
        unchecked_pairs = {(u["path"], u["reason"]) for u in res["unchecked_rules"]}
        self.assertEqual(
            unchecked_pairs,
            diag_pairs
            | {
                ("header.format.size_pt", "unsupported_check"),
                ("footer.format.size_pt", "unsupported_check"),
                ("cover_title.format.size_pt", "unsupported_check"),
            },
        )
        skipped_rule_pairs = {
            (s["path"], s["reason"]) for s in res["skipped"] if s.get("node_id") is None
        }
        self.assertEqual(skipped_rule_pairs, unchecked_pairs)

        issue_by_node = {i["node_id"]: i["status"] for i in res["issues"]}
        self.assertEqual(issue_by_node["hdr:1/p:1"], "readonly_protected")
        self.assertEqual(issue_by_node["ftr:1/p:1"], "readonly_protected")
        self.assertEqual(issue_by_node["p:2"], "recognize_only")
        self.assertNotIn("p:1", issue_by_node)

        # 不阻塞无关有效规则：增补有据的 body.format.bold=False 时该项正常检查，其余问题项仍不计入 match
        rules_with_valid = json.loads(json.dumps(rules_doc, ensure_ascii=False))
        rules_with_valid["objects"]["body"]["format"]["bold"] = False
        rules_with_valid["evidences"].append(
            {
                "id": "ev-bold",
                "object_id": "body",
                "section": "format",
                "key": "bold",
                "value": False,
                "raw": "不加粗",
                "origin": "explicit",
                "source": "规范A",
                "locator": "第6条",
                "overridden_by": None,
            }
        )
        res_valid = report.check_v2(raw, rules_with_valid, targets=targets)
        self.assertIs(res_valid["summary"]["has_effective_rules"], True)
        self.assertEqual(res_valid["summary"]["effective_rules"], 1)
        self.assertEqual(res_valid["summary"]["match"], 1)

        # 未知 targets 映射（含不存在对象名及配置中出现的自定义扩展对象名）仍抛 ValueError
        for bad_obj in ("nonexistent_object", "custom_epigraph"):
            with self.subTest(bad_obj=bad_obj):
                with self.assertRaises(ValueError):
                    report.check_v2(raw, rules_doc, targets={"p:1": bad_obj})

    def test_apply_v2_refusal_scenarios_zero_copy_creations(self):
        out_dir = self.tmp / "refusal_outputs"
        out_dir.mkdir()
        orig_open = Path.open
        copy_writes: list[Path] = []

        def spy_open(path_self, mode="r", *args, **kwargs):
            if "x" in mode or "w" in mode:
                copy_writes.append(path_self)
            return orig_open(path_self, mode, *args, **kwargs)

        raw = _make_docx(
            """
            <w:p><w:r><w:rPr><w:sz w:val="21"/></w:rPr><w:t>待改正文</w:t></w:r></w:p>
            <w:p/>
            <w:p/>
            <w:p><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>已合规正文</w:t></w:r></w:p>
            <w:p><w:r><w:t>封面标题</w:t></w:r></w:p>
            """
        )
        targets = {"p:1": "body", "p:4": "body", "p:5": "cover_title"}

        with mock.patch.object(Path, "open", new=spy_open), mock.patch.object(
            report, "_copy_docx_parts", wraps=report._copy_docx_parts
        ) as spy_copy:
            # 1) 检查后删除目标规则并沿用旧写入令牌 -> revision 失效拒写
            rules_before = _make_rules({"size_pt": 12})
            checked = report.check_v2(raw, rules_before, targets=targets)
            rules_deleted = {
                "objects": {},
                "evidences": rules_before["evidences"],
                "conflicts": [],
            }
            with self.assertRaisesRegex(ValueError, "重新检查"):
                report.apply_v2(
                    raw,
                    rules_deleted,
                    checked["revision"],
                    ["p:1"],
                    out_dir / "stale_deleted.docx",
                    targets=targets,
                )
            rules_ev_removed = {
                "objects": rules_before["objects"],
                "evidences": [],
                "conflicts": [],
            }
            with self.assertRaisesRegex(ValueError, "重新检查"):
                report.apply_v2(
                    raw,
                    rules_ev_removed,
                    checked["revision"],
                    ["p:1"],
                    out_dir / "stale_ev_removed.docx",
                    targets=targets,
                )

            # 2) 无论 extra_blank_lines 是否开启，直接指定含 11 类受保护标签的空段均拒写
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
            rules_off = _make_rules({"size_pt": 12})
            rules_on = _make_rules(
                {"size_pt": 12},
                extra_objects={"document": {"constraints": {"extra_blank_lines": True}}},
            )
            for tag, snippet in tag_snippets.items():
                raw_prot = _make_docx(
                    f"<w:p><w:r><w:rPr><w:sz w:val='21'/></w:rPr><w:t>正文</w:t></w:r></w:p>{snippet}<w:p/>"
                )
                for mode_name, rdoc in (("off", rules_off), ("on", rules_on)):
                    with self.subTest(tag=tag, extra_blank=mode_name):
                        chk = report.check_v2(raw_prot, rdoc, targets={"p:1": "body"})
                        with self.assertRaisesRegex(ValueError, "受保护结构节点"):
                            report.apply_v2(
                                raw_prot,
                                rdoc,
                                chk["revision"],
                                ["p:2"],
                                out_dir / f"prot_{tag}_{mode_name}.docx",
                                targets={"p:1": "body"},
                            )
                        # 即便同时选中一个合法可改段，只要包含受保护空段也必须整次拒写
                        with self.assertRaisesRegex(ValueError, "受保护结构节点"):
                            report.apply_v2(
                                raw_prot,
                                rdoc,
                                chk["revision"],
                                ["p:1", "p:2"],
                                out_dir / f"prot_mix_{tag}_{mode_name}.docx",
                                targets={"p:1": "body"},
                            )

            # 3) 未开启 extra_blank_lines 时直接指定普通连续空段拒写
            for blank_rules in (
                {"objects": {}, "evidences": [], "conflicts": []},
                _make_rules({}, extra_objects={"document": {"constraints": {"extra_blank_lines": False}}}),
            ):
                chk_blank = report.check_v2(raw, blank_rules, targets=targets)
                with self.assertRaises(ValueError):
                    report.apply_v2(
                        raw,
                        blank_rules,
                        chk_blank["revision"],
                        ["p:2"],
                        out_dir / "plain_blank_off.docx",
                        targets=targets,
                    )

            # 4) 指定页眉页脚或只读对象拒写
            hf_targets = {"hdr:1/p:1": "header", "ftr:1/p:1": "footer", "p:1": "header"}
            chk_hf = report.check_v2(raw, rules_before, targets=hf_targets)
            for bad_id in ("hdr:1/p:1", "ftr:1/p:1", "p:1"):
                with self.assertRaises(ValueError):
                    report.apply_v2(
                        raw,
                        rules_before,
                        chk_hf["revision"],
                        [bad_id],
                        out_dir / f"hf_{bad_id.replace(':', '_').replace('/', '_')}.docx",
                        targets=hf_targets,
                    )

            # 5) 空选择或无授权选择拒写（空列表、已合规节点、仅识别对象、未映射节点）
            for bad_sel in ([], ["p:4"], ["p:5"], ["p:99"]):
                with self.assertRaises(ValueError):
                    report.apply_v2(
                        raw,
                        rules_before,
                        checked["revision"],
                        bad_sel,
                        out_dir / "unauth.docx",
                        targets=targets,
                    )

            self.assertEqual(copy_writes, [])
            self.assertEqual(spy_copy.call_count, 0)
            self.assertEqual(list(out_dir.iterdir()), [])

    def test_apply_single_evidenced_body_and_cli_check_v2_parity(self):
        raw = _make_docx(
            """
            <w:p>
              <w:pPr><w:spacing w:before="120"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="21"/><w:b/></w:rPr><w:t>待修正文段</w:t></w:r>
            </w:p>
            <w:p>
              <w:pPr><w:spacing w:before="120"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="21"/><w:b/></w:rPr><w:t>未选正文段</w:t></w:r>
            </w:p>
            <w:p>
              <w:r><w:t>封面标题</w:t></w:r>
            </w:p>
            """
        )
        rules_doc = _make_rules({"size_pt": 12, "bold": False, "space_before": 0})
        rules_doc["objects"]["body"]["format"]["font_zh"] = "宋体"    # 缺证
        rules_doc["objects"]["body"]["format"]["size_ppt"] = 12      # 未知扩展
        targets = {"p:1": "body", "p:2": "body", "p:3": "cover_title"}

        docx_path = self.tmp / "parity.docx"
        docx_path.write_bytes(raw)
        rules_path = self.tmp / "rules.json"
        rules_path.write_text(json.dumps(rules_doc, ensure_ascii=False), encoding="utf-8")
        targets_path = self.tmp / "targets.json"
        targets_path.write_text(json.dumps(targets, ensure_ascii=False), encoding="utf-8")

        # CLI check 与直接调用 check_v2 给出完全一致的检查范围、问题集合与规则诊断
        direct = report.check_v2(raw, rules_doc, targets=targets)
        cli_buf = io.StringIO()
        with redirect_stdout(cli_buf):
            report.main(
                [
                    "check",
                    str(docx_path),
                    "--rules",
                    str(rules_path),
                    "--targets",
                    str(targets_path),
                ]
            )
        cli_res = json.loads(cli_buf.getvalue())
        self.assertEqual(cli_res["scope"], direct["scope"])
        self.assertEqual(cli_res["issues"], direct["issues"])
        self.assertEqual(cli_res["rule_diagnostics"], direct["rule_diagnostics"])
        self.assertEqual(cli_res["unchecked_rules"], direct["unchecked_rules"])
        self.assertEqual(cli_res["summary"], direct["summary"])
        self.assertEqual(cli_res["revision"], direct["revision"])

        # 无 --targets 时 CLI 与直接调用 check_v2 也完全一致
        direct_no_t = report.check_v2(raw, rules_doc)
        cli_buf_no_t = io.StringIO()
        with redirect_stdout(cli_buf_no_t):
            report.main(["check", str(docx_path), "--rules", str(rules_path)])
        cli_no_t = json.loads(cli_buf_no_t.getvalue())
        self.assertEqual(cli_no_t["scope"], direct_no_t["scope"])
        self.assertEqual(cli_no_t["issues"], direct_no_t["issues"])
        self.assertEqual(cli_no_t["rule_diagnostics"], direct_no_t["rule_diagnostics"])
        self.assertEqual(cli_no_t["unchecked_rules"], direct_no_t["unchecked_rules"])

        # 按用户选择仅修改 p:1，断言生成 1 份副本、完成唯一一次写后复查，原件/未选段/共享样式不变
        copy_dir = self.tmp / "single_copy_out"
        copy_dir.mkdir()
        out = copy_dir / "single_body_copy.docx"
        real_check = report.check_v2
        check_calls: list[bytes] = []

        def spy_check(data, rdoc, targets=None):
            check_calls.append(data)
            return real_check(data, rdoc, targets=targets)

        with mock.patch.object(report, "check_v2", side_effect=spy_check):
            after = report.apply_v2(
                raw, rules_doc, direct["revision"], ["p:1"], out, targets=targets
            )

        self.assertTrue(after["verified"])
        self.assertEqual(after["changed"], ["p:1"])
        self.assertEqual(list(copy_dir.iterdir()), [out])
        self.assertEqual(len(check_calls), 2)
        self.assertEqual(check_calls[0], raw)
        self.assertEqual(check_calls[1], out.read_bytes())
        # 原件字节完全不变
        self.assertEqual(docx_path.read_bytes(), raw)

        # 未选段 p:2、p:3 与共享样式/页眉页脚完全不变
        with ZipFile(io.BytesIO(raw)) as src, ZipFile(out) as dst:
            self.assertEqual(src.read("word/styles.xml"), dst.read("word/styles.xml"))
            self.assertEqual(src.read("word/header1.xml"), dst.read("word/header1.xml"))
            self.assertEqual(src.read("word/footer1.xml"), dst.read("word/footer1.xml"))
            old_ps = ET.fromstring(src.read(report.MAIN)).find(W + "body").findall(W + "p")
            new_ps = ET.fromstring(dst.read(report.MAIN)).find(W + "body").findall(W + "p")
            self.assertEqual(ET.tostring(old_ps[1]), ET.tostring(new_ps[1]))
            self.assertEqual(ET.tostring(old_ps[2]), ET.tostring(new_ps[2]))

        # 复查报告只覆盖已验证范围：p:1 全部匹配，p:2 保持 different，p:3 保持 recognize_only，诊断原样透传
        self.assertEqual(after["scope"], direct["scope"])
        self.assertEqual(after["rule_diagnostics"], direct["rule_diagnostics"])
        self.assertEqual(after["unchecked_rules"], direct["unchecked_rules"])
        after_by_pair = {(i["node_id"], i["key"]): i["status"] for i in after["issues"]}
        for key in ("size_pt", "bold", "space_before"):
            self.assertEqual(after_by_pair[("p:1", key)], "match")
            self.assertEqual(after_by_pair[("p:2", key)], "different")
        self.assertEqual(after_by_pair[("p:3", None)], "recognize_only")

    def test_number_title_gap_whitespace_strings_and_number_pattern_dict(self):
        raw = _make_docx(
            """
            <w:p><w:r><w:t>1 绪论</w:t></w:r></w:p>
            <w:p><w:r><w:t>2</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>设计</w:t></w:r></w:p>
            """
        )
        # 单个空格 " " 与字典 number_pattern 均能通过加载并正常核验
        rules_space = _make_rules(
            {},
            extra_objects={
                "heading_1": {
                    "constraints": {
                        "number_title_gap": " ",
                        "number_pattern": {"regex": r"^\d+\s+\S+"},
                    }
                }
            },
        )
        res_space = report.check_v2(raw, rules_space, targets={"p:1": "heading_1", "p:2": "heading_1"})
        by_pair = {(i["node_id"], i["key"]): i["status"] for i in res_space["issues"]}
        self.assertEqual(by_pair[("p:1", "number_title_gap")], "match")
        self.assertEqual(by_pair[("p:2", "number_title_gap")], "different")
        self.assertEqual(by_pair[("p:1", "number_pattern")], "match")

        # 制表符 "\t" 也能通过加载并正常核验
        rules_tab = _make_rules(
            {},
            extra_objects={"heading_1": {"constraints": {"number_title_gap": "\t"}}},
        )
        res_tab = report.check_v2(raw, rules_tab, targets={"p:1": "heading_1", "p:2": "heading_1"})
        tab_by_pair = {(i["node_id"], i["key"]): i["status"] for i in res_tab["issues"]}
        self.assertEqual(tab_by_pair[("p:1", "number_title_gap")], "different")
        self.assertEqual(tab_by_pair[("p:2", "number_title_gap")], "match")

        # 字典 count=False 必须在 _parse_gap_expected 被拒绝
        with self.assertRaises(ValueError):
            report._parse_gap_expected({"type": "space", "count": False})


if __name__ == "__main__":
    unittest.main()
