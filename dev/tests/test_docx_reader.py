import ast
import hashlib
import io
import json
import os
import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock
from xml.dom import minidom
from zipfile import BadZipFile, ZipFile

ROOT = Path(__file__).resolve().parents[1] / "haut-report-assistant"
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))
import docx_reader

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
HDR_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
FTR_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"


def _build_docx(parts: dict[str, bytes], *, duplicate: tuple[str, bytes] | None = None) -> bytes:
    buf = io.BytesIO()
    with ZipFile(buf, "w") as zf:
        for name, data in parts.items():
            zf.writestr(name, data)
        if duplicate is not None:
            zf.writestr(duplicate[0], duplicate[1])
    return buf.getvalue()


def _base_styles_xml(extra_styles: str = "", doc_defaults_rpr: str = "") -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W_NS}">'
        '<w:docDefaults>'
        f'<w:rPrDefault><w:rPr>{doc_defaults_rpr}</w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr/></w:pPrDefault>'
        '</w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/>'
        '<w:rPr>'
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
        '<w:sz w:val="24"/>'
        '</w:rPr>'
        '<w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>'
        '</w:style>'
        f'{extra_styles}'
        '</w:styles>'
    ).encode("utf-8")


def _wrap_doc(body_inner: str, *, w_decl: str | None = None) -> bytes:
    ns = w_decl if w_decl is not None else f'xmlns:w="{W_NS}" xmlns:r="{R_NS}"'
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document {ns}><w:body>{body_inner}</w:body></w:document>'
    ).encode("utf-8")


class TestDocxReaderTask1(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = Path(tmp.name)

    def _write_temp(self, name: str, data: bytes) -> Path:
        path = self.tmp / name
        path.write_bytes(data)
        return path

    def _make_rich_docx_bytes(self) -> bytes:
        styles = _base_styles_xml(
            extra_styles=(
                '<w:style w:type="paragraph" w:styleId="Heading1">'
                '<w:name w:val="heading 1"/>'
                '<w:basedOn w:val="Normal"/>'
                '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>'
                '<w:rPr><w:b/><w:sz w:val="32"/></w:rPr>'
                '</w:style>'
            )
        )
        numbering = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:numbering xmlns:w="{W_NS}">'
            '<w:abstractNum w:abstractNumId="1">'
            '<w:lvl w:ilvl="0">'
            '<w:start w:val="1"/>'
            '<w:numFmt w:val="decimal"/>'
            '<w:lvlText w:val="%1."/>'
            '</w:lvl>'
            '</w:abstractNum>'
            '<w:num w:numId="5"><w:abstractNumId w:val="1"/></w:num>'
            '</w:numbering>'
        ).encode("utf-8")
        comments = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:comments xmlns:w="{W_NS}">'
            '<w:comment w:id="7" w:author="教师" w:date="2026-12-20T10:00:00Z">'
            '<w:p><w:r><w:t>请核对字号</w:t></w:r></w:p>'
            '</w:comment>'
            '</w:comments>'
        ).encode("utf-8")
        rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{REL_NS}">'
            f'<Relationship Id="rIdH1" Type="{HDR_REL_TYPE}" Target="header1.xml"/>'
            f'<Relationship Id="rIdF1" Type="{FTR_REL_TYPE}" Target="footer1.xml"/>'
            '</Relationships>'
        ).encode("utf-8")
        header1 = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:hdr xmlns:w="{W_NS}">'
            '<w:p><w:r><w:t>河南工业大学课程设计报告</w:t></w:r></w:p>'
            '</w:hdr>'
        ).encode("utf-8")
        footer1 = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:ftr xmlns:w="{W_NS}">'
            '<w:p><w:r><w:t>第 1 页</w:t></w:r></w:p>'
            '</w:ftr>'
        ).encode("utf-8")
        footnotes = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:footnotes xmlns:w="{W_NS}">'
            '<w:footnote w:id="1"><w:p><w:r><w:t>不应被解析的脚注</w:t></w:r></w:p></w:footnote>'
            '</w:footnotes>'
        ).encode("utf-8")
        endnotes = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:endnotes xmlns:w="{W_NS}">'
            '<w:endnote w:id="1"><w:p><w:r><w:t>不应被解析的尾注</w:t></w:r></w:p></w:endnote>'
            '</w:endnotes>'
        ).encode("utf-8")

        body = (
            # p:1 — heading with numbering
            '<w:p>'
            '<w:pPr>'
            '<w:pStyle w:val="Heading1"/>'
            '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>'
            '<w:spacing w:beforeLines="50" w:after="120" w:line="300" w:lineRule="exact"/>'
            '<w:ind w:firstLine="480" w:firstLineChars="200" w:left="240" w:right="120"/>'
            '<w:jc w:val="both"/>'
            '</w:pPr>'
            '<w:r><w:t>引言</w:t></w:r>'
            '</w:p>'
            # p:2 — body paragraph with comment, textbox, drawing, field, page break
            '<w:p>'
            '<w:commentRangeStart w:id="7"/>'
            '<w:r><w:t>正文第一段</w:t></w:r>'
            '<w:commentRangeEnd w:id="7"/>'
            '<w:r><w:commentReference w:id="7"/></w:r>'
            '<w:r><w:br w:type="page"/></w:r>'
            '<w:r><w:lastRenderedPageBreak/></w:r>'
            '<w:r><w:drawing/></w:r>'
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            '<w:r><w:pict><w:txbxContent>'
            '<w:p><w:r><w:t>文本框内容</w:t></w:r></w:p>'
            '</w:txbxContent></w:pict></w:r>'
            '</w:p>'
            # table t:1 with header row + data row
            '<w:tbl>'
            '<w:tr>'
            '<w:tc><w:p><w:r><w:t>主要内容</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>备注</w:t></w:r></w:p></w:tc>'
            '</w:tr>'
            '<w:tr>'
            '<w:tc><w:p><w:r><w:t>实现模块</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>已完成</w:t></w:r></w:p></w:tc>'
            '</w:tr>'
            '</w:tbl>'
            # sectPr
            '<w:sectPr>'
            '<w:headerReference w:type="default" r:id="rIdH1"/>'
            '<w:footerReference w:type="default" r:id="rIdF1"/>'
            '<w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>'
            '</w:sectPr>'
        )
        return _build_docx({
            "word/document.xml": _wrap_doc(body),
            "word/styles.xml": styles,
            "word/numbering.xml": numbering,
            "word/comments.xml": comments,
            "word/_rels/document.xml.rels": rels,
            "word/header1.xml": header1,
            "word/footer1.xml": footer1,
            "word/footnotes.xml": footnotes,
            "word/endnotes.xml": endnotes,
        })

    def test_happy_path_rich_docx(self):
        raw = self._make_rich_docx_bytes()
        path = self._write_temp("rich.docx", raw)

        doc = docx_reader.read_docx(path, mode="report")
        self.assertEqual(set(doc.keys()), {"blocks", "tables", "comments", "sections", "meta"})
        self.assertEqual(doc["meta"]["sha256"], hashlib.sha256(raw).hexdigest())

        ids = [b["id"] for b in doc["blocks"]]
        self.assertIn("p:1", ids)
        self.assertIn("p:2", ids)
        self.assertIn("t:1/r:1/c:1/p:1", ids)
        self.assertIn("t:1/r:2/c:1/p:1", ids)
        self.assertIn("tbx:1/p:1", ids)
        self.assertIn("hdr:1/p:1", ids)
        self.assertIn("ftr:1/p:1", ids)

        patterns = {
            "p": re.compile(r"^p:[1-9]\d*$"),
            "t": re.compile(r"^t:[1-9]\d*/r:[1-9]\d*/c:[1-9]\d*/p:[1-9]\d*$"),
            "tbx": re.compile(r"^tbx:[1-9]\d*/p:[1-9]\d*$"),
            "hdr": re.compile(r"^hdr:[1-9]\d*/p:[1-9]\d*$"),
            "ftr": re.compile(r"^ftr:[1-9]\d*/p:[1-9]\d*$"),
        }
        for bid in ids:
            prefix = bid.split(":", 1)[0]
            self.assertIn(prefix, patterns)
            self.assertRegex(bid, patterns[prefix])

        # Footnotes/endnotes excluded
        parsed_parts = doc["meta"]["parsed_parts"]
        self.assertIn("word/document.xml", parsed_parts)
        self.assertIn("word/styles.xml", parsed_parts)
        self.assertIn("word/numbering.xml", parsed_parts)
        self.assertIn("word/comments.xml", parsed_parts)
        self.assertIn("word/header1.xml", parsed_parts)
        self.assertIn("word/footer1.xml", parsed_parts)
        self.assertNotIn("word/footnotes.xml", parsed_parts)
        self.assertNotIn("word/endnotes.xml", parsed_parts)
        all_texts = [b["text"] for b in doc["blocks"]]
        self.assertFalse(any("不应被解析的脚注" in t or "不应被解析的尾注" in t for t in all_texts))

        # Heading numbering & raw unit preservation
        by_id = {b["id"]: b for b in doc["blocks"]}
        p1 = by_id["p:1"]
        self.assertEqual(p1["style"]["style_id"], "Heading1")
        self.assertEqual(p1["style"]["outline_level"], 0)
        self.assertEqual(p1["style"]["num_info"]["num_fmt"], "decimal")
        self.assertEqual(p1["style"]["num_info"]["lvl_text"], "%1.")
        self.assertEqual(p1["effective"]["bold"], True)
        self.assertEqual(p1["effective"]["size_pt"], 16)
        self.assertEqual(p1["effective"]["alignment"], "both")
        self.assertEqual(p1["effective"]["space_before"]["lines_100"], 50)
        self.assertEqual(p1["effective"]["space_after"]["twips"], 120)
        self.assertEqual(p1["effective"]["line_spacing"]["line"], 300)
        self.assertEqual(p1["effective"]["line_spacing"]["line_rule"], "exact")
        self.assertEqual(p1["effective"]["special_indent"]["chars_100"], 200)
        self.assertEqual(p1["effective"]["special_indent"]["twips"], 480)
        self.assertEqual(p1["effective"]["left_indent"]["twips"], 240)
        self.assertEqual(p1["effective"]["right_indent"]["twips"], 120)

        # Flags & comments
        p2 = by_id["p:2"]
        self.assertTrue(p2["flags"]["has_page_break"])
        self.assertTrue(p2["flags"]["has_last_rendered_page_break"])
        self.assertTrue(p2["flags"]["has_drawing"])
        self.assertTrue(p2["flags"]["has_field"])
        self.assertEqual(p2["location"]["comment_ids"], ["7"])

        # Comments & sections & tables
        self.assertEqual(len(doc["comments"]), 1)
        self.assertEqual(doc["comments"][0]["id"], "7")
        self.assertIn("请核对字号", doc["comments"][0]["text"])
        self.assertEqual(len(doc["sections"]), 1)
        self.assertEqual(doc["sections"][0]["margins"]["top"]["twips"], 1440)
        self.assertAlmostEqual(doc["sections"][0]["margins"]["left"]["cm"], 3.175, places=3)
        self.assertEqual(len(doc["tables"]), 1)
        self.assertEqual(doc["tables"][0]["table_id"], 1)

    def test_parse_style_chain_termination(self):
        styles_raw = _base_styles_xml(
            extra_styles=(
                '<w:style w:type="paragraph" w:styleId="CycleA">'
                '<w:basedOn w:val="CycleB"/>'
                '<w:rPr><w:b/></w:rPr>'
                '</w:style>'
                '<w:style w:type="paragraph" w:styleId="CycleB">'
                '<w:basedOn w:val="CycleA"/>'
                '<w:rPr><w:sz w:val="22"/></w:rPr>'
                '</w:style>'
                '<w:style w:type="paragraph" w:styleId="SelfLoop">'
                '<w:basedOn w:val="SelfLoop"/>'
                '</w:style>'
            ),
            doc_defaults_rpr='<w:color w:val="333333"/>',
        )
        styles_el = minidom.parseString(styles_raw).documentElement

        res_cycle = docx_reader.parse_style_chain(styles_el, "CycleA")
        self.assertTrue(res_cycle["cycle_detected"])
        self.assertEqual(res_cycle["effective"]["bold"], True)
        self.assertEqual(res_cycle["effective"]["size_pt"], 11)
        self.assertEqual(res_cycle["effective"]["color"], "333333")

        res_self = docx_reader.parse_style_chain(styles_el, "SelfLoop")
        self.assertTrue(res_self["cycle_detected"])
        self.assertIsNone(res_self["effective"]["size_pt"])

        res_empty = docx_reader.parse_style_chain(styles_el, "")
        self.assertFalse(res_empty["cycle_detected"])
        self.assertEqual(res_empty["chain"], [])
        self.assertEqual(res_empty["effective"]["color"], "333333")

        res_none_el = docx_reader.parse_style_chain(None, "Normal")
        self.assertIsNone(res_none_el["effective"]["size_pt"])

    def test_error_paths_security_and_validation(self):
        # 1. DOCTYPE in document.xml
        p_dtd = self._write_temp(
            "dtd.docx",
            _build_docx({
                "word/document.xml": b'<!DOCTYPE foo><w:document xmlns:w="' + W_NS.encode() + b'"><w:body/></w:document>',
                "word/styles.xml": _base_styles_xml(),
            }),
        )
        with self.assertRaises(ValueError) as ctx:
            docx_reader.read_docx(p_dtd)
        self.assertTrue("DTD" in str(ctx.exception) or "DOCTYPE" in str(ctx.exception))

        # 2. Duplicate zip entries
        p_dup = self._write_temp(
            "dup.docx",
            _build_docx(
                {
                    "word/document.xml": _wrap_doc("<w:p/>"),
                    "word/styles.xml": _base_styles_xml(),
                },
                duplicate=("word/document.xml", _wrap_doc("<w:p/>")),
            ),
        )
        with self.assertRaises(ValueError) as ctx:
            docx_reader.read_docx(p_dup)
        self.assertIn("重复", str(ctx.exception))

        # 3. Digital signature
        p_sig = self._write_temp(
            "sig.docx",
            _build_docx({
                "word/document.xml": _wrap_doc("<w:p/>"),
                "word/styles.xml": _base_styles_xml(),
                "_xmlsignatures/sig1.xml": b"<sig/>",
            }),
        )
        with self.assertRaises(ValueError) as ctx:
            docx_reader.read_docx(p_sig)
        self.assertIn("签名", str(ctx.exception))

        # 4. Corrupt ZIP
        p_bad = self._write_temp("bad.docx", b"not a valid zip file at all")
        with self.assertRaises((BadZipFile, ValueError)):
            docx_reader.read_docx(p_bad)

        # 5. Encrypted CFB/OLE header
        p_enc = self._write_temp("enc.docx", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
        with self.assertRaises(ValueError) as ctx:
            docx_reader.read_docx(p_enc)
        self.assertIn("加密", str(ctx.exception))

        # 6. EncryptedPackage entry inside ZIP
        p_enc_zip = self._write_temp(
            "enc_zip.docx",
            _build_docx({
                "EncryptedPackage": b"secret",
                "EncryptionInfo": b"info",
            }),
        )
        with self.assertRaises(ValueError) as ctx:
            docx_reader.read_docx(p_enc_zip)
        self.assertIn("加密", str(ctx.exception))

        # 7. Non-standard xmlns:w
        p_ns = self._write_temp(
            "ns.docx",
            _build_docx({
                "word/document.xml": _wrap_doc("<w:p/>", w_decl='xmlns:w="http://example.com/not-word"'),
                "word/styles.xml": _base_styles_xml(),
            }),
        )
        with self.assertRaises(ValueError) as ctx:
            docx_reader.read_docx(p_ns)
        self.assertTrue("命名空间" in str(ctx.exception) or "w" in str(ctx.exception))

        # 8. Missing xmlns:w attribute (default namespace only)
        p_no_w = self._write_temp(
            "no_w.docx",
            _build_docx({
                "word/document.xml": (
                    f'<?xml version="1.0" encoding="UTF-8"?>'
                    f'<document xmlns="{W_NS}"><body/></document>'
                ).encode("utf-8"),
                "word/styles.xml": _base_styles_xml(),
            }),
        )
        with self.assertRaises(ValueError) as ctx:
            docx_reader.read_docx(p_no_w)
        self.assertTrue("命名空间" in str(ctx.exception) or "w" in str(ctx.exception))

        # 9. UTF-16 BOM encoded DOCTYPE in word/document.xml
        utf16_dtd = (
            '<?xml version="1.0" encoding="UTF-16"?>'
            '<!DOCTYPE foo>'
            f'<w:document xmlns:w="{W_NS}"><w:body/></w:document>'
        ).encode("utf-16")
        p_utf16_dtd = self._write_temp(
            "utf16_dtd.docx",
            _build_docx({
                "word/document.xml": utf16_dtd,
                "word/styles.xml": _base_styles_xml(),
            }),
        )
        with self.assertRaises(ValueError) as ctx:
            docx_reader.read_docx(p_utf16_dtd)
        self.assertTrue("DTD" in str(ctx.exception) or "DOCTYPE" in str(ctx.exception))

        # 10. DOCTYPE in word/styles.xml
        p_styles_dtd = self._write_temp(
            "styles_dtd.docx",
            _build_docx({
                "word/document.xml": _wrap_doc("<w:p/>"),
                "word/styles.xml": (
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<!DOCTYPE foo>'
                    f'<w:styles xmlns:w="{W_NS}"/>'
                ).encode("utf-8"),
            }),
        )
        with self.assertRaises(ValueError) as ctx:
            docx_reader.read_docx(p_styles_dtd)
        self.assertTrue("DTD" in str(ctx.exception) or "DOCTYPE" in str(ctx.exception))

        # 11. Mixed-case / backslash _xmlsignatures/ entry
        p_sig_case = self._write_temp(
            "sig_case.docx",
            _build_docx({
                "word/document.xml": _wrap_doc("<w:p/>"),
                "word/styles.xml": _base_styles_xml(),
                "_XMLSignatures\\sig1.xml": b"<sig/>",
            }),
        )
        with self.assertRaises(ValueError) as ctx:
            docx_reader.read_docx(p_sig_case)
        self.assertIn("签名", str(ctx.exception))

    def test_rstyle_does_not_clobber_paragraph_style_with_doc_defaults(self):
        styles = _base_styles_xml(
            extra_styles=(
                '<w:style w:type="paragraph" w:styleId="Heading1">'
                '<w:name w:val="heading 1"/>'
                '<w:basedOn w:val="Normal"/>'
                '<w:rPr><w:sz w:val="32"/></w:rPr>'
                '</w:style>'
                '<w:style w:type="character" w:styleId="AccentChar">'
                '<w:name w:val="AccentChar"/>'
                '<w:rPr><w:color w:val="FF0000"/><w:i/></w:rPr>'
                '</w:style>'
            ),
            doc_defaults_rpr='<w:sz w:val="21"/>',
        )
        body = (
            '<w:p>'
            '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
            '<w:r><w:rPr><w:rStyle w:val="AccentChar"/></w:rPr><w:t>强调标题</w:t></w:r>'
            '</w:p>'
        )
        path = self._write_temp(
            "rstyle.docx",
            _build_docx({
                "word/document.xml": _wrap_doc(body),
                "word/styles.xml": styles,
            }),
        )
        doc = docx_reader.read_docx(path)
        p1 = doc["blocks"][0]
        self.assertEqual(p1["effective"]["size_pt"], 16)
        self.assertEqual(p1["effective"]["color"], "FF0000")

    def test_boundary_bold_override_mixed_and_missing_optional_parts(self):
        styles = _base_styles_xml(
            extra_styles=(
                '<w:style w:type="paragraph" w:styleId="BoldBody">'
                '<w:basedOn w:val="Normal"/>'
                '<w:rPr><w:b/></w:rPr>'
                '</w:style>'
            )
        )
        body = (
            # p:1 — style bold=True, run explicitly sets w:b="0"
            '<w:p>'
            '<w:pPr><w:pStyle w:val="BoldBody"/></w:pPr>'
            '<w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>取消加粗</w:t></w:r>'
            '</w:p>'
            # p:2 — mixed sizes 10.5pt and 12pt
            '<w:p>'
            '<w:r><w:rPr><w:sz w:val="21"/></w:rPr><w:t>小字</w:t></w:r>'
            '<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>大字</w:t></w:r>'
            '</w:p>'
            # p:3 — mixed bold (one bold, one w:b="false")
            '<w:p>'
            '<w:r><w:rPr><w:b/></w:rPr><w:t>粗</w:t></w:r>'
            '<w:r><w:rPr><w:b w:val="false"/></w:rPr><w:t>细</w:t></w:r>'
            '</w:p>'
            # p:4 — numPr present while numbering.xml is missing
            '<w:p>'
            '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr>'
            '<w:r><w:t>缺编号部件</w:t></w:r>'
            '</w:p>'
        )
        path = self._write_temp(
            "minimal.docx",
            _build_docx({
                "word/document.xml": _wrap_doc(body),
                "word/styles.xml": styles,
            }),
        )
        doc = docx_reader.read_docx(path)
        by_id = {b["id"]: b for b in doc["blocks"]}

        self.assertIs(by_id["p:1"]["effective"]["bold"], False)
        self.assertIn("bold", by_id["p:1"]["direct_keys"])

        self.assertEqual(by_id["p:2"]["effective"]["size_pt"], "mixed")
        self.assertIn("size_pt", by_id["p:2"]["direct_keys"])

        self.assertEqual(by_id["p:3"]["effective"]["bold"], "mixed")
        self.assertIn("bold", by_id["p:3"]["direct_keys"])

        self.assertEqual(doc["comments"], [])
        self.assertIsNone(by_id["p:4"]["style"]["num_info"]["num_fmt"])

    def test_readonly_invariant_and_stdlib_only_imports(self):
        raw = self._make_rich_docx_bytes()
        path = self._write_temp("ro.docx", raw)
        old_stat = path.stat()
        os.utime(path, ns=(old_stat.st_atime_ns, old_stat.st_mtime_ns))
        before_mtime_ns = path.stat().st_mtime_ns

        _ = docx_reader.read_docx(path, mode="report")

        self.assertEqual(path.read_bytes(), raw)
        self.assertEqual(path.stat().st_mtime_ns, before_mtime_ns)

        # AST check: stdlib imports only
        source = (SCRIPTS / "docx_reader.py").read_text(encoding="utf-8")
        tree = ast.parse(source)
        allowed = set(sys.stdlib_module_names)
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    top = alias.name.split(".", 1)[0]
                    self.assertIn(top, allowed, f"Non-stdlib import: {alias.name}")
            elif isinstance(node, ast.ImportFrom):
                if node.level == 0 and node.module:
                    top = node.module.split(".", 1)[0]
                    self.assertIn(top, allowed, f"Non-stdlib import from: {node.module}")


class TestDocxReaderTask2(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = Path(tmp.name)

    def _write_temp(self, name: str, data: bytes) -> Path:
        path = self.tmp / name
        path.write_bytes(data)
        return path

    def test_happy_path_compact_cross_container_context(self):
        comments = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:comments xmlns:w="{W_NS}">'
            '<w:comment w:id="42" w:author="审阅者" w:date="2026-12-21T08:00:00Z">'
            '<w:p><w:r><w:t>这段批注正文只能出现一次</w:t></w:r></w:p>'
            '</w:comment>'
            '</w:comments>'
        ).encode("utf-8")
        rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{REL_NS}">'
            f'<Relationship Id="rIdH1" Type="{HDR_REL_TYPE}" Target="header1.xml"/>'
            f'<Relationship Id="rIdF1" Type="{FTR_REL_TYPE}" Target="footer1.xml"/>'
            '</Relationships>'
        ).encode("utf-8")
        header1 = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:hdr xmlns:w="{W_NS}">'
            '<w:p><w:r><w:t>精简页眉内容</w:t></w:r></w:p>'
            '</w:hdr>'
        ).encode("utf-8")
        footer1 = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:ftr xmlns:w="{W_NS}">'
            '<w:p><w:r><w:t>精简页脚内容</w:t></w:r></w:p>'
            '</w:ftr>'
        ).encode("utf-8")
        body = (
            # p:1 with comment + textbox
            '<w:p>'
            '<w:commentRangeStart w:id="42"/>'
            '<w:r><w:t>带批注段落</w:t></w:r>'
            '<w:commentRangeEnd w:id="42"/>'
            '<w:r><w:commentReference w:id="42"/></w:r>'
            '<w:r><w:pict><w:txbxContent>'
            '<w:p><w:r><w:t>文本框独立正文</w:t></w:r></w:p>'
            '</w:txbxContent></w:pict></w:r>'
            '</w:p>'
            # Table 1: row 1 merged header (gridSpan=2 -> "基本信息") + blank col 3
            '<w:tbl>'
            '<w:tr>'
            '<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>'
            '<w:p><w:r><w:t>基本信息</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>   </w:t></w:r></w:p></w:tc>'
            '</w:tr>'
            '<w:tr>'
            '<w:tc><w:p><w:r><w:t>第二行保密词</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>第二行二列</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>第二行三列</w:t></w:r></w:p></w:tc>'
            '</w:tr>'
            '<w:tr>'
            '<w:tc><w:p><w:r><w:t>第三行一列</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>第三行二列</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>第三行三列</w:t></w:r></w:p></w:tc>'
            '</w:tr>'
            '</w:tbl>'
            # Table 2: simple header "主要内容"
            '<w:tbl>'
            '<w:tr><w:tc><w:p><w:r><w:t>主要内容</w:t></w:r></w:p></w:tc></w:tr>'
            '<w:tr><w:tc><w:p><w:r><w:t>第二行</w:t></w:r></w:p></w:tc></w:tr>'
            '<w:tr><w:tc><w:p><w:r><w:t>核心结论</w:t></w:r></w:p></w:tc></w:tr>'
            '</w:tbl>'
            '<w:sectPr>'
            '<w:headerReference w:type="default" r:id="rIdH1"/>'
            '<w:footerReference w:type="default" r:id="rIdF1"/>'
            '</w:sectPr>'
        )
        path = self._write_temp(
            "ctx.docx",
            _build_docx({
                "word/document.xml": _wrap_doc(body),
                "word/styles.xml": _base_styles_xml(),
                "word/comments.xml": comments,
                "word/_rels/document.xml.rels": rels,
                "word/header1.xml": header1,
                "word/footer1.xml": footer1,
            }),
        )
        doc = docx_reader.read_docx(path, mode="report")
        by_id = {b["id"]: b for b in doc["blocks"]}

        # Table 1 gridSpan header expansion and blank header -> ""
        r3c1 = by_id["t:1/r:3/c:1/p:1"]
        r3c2 = by_id["t:1/r:3/c:2/p:1"]
        r3c3 = by_id["t:1/r:3/c:3/p:1"]
        self.assertEqual(r3c1["location"]["table_id"], 1)
        self.assertEqual(r3c1["location"]["row"], 3)
        self.assertEqual(r3c1["location"]["col"], 1)
        self.assertEqual(r3c1["location"]["header"], "基本信息")
        self.assertEqual(r3c2["location"]["header"], "基本信息")
        self.assertEqual(r3c3["location"]["header"], "")
        self.assertNotIn("第二行保密词", json.dumps(r3c1, ensure_ascii=False))

        # Table 2 simple header
        t2r3c1 = by_id["t:2/r:3/c:1/p:1"]
        self.assertEqual(t2r3c1["location"]["table_id"], 2)
        self.assertEqual(t2r3c1["location"]["row"], 3)
        self.assertEqual(t2r3c1["location"]["col"], 1)
        self.assertEqual(t2r3c1["location"]["header"], "主要内容")

        # Compact tables index (no body text duplication)
        t1_meta = doc["tables"][0]
        self.assertEqual(t1_meta["table_id"], 1)
        self.assertEqual(t1_meta["rows"], 3)
        self.assertEqual(t1_meta["cols"], 3)
        self.assertEqual(t1_meta["headers"], ["基本信息", "基本信息", ""])
        self.assertNotIn("第二行保密词", json.dumps(doc["tables"], ensure_ascii=False))

        # Commented paragraph carries only comment_ids; full text stored once in top-level comments
        p1 = by_id["p:1"]
        self.assertEqual(p1["location"]["comment_ids"], ["42"])
        self.assertNotIn("这段批注正文只能出现一次", json.dumps(p1, ensure_ascii=False))
        self.assertEqual(len(doc["comments"]), 1)
        self.assertEqual(doc["comments"][0]["text"], "这段批注正文只能出现一次")

        # Header/footer/textbox carry compact location only
        self.assertEqual(by_id["hdr:1/p:1"]["location"]["container"], "header")
        self.assertEqual(by_id["hdr:1/p:1"]["location"]["section"], 1)
        self.assertNotIn("精简页眉内容", json.dumps(by_id["hdr:1/p:1"]["location"], ensure_ascii=False))
        self.assertEqual(by_id["ftr:1/p:1"]["location"]["container"], "footer")
        self.assertEqual(by_id["ftr:1/p:1"]["location"]["section"], 1)
        self.assertNotIn("精简页脚内容", json.dumps(by_id["ftr:1/p:1"]["location"], ensure_ascii=False))
        self.assertEqual(by_id["tbx:1/p:1"]["location"]["container"], "textbox")
        self.assertEqual(by_id["tbx:1/p:1"]["location"]["textbox_id"], 1)
        self.assertNotIn("文本框独立正文", json.dumps(by_id["tbx:1/p:1"]["location"], ensure_ascii=False))

    def test_chunk_document_termination_no_split_when_small(self):
        self.assertEqual(docx_reader.REPORT_TEXT_LIMIT, 400)
        self.assertEqual(docx_reader.CHUNK_MAX_CHARS, 20000)
        self.assertEqual(docx_reader.CHUNK_OVERLAP, 3)

        body = "".join(f'<w:p><w:r><w:t>短段落{i}</w:t></w:r></w:p>' for i in range(5))
        path = self._write_temp(
            "small.docx",
            _build_docx({
                "word/document.xml": _wrap_doc(body),
                "word/styles.xml": _base_styles_xml(),
            }),
        )
        doc = docx_reader.read_docx(path, mode="report")
        chunks = docx_reader.chunk_document(doc, max_chars=20000, overlap=3)
        self.assertEqual(len(chunks), 1)
        self.assertEqual(chunks[0]["blocks"], doc["blocks"])

    def test_convert_doc_error_paths_and_cleanup(self):
        raw_doc = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1fake-doc-payload"
        doc_path = self._write_temp("legacy.doc", raw_doc)

        # 1. Unavailable Word -> RuntimeError mentioning "另存为 .docx", converter called 0 times
        conv_calls = 0

        def never_called(_src: Path, _dst: Path) -> None:
            nonlocal conv_calls
            conv_calls += 1

        with self.assertRaises(RuntimeError) as ctx:
            docx_reader.convert_doc_to_temp_docx(
                doc_path,
                word_detector=lambda: False,
                converter=never_called,
            )
        self.assertIn("另存为 .docx", str(ctx.exception))
        self.assertEqual(conv_calls, 0)
        self.assertEqual(doc_path.read_bytes(), raw_doc)

        # 2. Converter raises after starting -> cleanup runs exact 1 time, temp file/dir deleted
        captured_dst: list[Path] = []
        cleanup_calls = 0

        def failing_converter(_src: Path, dst: Path) -> None:
            captured_dst.append(dst)
            dst.write_bytes(b"partial-temp-docx")
            raise OSError("模拟 Word 转换崩溃")

        def track_cleanup() -> None:
            nonlocal cleanup_calls
            cleanup_calls += 1

        with self.assertRaises(RuntimeError) as ctx:
            docx_reader.convert_doc_to_temp_docx(
                doc_path,
                word_detector=lambda: True,
                converter=failing_converter,
                cleanup=track_cleanup,
            )
        self.assertIn("另存为 .docx", str(ctx.exception))
        self.assertEqual(cleanup_calls, 1)
        self.assertEqual(len(captured_dst), 1)
        self.assertFalse(captured_dst[0].exists())
        self.assertFalse(captured_dst[0].parent.exists())
        self.assertEqual(doc_path.read_bytes(), raw_doc)

    def test_boundary_mode_truncation_and_invalid_mode(self):
        long_text = "甲" * 600
        exact_text = "乙" * 400
        body = (
            f'<w:p><w:r><w:t>{long_text}</w:t></w:r></w:p>'
            f'<w:p><w:r><w:t>{exact_text}</w:t></w:r></w:p>'
        )
        path = self._write_temp(
            "long_para.docx",
            _build_docx({
                "word/document.xml": _wrap_doc(body),
                "word/styles.xml": _base_styles_xml(),
            }),
        )

        spec_doc = docx_reader.read_docx(path, mode="spec")
        self.assertEqual(len(spec_doc["blocks"][0]["text"]), 600)
        self.assertFalse(spec_doc["blocks"][0]["truncated"])
        self.assertEqual(spec_doc["blocks"][0]["total_chars"], 600)

        report_doc = docx_reader.read_docx(path, mode="report")
        self.assertEqual(len(report_doc["blocks"][0]["text"]), 400)
        self.assertEqual(report_doc["blocks"][0]["text"], long_text[:400])
        self.assertTrue(report_doc["blocks"][0]["truncated"])
        self.assertEqual(report_doc["blocks"][0]["total_chars"], 600)

        self.assertEqual(len(report_doc["blocks"][1]["text"]), 400)
        self.assertFalse(report_doc["blocks"][1]["truncated"])
        self.assertEqual(report_doc["blocks"][1]["total_chars"], 400)

        with self.assertRaises(ValueError):
            docx_reader.read_docx(path, mode="invalid")

    def test_chunk_document_keeps_table_intact_and_cli_utf8_json(self):
        # Construct > 20000 chars doc with a table crossing the 20000-char boundary
        filler = "丙" * 380
        pre_paras = "".join(
            f'<w:p><w:r><w:t>前置{i:02d}{filler}</w:t></w:r></w:p>' for i in range(25)
        )
        table_rows = (
            '<w:tr>'
            '<w:tc><w:p><w:r><w:t>字段</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>说明</w:t></w:r></w:p></w:tc>'
            '</w:tr>'
            + "".join(
                '<w:tr>'
                f'<w:tc><w:p><w:r><w:t>项{r}</w:t></w:r></w:p></w:tc>'
                f'<w:tc><w:p><w:r><w:t>详情{r}{filler}</w:t></w:r></w:p></w:tc>'
                '</w:tr>'
                for r in range(1, 10)
            )
        )
        post_paras = "".join(
            f'<w:p><w:r><w:t>后置{i:02d}{filler}</w:t></w:r></w:p>' for i in range(15)
        )
        long_spec_para = f'<w:p><w:r><w:t>{"丁" * 600}</w:t></w:r></w:p>'
        path = self._write_temp(
            "big.docx",
            _build_docx({
                "word/document.xml": _wrap_doc(pre_paras + f"<w:tbl>{table_rows}</w:tbl>" + post_paras + long_spec_para),
                "word/styles.xml": _base_styles_xml(),
            }),
        )

        doc = docx_reader.read_docx(path, mode="report")
        total_chars = len(json.dumps(doc["blocks"], ensure_ascii=False, separators=(",", ":")))
        self.assertGreater(total_chars, 20000)

        chunks = docx_reader.chunk_document(doc, max_chars=20000, overlap=3)
        self.assertGreaterEqual(len(chunks), 2)

        # All nodes with table_id == 1 MUST stay inside one single chunk
        owner_chunks = {
            idx
            for idx, chunk in enumerate(chunks)
            for b in chunk["blocks"]
            if b.get("location", {}).get("table_id") == 1
        }
        self.assertEqual(len(owner_chunks), 1, f"table_id=1 split across chunks: {owner_chunks}")

        # Verify total count of table_id == 1 blocks in that single chunk matches source
        expected_t1_ids = [
            b["id"] for b in doc["blocks"] if b.get("location", {}).get("table_id") == 1
        ]
        owner_idx = next(iter(owner_chunks))
        actual_t1_ids = [
            b["id"] for b in chunks[owner_idx]["blocks"] if b.get("location", {}).get("table_id") == 1
        ]
        self.assertEqual(actual_t1_ids, expected_t1_ids)

        # Verify adjacent chunks share trailing 3-block overlap reference
        for i in range(len(chunks) - 1):
            prev_primary = [b for b in chunks[i]["blocks"] if not b.get("overlap_from_prev")]
            expected_tail_ids = [b["id"] for b in prev_primary[-3:]]
            actual_overlap_ids = [b["id"] for b in chunks[i + 1]["overlap_from_prev"]]
            self.assertEqual(actual_overlap_ids, expected_tail_ids)
            self.assertEqual(len(actual_overlap_ids), 3)
            self.assertTrue(all(b.get("overlap_from_prev") is True for b in chunks[i + 1]["overlap_from_prev"]))
            self.assertEqual(chunks[i]["meta"]["chunk_index"], i)
            self.assertEqual(chunks[i]["meta"]["chunk_count"], len(chunks))

        # CLI check: valid UTF-8 JSON output via read.py in spec mode
        proc = subprocess.run(
            [sys.executable, str(SCRIPTS / "read.py"), str(path), "--mode", "spec"],
            capture_output=True,
            check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr.decode("utf-8", errors="replace"))
        stdout_text = proc.stdout.decode("utf-8")
        cli_doc = json.loads(stdout_text)
        self.assertEqual(cli_doc["status"], "success")
        self.assertIn("formats", cli_doc)
        para_objs = [o for o in cli_doc["objects"] if o["type"] == "paragraph"]
        self.assertEqual(len(para_objs[-1]["text"]), 600)
        self.assertNotIn("truncated", para_objs[-1])

    def test_word_convert_script_disables_macros(self):
        fake_proc = mock.Mock(returncode=0, stderr="", stdout="")
        with mock.patch.object(docx_reader.subprocess, "run", return_value=fake_proc) as mock_run:
            docx_reader._default_convert_doc_with_word(self.tmp / "a.doc", self.tmp / "a.docx")
        self.assertEqual(mock_run.call_count, 1)
        cmd = mock_run.call_args.args[0]
        ps_script = cmd[-1]
        self.assertIn("$word.AutomationSecurity = 3", ps_script)
        self.assertLess(
            ps_script.index("$word.AutomationSecurity = 3"),
            ps_script.index("$word.Documents.Open("),
        )

    def test_cleanup_temp_docx_refuses_dir_outside_tempdir(self):
        fake_tmp_root = self.tmp / "fake_temp"
        fake_tmp_root.mkdir()
        outside_dir = self.tmp / "outside" / "haut_doc_fake"
        outside_dir.mkdir(parents=True)
        outside_file = outside_dir / "keep.docx"
        outside_file.write_bytes(b"keep")

        inside_dir = fake_tmp_root / "haut_doc_real"
        inside_dir.mkdir()
        inside_file = inside_dir / "drop.docx"
        inside_file.write_bytes(b"drop")

        with mock.patch.object(docx_reader.tempfile, "gettempdir", return_value=str(fake_tmp_root)):
            docx_reader.cleanup_temp_docx(outside_file)
            self.assertTrue(outside_dir.exists())
            self.assertTrue(outside_file.exists())

            docx_reader.cleanup_temp_docx(inside_file)
            self.assertFalse(inside_dir.exists())

    def test_chunk_document_trailing_table_overlap(self):
        def make_block(bid: str, text: str, table_id: int | None = None) -> dict:
            loc: dict = {"container": "table" if table_id else "body", "section": 1}
            if table_id is not None:
                loc["table_id"] = table_id
            return {
                "id": bid,
                "text": text,
                "location": loc,
                "style": {"style_id": "Normal", "style_name": "Normal", "outline_level": None, "num_info": None},
                "effective": {},
                "direct_keys": [],
                "flags": {},
            }

        table_blocks = [make_block(f"t:1/r:{r}/c:1/p:1", f"行{r}" + "戊" * 120, table_id=1) for r in range(1, 6)]
        after_blocks = [make_block(f"p:{i}", f"后段{i}" + "己" * 150) for i in range(1, 6)]
        doc = {
            "blocks": table_blocks + after_blocks,
            "tables": [{"table_id": 1, "rows": 5, "cols": 1, "headers": ["行1"]}],
            "comments": [],
            "sections": [],
            "meta": {"filename": "trailing_tbl.docx", "mode": "report"},
        }
        table_size = len(json.dumps(table_blocks, ensure_ascii=False, separators=(",", ":")))
        chunks = docx_reader.chunk_document(doc, max_chars=table_size + 50, overlap=3)
        self.assertGreaterEqual(len(chunks), 2)

        # Table 1 MUST appear exclusively in chunk 0's blocks (zero leakage into chunk 1's blocks)
        owner_chunks = {
            idx
            for idx, chunk in enumerate(chunks)
            for b in chunk["blocks"]
            if b.get("location", {}).get("table_id") == 1
        }
        self.assertEqual(owner_chunks, {0})
        self.assertEqual(
            [b["id"] for b in chunks[0]["blocks"] if b.get("location", {}).get("table_id") == 1],
            [b["id"] for b in table_blocks],
        )
        # overlap_from_prev MUST preserve all 3 trailing table blocks as context reference
        self.assertEqual(
            [b["id"] for b in chunks[1]["overlap_from_prev"]],
            [b["id"] for b in table_blocks[-3:]],
        )
        self.assertTrue(all(b.get("overlap_from_prev") is True for b in chunks[1]["overlap_from_prev"]))


if __name__ == "__main__":
    unittest.main()
