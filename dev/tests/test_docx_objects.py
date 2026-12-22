"""用最小合成 DOCX 核对原生对象、位置与读取顺序。"""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from xml.sax.saxutils import escape
from zipfile import BadZipFile, ZipFile

SCRIPTS = Path(__file__).resolve().parents[1] / "haut-report-assistant" / "scripts"
sys.path.insert(0, str(SCRIPTS))
import docx_reader as reader
import read as read_tool
import read_detail as detail_tool

NS = (
    f'xmlns:w="{reader.W}" xmlns:r="{reader.R_NS}" xmlns:mc="{reader.MC_NS}" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
    'xmlns:x="urn:unsupported"'
)


def p(text):
    return f'<w:p><w:r><w:t>{escape(text)}</w:t></w:r></w:p>'


def sdt(content, *, locked=False):
    props = '<w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr>' if locked else ''
    return f'<w:sdt>{props}<w:sdtContent>{content}</w:sdtContent></w:sdt>'


def document(body):
    return f'<w:document {NS}><w:body>{body}</w:body></w:document>'.encode()


class DocxCase(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = Path(tmp.name)

    def docx(self, body, parts=None, *, name="fixture.docx"):
        path = self.tmp / name
        with ZipFile(path, "w") as package:
            package.writestr(reader.MAIN, document(body))
            for part, data in (parts or {}).items():
                package.writestr(part, data)
        return path


class Views(DocxCase):
    def test_formats(self):
        styles = f"""<w:styles {NS}><w:style w:styleId="Normal"><w:rPr><w:sz w:val="24"/></w:rPr></w:style></w:styles>"""
        other = """<w:p><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>乙</w:t></w:r></w:p>"""
        path = self.docx(p("甲") + other, {reader.STYLES: styles})
        result = read_tool.read(path)
        self.assertEqual([o["format_id"] for o in result["objects"]], ["f1", "f1"])
        self.assertEqual(result["formats"]["f1"]["count"], 2)
        self.assertNotIn("runs", result["objects"][0])
        detail = detail_tool.read_detail(path, ["p:1", "p:2"])
        self.assertEqual([o["runs"][0]["sources"]["size_pt"]["origin"] for o in detail["objects"]],
                         ["style:Normal", "direct"])

    def test_no_ids(self):
        with self.assertRaises(ValueError):
            detail_tool.read_detail(self.docx(p("样例")), [])

    def test_unknown(self):
        with self.assertRaisesRegex(ValueError, "p:99"):
            detail_tool.read_detail(self.docx(p("样例")), ["p:99"])

    def test_preview(self):
        text = "甲" * 100
        path = self.docx(p(text) + f"""<w:p><w:r><w:t>{text}</w:t></w:r><w:r>
            <w:rPr><w:sz w:val="24"/></w:rPr><w:t>乙</w:t></w:r></w:p>""")
        result = read_tool.read(path)
        first, second = result["objects"]
        self.assertNotIn("truncated", first)
        self.assertNotIn("total_chars", first)
        self.assertNotIn("location", first)
        self.assertNotIn("flags", first)
        self.assertNotIn("writable", first)
        self.assertEqual((second["text"], second["total_chars"], second["truncated"]), (text, 101, True))
        self.assertEqual(result["formats"][second["format_id"]]["size_pt"], "mixed")
        self.assertEqual(read_tool.read(path, "spec")["objects"][1]["text"], text + "乙")
        self.assertEqual(detail_tool.read_detail(path, ["p:2"])["objects"][0]["text"], text + "乙")

    def test_section_type_not_overwritten(self):
        path = self.docx(p("正文") + '<w:sectPr><w:type w:val="nextPage"/></w:sectPr>')
        result = read_tool.read(path)
        self.assertEqual(result["summary"]["counts"].get("section"), 1)
        self.assertNotIn("nextPage", result["summary"]["counts"])
        sec = next(o for o in result["objects"] if o["id"] == "sect:1")
        self.assertEqual(sec["type"], "section")
        self.assertEqual(sec["section_type"], "nextPage")

    def test_order(self):
        path = self.docx(p("长" * 500) + p("丙"))
        with patch.object(reader, "read_docx", wraps=reader.read_docx) as parse:
            detail = detail_tool.read_detail(path, ["p:2", "p:1", "p:2"])
            self.assertEqual(parse.call_count, 1)
        self.assertEqual([o["id"] for o in detail["objects"]], ["p:2", "p:1"])
        self.assertEqual(len(detail["objects"][1]["text"]), 500)
        self.assertEqual(len(read_tool.read(path)["objects"][0]["text"]), 100)


class Runs(DocxCase):
    def block(self, props, parts=None):
        body = f"<w:p><w:r><w:rPr>{props}</w:rPr><w:t>文字</w:t></w:r></w:p>"
        return reader.read_docx(self.docx(body, parts), mode="spec")["blocks"][0]

    def test_theme(self):
        parts = {
            reader.DOC_RELS: f"""<Relationships xmlns="{reader.REL_NS}"><Relationship Id="theme"
                Type="{reader.R_NS}/theme" Target="theme/custom.xml"/></Relationships>""",
            "word/theme/custom.xml": f"""<a:theme {NS}><a:themeElements>
                <a:fontScheme><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="宋体"/>
                </a:minorFont></a:fontScheme>
                <a:clrScheme><a:accent1><a:srgbClr val="123abc"/></a:accent1></a:clrScheme>
                </a:themeElements></a:theme>""",
        }
        b = self.block("""<w:rFonts w:asciiTheme="minorAscii" w:eastAsiaTheme="minorEastAsia"/>
                       <w:color w:themeColor="accent1" w:val="FFFFFF"/>""", parts)
        run = b["runs"][0]
        self.assertEqual(run["effective"]["font_en"], "Calibri")
        self.assertEqual(b["effective"]["font_zh"], "宋体")
        self.assertEqual(b["effective"]["color"], "123ABC")
        self.assertEqual(run["raw"]["rFonts"]["asciiTheme"], "minorAscii")

    def test_missing(self):
        run = self.block("<w:rFonts w:eastAsiaTheme=\"majorEastAsia\"/>")["runs"][0]
        self.assertIsNone(run["effective"]["font_zh"])
        self.assertEqual(run["sources"]["font_zh"]["unresolved"], "majorEastAsia")

    def test_cycle(self):
        styles = f"""<w:styles {NS}><w:style w:styleId="Normal"><w:basedOn w:val="Normal"/>
                     <w:rPr><w:sz w:val="20"/></w:rPr></w:style></w:styles>"""
        b = self.block("<w:sz w:val=\"24\"/>", {reader.STYLES: styles})
        self.assertTrue(b["style"]["cycle_detected"])
        self.assertEqual(b["runs"][0]["effective"]["size_pt"], 12)

    def test_direct_off(self):
        styles = f"""<w:styles {NS}><w:style w:styleId="Normal"><w:rPr><w:b/></w:rPr></w:style></w:styles>"""
        b = self.block("<w:b w:val=\"0\"/>", {reader.STYLES: styles})
        self.assertIs(b["runs"][0]["effective"]["bold"], False)
        self.assertIn("bold", b["runs"][0]["direct_keys"])

    def test_revision(self):
        path = self.docx("""<w:p><w:del w:id="1"><w:r><w:delText>五号</w:delText></w:r></w:del>
                         <w:ins w:id="2"><w:r><w:t>小四号</w:t></w:r></w:ins></w:p>""")
        before = (path.read_bytes(), path.stat().st_mtime_ns)
        b = reader.read_docx(path, mode="spec")["blocks"][0]
        self.assertEqual(b["text"], "小四号")
        self.assertEqual([(r["type"], r["text"]) for r in b["revisions"]], [("del", "五号"), ("ins", "小四号")])
        self.assertEqual((path.read_bytes(), path.stat().st_mtime_ns), before)


class Traversal(DocxCase):
    def traverse(self, body):
        doc = reader.read_docx(self.docx(body))
        root = reader.parse_xml(document(body))
        nodes = list(reader.iter_document_nodes(root))
        again = list(reader.iter_document_nodes(root))
        ids = [n["id"] for n in nodes]
        self.assertEqual(len(ids), len(set(ids)))
        self.assertEqual(ids, [n["id"] for n in again])
        for first, second in zip(nodes, again):
            self.assertIs(first["element"], second["element"])
        self.assertEqual([b["id"] for b in doc["blocks"]],
                         [n["id"] for n in nodes if n["type"] == "paragraph"])
        return doc, nodes

    def test_sdt(self):
        body = ''.join([
            sdt(sdt(p('甲'))), sdt(sdt(p('乙')), locked=True),
            sdt(f'<w:customXml>{p("丙")}</w:customXml>'),
            sdt(f'<w:del>{p("旧")}</w:del><w:ins>{p("丁")}</w:ins>'),
            sdt('<w:p><x:unknown><w:r><w:t>戊</w:t></w:r></x:unknown></w:p>'),
            sdt(p('己')),
        ])
        doc, nodes = self.traverse(body)
        self.assertEqual([b["text"] for b in doc["blocks"]], list('甲乙丙丁戊己'))
        self.assertEqual([n["id"] for n in nodes], [f'p:{i}' for i in range(1, 7)])
        self.assertEqual([n["writable"] for n in nodes], [True, False, True, False, False, True])

    def test_empty(self):
        doc, nodes = self.traverse(sdt('') + '<w:sdt><w:sdtPr/></w:sdt>')
        self.assertEqual(nodes, [])
        self.assertEqual(doc["blocks"], [])
        self.assertEqual(doc["tables"], [])

    def test_choice(self):
        body = (f'<mc:AlternateContent><mc:Choice Requires="w x">{p("不支持")}</mc:Choice>'
                f'<mc:Fallback>{sdt(p("后备"))}</mc:Fallback></mc:AlternateContent>')
        doc, nodes = self.traverse(body)
        self.assertEqual([b["text"] for b in doc["blocks"]], ['后备'])
        self.assertEqual([n["id"] for n in nodes], ['p:1'])

    def test_cell_order(self):
        inner = f'<w:tbl><w:tr><w:tc>{p("内表")}</w:tc></w:tr></w:tbl>'
        cell = ('<w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge w:val="restart"/></w:tcPr>'
                f'{p("前")}{sdt(inner)}{p("后")}</w:tc>')
        body = (f'<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr>{sdt(cell)}</w:tr>'
                '<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge/></w:tcPr>'
                '<w:p/></w:tc></w:tr></w:tbl>')
        doc, nodes = self.traverse(body)
        self.assertEqual([n["id"] for n in nodes], [
            't:1', 't:1/r:1/c:1/p:1', 't:2', 't:2/r:1/c:1/p:1',
            't:1/r:1/c:1/p:2', 't:1/r:2/c:1/p:1',
        ])
        self.assertEqual([b["text"] for b in doc["blocks"]], ['前', '内表', '后', ''])
        outer, nested = doc["tables"]
        self.assertEqual(outer["headers"], ['前后', '前后'])
        self.assertEqual(nested["parent_table_id"], 1)
        first, _, last, continuation = [b["location"] for b in doc["blocks"]]
        for loc in (first, last):
            self.assertEqual((loc["grid_span"], loc["row_span"], loc["v_merge"]), (2, 2, 'restart'))
            self.assertTrue(loc["is_header"])
        self.assertEqual(continuation["v_merge"], 'continue')

    def test_drawing(self):
        body = (
            '<w:p><w:r><w:t>宿主</w:t><mc:AlternateContent><mc:Choice Requires="wps">'
            '<w:drawing><wp:anchor><wp:extent cx="300" cy="400"/><a:graphic>'
            '<wps:txbx><w:txbxContent><w:p><w:r><w:t>框内</w:t><w:drawing>'
            '<wp:inline><wp:extent cx="120" cy="80"/><a:graphic><a:blip r:embed="rId9"/>'
            '</a:graphic></wp:inline></w:drawing></w:r></w:p></w:txbxContent></wps:txbx>'
            '</a:graphic></wp:anchor></w:drawing></mc:Choice>'
            '<mc:Fallback><w:t>重复</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>'
        )
        doc, nodes = self.traverse(body)
        self.assertEqual([n["type"] for n in nodes], ['paragraph', 'textbox', 'paragraph', 'image'])
        self.assertEqual([b["text"] for b in doc["blocks"]], ['宿主', '框内'])
        box, = doc["meta"]["textboxes"]
        self.assertEqual((box["host_id"], box["anchor"], box["cx"], box["cy"]), ('p:1', 'anchor', 300, 400))
        self.assertEqual(doc["blocks"][1]["location"]["host_id"], 'p:1')
        image, = doc["meta"]["images"]
        self.assertEqual((image["host_id"], image["r_id"]), ('tbx:1/p:1', 'rId9'))
        self.assertEqual((image["anchor"], image["cx"], image["cy"]), ('inline', 120, 80))


def relationships(*entries):
    items = "".join(
        f'<Relationship Id="{rid}" Type="{reader.R_NS}/{kind}" Target="{target}" '
        f'TargetMode="{mode[0] if mode else "Internal"}"/>'
        for rid, kind, target, *mode in entries
    )
    return f'<Relationships xmlns="{reader.REL_NS}">{items}</Relationships>'


class Status(DocxCase):
    image = '<w:p><w:r><w:drawing><wp:inline><a:blip r:embed="I"/></wp:inline></w:drawing></w:r></w:p>'

    def cli(self, script, path, code, *args):
        proc = subprocess.run([sys.executable, str(SCRIPTS / script), str(path), *args],
                              capture_output=True)
        self.assertEqual(proc.returncode, code, proc.stderr.decode('utf-8', errors='replace'))
        return json.loads(proc.stdout.decode('utf-8'))

    def test_valid(self):
        path = self.docx(p('正文'))
        result = self.cli('read.py', path, 0)
        self.assertEqual((result['status'], result['objects'][0]['text']), ('success', '正文'))
        detail = self.cli('read_detail.py', path, 0, '--ids', 'p:1')
        self.assertEqual((detail['status'], detail['objects'][0]['text']), ('success', '正文'))
        error = self.cli('read_detail.py', path, 1, '--ids', 'p:99')
        self.assertEqual(error['status'], 'failed')
        self.assertIn('p:99', error['warnings'][0]['reason'])
        missing_ids = subprocess.run([sys.executable, str(SCRIPTS / 'read_detail.py'), str(path)],
                                     capture_output=True)
        self.assertEqual(missing_ids.returncode, 2)
        empty_ids = subprocess.run([sys.executable, str(SCRIPTS / 'read_detail.py'), str(path), '--ids', 'p:1, '],
                                   capture_output=True)
        self.assertEqual(empty_ids.returncode, 2)

    def test_empty_image(self):
        self.assertEqual(read_tool.read(self.docx(''))['status'], 'success')
        parts = {reader.DOC_RELS: relationships(('I', 'image', 'media/a.png')), 'word/media/a.png': b'png'}
        result = read_tool.read(self.docx(self.image, parts))
        self.assertEqual(result['status'], 'success')
        self.assertEqual(result['summary']['counts']['image'], 1)

    def test_bad_zip(self):
        bad = self.tmp / 'bad.docx'
        bad.write_bytes(b'not a zip')
        xml = self.tmp / 'xml.docx'
        with ZipFile(xml, 'w') as package:
            package.writestr(reader.MAIN, b'<broken>')
        for path, exc in ((bad, BadZipFile), (xml, ValueError)):
            with self.subTest(path=path):
                with self.assertRaises(exc):
                    reader.read_docx(path)
                for result in (read_tool.read(path), detail_tool.read_detail(path, ['p:1']),
                               self.cli('read.py', path, 1),
                               self.cli('read_detail.py', path, 1, '--ids', 'p:1')):
                    self.assertEqual(result['status'], 'failed')
                    self.assertTrue(result['warnings'][0]['reason'])

    def test_partial(self):
        path = self.docx(p('可靠') + '<w:p><w:r><w:object><x:ole/></w:object></w:r></w:p>')
        result = self.cli('read.py', path, 2)
        self.assertEqual(result['status'], 'partial')
        first, affected = result['objects']
        self.assertEqual(first['text'], '可靠')
        self.assertTrue(first.get('writable', True))
        self.assertNotIn('writable', first)
        self.assertFalse(affected['writable'])
        warning = result['warnings'][0]
        self.assertEqual(warning['location']['id'], 'p:2')
        self.assertTrue(warning['code'] and warning['reason'] and affected['protection'])
        self.assertEqual(detail_tool.read_detail(path, ['p:1'])['status'], 'partial')
        self.assertEqual(self.cli('read_detail.py', path, 2, '--ids', 'p:1')['status'], 'partial')

    def test_lost_body(self):
        body = (f'<x:wrapper>{p("遗漏")}</x:wrapper>'
                '<w:sectPr><w:footerReference r:id="F"/></w:sectPr>')
        parts = {reader.DOC_RELS: relationships(('F', 'footer', 'f.xml')),
                 'word/f.xml': f'<w:ftr {NS}>{p("页脚")}</w:ftr>'}
        path = self.docx(body, parts)
        result = self.cli('read.py', path, 1)
        self.assertEqual(result['status'], 'failed')
        self.assertEqual(result['warnings'][0]['location']['part'], reader.MAIN)
        self.assertEqual(self.cli('read_detail.py', path, 1, '--ids', 'ftr:1/p:1')['status'], 'failed')
        self.assertEqual(read_tool.read(self.docx(p('保留') + body, parts))['status'], 'partial')

    def test_missing_references(self):
        body = (p('安全') + self.image + '<w:p><w:r><w:commentReference w:id="4"/></w:r></w:p>'
                '<w:p><w:r><w:footnoteReference w:id="5"/></w:r></w:p>')
        doc = reader.read_docx(self.docx(body, {reader.DOC_RELS: relationships(('I', 'image', 'lost.png'))}))
        self.assertEqual(doc['meta']['status'], 'partial')
        self.assertEqual({w['location']['id'] for w in doc['meta']['warnings']}, {'p:2', 'p:3', 'p:4'})
        self.assertEqual([b['writable'] for b in doc['blocks']], [True, False, False, False])
        self.assertTrue(all(b['protection'] for b in doc['blocks'][1:]))

    def test_revision_and_fields(self):
        body = (f'<w:del>{p("删除")}</w:del><w:ins>{p("保留")}</w:ins>'
                '<w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>2</w:t></w:r></w:fldSimple>'
                '<w:r><w:fldChar w:fldCharType="end"/><w:drawing/></w:r></w:p>'
                f'<mc:AlternateContent><mc:Choice Requires="x"><x:omit>{p("忽略")}</x:omit></mc:Choice>'
                f'<mc:Fallback>{sdt(p("后备"))}</mc:Fallback></mc:AlternateContent>')
        result = read_tool.read(self.docx(body))
        self.assertEqual(result['status'], 'success')
        self.assertTrue(result['warnings'])
        self.assertEqual([o['text'] for o in result['objects']], ['保留', '2', '后备'])
        self.assertFalse(result['objects'][0]['writable'])

    def test_unknown(self):
        for content in ('<x:opaque/>', '<w:unknown/>', '<w:drawing><a:graphic><x:chart/></a:graphic></w:drawing>'):
            with self.subTest(content=content):
                result = read_tool.read(self.docx(p('可靠') + f'<w:p><w:r>{content}</w:r></w:p>'))
                self.assertEqual(result['status'], 'partial')
                self.assertFalse(result['objects'][1]['writable'])


class Parts(DocxCase):
    def test_random_footer(self):
        body = ('<w:p><w:pPr><w:sectPr><w:footerReference r:id="F" w:type="default"/>'
                '</w:sectPr></w:pPr></w:p><w:sectPr/>')
        table = f'<w:tbl><w:tr><w:tc>{p("格内")}</w:tc></w:tr></w:tbl>'
        doc = reader.read_docx(self.docx(body, {
            reader.DOC_RELS: relationships(("F", "footer", "../parts/./random.xml")),
            "parts/random.xml": f'<w:ftr {NS}>{sdt(p("生效") + table)}</w:ftr>',
            "word/footer2.xml": f'<w:ftr {NS}>{p("孤立")}</w:ftr>',
        }))
        _, footer, cell = doc["blocks"]
        self.assertEqual([footer["text"], cell["text"]], ["生效", "格内"])
        self.assertEqual(footer["id"], "ftr:1/p:1")
        self.assertEqual(cell["location"]["part"], "parts/random.xml")
        self.assertFalse(cell["writable"])
        self.assertTrue(cell["id"].startswith("ftr:1/"))
        self.assertEqual([r["section"] for r in cell["location"]["references"]], [1, 2])
        self.assertTrue(doc["sections"][1]["footer_refs"][0]["inherited"])
        self.assertNotIn("word/footer2.xml", doc["meta"]["parsed_parts"])

    def test_orphan(self):
        doc = reader.read_docx(self.docx("", {
            reader.DOC_RELS: relationships(("F", "footer", "footer1.xml")),
            "word/footer1.xml": f'<w:ftr {NS}>{p("未引用")}</w:ftr>',
        }))
        self.assertEqual(doc["blocks"], [])
        self.assertEqual(doc["sections"], [])
        self.assertNotIn("word/footer1.xml", doc["meta"]["parsed_parts"])

    def test_unsafe(self):
        for entry in (("F", "footer", "footer1.xml", "External"),
                      ("F", "footer", "https://example.invalid/a"),
                      ("F", "footer", "../../word/footer1.xml"),
                      ("F", "footer", "/../word/footer1.xml"),
                      ("F", "header", "footer1.xml"), ("F", "footer", "missing.xml")):
            with self.subTest(entry=entry), patch("urllib.request.urlopen") as external:
                doc = reader.read_docx(self.docx(
                    '<w:sectPr><w:footerReference r:id="F"/></w:sectPr>', {
                        reader.DOC_RELS: relationships(entry),
                        "word/footer1.xml": f'<w:ftr {NS}>{p("禁止读取")}</w:ftr>',
                    }))
                external.assert_not_called()
                self.assertEqual(doc["blocks"], [])
                self.assertNotIn("word/footer1.xml", doc["meta"]["parsed_parts"])
                warning, = doc["meta"]["warnings"]
                self.assertEqual(warning["location"]["r_id"], "F")
                self.assertTrue(warning["code"] and warning["reason"])

    def test_shared(self):
        refs = "".join(f'<w:headerReference w:type="{kind}" r:id="H"/>'
                       for kind in ("default", "first", "even"))
        body = (f'<w:p><w:pPr><w:sectPr>{refs}<w:titlePg/></w:sectPr></w:pPr></w:p>'
                '<w:sectPr><w:titlePg w:val="0"/></w:sectPr>')
        path = self.docx(body, {
            reader.DOC_RELS: relationships(("H", "header", "/word/shared.xml"),
                                           ("S", "settings", "options.xml")),
            "word/options.xml": f'<w:settings {NS}><w:evenAndOddHeaders/></w:settings>',
            "word/shared.xml": f'<w:hdr {NS}>{p("共享")}</w:hdr>',
        })
        with patch.object(reader, "parse_xml", wraps=reader.parse_xml) as parse:
            doc = reader.read_docx(path)
        self.assertEqual(sum(c.args[1] == "word/shared.xml" for c in parse.call_args_list), 1)
        _, header = doc["blocks"]
        self.assertEqual({(r["section"], r["type"]) for r in header["location"]["references"]},
                         {(1, "default"), (1, "first"), (1, "even"), (2, "default"), (2, "even")})
        second = {r["type"]: r for r in doc["sections"][1]["header_refs"]}
        self.assertFalse(second["first"]["applicable"])
        self.assertTrue(second["even"]["inherited"])

    def test_notes(self):
        body = ('<w:p><w:commentRangeStart w:id="7"/><w:r><w:t>甲</w:t>'
                '<w:footnoteReference w:id="7"/><w:endnoteReference w:id="7"/></w:r></w:p>'
                '<w:p><w:r><w:t>乙</w:t></w:r><w:commentRangeEnd w:id="7"/>'
                '<w:r><w:commentReference w:id="7"/></w:r></w:p>' + p("丙"))
        table = ('<w:tbl><w:tr><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr>'
                 '<w:t>内表</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
        parts = {reader.DOC_RELS: relationships(("F", "footnotes", "f.xml"),
                                                ("E", "endnotes", "e.xml"),
                                                ("C", "comments", "c.xml"))}
        for kind in ("footnote", "endnote", "comment"):
            sep = (f'<w:{kind} w:id="0" w:type="separator">{p("分隔符")}</w:{kind}>'
                   if kind != "comment" else "")
            parts[f"word/{kind[0]}.xml"] = (
                f'<w:{kind}s {NS}>{sep}<w:{kind} w:id="7">{sdt(p(kind) + table)}'
                f'</w:{kind}></w:{kind}s>')
        doc = reader.read_docx(self.docx(body, parts))
        self.assertEqual(doc["meta"]["warnings"], [])
        self.assertEqual(doc["blocks"][0]["location"]["note_ids"], ["footnote:7", "endnote:7"])
        self.assertNotIn("comment_ids", doc["blocks"][2]["location"])
        comment, = doc["comments"]
        self.assertEqual(comment["reference_ids"], ["p:1", "p:2"])
        notes = doc["meta"]["notes"]
        self.assertEqual([n["id"] for n in notes], ["footnote:7", "endnote:7"])
        self.assertEqual([n["reference_ids"] for n in notes], [["p:1"], ["p:1"]])
        ids = set()
        for item in [*notes, comment]:
            first, nested = item["blocks"]
            self.assertEqual(first["text"], item["type"])
            self.assertEqual(item["tables"][0]["headers"], ["内表"])
            self.assertTrue(nested["effective"]["bold"])
            self.assertFalse(nested["writable"])
            ids.update([first["id"], nested["id"], item["tables"][0]["id"]])
        self.assertEqual(len(ids), 9)

    def test_missing_note(self):
        body = '<w:p><w:r><w:footnoteReference w:id="3"/></w:r></w:p>'
        doc = reader.read_docx(self.docx(body))
        warning, = doc["meta"]["warnings"]
        self.assertEqual(warning["location"]["id"], "p:1")
        self.assertEqual(warning["location"]["note_id"], "footnote:3")

    def test_theme_relationship(self):
        for mode in ("Internal", "External"):
            with self.subTest(mode=mode):
                path = self.docx(p("甲"), {
                    reader.DOC_RELS: relationships(("T", "theme", "../palette.xml", mode)),
                    "palette.xml": f"<a:theme {NS}/>",
                })
                doc = reader.read_docx(path)
                self.assertEqual("palette.xml" in doc["meta"]["parsed_parts"], mode == "Internal")
