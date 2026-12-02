"""Run: python3 -m unittest discover -s tests"""
import csv, io, pathlib, subprocess, sys, tempfile, unittest, zipfile
import xml.etree.ElementTree as ET
ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import headings as h
NS = f'xmlns:w="{h.W}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14"'
B, U = "<w:rPr><w:b/></w:rPr>", '<w:rPr><w:u w:val="single"/></w:rPr>'
def p(t, rpr="", ppr=""): return f'<w:p w14:paraId="1">{ppr}<w:r>{rpr}<w:t xml:space="preserve">{t}</w:t></w:r></w:p>'
BODY = [p("Town Board &amp; Minutes", B), p("The board met at seven."), p("OLD BUSINESS", ppr="<w:pPr/>"),
        p("New business", U, '<w:pPr><w:jc w:val="left"/></w:pPr>'), p("Reports", B, '<w:pPr><w:pStyle w:val="ListParagraph"/></w:pPr>'),
        p("Not bold", '<w:rPr><w:b w:val="0"/></w:rPr>'), p("This bold line ends like a sentence.", B),
        "<w:p><w:r>" + B + "<w:t>Present:</w:t><w:tab/><w:t>Absent:</w:t></w:r></w:p>",
        "<w:tbl><w:tr><w:tc>" + p("Cell heading", B) + "</w:tc></w:tr></w:tbl>",
        "<w:p><w:r><w:pict><w:txbxContent>" + p("Text box", B) + "</w:txbxContent></w:pict></w:r><w:r>" + B + "<w:t>Adjournment</w:t></w:r></w:p>",
        "<w:p><w:del><w:r>" + B + "<w:delText>Deleted</w:delText></w:r></w:del></w:p>"]
STY = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/></w:style>'
CORE = '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">%s</cp:coreProperties>'

class T(unittest.TestCase):
    def setUp(self): self.t = tempfile.TemporaryDirectory(); self.d = pathlib.Path(self.t.name)
    def tearDown(self): self.t.cleanup()
    def make(self, name="in.docx", body=BODY, sty=STY, core="<dc:title/>", extra=()):
        with zipfile.ZipFile(self.d / name, "w") as z:
            z.writestr("word/document.xml", f'<?xml version="1.0" encoding="UTF-8"?><w:document {NS}><w:body>{"".join(body)}</w:body></w:document>')
            z.writestr("word/styles.xml", f'<w:styles {NS}>{sty}</w:styles>'); z.writestr("docProps/core.xml", CORE % core); z.writestr("word/media/x.bin", b"\0\1")
            for n, v in extra: z.writestr(n, v)
        return self.d / name
    def cli(self, *a): return subprocess.run([sys.executable, str(ROOT / "headings.py"), *map(str, a)], capture_output=True, text=True)
    def rows(self, f, *a): return list(csv.DictReader(io.StringIO(self.cli("plan", f, *a).stdout), delimiter="\t"))
    def test_plan(self):
        got = [(r["level"], r["text"]) for r in self.rows(self.make())]
        self.assertEqual(got, [("1", "Town Board & Minutes"), ("2", "OLD BUSINESS"), ("2", "New business"), ("2", "Reports"),
                               ("0", "This bold line ends like a sentence."), ("0", "Present: Absent:"), ("2", "Adjournment")])
    def test_plan_all_lists_every_text(self):
        r = self.rows(self.make(), "--all"); self.assertEqual(len(r), 9); self.assertIn(("0", "Not bold"), [(x["level"], x["text"]) for x in r])
    def test_repeated_form_lines_get_level_0(self):
        r = self.rows(self.make(body=[p("Minutes", B), p("NAYS:"), p("NAYS:"), p("Nays:", B)])); self.assertEqual([x["level"] for x in r], ["1", "0", "0", "0"])
    def test_apply(self):
        f = self.make(); before = f.read_bytes(); (self.d / "p.tsv").write_text(self.cli("plan", f).stdout)
        r = self.cli("apply", f, self.d / "p.tsv", self.d / "out.docx", "--title", "Minutes <1> & more"); self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(f.read_bytes(), before)
        z, doc, sty = h.load(self.d / "out.docx"); names, _ = h.styles(sty)
        self.assertEqual([h.level_of(x["style"], names) for x in h.paragraphs(doc)], [1, 0, 2, 2, 2, 0, 0, 0, 2, 0])
        texts = lambda path: ["".join(e.itertext()) for e in ET.fromstring(zipfile.ZipFile(path).read("word/document.xml")).iter("{%s}p" % h.W)]
        self.assertEqual(texts(f), texts(self.d / "out.docx"))
        self.assertIn(b'mc:Ignorable="w14"', doc); self.assertEqual(z.read("word/media/x.bin"), b"\0\1")
        for e in ET.fromstring(doc).iter("{%s}pPr" % h.W): self.assertLessEqual([c.tag.split("}")[1] for c in e].count("pStyle"), 1); 
        self.assertIn('<w:pPr><w:pStyle w:val="Heading2"/><w:jc w:val="left"/></w:pPr>', doc.decode())
        self.assertEqual(ET.fromstring(z.read("docProps/core.xml"))[0].text, "Minutes <1> & more")
        self.assertEqual({r["why"] for r in self.rows(self.d / "out.docx") if r["level"] != "0"}, {"is a heading already"})
    def test_uses_existing_localised_heading_style(self):
        f = self.make(sty=STY + '<w:style w:type="paragraph" w:styleId="berschrift1"><w:name w:val="heading 1"/></w:style>')
        h.apply(str(f), [(1, 0, "Town Board & Minutes")], str(self.d / "o.docx")); z, doc, sty = h.load(self.d / "o.docx")
        self.assertIn(b'<w:pStyle w:val="berschrift1"/>', doc); self.assertNotIn(b'"Heading1"', sty)
    def test_refusals_write_nothing(self):
        f, o = self.make(), str(self.d / "o.docx")
        for rows in ([(1, 0, "Other text")], [(7, 0, "Town Board & Minutes")], [(1, 99, "x")]):
            with self.assertRaises(ValueError): h.apply(str(f), rows, o)
        signed = self.make("s.docx", extra=[("_xmlsignatures/sig1.xml", "<x/>")]); (self.d / "no.docx").write_text("no zip")
        for x in (signed, self.d / "no.docx", self.d / "missing.docx"): self.assertEqual(self.cli("plan", x).returncode, 2)
        with self.assertRaises(ValueError): h.apply(str(f), [], str(f))
        self.assertFalse(pathlib.Path(o).exists())

if __name__ == "__main__": unittest.main()
