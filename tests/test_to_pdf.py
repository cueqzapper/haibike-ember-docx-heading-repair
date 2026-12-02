"""Skipped if mammoth, weasyprint or pdftotext is missing."""
import importlib.util, pathlib, shutil, subprocess, sys, tempfile, unittest, zipfile
ROOT = pathlib.Path(__file__).resolve().parent.parent
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
OK = all(importlib.util.find_spec(m) for m in ("mammoth", "weasyprint")) and shutil.which("pdftotext")

@unittest.skipUnless(OK, "mammoth, weasyprint and pdftotext needed")
class T(unittest.TestCase):
    def run_(self, style):
        with tempfile.TemporaryDirectory() as d:
            src, dst = pathlib.Path(d, "in.docx"), pathlib.Path(d, "out.pdf")
            with zipfile.ZipFile(src, "w") as z:
                z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>')
                z.writestr("_rels/.rels", f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>')
                z.writestr("word/styles.xml", f'<w:styles {W}><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style></w:styles>')
                z.writestr("word/header1.xml", f"<w:hdr {W}><w:p><w:r><w:t>Town of Example</w:t></w:r></w:p></w:hdr>")
                z.writestr("word/document.xml", f"<w:document {W}><w:body><w:p>{style}<w:r><w:t>Minutes</w:t></w:r></w:p><w:p><w:r><w:t>Present</w:t><w:tab/><w:t>Absent</w:t></w:r></w:p></w:body></w:document>")
            cmd = [sys.executable, str(ROOT / "to_pdf.py"), str(src), str(dst), "--title", "T & T"]
            r = subprocess.run(cmd, capture_output=True, text=True); again = subprocess.run(cmd, capture_output=True, text=True)
            return r, again, dst.read_bytes()
    def test_with_heading(self):
        r, again, pdf = self.run_('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
        self.assertEqual(r.returncode, 0, r.stderr); self.assertIn("missing in the PDF: 0", r.stdout); self.assertIn("headings: 1\n", r.stdout)
        self.assertIn("Town of Example", r.stdout); self.assertIn("1 tab stops", r.stdout); self.assertTrue(pdf.startswith(b"%PDF")); self.assertEqual(again.returncode, 2)
    def test_without_heading_warns(self): self.assertIn("run headings.py first", self.run_("")[0].stdout)

if __name__ == "__main__": unittest.main()
