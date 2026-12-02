#!/usr/bin/env python3
"""Word file with real headings -> tagged PDF (PDF/UA-1 mode of WeasyPrint), simple layout.

  python3 to_pdf.py in.docx out.pdf --title "Document title" [--lang en-US]

Needs: pip install mammoth weasyprint, and pdftotext (poppler). Local files only, no network calls.
It compares the words of the Word body with the words of the PDF and reports what is missing,
and it lists what a person must look at. The layout is NOT kept: this makes a plain, readable document.
Exit codes: 0 no word of the body is missing, 1 words are missing (look at the PDF), 2 refused, nothing written.
"""
import argparse, collections, html, logging, os, re, subprocess, sys, zipfile
import xml.etree.ElementTree as ET
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
CSS = "@page{size:%s;margin:2cm}body{font:11pt/1.4 sans-serif}table{border-collapse:collapse}td,th{border:1px solid #666;padding:3pt}img{max-width:100%%}"

def words(s): return collections.Counter(re.findall(r"\w+", s.lower()))
def text(xml):
    return " ".join("".join((e.text or "") if e.tag == W + "t" else " " if e.tag in (W + "tab", W + "br") else "" for e in p.iter())
                    for p in ET.fromstring(xml).iter(W + "p"))
def no_fetch(url, *a, **k):
    if url.startswith("data:"):
        from weasyprint import default_url_fetcher
        return default_url_fetcher(url)
    raise ValueError("external files are not loaded")

def main():
    a = argparse.ArgumentParser(); a.add_argument("src"); a.add_argument("dst"); a.add_argument("--title", required=True)
    a.add_argument("--lang", default="en-US"); a.add_argument("--page", default="letter", choices=["letter", "A4"]); a = a.parse_args()
    import mammoth, weasyprint
    logging.disable(logging.ERROR)
    if os.path.exists(a.dst): raise ValueError(f"{a.dst} exists already")
    with zipfile.ZipFile(a.src) as z:
        doc = z.read("word/document.xml"); body = text(doc)
        if b"<!DOCTYPE" in doc: raise ValueError("DTD in XML is not allowed")
        margin = " ".join(text(z.read(n)) for n in z.namelist() if re.fullmatch(r"word/(header|footer)\d*\.xml", n)).strip()
    with open(a.src, "rb") as f: inner = mammoth.convert_to_html(f).value
    page = (f'<!doctype html><html lang="{html.escape(a.lang, True)}"><head><meta charset="utf-8"><title>{html.escape(a.title)}</title>'
            f"<style>{CSS % a.page}</style></head><body><main>{inner}</main></body></html>")
    weasyprint.HTML(string=page, url_fetcher=no_fetch).write_pdf(a.dst, pdf_variant="pdf/ua-1")
    out = subprocess.run(["pdftotext", a.dst, "-"], capture_output=True, text=True, check=True).stdout
    missing = words(body) - words(re.sub(r"(\w)[-­‐]\n(\w)", r"\1\2", out))
    print("words in the Word body:", sum(words(body).values()), "| missing in the PDF:", sum(missing.values()), " ".join(list(missing)[:10]))
    n = len(re.findall(r"<h[1-6]", inner))
    for say, bad in ((f"headings: {n}" + ("" if n else " - a screen reader user cannot jump; run headings.py first"), True),
                     (f"header/footer text was left out: {margin[:80]!r}", bool(margin)),
                     (f"{inner.count('<table')} table(s): check header cells and reading order", "<table" in inner),
                     (f"{inner.count('<img')} image(s): check the alt texts", "<img" in inner),
                     (f"{doc.count(b'<w:tab/>')} tab stops: columns made with tabs are read line by line", b"<w:tab/>" in doc)):
        if bad: print("look:", say)
    return 1 if missing else 0

if __name__ == "__main__":
    try: sys.exit(main())
    except (ValueError, KeyError, OSError, zipfile.BadZipFile, ET.ParseError, ImportError, subprocess.CalledProcessError) as e:
        print("refused:", e, file=sys.stderr); sys.exit(2)
