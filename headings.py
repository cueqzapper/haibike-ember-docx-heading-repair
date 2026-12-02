#!/usr/bin/env python3
"""docx-heading-repair: turn bold "fake headings" in a Word file into real heading styles.

  headings.py plan  in.docx [--all] > plan.tsv    list likely headings with a suggested level
                                                  (--all: every paragraph with text, the others with level 0)
  (a person edits the first column: 1-6 = heading level, 0 = leave it alone)
  headings.py apply in.docx plan.tsv out.docx [--title "Document title"]

Why: Word writes tags into a PDF from styles, not from bold text. Without heading styles a
screen reader user cannot jump through the document.
Standard library only, no network calls. The input file is never changed. Texts are never changed.
Exit codes: 0 done, 2 refused or unreadable input (nothing is written).
"""
import csv, io, os, re, sys, zipfile
from collections import Counter
from xml.parsers import expat
from xml.sax.saxutils import escape, quoteattr
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MAX = 100_000_000

def on(a): return a.get(W + " val", "1") not in ("0", "false", "off", "none")

def parse(xml, handler_start, handler_end=None, handler_text=None):
    p = expat.ParserCreate(namespace_separator=" ")
    def no_dtd(*a): raise ValueError("DTD in XML is not allowed")
    p.StartDoctypeDeclHandler = no_dtd; p.buffer_text = False
    p.StartElementHandler = lambda n, a: handler_start(n, a, p.CurrentByteIndex)
    if handler_end: p.EndElementHandler = lambda n: handler_end(n)
    if handler_text: p.CharacterDataHandler = handler_text
    p.Parse(xml, True)

def tag_end(xml, i):
    """Byte index after the '>' of the tag that starts at i (quotes respected)."""
    q = None
    for j in range(i, len(xml)):
        c = xml[j:j + 1]
        if q: q = None if c == q else q
        elif c in (b'"', b"'"): q = c
        elif c == b">": return j + 1
    raise ValueError("broken XML")

def paragraphs(xml):
    """Body paragraphs outside tables and text boxes: text, formatting and byte positions."""
    out, path, cur, run, skip = [], [], None, None, 0
    def start(n, a, i):
        nonlocal cur, run, skip
        path.append(n); n = n.replace(W + " ", "w:")
        if n == "w:tbl": skip += 1
        if n == "w:p":
            if cur is None and not skip: cur = dict(start=i, depth=len(path), ppr=None, pstyle=None, style="", runs=[])
            else: skip += 1
        elif cur and not skip:
            up = [x.replace(W + " ", "w:") for x in path[-3:-1]]
            if n == "w:pPr" and up[-1] == "w:p": cur["ppr"] = i
            elif n == "w:pStyle" and up == ["w:p", "w:pPr"]: cur["pstyle"], cur["style"] = i, a.get(W + " val", "")
            elif n == "w:r": run = dict(t="", b=False, u=False, caps=False); cur["runs"].append(run)
            elif run is not None and up == ["w:r", "w:rPr"] and n in ("w:b", "w:u", "w:caps"): run[n[2:]] = on(a)
            elif run is not None and n in ("w:tab", "w:br", "w:cr") and up[-1] == "w:r": run["t"] += "\t" if n == "w:tab" else "\n"
    def end(n):
        nonlocal cur, run, skip
        d = len(path); path.pop(); n = n.replace(W + " ", "w:")
        if n == "w:tbl": skip -= 1
        elif n == "w:p":
            if skip: skip -= 1
            elif cur and d == cur["depth"]: out.append(cur); cur = run = None
        elif n == "w:r" and not skip: run = None
    def text(s):
        if run is not None and not skip and path[-1] == W + " t": run["t"] += s
    parse(xml, start, end, text)
    for p in out: p["text"] = re.sub(r"[ \xa0]+", " ", "".join(r["t"] for r in p["runs"])).strip()
    return out

def styles(xml):
    """styleId -> name for paragraph styles, and the default paragraph style."""
    names, cur, default = {}, None, ""
    def start(n, a, i):
        nonlocal cur, default
        if n == W + " style":
            cur = a.get(W + " styleId") if a.get(W + " type") == "paragraph" else None
            if cur and a.get(W + " default") in ("1", "true"): default = cur
        elif n == W + " name" and cur and cur not in names: names[cur] = a.get(W + " val", "")
    parse(xml, start); return names, default

def level_of(style, names):
    m = re.fullmatch(r"heading ([1-9])", names.get(style, "").lower()); return int(m[1]) if m else 0

def plan(paras, names, everything=False):
    rows, first = [], not any(level_of(p["style"], names) for p in paras)
    for i, p in enumerate(paras):
        t, runs = p["text"], [r for r in p["runs"] if r["t"].strip()]
        lv = level_of(p["style"], names)
        if lv and t: rows.append((lv, i, "is a heading already", t)); continue
        if not runs: continue
        if everything: rows.append((0, i, "", t))
        if len(t) > 100 or len(t.split()) > 12 or not re.search(r"[^\W\d_]{2}", t): continue
        why = [w for w, k in (("bold", "b"), ("underlined", "u"), ("capitals", "caps")) if all(r[k] for r in runs)]
        if "capitals" not in why and t.upper() == t and len(re.findall(r"[^\W\d_]", t)) >= 4: why.append("capitals")
        if not why: continue
        odd = "has a tab or line break" if re.search(r"[\t\n]", t) else "ends like a sentence" if t[-1] in ".,;!?" else ""
        if everything: rows.pop()
        rows.append((0 if odd else 1 if first else 2, i, " and ".join(why) + (", but " + odd if odd else ""), t))
        if not odd: first = False
    n = Counter(r[3].lower() for r in rows)  # "NAYS:" ten times is a form line, not a section
    return [(0, i, w + ", but the same text comes 3 or more times", t) if lv and w != "is a heading already" and n[t.lower()] > 2 else (lv, i, w, t) for lv, i, w, t in rows]

def load(path):
    z = zipfile.ZipFile(path); names = z.namelist()
    if "word/document.xml" not in names: raise ValueError("not a Word .docx file")
    if any(n.startswith("_xmlsignatures/") for n in names): raise ValueError("the file is digitally signed; a change would break the signature")
    if sum(i.file_size for i in z.infolist()) > MAX: raise ValueError("file too large when unpacked")
    doc = z.read("word/document.xml")
    if f'xmlns:w="{W}"'.encode() not in doc: raise ValueError("unusual XML prefix or strict OOXML; save the file again as .docx")
    if re.match(rb"\xff\xfe|\xfe\xff", doc): raise ValueError("UTF-16 is not supported")
    return z, doc, z.read("word/styles.xml") if "word/styles.xml" in names else None

def apply(src, rows, dst, title=None):
    if os.path.exists(dst): raise ValueError(f"{dst} exists already")
    z, doc, sty = load(src)
    if sty is None: raise ValueError("the file has no styles part")
    paras = paragraphs(doc); names, default = styles(sty); new = {}; edits = []
    for lv, i, text in rows:
        if not 0 <= i < len(paras) or re.sub(r"\s+", " ", paras[i]["text"]) != text: raise ValueError(f"plan does not fit the file at paragraph {i}: {text!r}")
        if not 0 <= lv <= 6: raise ValueError(f"level must be 0 to 6, not {lv}")
        p = paras[i]
        if lv == 0 or level_of(p["style"], names) == lv: continue
        sid = next((s for s in names if level_of(s, names) == lv), None)
        if not sid:
            sid = f"Heading{lv}"
            while sid in names: sid += "x"
            names[sid] = f"heading {lv}"; new[lv] = sid
        s = f'<w:pStyle w:val={quoteattr(sid)}/>'.encode()
        if p["pstyle"] is not None: edits.append((p["pstyle"], tag_end(doc, p["pstyle"]), s))
        elif p["ppr"] is not None:
            e = tag_end(doc, p["ppr"]); empty = doc[e - 2:e] == b"/>"
            edits.append((p["ppr"], e, b"<w:pPr>" + s + b"</w:pPr>") if empty else (e, e, s))
        else: e = tag_end(doc, p["start"]); edits.append((e, e, b"<w:pPr>" + s + b"</w:pPr>"))
    for a, b, s in sorted(edits, reverse=True): doc = doc[:a] + s + doc[b:]
    add = "".join(f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="heading {lv}"/>' + (f"<w:basedOn w:val={quoteattr(default)}/><w:next w:val={quoteattr(default)}/>" if default else "")
                  + f'<w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val="{lv - 1}"/></w:pPr></w:style>' for lv, sid in sorted(new.items())).encode()
    if add:
        k = sty.rfind(b"</w:styles>")
        if k < 0: raise ValueError("unusual styles part")
        sty = sty[:k] + add + sty[k:]
    change = {"word/document.xml": doc, "word/styles.xml": sty}
    if title is not None:
        core = z.read("docProps/core.xml") if "docProps/core.xml" in z.namelist() else None
        if core is None: raise ValueError("no document properties part; set the title in Word")
        t = ('<dc:title xmlns:dc="http://purl.org/dc/elements/1.1/">' + escape(title) + "</dc:title>").encode()
        core, n = re.subn(rb"<dc:title(?:\s[^>]*)?(?:/>|>.*?</dc:title>)", lambda m: t, core, count=1, flags=re.S)
        if not n:
            core, n = re.subn(rb"</([\w.-]+:)?coreProperties>\s*$", lambda m: t + m[0], core)
            if not n: raise ValueError("unusual document properties part")
        change["docProps/core.xml"] = core
    for data in change.values(): parse(data, lambda *a: None)  # still well-formed?
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as o:
        for inf in z.infolist(): o.writestr(inf, change.get(inf.filename, None) or z.read(inf.filename))
    with open(dst, "xb") as f: f.write(buf.getvalue())
    return len(edits)

def main(a):
    try:
        if a and a[0] == "plan" and (len(a) == 2 or a[2:] == ["--all"]):
            z, doc, sty = load(a[1]); names = styles(sty)[0] if sty else {}
            w = csv.writer(sys.stdout, delimiter="\t", lineterminator="\n"); w.writerow(["level", "paragraph", "why", "text"])
            for lv, i, why, t in plan(paragraphs(doc), names, len(a) == 3): w.writerow([lv, i, why, re.sub(r"\s+", " ", t)])
        elif a and a[0] == "apply" and (len(a) == 4 or len(a) == 6 and a[4] == "--title"):
            with open(a[2], encoding="utf-8", newline="") as f: rows = [(int(r["level"]), int(r["paragraph"]), r["text"]) for r in csv.DictReader(f, delimiter="\t")]
            print(f"{apply(a[1], rows, a[3], a[5] if len(a) == 6 else None)} paragraphs changed")
        else: print(__doc__, file=sys.stderr); return 2
    except (OSError, ValueError, KeyError, TypeError, zipfile.BadZipFile, expat.ExpatError) as e: print(f"refused: {e}", file=sys.stderr); return 2
    return 0

if __name__ == "__main__": sys.exit(main(sys.argv[1:]))
