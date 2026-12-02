# docx-heading-repair

Turns "fake headings" in a Word file (bold, underlined or capital lines) into real heading styles, and sets the document title.

Why: Word builds the tags of a PDF from styles, not from bold text. Without heading styles, a screen reader user cannot jump from section to section.

## Use

Python 3.9 or newer, nothing to install.

```
python3 headings.py plan minutes.docx > plan.tsv
# a person edits the first column: 1-6 = heading level, 0 = leave it alone
python3 headings.py apply minutes.docx plan.tsv minutes-new.docx --title "Town Board minutes, 21 April 2026"
```

`plan --all` lists every paragraph with text. Use it if the headings are plain text.

**Always edit the plan.** The suggestions are guesses (see the numbers below).

What `apply` does:
- It changes only the paragraph styles, the missing heading styles and the title. Texts, pictures and all other parts of the file stay the same.
- Text formatting set by hand stays, so a bold underlined line still looks bold and underlined. Spacing around it can change.
- It writes a new file and never overwrites one. If the plan does not match the file, it stops and writes nothing.

## From the repaired Word file to a tagged PDF

```
pip install mammoth weasyprint      # and pdftotext from poppler
python3 to_pdf.py minutes-new.docx minutes.pdf --title "Town Board minutes, 21 April 2026"
```

It makes a plain, tagged PDF. The Word layout is **not** kept, and page headers and footers are left out. The script counts missing words and lists what a person must look at: no headings, left-out headers, tables, images, columns made with tabs.

Measured on 2 December 2026 with veraPDF 1.30.4, profile PDF/UA-1:

| Files | Pass the machine check |
| --- | --- |
| 40 agendas and minutes as published by 40 small US public bodies | 0 |
| 8 Word files of two towns, converted with this script | 8, with no word of the body missing |

**Passing is not the same as accessible.** 4 of these 8 PDFs have no heading at all and still pass. 6 contain tab stops, some of them used for columns that a screen reader reads line by line. Of the 40 published files, 3 lack only the PDF/UA mark.

## Tested

- 8 unit tests with small generated files: `python3 -m unittest discover -s tests` (2 of them need mammoth, weasyprint and poppler)
- 8 real Word files (minutes and notices) from the websites of two small US towns. None had a heading style or a title. After `apply`, python-docx opened all 8, all paragraph texts were the same, and no other file part had changed.
- How good are the suggestions? By my own reading:

| File | Suggested | Real section headings | Parts of a title split over lines | Wrong |
| --- | --- | --- | --- | --- |
| Minutes, long | 37 | 22 | 8 | 7 |
| Workshop minutes | 10 | 6 | 0 | 4 |
| 4 minutes of the other town and 2 notices | 2 | 0 | 0 | 2 |

So it saves work only where the author marked headings with bold, underline or capitals. For the other town it found nothing useful.

## Limits

- Not tested: the PDF that Word itself exports from the result. Check it with a PDF checker.
- Headings inside tables and text boxes are not touched.
- It does not make a document accessible on its own. Lists, tables, alt texts and reading order need other work.
- Digitally signed files, strict OOXML and `.doc` files are refused.

MIT licence.
