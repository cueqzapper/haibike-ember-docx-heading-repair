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

## Tested

- 6 unit tests with small generated files: `python3 -m unittest discover -s tests`
- 8 real Word files (minutes and notices) from the websites of two small US towns. None had a heading style or a title. After `apply`, python-docx opened all 8, all paragraph texts were the same, and no other file part had changed.
- How good are the suggestions? By my own reading:

| File | Suggested | Real section headings | Parts of a title split over lines | Wrong |
| --- | --- | --- | --- | --- |
| Minutes, long | 37 | 22 | 8 | 7 |
| Workshop minutes | 10 | 6 | 0 | 4 |
| 4 minutes of the other town and 2 notices | 2 | 0 | 0 | 2 |

So it saves work only where the author marked headings with bold, underline or capitals. For the other town it found nothing useful.

## Limits

- Not tested: the PDF that Word exports from the result. Check it with a PDF checker.
- Headings inside tables and text boxes are not touched.
- It does not make a document accessible on its own. Lists, tables, alt texts and reading order need other work.
- Digitally signed files, strict OOXML and `.doc` files are refused.

MIT licence.
