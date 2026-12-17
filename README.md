# DOCX Sanitizer for InDesign

Trim, clean and sanitize Word `.docx` files so they **Place** cleanly in InDesign:
no local overrides, no Word junk, consistent styles and proper typography.

Python core + CLI + drag-and-drop web UI. Works directly on the document XML,
so Word is not needed.

## What it does (all toggleable)

| Area | Cleanup |
|---|---|
| Word junk | Accept tracked changes, remove comments, hidden text, bookmarks; flatten fields, hyperlinks, content controls; strip rsid IDs; optionally remove images/text boxes and page breaks |
| Formatting | Strip local formatting (fonts, sizes, colors, highlights, indents, spacing, alignment); keep bold/italic/underline/strike/small caps/super/subscript, by default as character styles (`Bold`, `Italic`, `Bold Italic`, `Superscript`…) |
| Styles | Normalize to a small set (Normal, Title, Subtitle, Heading 1–9, Quote, List styles, Caption, Footnote/Endnote Text, TOC); keep your custom styles; delete unused styles |
| Whitespace | Remove empty paragraphs, collapse multiple spaces, trim paragraph ends, fix spaces before punctuation, remove leading tabs, handle manual line breaks |
| Typography | Curly or angular («») quotes, `--` → em dash, ` - ` → en/em dash, `...` → `…`, non-breaking space in `50 %` / `20 €`, remove soft hyphens and zero-width chars |

Footnotes and endnotes are cleaned too. Every run prints a report of what changed.

## Install

```bash
python3 -m venv .venv
.venv/bin/pip install -e ".[dev]"
```

## Web UI

```bash
.venv/bin/docx-sanitize-web --port 5000   # open http://localhost:5000
```

Drop one or more `.docx` files, adjust options (remembered in the browser), click **Clean & download**.
Several files come back as a `.zip`.

## CLI

```bash
docx-sanitize book.docx                    # -> book_clean.docx
docx-sanitize chapters/ -o clean/ --report # whole folder, JSON report
docx-sanitize book.docx --quotes angular --spaced-hyphen em --no-character-styles
docx-sanitize --help                       # all options
```

## Python

```python
from docx_sanitizer import Options, sanitize_file
report = sanitize_file("in.docx", "out.docx", Options(quotes="angular"))
print(report.as_dict())
```

## InDesign tips

- In **Place → Show Import Options**, choose *Preserve Styles and Formatting* and
  *Customize Style Import* to map Word styles (`Heading 1`, `Bold`, `Italic`…) to your InDesign styles.
- Since local formatting is gone, the style mapping is all that matters.

## Tests

```bash
.venv/bin/python -m pytest
python samples/make_messy_sample.py   # regenerate the messy sample file
```

`.doc` (Word 97-2003) files are not supported: save them as `.docx` first.
