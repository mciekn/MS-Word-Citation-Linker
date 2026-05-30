# MS-Word-Citation-Linker

Make the in-text citations in a Word document clickable: each native Word
citation (e.g. `[12]` or `(Smith, 2020)`) becomes an internal hyperlink that
jumps straight to its matching entry in the auto-generated bibliography.

Built for documents that use Word's built-in **References → Insert Citation +
Bibliography** feature. Uses only the Python standard library — no
`pip install`, no lxml, no python-docx.

## Why

Word generates a bibliography but does **not** link in-text citations to their
reference entries. In a long thesis or paper that means a lot of manual
scrolling. This script wires those links up automatically by reading the raw
OOXML.

## Features

- Links every in-text `CITATION` field to its bibliography entry.
- Works with both numeric/IEEE styles (`[n]`) and author-year styles
  (`(Author, Year)`).
- Namespace-agnostic source parsing (handles both the `2004/10` Microsoft and
  `2006` transitional OOXML bibliography schemas).
- Bookmarks each bibliography entry and wraps each citation in a real internal
  `w:hyperlink` (no external relationships).
- Reports unmatched and ambiguous citations instead of guessing — a numeric
  citation with no matching entry is flagged, never mislinked.
- Never overwrites your input; writes a new `*.crossref.docx`.
- Preserves every other part of the document untouched.
- Hardened XML parsing: rejects DTD/entity declarations to avoid XXE and
  entity-expansion attacks.

## Requirements

- Python 3.9+
- No third-party packages.

## Usage

```bash
# Preview the citation -> entry mapping without writing anything
python docx_cross_reference.py paper.docx --report-only

# Produce paper.crossref.docx with all links wired up
python docx_cross_reference.py paper.docx

# Custom output path
python docx_cross_reference.py paper.docx --output linked.docx

# Keep the bibliography as a live field (default unlinks it to static text)
python docx_cross_reference.py paper.docx --keep-bibliography-live

# Style linked citations like normal hyperlinks (blue + underline)
python docx_cross_reference.py paper.docx --style-links
