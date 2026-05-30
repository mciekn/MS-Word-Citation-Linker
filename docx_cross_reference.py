#!/usr/bin/env python3
"""Turn native Word citations into clickable internal links to their bibliography entries.

This scans a .docx that uses Word's built-in citation/bibliography feature
(References tab -> Insert Citation + Bibliography), figures out which auto
generated bibliography entry each in-text CITATION field refers to, drops a
bookmark on every entry, and wraps each in-text citation in an internal
hyperlink that jumps to that bookmark.

Only the Python standard library is used (zipfile + xml.etree), so it runs
without `pip install`.

Usage:
    python scripts/docx_cross_reference.py paper.docx
    python scripts/docx_cross_reference.py paper.docx --output linked.docx
    python scripts/docx_cross_reference.py paper.docx --report-only
    python scripts/docx_cross_reference.py paper.docx --keep-bibliography-live
    python scripts/docx_cross_reference.py paper.docx --style-links

How it works (OOXML primer):
    * In-text citations are complex fields: a `w:r` holding
      `<w:fldChar w:fldCharType="begin"/>`, one or more `w:instrText` runs
      carrying ` CITATION <Tag> \\l 1033 `, a `separate` fldChar, the cached
      display text (e.g. "(Smith, 2020)"), and an `end` fldChar. `<Tag>` is the
      join key.
    * Source metadata (Tag, authors, year, title) lives in customXml/item*.xml
      using the MS Office bibliography schema (b:Source / b:Tag).
    * The bibliography is a `BIBLIOGRAPHY` field whose result spans one
      paragraph per entry. Entries carry no tag marker, so the citation->entry
      mapping is heuristic (numeric "[n]" exact match, else author surname +
      year, with a title-token fallback).
    * Internal links are `w:hyperlink` elements with a `w:anchor` (and no
      `r:id`) pointing at a `w:bookmarkStart`/`w:bookmarkEnd` pair.

Known limitations:
    * Author-year entry matching is heuristic; unmatched entries are reported,
      never guessed.
    * Multi-source citations (the `\\m` merge switch) link to the first source.
    * Manually typed (non-field) citations are out of scope.
    * Bookmarks placed inside a *live* bibliography field are discarded when
      Word refreshes it, so by default the bibliography field is "unlinked"
      (converted to static text). Pass --keep-bibliography-live to opt out.
"""
from __future__ import annotations

import argparse
import re
import sys
import zipfile
from dataclasses import dataclass, field as dc_field
from pathlib import Path
from xml.etree import ElementTree as ET

# ----------------------------------------------------------------------------
# Namespaces
# ----------------------------------------------------------------------------
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
B = "http://schemas.microsoft.com/office/word/2004/10/bibliography"
XML = "http://www.w3.org/XML/1998/namespace"

DOCUMENT_PART = "word/document.xml"


def w(tag: str) -> str:
    return f"{{{W}}}{tag}"


def b(tag: str) -> str:
    return f"{{{B}}}{tag}"


def local(tag: str) -> str:
    """Strip the {namespace} prefix from an element tag."""
    return tag.rsplit("}", 1)[-1]


# ----------------------------------------------------------------------------
# Data models
# ----------------------------------------------------------------------------
@dataclass
class Source:
    tag: str
    author_last: str = ""
    year: str = ""
    title: str = ""


@dataclass
class Field:
    """A reconstructed Word field (complex via fldChar, or simple via fldSimple)."""

    kind: str  # "complex" | "simple"
    instr: str = ""
    display: str = ""
    # complex field runs (each is a w:r element)
    begin_run: ET.Element | None = None
    separate_run: ET.Element | None = None
    end_run: ET.Element | None = None
    instr_runs: list = dc_field(default_factory=list)
    # simple field element (w:fldSimple)
    simple_elem: ET.Element | None = None

    @property
    def instr_kind(self) -> str:
        m = re.match(r"\s*([A-Z]+)", self.instr)
        return m.group(1) if m else ""

    def citation_tags(self) -> list[str]:
        """Primary tag plus any merged (\\m) tags, in order."""
        m = re.search(r"CITATION\s+([^\s\\]+)", self.instr)
        if not m:
            return []
        tags = [m.group(1)]
        tags.extend(re.findall(r"\\m\s+([^\s\\]+)", self.instr))
        return tags


@dataclass
class Entry:
    """A bibliography entry (a paragraph inside the BIBLIOGRAPHY field result)."""

    paragraph: ET.Element
    text: str


# ----------------------------------------------------------------------------
# XML helpers
# ----------------------------------------------------------------------------
def build_parent_map(root: ET.Element) -> dict:
    return {child: parent for parent in root.iter() for child in parent}


def doc_order_index(root: ET.Element) -> dict:
    return {el: i for i, el in enumerate(root.iter())}


def ancestor_paragraph(el: ET.Element, parent_map: dict) -> ET.Element | None:
    cur = el
    while cur is not None:
        if local(cur.tag) == "p":
            return cur
        cur = parent_map.get(cur)
    return None


def visible_text(element: ET.Element) -> str:
    """Concatenate all w:t display text under an element (ignores w:instrText)."""
    return "".join(t.text or "" for t in element.iter(w("t")))


_DTD_RE = re.compile(rb"<!(?:DOCTYPE|ENTITY)", re.IGNORECASE)


def safe_fromstring(data: bytes) -> ET.Element:
    """Parse XML while refusing DTDs/entities.

    Word OOXML parts never legitimately contain a DOCTYPE or custom entity
    declarations, so rejecting them up front removes the XXE / entity-expansion
    ("billion laughs") attack surface (CWE-611) of xml.etree without pulling in
    a third-party parser. xml.etree additionally never resolves external
    entities, so this leaves no entity-based attack vector.
    """
    raw = bytes(data) if isinstance(data, (bytes, bytearray)) else data.encode("utf-8")
    if _DTD_RE.search(raw):
        raise ValueError("refusing to parse XML containing a DTD/entity declaration")
    return ET.fromstring(raw)  # noqa: S314 - DTD/entities rejected above


def register_namespaces(raw_xml: bytes) -> None:
    """Register every xmlns prefix found in the source so output keeps prefixes."""
    text = raw_xml.decode("utf-8", errors="replace")
    for prefix, uri in re.findall(r'xmlns:([A-Za-z0-9_.\-]+)="([^"]+)"', text):
        if prefix == "xml":
            continue
        try:
            ET.register_namespace(prefix, uri)
        except (ValueError, KeyError):
            pass
    m = re.search(r'\sxmlns="([^"]+)"', text)
    if m:
        try:
            ET.register_namespace("", m.group(1))
        except (ValueError, KeyError):
            pass


def serialize(root: ET.Element) -> bytes:
    decl = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    return decl + ET.tostring(root, encoding="unicode").encode("utf-8")


# ----------------------------------------------------------------------------
# Step 1: source metadata from customXml
# ----------------------------------------------------------------------------
def parse_sources(zf: zipfile.ZipFile) -> dict[str, Source]:
    """Read the bibliography source store from customXml.

    Word emits the bibliography part under one of two namespaces depending on
    version/style (the 2004/10 Microsoft one or the 2006 transitional OOXML
    one), so matching is done by local element name to stay namespace-agnostic.
    """
    sources: dict[str, Source] = {}
    for name in zf.namelist():
        if not (name.startswith("customXml/") and name.endswith(".xml")):
            continue
        try:
            root = safe_fromstring(zf.read(name))
        except (ET.ParseError, ValueError):
            continue
        src_elems = [el for el in root.iter() if local(el.tag) == "Source"]
        for src in src_elems:
            tag = author_last = year = title = corporate = ""
            for child in src.iter():
                ln = local(child.tag)
                text = (child.text or "").strip()
                if ln == "Tag" and not tag:
                    tag = text
                elif ln == "Last" and not author_last:
                    author_last = text
                elif ln == "Corporate" and not corporate:
                    corporate = text
                elif ln == "Year" and not year:
                    year = text
                elif ln == "Title" and not title:
                    title = text
            if not tag:
                continue
            sources[tag] = Source(
                tag=tag,
                author_last=author_last or corporate,
                year=year,
                title=title,
            )
    return sources


# ----------------------------------------------------------------------------
# Step 2 + 3: scan document for fields
# ----------------------------------------------------------------------------
def scan_fields(root: ET.Element, parent_map: dict) -> list[Field]:
    """Reconstruct complex (fldChar) and simple (fldSimple) fields in doc order."""
    fields: list[Field] = []
    stack: list[Field] = []

    for el in root.iter():
        name = local(el.tag)
        if name == "fldChar":
            ftype = el.get(w("fldCharType"))
            run = parent_map.get(el)
            if ftype == "begin":
                f = Field(kind="complex", begin_run=run)
                f._sep_seen = False  # type: ignore[attr-defined]
                stack.append(f)
            elif ftype == "separate" and stack:
                stack[-1].separate_run = run
                stack[-1]._sep_seen = True  # type: ignore[attr-defined]
            elif ftype == "end" and stack:
                f = stack.pop()
                f.end_run = run
                fields.append(f)
        elif name == "instrText" and stack:
            stack[-1].instr += el.text or ""
            run = parent_map.get(el)
            if run is not None:
                stack[-1].instr_runs.append(run)
        elif name == "t" and stack and getattr(stack[-1], "_sep_seen", False):
            stack[-1].display += el.text or ""
        elif name == "fldSimple":
            instr = el.get(w("instr")) or ""
            fields.append(
                Field(kind="simple", instr=instr, display=visible_text(el), simple_elem=el)
            )

    return fields


def collect_bibliography_entries(
    bib: Field, root: ET.Element, parent_map: dict, order: dict
) -> list[Entry]:
    """Gather the entry paragraphs that fall inside the bibliography field span."""
    entries: list[Entry] = []

    if bib.kind == "simple" and bib.simple_elem is not None:
        for para in bib.simple_elem.iter(w("p")):
            txt = visible_text(para).strip()
            if txt:
                entries.append(Entry(paragraph=para, text=txt))
        return entries

    begin_para = ancestor_paragraph(bib.begin_run, parent_map) if bib.begin_run is not None else None
    end_para = ancestor_paragraph(bib.end_run, parent_map) if bib.end_run is not None else None
    if begin_para is None or end_para is None:
        return entries

    lo, hi = order.get(begin_para, 0), order.get(end_para, 0)
    for para in root.iter(w("p")):
        pos = order.get(para, -1)
        if lo <= pos <= hi:
            txt = visible_text(para).strip()
            if txt:
                entries.append(Entry(paragraph=para, text=txt))
    return entries


# ----------------------------------------------------------------------------
# Step 4: match each tag to a bibliography entry
# ----------------------------------------------------------------------------
# A bibliography entry can be just the number label ("[1]" in its own
# paragraph/table cell, as IEEE-style templates emit) or the number followed by
# the reference text ("[1] Author, ...").
_LEADING_NUM = re.compile(r"^\s*\[?(\d+)\]?[\.\)]?\s")
_PURE_NUM = re.compile(r"^\s*\[?(\d+)\]?[\.\)]?\s*$")


def _normalize(text: str) -> str:
    return re.sub(r"\s+", " ", text).lower()


def _citation_number(display: str) -> str | None:
    m = _PURE_NUM.match(display or "")
    return m.group(1) if m else None


def _build_number_index(entries: list[Entry]) -> dict[str, Entry]:
    """Map a citation number to its bibliography entry.

    Standalone number-label paragraphs (e.g. "[1]") win over entries that merely
    begin with a number, since the label is the precise jump target.
    """
    index: dict[str, Entry] = {}
    for entry in entries:
        m = _PURE_NUM.match(entry.text)
        if m:
            index.setdefault(m.group(1), entry)
    for entry in entries:
        m = _LEADING_NUM.match(entry.text)
        if m:
            index.setdefault(m.group(1), entry)
    return index


def match_tags_to_entries(
    tags_with_display: dict[str, str],
    sources: dict[str, Source],
    entries: list[Entry],
) -> tuple[dict[str, Entry], list[str], list[str]]:
    """Return (tag -> entry, unmatched_tags, ambiguous_tags)."""
    matched: dict[str, Entry] = {}
    unmatched: list[str] = []
    ambiguous: list[str] = []
    used: set[int] = set()

    number_index = _build_number_index(entries)

    for tag, display in tags_with_display.items():
        cit_num = _citation_number(display)

        if cit_num is not None:
            # Numeric style: match strictly by the bracketed number. If the
            # number has no entry (e.g. an incomplete bibliography), report it
            # unmatched rather than guessing by author, which would link to the
            # wrong reference.
            entry = number_index.get(cit_num)
            if entry is None:
                unmatched.append(tag)
                continue
        else:
            # Author-year style: match on surname + year, then title token.
            src = sources.get(tag)
            entry = None
            if src is not None:
                entry, is_ambiguous = _match_author_year(src, entries, used)
                if is_ambiguous:
                    ambiguous.append(tag)
            if entry is None:
                unmatched.append(tag)
                continue

        matched[tag] = entry
        used.add(id(entry))

    return matched, unmatched, ambiguous


def _match_author_year(
    src: Source, entries: list[Entry], used: set[int]
) -> tuple[Entry | None, bool]:
    surname = _normalize(src.author_last)
    year = src.year.strip()
    title_token = ""
    if src.title:
        # first reasonably long word of the title as a tie-breaker
        for word in re.findall(r"[A-Za-z]{4,}", src.title):
            title_token = word.lower()
            break

    candidates: list[Entry] = []
    for entry in entries:
        norm = _normalize(entry.text)
        score = 0
        if surname and surname in norm:
            score += 2
        if year and year in norm:
            score += 1
        if score < (2 if surname else 1):
            continue
        candidates.append(entry)

    if not candidates:
        return None, False

    # Prefer an unused entry; disambiguate further with the title token.
    def rank(entry: Entry) -> tuple:
        norm = _normalize(entry.text)
        return (
            id(entry) in used,  # False (unused) sorts first
            not (title_token and title_token in norm),
        )

    candidates.sort(key=rank)
    best = candidates[0]
    fresh = [c for c in candidates if id(c) not in used]
    is_ambiguous = len(fresh) > 1 or (not fresh and len(candidates) > 1)
    return best, is_ambiguous


# ----------------------------------------------------------------------------
# Step 5: mutate the XML (bookmarks + hyperlinks + unlink bibliography)
# ----------------------------------------------------------------------------
def sanitize_bookmark(tag: str, taken: set[str]) -> str:
    base = re.sub(r"[^A-Za-z0-9_]", "_", tag)
    if not base or not re.match(r"[A-Za-z_]", base):
        base = "_" + base
    name = f"_Ref_Cite_{base}"[:40]
    candidate = name
    counter = 1
    while candidate in taken:
        suffix = f"_{counter}"
        candidate = name[: 40 - len(suffix)] + suffix
        counter += 1
    taken.add(candidate)
    return candidate


def max_bookmark_id(root: ET.Element) -> int:
    best = 0
    for bm in root.iter(w("bookmarkStart")):
        try:
            best = max(best, int(bm.get(w("id"), "0")))
        except ValueError:
            continue
    return best


def add_bookmark(paragraph: ET.Element, name: str, bookmark_id: int) -> None:
    start = ET.Element(w("bookmarkStart"))
    start.set(w("id"), str(bookmark_id))
    start.set(w("name"), name)
    end = ET.Element(w("bookmarkEnd"))
    end.set(w("id"), str(bookmark_id))

    children = list(paragraph)
    insert_at = 0
    if children and local(children[0].tag) == "pPr":
        insert_at = 1
    paragraph.insert(insert_at, start)
    paragraph.append(end)


def apply_hyperlink_style(run: ET.Element) -> None:
    if local(run.tag) != "r":
        return
    rpr = run.find(w("rPr"))
    if rpr is None:
        rpr = ET.Element(w("rPr"))
        run.insert(0, rpr)
    if rpr.find(w("rStyle")) is None:
        style = ET.Element(w("rStyle"))
        style.set(w("val"), "Hyperlink")
        rpr.insert(0, style)


def wrap_citation(
    cit: Field, parent_map: dict, anchor: str, style_links: bool
) -> bool:
    """Wrap a citation field's runs in an internal w:hyperlink. Returns success."""
    hyperlink = ET.Element(w("hyperlink"))
    hyperlink.set(w("anchor"), anchor)
    hyperlink.set(w("history"), "1")

    if cit.kind == "simple" and cit.simple_elem is not None:
        parent = parent_map.get(cit.simple_elem)
        if parent is None:
            return False
        children = list(parent)
        idx = children.index(cit.simple_elem)
        parent.remove(cit.simple_elem)
        hyperlink.append(cit.simple_elem)
        if style_links:
            for run in cit.simple_elem.iter(w("r")):
                apply_hyperlink_style(run)
        parent.insert(idx, hyperlink)
        return True

    if cit.begin_run is None or cit.end_run is None:
        return False
    parent = parent_map.get(cit.begin_run)
    if parent is None or parent is not parent_map.get(cit.end_run):
        # begin/end live in different parents; cannot safely wrap
        return False

    children = list(parent)
    try:
        i0 = children.index(cit.begin_run)
        i1 = children.index(cit.end_run)
    except ValueError:
        return False
    if i0 > i1:
        return False

    span = children[i0 : i1 + 1]
    for el in span:
        parent.remove(el)
        hyperlink.append(el)
        if style_links and local(el.tag) == "r":
            apply_hyperlink_style(el)
    parent.insert(i0, hyperlink)
    return True


def unlink_bibliography(bib: Field, parent_map: dict) -> None:
    """Remove the field plumbing so the bibliography becomes static text.

    This preserves the entry bookmarks even if the user later refreshes fields.
    """
    if bib.kind == "simple" and bib.simple_elem is not None:
        # Replace the fldSimple wrapper with its children, in place.
        parent = parent_map.get(bib.simple_elem)
        if parent is None:
            return
        children = list(parent)
        idx = children.index(bib.simple_elem)
        parent.remove(bib.simple_elem)
        for offset, child in enumerate(list(bib.simple_elem)):
            parent.insert(idx + offset, child)
        return

    runs_to_drop = [bib.begin_run, bib.separate_run, bib.end_run, *bib.instr_runs]
    for run in runs_to_drop:
        if run is None:
            continue
        parent = parent_map.get(run)
        if parent is not None and run in list(parent):
            parent.remove(run)


# ----------------------------------------------------------------------------
# Orchestration
# ----------------------------------------------------------------------------
@dataclass
class Result:
    citations: int = 0
    unique_tags: int = 0
    entries: int = 0
    linked: int = 0
    matched_tags: list[str] = dc_field(default_factory=list)
    unmatched_tags: list[str] = dc_field(default_factory=list)
    ambiguous_tags: list[str] = dc_field(default_factory=list)
    unwrappable: int = 0
    bibliography_found: bool = False


def process_document(
    raw_document: bytes,
    zf: zipfile.ZipFile,
    *,
    report_only: bool,
    keep_bibliography_live: bool,
    style_links: bool,
) -> tuple[bytes | None, Result]:
    register_namespaces(raw_document)
    root = safe_fromstring(raw_document)
    parent_map = build_parent_map(root)
    order = doc_order_index(root)

    sources = parse_sources(zf)
    fields = scan_fields(root, parent_map)

    citations = [f for f in fields if f.instr_kind == "CITATION"]
    bibs = [f for f in fields if f.instr_kind == "BIBLIOGRAPHY"]

    result = Result()
    result.citations = len(citations)
    result.bibliography_found = bool(bibs)

    if not bibs:
        return None, result

    bib = bibs[0]
    entries = collect_bibliography_entries(bib, root, parent_map, order)
    result.entries = len(entries)

    # tag -> representative display text (first occurrence wins)
    tags_with_display: dict[str, str] = {}
    for cit in citations:
        for i, tag in enumerate(cit.citation_tags()):
            display = cit.display if i == 0 else ""
            tags_with_display.setdefault(tag, display)
    result.unique_tags = len(tags_with_display)

    matched, unmatched, ambiguous = match_tags_to_entries(
        tags_with_display, sources, entries
    )
    result.matched_tags = sorted(matched.keys())
    result.unmatched_tags = sorted(unmatched)
    result.ambiguous_tags = sorted(set(ambiguous))

    if report_only:
        return None, result

    # Assign one bookmark per matched entry (an entry may back several tags).
    next_id = max_bookmark_id(root) + 1
    taken_names: set[str] = set()
    for bm in root.iter(w("bookmarkStart")):
        nm = bm.get(w("name"))
        if nm:
            taken_names.add(nm)

    entry_bookmark: dict[int, str] = {}
    tag_anchor: dict[str, str] = {}
    for tag, entry in matched.items():
        key = id(entry)
        if key not in entry_bookmark:
            name = sanitize_bookmark(tag, taken_names)
            add_bookmark(entry.paragraph, name, next_id)
            next_id += 1
            entry_bookmark[key] = name
        tag_anchor[tag] = entry_bookmark[key]

    # Wrap each in-text citation that has a matched primary tag.
    for cit in citations:
        tags = cit.citation_tags()
        if not tags:
            continue
        anchor = tag_anchor.get(tags[0])
        if anchor is None:
            continue
        if wrap_citation(cit, parent_map, anchor, style_links):
            result.linked += 1
        else:
            result.unwrappable += 1

    if not keep_bibliography_live:
        unlink_bibliography(bib, parent_map)

    return serialize(root), result


def rezip(input_path: Path, output_path: Path, new_document: bytes) -> None:
    with zipfile.ZipFile(input_path) as zin:
        infos = zin.infolist()
        payload = {info.filename: zin.read(info.filename) for info in infos}
    payload[DOCUMENT_PART] = new_document
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in infos:
            zout.writestr(info, payload[info.filename])


def print_report(result: Result, *, report_only: bool) -> None:
    print("=" * 60)
    print("docx citation cross-linker")
    print("=" * 60)
    if not result.bibliography_found:
        print("No BIBLIOGRAPHY field found - nothing to link.")
        print("Make sure the document uses Word's References > Bibliography.")
        return
    print(f"In-text citation fields found : {result.citations}")
    print(f"Unique source tags cited      : {result.unique_tags}")
    print(f"Bibliography entries found    : {result.entries}")
    print(f"Tags matched to an entry      : {len(result.matched_tags)}")
    if not report_only:
        print(f"Citations linked              : {result.linked}")
        if result.unwrappable:
            print(f"Citations not wrappable       : {result.unwrappable}")
    if result.unmatched_tags:
        print(f"Unmatched tags ({len(result.unmatched_tags)}): {', '.join(result.unmatched_tags)}")
    if result.ambiguous_tags:
        print(
            f"Ambiguous matches ({len(result.ambiguous_tags)}): "
            f"{', '.join(result.ambiguous_tags)} (verify these manually)"
        )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Link in-text Word citations to their bibliography entries."
    )
    parser.add_argument("input", type=Path, help="Path to the source .docx")
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Output .docx path (default: <input>.crossref.docx). Never overwrites input.",
    )
    parser.add_argument(
        "--report-only",
        action="store_true",
        help="Print the citation->entry mapping without writing a file.",
    )
    parser.add_argument(
        "--keep-bibliography-live",
        action="store_true",
        help="Do not unlink the bibliography field (bookmarks may be lost on field refresh).",
    )
    parser.add_argument(
        "--style-links",
        action="store_true",
        help="Apply Word's Hyperlink character style to linked citations (blue/underline).",
    )
    args = parser.parse_args(argv)

    input_path: Path = args.input
    if not input_path.is_file():
        print(f"error: file not found: {input_path}", file=sys.stderr)
        return 2
    if input_path.suffix.lower() != ".docx":
        print(f"error: expected a .docx file, got: {input_path}", file=sys.stderr)
        return 2

    try:
        with zipfile.ZipFile(input_path) as zf:
            if DOCUMENT_PART not in zf.namelist():
                print(f"error: {DOCUMENT_PART} missing - not a Word document?", file=sys.stderr)
                return 2
            raw_document = zf.read(DOCUMENT_PART)
            new_document, result = process_document(
                raw_document,
                zf,
                report_only=args.report_only,
                keep_bibliography_live=args.keep_bibliography_live,
                style_links=args.style_links,
            )
    except zipfile.BadZipFile:
        print(f"error: not a valid .docx (zip) file: {input_path}", file=sys.stderr)
        return 2

    print_report(result, report_only=args.report_only)

    if args.report_only:
        return 0
    if not result.bibliography_found:
        return 1
    if new_document is None:
        return 1

    output_path: Path = args.output or input_path.with_suffix(".crossref.docx")
    if output_path.resolve() == input_path.resolve():
        print("error: output path must differ from input path", file=sys.stderr)
        return 2

    rezip(input_path, output_path, new_document)
    print("-" * 60)
    print(f"Wrote: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
