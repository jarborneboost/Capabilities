# /// script
# requires-python = ">=3.10"
# dependencies = ["pdf2docx>=0.5.8", "python-docx>=1.2", "openpyxl>=3.1"]
# ///
"""Annotate a copy of the source document with the sources cited in the requirements Excel file.

    uv run annotate.py <source.docx|source.pdf> <requirements.xlsx>

Writes `<source name> - Annotated.docx` next to the Excel file, where every cited passage
is highlighted and commented with its requirement ID, and links each Location cell in the
Excel file to the requirement's first source. A PDF source is converted to Word first: the
annotated copy is always a Word document. Quotes that cannot be found are reported, never
guessed. Safe to run again: it always starts from the source document.
"""
from __future__ import annotations

import enum
import logging
import re
import sys
import tempfile
import warnings
from copy import copy, deepcopy
from dataclasses import dataclass, field
from pathlib import Path

import docx
import openpyxl
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.run import Run
from openpyxl.worksheet.hyperlink import Hyperlink

# ================================================================= constants

AUTHOR = "extract-requirements"  # author shown on highlights and comments
AUTHOR_INITIALS = "ER"

# --- matching
MIN_QUOTE_CHARS = 4  # shorter quotes match too many places to be useful
MAX_MATCHES = 5  # enough to tell "found" from "ambiguous"; more only costs time
TABLE_MAX_GAP = 3  # chars allowed between the cell values of a table row, e.g. a row number
ELLIPSIS_MAX_GAP = 3000  # chars an omission marked with "..." may skip, about one page
ANCHOR_LEN = 30  # chars matched at the start and at the end of a long quote as a fallback
ANCHOR_SLACK_RATIO = 1.5  # an anchored match may be this much longer than the quote,
ANCHOR_SLACK_CHARS = 200  # plus this, for page headers/footers or bullets inside the passage

# --- colours
WORD_HIGHLIGHT = {"*": WD_COLOR_INDEX.YELLOW, "": WD_COLOR_INDEX.YELLOW, "-": WD_COLOR_INDEX.TURQUOISE}
LINK_COLOR = "0563C1"  # Office's default hyperlink blue

# --- Word
BOOKMARK_MAX_LEN = 40  # Word drops bookmarks with longer names
MARKER_HALF_POINTS = "16"  # marker font size (8 pt) in Word's half-point unit
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# --- Excel and wording
HEADERS = {
    "id": {"id"},
    "text": {"original text", "opprinnelig tekst"},
    "loc": {"location", "plassering"},
}
NORWEGIAN_LOCATION_HEADER = "plassering"
LANG_WORDS = {
    "en": {"also": "also", "qualifier": "qualifier"},
    "no": {"also": "også", "qualifier": "presisering"},
}
PAGE_RE = re.compile(r"\b(?:page|side)\s+(\d+)(?:\s*[-–]\s*(\d+))?", re.I)
ELLIPSIS_RE = re.compile(r"\[\.\.\.\]|\.\.\.|…")
EXTERNAL_PREFIXES = ("http://", "https://")


class AnnotateError(Exception):
    """A problem with the input that the user has to fix; reported without a traceback."""


# ================================================================= data model

class Status(enum.Enum):
    FOUND = "found"
    APPROXIMATE = "approximate"  # only the start and end of a long quote matched
    AMBIGUOUS = "ambiguous"  # several matches; the one on the stated page (or the first) is used
    NOT_FOUND = "not found"
    EXTERNAL = "external"  # cited from a link, not from the document
    TOO_SHORT = "too short"

    @property
    def found(self) -> bool:
        return self in (Status.FOUND, Status.APPROXIMATE, Status.AMBIGUOUS)


@dataclass(frozen=True)
class WordSpan:
    start: int  # offsets in the normalised document text; end is exclusive
    end: int


@dataclass
class Match:
    """Result of locating a source: where it is, or why it isn't."""
    status: Status
    note: str = ""
    span: WordSpan | None = None


@dataclass
class Placed:
    """Result of annotating a source: where links to it point."""
    link: str  # bookmark name, used as the Excel link's sub-address


@dataclass(eq=False)
class Source:
    """One quoted passage of a requirement, as read from the Excel file."""
    req: str
    k: int  # 1-based position among the requirement's sources
    n: int
    marker: str  # "*" obligation, "-" qualifier, "" single source
    quote: str
    location: str
    warning: str = ""  # problem with the Excel row itself
    match: Match | None = None
    placed: Placed | None = None

    @property
    def found(self) -> bool:
        return self.match is not None and self.match.status.found

    def page_hint(self) -> list[int]:
        """0-based pages named in the location, e.g. "page 28-29" -> [27, 28]."""
        m = PAGE_RE.search(self.location)
        if not m:
            return []
        first = int(m.group(1))
        return list(range(first - 1, int(m.group(2) or first)))


@dataclass
class Requirement:
    rid: str
    row: int  # Excel row
    sources: list[Source] = field(default_factory=list)

    def found_sources(self) -> list[Source]:
        return [s for s in self.sources if s.found]

    def next_found(self, src: Source) -> Source | None:
        """The source the marker link of src leads to, cycling; None with fewer than two."""
        found = self.found_sources()
        if len(found) < 2:
            return None
        return found[(found.index(src) + 1) % len(found)]

    def link_source(self) -> Source | None:
        """The source the Location cell links to: the first found obligation, else any found."""
        found = self.found_sources()
        return next((s for s in found if s.marker in ("*", "")), found[0] if found else None)


# ================================================================= text matching

_TRANS = str.maketrans({
    "‘": "'", "’": "'", "‚": "'", "“": '"', "”": '"', "„": '"',
    "«": '"', "»": '"', "–": "-", "—": "-", "−": "-", "‑": "-",
    "­": "", "•": "", "": "", "▪": "", "●": "", "…": "...",
})


def norm(c: str) -> str:
    """Normalised, whitespace-free form of one character (may be empty or several chars).

    Typographic quotes and dashes become plain ones, soft hyphens and bullets disappear,
    case is ignored: quotes copied from a document match its text despite such differences.
    """
    return "".join(x for x in c.translate(_TRANS).lower() if not x.isspace())


def compact(s: str) -> str:
    return "".join(norm(c) for c in s)


@dataclass
class Pattern:
    segments: list[str]  # normalised parts that must occur in order
    max_gap: int  # chars allowed between two segments
    kind: str  # "text", "table" or "ellipsis"

    @property
    def length(self) -> int:
        return sum(len(s) for s in self.segments)


def pattern_for(quote: str) -> Pattern:
    if "|" in quote:  # table row: cell values separated by " | "
        return Pattern([s for s in map(compact, quote.split("|")) if s], TABLE_MAX_GAP, "table")
    parts = ELLIPSIS_RE.split(quote)
    if len(parts) > 1:
        return Pattern([s for s in map(compact, parts) if s], ELLIPSIS_MAX_GAP, "ellipsis")
    return Pattern([compact(quote)], 0, "text")


def find_spans(text: str, pat: Pattern) -> list[tuple[int, int]]:
    """(start, end) spans in text where the segments occur in order within max_gap."""
    spans: list[tuple[int, int]] = []
    if not pat.segments:
        return spans
    pos = 0
    while len(spans) < MAX_MATCHES:
        start = text.find(pat.segments[0], pos)
        if start < 0:
            break
        end = start + len(pat.segments[0])
        for seg in pat.segments[1:]:
            j = text.find(seg, end)
            if j < 0 or j - end > pat.max_gap:
                break
            end = j + len(seg)
        else:
            spans.append((start, end))
        pos = start + 1
    return spans


def find_anchored(text: str, quote_c: str) -> list[tuple[int, int]]:
    """Fallback for long quotes: the first and last ANCHOR_LEN chars, close enough together."""
    spans: list[tuple[int, int]] = []
    if len(quote_c) < 3 * ANCHOR_LEN:
        return spans
    head, tail = quote_c[:ANCHOR_LEN], quote_c[-ANCHOR_LEN:]
    max_len = len(quote_c) * ANCHOR_SLACK_RATIO + ANCHOR_SLACK_CHARS
    pos = 0
    while len(spans) < MAX_MATCHES:
        start = text.find(head, pos)
        if start < 0:
            break
        t = text.find(tail, start + ANCHOR_LEN)
        if t >= 0 and t + ANCHOR_LEN - start <= max_len:
            spans.append((start, t + ANCHOR_LEN))
        pos = start + 1
    return spans


def search(text: str, quote: str) -> tuple[list[tuple[int, int]], Status] | Status:
    """Spans of quote in text, and FOUND or APPROXIMATE; or TOO_SHORT / NOT_FOUND."""
    pat = pattern_for(quote)
    if pat.length < MIN_QUOTE_CHARS:
        return Status.TOO_SHORT
    spans = find_spans(text, pat)
    if spans:
        return spans, Status.FOUND
    if pat.kind == "text":
        spans = find_anchored(text, "".join(pat.segments))
        if spans:
            return spans, Status.APPROXIMATE
    return Status.NOT_FOUND


# ================================================================= Excel

def strip_quote(s: str) -> str:
    s = s.strip()
    if len(s) >= 2 and s[0] in "\"“«„'" and s[-1] in "\"”»“'":
        s = s[1:-1].strip()
    return s


def _lines(value) -> list[str]:
    return [line.strip() for line in str(value or "").splitlines() if line.strip()]


def read_requirements(ws) -> tuple[dict[str, int], str, list[Requirement]]:
    """Column numbers, output language ("en"/"no") and requirements of the sheet."""
    header = {str(c.value or "").strip().lower(): c.column for c in ws[1]}
    cols: dict[str, int] = {}
    for key, names in HEADERS.items():
        col = next((c for name, c in header.items() if name in names), None)
        if col is None:
            raise AnnotateError(f"Column not found in the Excel header: one of {sorted(names)}")
        cols[key] = col
    lang = "no" if NORWEGIAN_LOCATION_HEADER in header else "en"

    reqs = []
    for row in range(2, ws.max_row + 1):
        rid = ws.cell(row, cols["id"]).value
        if not rid:
            continue
        req = Requirement(str(rid).strip(), row)
        quotes, locs = _lines(ws.cell(row, cols["text"]).value), _lines(ws.cell(row, cols["loc"]).value)
        warning = f"{len(quotes)} quotes but {len(locs)} locations" if len(quotes) != len(locs) else ""
        for i, line in enumerate(quotes):
            marker = line[0] if line[:2] in ("* ", "- ") else ""
            loc = locs[i] if i < len(locs) else ""
            if loc[:2] in ("* ", "- "):
                loc = loc[2:].strip()
            src = Source(req.rid, i + 1, len(quotes), marker, strip_quote(line[2:] if marker else line),
                         loc, warning)
            if loc.lower().startswith(EXTERNAL_PREFIXES):
                src.match = Match(Status.EXTERNAL)
            req.sources.append(src)
        reqs.append(req)
    return cols, lang, reqs


def write_links(ws, loc_col: int, reqs: list[Requirement], target: str) -> None:
    """Link each Location cell to its requirement's link source; remove stale links."""
    for req in reqs:
        cell = ws.cell(req.row, loc_col)
        src = req.link_source()
        font = copy(cell.font)
        if src and src.placed:
            cell.hyperlink = Hyperlink(ref=cell.coordinate, target=target, location=src.placed.link)
            font.color, font.underline = LINK_COLOR, "single"
        else:
            cell.hyperlink = None
            if font.color is not None and str(font.color.rgb).endswith(LINK_COLOR):
                font.color, font.underline = None, None
        cell.font = font


# ================================================================= wording

def comment_text(src: Source, req: Requirement, words: dict[str, str]) -> str:
    text = req.rid
    if src.n > 1:
        text += f" ({src.k}/{src.n})"
    if src.marker == "-":
        text += f", {words['qualifier']}"
    others = [o.location for o in req.sources if o is not src and o.location]
    if others:
        text += f" – {words['also']}: " + "; ".join(others)
    return text


def bookmark_name(rid: str, k: int) -> str:
    """Word bookmark name: letters, digits and "_" only, starting with a letter."""
    name = re.sub(r"\W", "_", rid, flags=re.ASCII)
    if not name[:1].isalpha():
        name = "R_" + name
    suffix = f"_{k}"
    return name[: BOOKMARK_MAX_LEN - len(suffix)] + suffix


# ================================================================= annotators

# ----------------------------------------------------------------- Word

class WordAnnotator:
    """Works on the document XML: Word stores a sentence as several runs (pieces of text
    with one formatting), so a quote is found in the joined text and its runs are split
    where the quote starts and ends.

    pdf_pages: the page count of the PDF the document was converted from. The sections
    of the converted document that start on a new page match the PDF's pages, so the pages
    are known again and the page stated in a Location decides between passages that occur
    more than once. 0 for a Word source,
    whose pages are only known when Word lays it out.
    """

    def __init__(self, path: Path, pdf_pages: int = 0):
        self.doc = docx.Document(path)
        self.body = self.doc.element.body
        self.page_of = self._pages_by_section(pdf_pages)  # paragraph -> 0-based page
        self.marker_anchors: set[str] = set()  # anchors of our marker links, kept out of the text
        ids = [int(b.get(qn("w:id"))) for b in self.body.iter(qn("w:bookmarkStart"))
               if b.get(qn("w:id"), "").isdigit()]
        self.next_bookmark_id = max(ids, default=0) + 1

    # --- the document text

    @staticmethod
    def _para(el):
        while el is not None and el.tag != qn("w:p"):
            el = el.getparent()
        return el

    def _hidden(self, r, p) -> bool:
        """Runs that are not document text: deleted (tracked change) or our own markers."""
        el = r.getparent()
        while el is not p:
            if el.tag == qn("w:del"):
                return True
            if el.tag == qn("w:hyperlink") and el.get(qn("w:anchor")) in self.marker_anchors:
                return True
            el = el.getparent()
        return False

    @staticmethod
    def _units(r) -> list[tuple[object, str]]:
        """(child element, text) for the run's content, in order; tabs and breaks count as spaces."""
        out = []
        for c in r:
            if c.tag == qn("w:t"):
                out.append((c, c.text or ""))
            elif c.tag in (qn("w:tab"), qn("w:br"), qn("w:cr")):
                out.append((c, " "))
            elif c.tag == qn("w:noBreakHyphen"):
                out.append((c, "-"))
            elif c.tag != qn("w:rPr"):
                out.append((c, ""))
        return out

    def _runs(self) -> list:
        """All text runs in document order, including tables and text boxes."""
        runs = []
        for p in self.body.iter(qn("w:p")):
            runs.extend(r for r in p.iter(qn("w:r")) if self._para(r.getparent()) is p and not self._hidden(r, p))
        return runs

    def _pages_by_section(self, pdf_pages: int) -> dict:
        """0-based page of every paragraph, or {} when the pages don't add up.

        A paragraph's sectPr ends a section, and its type says how that section starts:
        on a new page (the default) or, for a change of column layout, on the same page.
        """
        if not pdf_pages:
            return {}
        section_of, starts_page, section = {}, [], 0
        for p in self.body.iter(qn("w:p")):
            section_of[p] = section
            ppr = p.find(qn("w:pPr"))
            sect = ppr.find(qn("w:sectPr")) if ppr is not None else None
            if sect is not None:
                starts_page.append(self._starts_page(sect))
                section += 1
        last = self.body.find(qn("w:sectPr"))
        starts_page.append(last is None or self._starts_page(last))
        page_of_section, page = [], -1
        for i, new_page in enumerate(starts_page):
            page += 1 if new_page or i == 0 else 0
            page_of_section.append(page)
        if page + 1 != pdf_pages:
            print(f"Note: the Word copy has {page + 1} pages for {pdf_pages} PDF pages, so the "
                  "page in Location cannot be used to choose between repeated passages.",
                  file=sys.stderr)
            return {}
        return {p: page_of_section[i] for p, i in section_of.items()}

    @staticmethod
    def _starts_page(sect) -> bool:
        t = sect.find(qn("w:type"))
        return t is None or t.get(qn("w:val")) not in ("continuous", "nextColumn")

    def _stream(self) -> tuple[str, list[tuple[object, int]], list]:
        """Normalised text, a (run, offset in run) per character, and the runs in order."""
        runs = self._runs()
        chars, refs = [], []
        for r in runs:
            for i, c in enumerate("".join(t for _, t in self._units(r))):
                for nc in norm(c):
                    chars.append(nc)
                    refs.append((r, i))
        return "".join(chars), refs, runs

    def has_text(self) -> bool:
        return bool(self._stream()[0])

    def locate(self, sources: list[Source]) -> None:
        text, refs, _ = self._stream()
        pages = [self.page_of.get(self._para(r)) for r, _ in refs] if self.page_of else []
        for src in sources:
            if src.match is None:
                src.match = self._locate(src, text, pages)

    @staticmethod
    def _page_range(pages: list[int], wanted: set[int]) -> tuple[int, int] | None:
        """(start, end) of the text on the wanted pages, which lie next to each other."""
        idx = [i for i, pg in enumerate(pages) if pg in wanted]
        return (idx[0], idx[-1] + 1) if idx else None

    def _locate(self, src: Source, text: str, pages: list[int]) -> Match:
        """Search the stated page and its neighbours first, then the whole document."""
        hint = src.page_hint() if pages else []
        ranges = []
        if hint:
            near = {q for p in hint for q in (p - 1, p, p + 1)}
            ranges.append(self._page_range(pages, near))
        ranges.append((0, len(text)))
        best = None
        for rng in filter(None, ranges):
            result = search(text[rng[0]:rng[1]], src.quote)
            if result is Status.TOO_SHORT:
                return Match(Status.TOO_SHORT)
            if isinstance(result, Status):
                continue
            spans, status = result
            spans = [(a + rng[0], b + rng[0]) for a, b in spans]
            if status is Status.FOUND:  # an exact match beats any approximate one
                return self._match(spans, status, hint, pages)
            best = best or (spans, status)
        return self._match(*best, hint, pages) if best else Match(Status.NOT_FOUND)

    @staticmethod
    def _match(spans, status: Status, hint: list[int], pages: list[int]) -> Match:
        chosen = next((s for s in spans if pages and pages[s[0]] in hint), spans[0])
        if len(spans) == 1:
            return Match(status, span=WordSpan(*chosen))
        where = f"page {pages[chosen[0]] + 1}" if pages else "the first"
        return Match(Status.AMBIGUOUS, f"{len(spans)} matches, used {where}", WordSpan(*chosen))

    # --- editing

    def _split(self, r, off: int) -> None:
        """Split run r so that a new run starts at text offset off (no-op at the run's edges)."""
        units = self._units(r)
        if off <= 0 or off >= sum(len(t) for _, t in units):
            return
        right = deepcopy(r)
        pos = 0
        for (left_child, t), right_child in zip(units, [c for c in right if c.tag != qn("w:rPr")]):
            start, end = pos, pos + len(t)
            if end <= off:
                right.remove(right_child)
            elif start >= off:
                r.remove(left_child)
            else:  # the w:t containing the split point
                left_child.text, right_child.text = t[: off - start], t[off - start:]
                left_child.set(XML_SPACE, "preserve")
                right_child.set(XML_SPACE, "preserve")
            pos = end
        r.addnext(right)

    def _split_at_boundaries(self, spans: list[WordSpan]) -> None:
        """Split runs so every span starts and ends on a run boundary.

        Works from the end of the document backwards: splitting a run only adds a run after
        it, so the (run, offset) positions of earlier boundaries stay valid.
        """
        text, refs, runs = self._stream()
        order = {id(r): i for i, r in enumerate(runs)}
        cuts = set()
        for span in spans:
            r, off = refs[span.start]
            cuts.add((order[id(r)], off, r))
            r, off = refs[span.end - 1]
            cuts.add((order[id(r)], off + 1, r))
        for _, off, r in sorted(cuts, key=lambda c: (c[0], c[1]), reverse=True):
            self._split(r, off)

    @staticmethod
    def _top(el, p):
        """el's ancestor (or el itself) that is a direct child of paragraph p."""
        while el.getparent() is not p:
            el = el.getparent()
        return el

    def _after_annotations(self, el):
        """The last of el's following siblings that belong to annotations of an earlier source
        on the same passage, so a new marker comes after them instead of inside them."""
        while (nxt := el.getnext()) is not None and (
            nxt.tag in (qn("w:bookmarkEnd"), qn("w:commentRangeEnd"))
            or (nxt.tag == qn("w:hyperlink") and nxt.get(qn("w:anchor")) in self.marker_anchors)
            or (nxt.tag == qn("w:r") and nxt.find(qn("w:commentReference")) is not None)
        ):
            el = nxt
        return el

    @staticmethod
    def _link(text: str, anchor: str):
        """A small blue hyperlink to a bookmark in the same document."""
        h = OxmlElement("w:hyperlink")
        h.set(qn("w:anchor"), anchor)
        h.set(qn("w:history"), "1")
        r, rpr = OxmlElement("w:r"), OxmlElement("w:rPr")
        for tag, val in (("w:color", LINK_COLOR), ("w:sz", MARKER_HALF_POINTS), ("w:u", "single")):
            el = OxmlElement(tag)
            el.set(qn("w:val"), val)
            rpr.append(el)
        t = OxmlElement("w:t")
        t.text = text
        t.set(XML_SPACE, "preserve")
        r.append(rpr)
        r.append(t)
        h.append(r)
        return h

    def _bookmark(self, name: str, first, last) -> object:
        """Bookmark from the start of run first to the end of run last; returns its end element."""
        start, end = OxmlElement("w:bookmarkStart"), OxmlElement("w:bookmarkEnd")
        start.set(qn("w:id"), str(self.next_bookmark_id))
        start.set(qn("w:name"), name)
        end.set(qn("w:id"), str(self.next_bookmark_id))
        self.next_bookmark_id += 1
        self._top(first, self._para(first)).addprevious(start)
        self._top(last, self._para(last)).addnext(end)
        return end

    def annotate(self, reqs: list[Requirement], words: dict[str, str], out: Path) -> None:
        found = [s for req in reqs for s in req.found_sources()]
        self._split_at_boundaries([s.match.span for s in found])
        _, refs, runs = self._stream()  # one rebuild: the annotations below add no text
        order = {id(r): i for i, r in enumerate(runs)}
        for req in reqs:
            multi = len(req.found_sources()) > 1
            for src in req.found_sources():
                span = src.match.span
                first, last = refs[span.start][0], refs[span.end - 1][0]
                passage = runs[order[id(first)]: order[id(last)] + 1]  # includes space-only runs
                for r in passage:
                    Run(r, None).font.highlight_color = WORD_HIGHLIGHT[src.marker]
                name = bookmark_name(req.rid, src.k)
                end = self._bookmark(name, first, last)
                nxt = req.next_found(src)
                target = bookmark_name(req.rid, nxt.k) if nxt else name
                label = f" [{req.rid} {src.k}/{src.n} »]" if multi else f" [{req.rid}]"
                self._after_annotations(end).addnext(self._link(label, target))
                self.marker_anchors.add(target)
                self.doc.add_comment([Run(first, None), Run(last, None)], text=comment_text(src, req, words),
                                     author=AUTHOR, initials=AUTHOR_INITIALS)
                src.placed = Placed(link=name)
        self.doc.save(out)


# ================================================================= running

def pdf_to_docx(pdf: Path, out: Path) -> int:
    """Convert pdf to a Word document at out, for annotation; returns the PDF's page count."""
    with warnings.catch_warnings():  # pdf2docx still imports PyMuPDF by its deprecated name
        warnings.simplefilter("ignore", FutureWarning)
        from pdf2docx import Converter  # here, not at the top: it is slow to import
    logging.getLogger().setLevel(logging.WARNING)  # pdf2docx logs every page at INFO level
    try:
        cv = Converter(str(pdf))
        try:
            page_count = cv.fitz_doc.page_count
            cv.convert(str(out))
        finally:
            cv.close()
    except Exception as e:
        raise AnnotateError(f"Could not convert {pdf.name} to Word: {e}") from None
    return page_count


def annotate_files(source: Path, xlsx: Path) -> tuple[Path, list[Requirement]]:
    """Annotate a Word copy of source with the sources in xlsx and link xlsx to it.

    Returns the path of the annotated document, always `<source name> - Annotated.docx`.
    """
    kind = source.suffix.lower()
    if kind not in (".docx", ".pdf"):
        raise AnnotateError(f"Unsupported source format {kind!r}: use .docx or .pdf "
                            "(save .doc files as .docx first).")
    out = xlsx.parent / f"{source.stem} - Annotated.docx"
    wb = openpyxl.load_workbook(xlsx)
    ws = wb.active
    cols, lang, reqs = read_requirements(ws)
    with tempfile.TemporaryDirectory() as tmp:
        pdf_pages = 0
        if kind == ".pdf":
            converted = Path(tmp) / f"{source.stem}.docx"
            pdf_pages = pdf_to_docx(source, converted)
            source = converted
        annotator = WordAnnotator(source, pdf_pages)
        if kind == ".pdf" and not annotator.has_text():
            raise AnnotateError("The PDF has no text layer (scanned?). Run OCR on it first.")
        annotator.locate([s for req in reqs for s in req.sources])
        annotator.annotate(reqs, LANG_WORDS[lang], out)
    write_links(ws, cols["loc"], reqs, out.name)
    try:
        wb.save(xlsx)
    except PermissionError:
        raise AnnotateError(f"Annotated document written, but {xlsx.name} is open in Excel: "
                            "close it and run again.") from None
    return out, reqs


def report(out: Path, reqs: list[Requirement]) -> str:
    sources = [s for req in reqs for s in req.sources]
    counts: dict[str, int] = {}
    for s in sources:
        counts[s.match.status.value] = counts.get(s.match.status.value, 0) + 1
    lines = [f"Annotated: {out.name}",
             f"Sources: {len(sources)} | " + " | ".join(f"{k}: {v}" for k, v in sorted(counts.items()))]
    attention = (Status.NOT_FOUND, Status.TOO_SHORT, Status.AMBIGUOUS, Status.APPROXIMATE)
    problems = [s for s in sources if s.match.status in attention or s.warning]
    if problems:
        lines.append("\nCheck these sources (fix the quote in the Excel file and run again):")
        for s in problems:
            notes = ", ".join(x for x in (s.match.note, s.warning) if x)
            notes = f" ({notes})" if notes else ""
            lines.append(f"- {s.req} source {s.k}/{s.n} [{s.match.status.value}]{notes}: {s.location}\n"
                         f"    \"{s.quote[:150]}\"")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> None:
    argv = sys.argv[1:] if argv is None else argv
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if len(argv) != 2:
        sys.exit(__doc__)
    try:
        out, reqs = annotate_files(Path(argv[0]), Path(argv[1]))
    except AnnotateError as e:
        sys.exit(str(e))
    print(report(out, reqs))


if __name__ == "__main__":
    main()
