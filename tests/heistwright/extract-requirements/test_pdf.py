"""Annotating a PDF end to end: it is converted to Word, and the annotated copy is a .docx
(see conftest.pdf_case for the generated document)."""
import docx
import openpyxl
import pymupdf
import pytest
from docx.oxml.ns import qn

SIMPLE_ROWS = [("REQ-001", '"Some text."', "page 1")]


@pytest.fixture
def run(ann, pdf_case):
    pdf, xlsx = pdf_case
    out, reqs = ann.annotate_files(pdf, xlsx)
    return out, {r.rid: r for r in reqs}, xlsx


def _status(req, k=0):
    return req.sources[k].match.status


def test_output_is_word_only(run):
    out, _, xlsx = run
    assert out.name == "Customer document - Annotated.docx"
    assert out.exists() and docx.Document(out)
    assert not list(xlsx.parent.glob("* - Annotated.pdf"))


def test_statuses(ann, run):
    _, reqs, _ = run
    S = ann.Status
    assert _status(reqs["REQ-001"]) is S.FOUND
    # the page number sits between the two halves of the passage: only its ends match
    assert _status(reqs["REQ-002"], 0) in (S.FOUND, S.APPROXIMATE)
    assert _status(reqs["REQ-002"], 1) is S.FOUND  # quoted from the margin comment
    assert _status(reqs["REQ-003"]) is S.FOUND  # table row
    assert _status(reqs["REQ-004"]) is S.FOUND  # part of a margin comment
    assert _status(reqs["REQ-005"]) is S.FOUND  # on pages 1 and 3, but the stated page decides
    assert _status(reqs["REQ-006"]) is S.NOT_FOUND
    assert _status(reqs["REQ-007"]) is S.TOO_SHORT
    assert _status(reqs["REQ-008"]) is S.AMBIGUOUS  # on pages 1 and 3, no page stated


def _text_before_bookmark(out, name: str) -> str:
    """The document text up to the start of bookmark name."""
    text = []
    for el in docx.Document(out).element.body.iter(qn("w:t"), qn("w:bookmarkStart")):
        if el.tag == qn("w:bookmarkStart"):
            if el.get(qn("w:name")) == name:
                return "".join(text)
        else:
            text.append(el.text or "")
    raise AssertionError(f"no bookmark {name}")


def test_stated_page_decides_between_duplicates(run):
    out, reqs, _ = run
    assert "3 Reminders" in _text_before_bookmark(out, "REQ_005_1")  # page 3, not page 1
    assert "3 Reminders" not in _text_before_bookmark(out, "REQ_008_1")  # no page: the first
    assert reqs["REQ-008"].sources[0].match.note == "2 matches, used page 1"


def test_pages_ignored_when_sections_do_not_match(ann, word_doc, capsys):
    annotator = ann.WordAnnotator(word_doc, pdf_pages=5)  # a single section: 1 page, not 5
    assert annotator.page_of == {}
    assert "cannot be used" in capsys.readouterr().err


def test_annotations_in_word(run):
    out, _, _ = run
    d = docx.Document(out)
    bookmarks = {b.get(qn("w:name")) for b in d.element.body.iter(qn("w:bookmarkStart"))}
    assert {"REQ_001_1", "REQ_002_1", "REQ_002_2", "REQ_003_1"} <= bookmarks
    assert "REQ_006_1" not in bookmarks
    comments = [c.text for c in d.comments]
    assert "REQ-001" in comments
    assert "REQ-002 (1/2) – also: Section 1 Invoicing, page 2" in comments


def test_excel_links(run):
    out, reqs, xlsx = run
    ws = openpyxl.load_workbook(xlsx).active
    links = {ws.cell(r.row, 1).value: ws.cell(r.row, 3).hyperlink for r in reqs.values()}
    assert (links["REQ-001"].target, links["REQ-001"].location) == (out.name, "REQ_001_1")
    assert links["REQ-006"] is None and links["REQ-007"] is None


def test_rerun_gives_the_same_result(ann, run, pdf_case):
    out, _, xlsx = run
    first = [c.text for c in docx.Document(out).comments]
    ann.annotate_files(pdf_case[0], xlsx)
    assert [c.text for c in docx.Document(out).comments] == first


def test_pdf_without_text_layer(ann, tmp_path, make_xlsx):
    blank = tmp_path / "scan.pdf"
    doc = pymupdf.open()
    doc.new_page()
    doc.save(blank)
    with pytest.raises(ann.AnnotateError, match="no text layer"):
        ann.annotate_files(blank, make_xlsx(tmp_path / "r.xlsx", SIMPLE_ROWS))


def test_unsupported_format(ann, tmp_path, make_xlsx):
    with pytest.raises(ann.AnnotateError, match="Unsupported source format"):
        ann.annotate_files(tmp_path / "old.doc", make_xlsx(tmp_path / "r.xlsx", SIMPLE_ROWS))
