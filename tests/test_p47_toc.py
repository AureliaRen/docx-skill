# -*- coding: utf-8 -*-
"""P47 regressions: ``docx_toc`` rebuild keeps its true XML place across tables.

The old rebuild remembered only the paragraph before the first removed TOC line.
A ``w:tbl`` between that paragraph and the TOC was invisible to the cursor, so
``anchor.getnext()`` returned the table and the rebuilt TOC was inserted before
it.  The JSON meanwhile kept reporting the same paragraph ordinal, because
``doc.paragraphs`` does not count block-level tables.

These tests pin the repaired contract on the saved XML (not just on the
in-memory document):

* a TOC written after a table, between two tables, or after tables only (no
  preceding paragraph at all) is rebuilt at exactly the same block position;
* with and without a TOC title, and when a title is added or removed in place;
* ``inserted_at`` stays the measured 0-based index in ``doc.paragraphs`` and
  the paragraph found there really is the first paragraph this build wrote.

Run:  python -X utf8 -m pytest tests/test_p47_toc.py -q
"""
from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

from docx import Document  # noqa: E402

import docx_toc as toc  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS
ENTRY_MARK = "_DocxTocEntry"
TITLE_MARK = "_DocxTocTitleTag"


# ---- saved-XML layout helpers -----------------------------------------------

def _bookmark_names(element):
    return [b.get(W + "name") or "" for b in element.iter(W + "bookmarkStart")]


def _layout_of(path):
    """Block sequence of ``word/document.xml`` as stored on disk."""
    with zipfile.ZipFile(path) as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    body = root.find(W + "body")
    layout = []
    for child in body:
        tag = etree.QName(child).localname
        if tag == "p":
            names = _bookmark_names(child)
            text = "".join(t.text or "" for t in child.iter(W + "t"))
            if any(n.startswith(ENTRY_MARK) for n in names):
                layout.append("TOC-ENTRY:" + text)
            elif any(n.startswith(TITLE_MARK) for n in names):
                layout.append("TOC-TITLE:" + text)
            else:
                layout.append("P:" + text)
        elif tag == "tbl":
            text = "".join(t.text or "" for t in child.iter(W + "t"))
            layout.append("TBL:" + text)
        else:
            layout.append(tag)
    return layout


def _first_toc_body_child(path):
    """0-based body-child index of the first paragraph carrying a TOC marker."""
    with zipfile.ZipFile(path) as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    body = root.find(W + "body")
    for index, child in enumerate(body):
        if etree.QName(child).localname != "p":
            continue
        names = _bookmark_names(child)
        if any(n.startswith((ENTRY_MARK, TITLE_MARK)) for n in names):
            return index
    raise AssertionError("no TOC paragraph found in saved document.xml")


def _first_toc_paragraph(doc):
    for para in doc.paragraphs:
        if toc.is_our_toc_paragraph(para) or toc.is_our_toc_title(para):
            return para
    raise AssertionError("no TOC paragraph in document")


# ---- builders ----------------------------------------------------------------

def _save(doc, path):
    doc.save(str(path))
    return path


def _add_table_before(doc, reference_element, text):
    table = doc.add_table(rows=1, cols=1)
    table.cell(0, 0).text = text
    reference_element.addprevious(table._tbl)
    return table


def _doc_with_table_before_closing(tmp_path, name="audit_input.docx"):
    """The audit fixture: heading paragraph, one table, closing paragraph."""
    doc = Document()
    doc.add_heading("Chapter", level=1)
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "table body"
    doc.add_paragraph("Closing note")
    return _save(doc, tmp_path / name)


def _doc_toc_between_tables(tmp_path, title=None):
    """Body: heading, table one, old TOC, table two, closing, sectPr."""
    doc = Document()
    doc.add_heading("Chapter", level=1)
    doc.add_paragraph("Closing note")
    toc.build_static_toc(doc, insert_at=1, title=title)
    first_toc_element = _first_toc_paragraph(doc)._p
    closing_element = doc.paragraphs[-1]._p
    _add_table_before(doc, first_toc_element, "table one")
    _add_table_before(doc, closing_element, "table two")
    return _save(doc, tmp_path / "between_tables.docx")


def _doc_tables_before_toc(tmp_path, n_tables=1, title=None):
    """Body: table(s) only, then old TOC, then heading/closing/sectPr.

    No paragraph at all precedes the old TOC -- only block-level tables do.
    """
    doc = Document()
    doc.add_heading("Chapter", level=1)
    doc.add_paragraph("Closing note")
    toc.build_static_toc(doc, insert_at=0, title=title)
    first_toc_element = _first_toc_paragraph(doc)._p
    for i in range(1, n_tables + 1):
        _add_table_before(doc, first_toc_element, "table %d" % i)
    return _save(doc, tmp_path / "tables_then_toc.docx")


# ---- CLI helpers -------------------------------------------------------------

def _run_ok(capsys, *args):
    code = toc.main([str(a) for a in args])
    captured = capsys.readouterr()
    assert code == 0, captured.err
    assert captured.err == ""
    return json.loads(captured.out)


# ---- regression 1: after a table, rebuild stays after the table --------------

@pytest.mark.parametrize("title", [None, "目录"])
def test_rebuild_after_table_keeps_xml_order(tmp_path, capsys, title):
    src = _doc_with_table_before_closing(tmp_path)
    once = tmp_path / "once.docx"
    twice = tmp_path / "twice.docx"

    first_args = [src, "-o", once, "--insert-at", "1"]
    if title is not None:
        first_args += ["--title", title]
    first = _run_ok(capsys, *first_args)

    expected = ["P:Chapter", "TBL:table body"]
    if title is not None:
        expected.append("TOC-TITLE:" + title)
    expected += ["TOC-ENTRY:Chapter", "P:Closing note", "sectPr"]
    assert _layout_of(once) == expected
    assert first["entries"] == 1
    assert first["inserted_at"] == 1
    assert first["dropped_entries"] == 0 and first["dropped_titles"] == 0

    second_args = [once, "-o", twice]
    if title is not None:
        second_args += ["--title", title]
    second = _run_ok(capsys, *second_args)

    assert _layout_of(twice) == expected, "rebuild crossed the table"
    assert second["entries"] == 1
    assert second["dropped_entries"] == 1
    assert second["dropped_titles"] == (1 if title is not None else 0)
    assert second["inserted_at"] == 1

    reopened = Document(str(twice))
    landing = reopened.paragraphs[second["inserted_at"]]
    if title is not None:
        assert toc.is_our_toc_title(landing)
        assert landing.text == title
    else:
        assert toc.is_our_toc_paragraph(landing)
        assert landing.text.startswith("Chapter")


# ---- regression 2: old TOC sandwiched between two tables ---------------------

@pytest.mark.parametrize("title", [None, "目录"])
def test_rebuild_keeps_toc_between_two_tables(tmp_path, capsys, title):
    src = _doc_toc_between_tables(tmp_path, title=title)
    expected = ["P:Chapter", "TBL:table one"]
    if title is not None:
        expected.append("TOC-TITLE:" + title)
    expected += ["TOC-ENTRY:Chapter", "TBL:table two", "P:Closing note",
                 "sectPr"]
    assert _layout_of(src) == expected, "fixture must start with TOC between tables"

    out = tmp_path / "rebuilt.docx"
    args = [src, "-o", out]
    if title is not None:
        args += ["--title", title]
    report = _run_ok(capsys, *args)

    assert _layout_of(out) == expected
    assert report["entries"] == 1
    assert report["dropped_entries"] == 1
    assert report["dropped_titles"] == (1 if title is not None else 0)
    assert report["inserted_at"] == 1
    reopened = Document(str(out))
    landing = reopened.paragraphs[report["inserted_at"]]
    if title is not None:
        assert toc.is_our_toc_title(landing)
    else:
        assert toc.is_our_toc_paragraph(landing)
    assert len([p for p in reopened.paragraphs if toc.is_our_toc_paragraph(p)]) == 1


# ---- regression 3: only tables before the old TOC, no preceding paragraph ----

@pytest.mark.parametrize("title", [None, "目录"])
@pytest.mark.parametrize("n_tables", [1, 2])
def test_rebuild_when_only_tables_precede_old_toc(tmp_path, capsys, title, n_tables):
    src = _doc_tables_before_toc(tmp_path, n_tables=n_tables, title=title)
    expected = ["TBL:table %d" % i for i in range(1, n_tables + 1)]
    if title is not None:
        expected.append("TOC-TITLE:" + title)
    expected += ["TOC-ENTRY:Chapter", "P:Chapter", "P:Closing note", "sectPr"]
    assert _layout_of(src) == expected, "fixture must have only tables before the TOC"

    out = tmp_path / "rebuilt.docx"
    args = [src, "-o", out]
    if title is not None:
        args += ["--title", title]
    report = _run_ok(capsys, *args)

    assert _layout_of(out) == expected
    assert report["entries"] == 1
    assert report["dropped_entries"] == 1
    assert report["dropped_titles"] == (1 if title is not None else 0)
    assert report["inserted_at"] == 0
    reopened = Document(str(out))
    first_para = reopened.paragraphs[0]
    if title is not None:
        assert toc.is_our_toc_title(first_para)
    else:
        assert toc.is_our_toc_paragraph(first_para)


# ---- regression 4: inserted_at is a measured paragraph index ----------------

def test_inserted_at_is_paragraph_index_not_xml_child_ordinal(tmp_path, capsys):
    doc = Document()
    doc.add_heading("Chapter", level=1)
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "table body"
    doc.add_paragraph("Body A")
    doc.add_paragraph("Body B")
    src = _save(doc, tmp_path / "explicit.docx")
    out = tmp_path / "placed.docx"
    rebuilt = tmp_path / "rebuilt.docx"

    report = _run_ok(capsys, src, "-o", out, "--insert-at", "2")
    expected = ["P:Chapter", "TBL:table body", "P:Body A",
                "TOC-ENTRY:Chapter", "P:Body B", "sectPr"]
    assert _layout_of(out) == expected
    # The contract is doc.paragraphs index (heading=0, Body A=1, TOC=2 ...);
    # the block-level table is deliberately not part of that ordinal.
    assert report["inserted_at"] == 2
    assert _first_toc_body_child(out) == 3
    reopened = Document(str(out))
    assert len(reopened.paragraphs) == 4
    assert reopened.paragraphs[report["inserted_at"]].text.startswith("Chapter")
    assert toc.is_our_toc_paragraph(reopened.paragraphs[report["inserted_at"]])
    assert reopened.paragraphs[3].text == "Body B"

    second = _run_ok(capsys, out, "-o", rebuilt)
    assert _layout_of(rebuilt) == expected
    assert second["inserted_at"] == 2
    reopened_again = Document(str(rebuilt))
    assert toc.is_our_toc_paragraph(reopened_again.paragraphs[2])
    assert toc.is_our_toc_paragraph(reopened_again.paragraphs[second["inserted_at"]])


# ---- regression 5: drop_existing_toc exposes the real XML anchor -------------

def test_drop_existing_toc_anchor_is_adjacent_xml_sibling():
    doc = Document()
    doc.add_heading("Chapter", level=1)
    table = doc.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "table body"
    doc.add_paragraph("Closing note")
    table_element = table._tbl
    toc.build_static_toc(doc, insert_at=1)

    report = toc.drop_existing_toc(doc)
    assert report["entries"] == 1
    assert report["anchor"] is table_element, "anchor must be the table block sibling"

    top = Document()
    top.add_heading("Chapter", level=1)
    top.add_paragraph("Closing note")
    toc.build_static_toc(top, insert_at=0)
    top_report = toc.drop_existing_toc(top)
    assert top_report["entries"] == 1
    assert top_report["anchor"] is None, "a TOC at the body start has no previous sibling"


# ---- regression 6: title added/removed on rebuild stays after the table -----

def test_rebuild_can_add_then_remove_title_in_place_after_table(tmp_path, capsys):
    src = _doc_with_table_before_closing(tmp_path)
    plain1 = tmp_path / "plain1.docx"
    titled = tmp_path / "titled.docx"
    plain2 = tmp_path / "plain2.docx"
    expected_plain = ["P:Chapter", "TBL:table body", "TOC-ENTRY:Chapter",
                      "P:Closing note", "sectPr"]
    expected_titled = ["P:Chapter", "TBL:table body", "TOC-TITLE:目录",
                       "TOC-ENTRY:Chapter", "P:Closing note", "sectPr"]

    first = _run_ok(capsys, src, "-o", plain1, "--insert-at", "1")
    assert _layout_of(plain1) == expected_plain
    assert first["inserted_at"] == 1

    added = _run_ok(capsys, plain1, "-o", titled, "--title", "目录")
    assert _layout_of(titled) == expected_titled
    assert added["dropped_entries"] == 1 and added["dropped_titles"] == 0
    assert added["inserted_at"] == 1

    removed = _run_ok(capsys, titled, "-o", plain2)
    assert _layout_of(plain2) == expected_plain
    assert removed["dropped_entries"] == 1 and removed["dropped_titles"] == 1
    assert removed["inserted_at"] == 1
