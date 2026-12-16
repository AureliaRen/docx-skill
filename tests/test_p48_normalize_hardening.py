# -*- coding: utf-8 -*-
"""P48 Round 2 regression tests for ``docx_edit.normalize``.

The production implementation buffers text fragments and reuses the current
previous run's serialized ``w:rPr`` key lazily.  These tests pin the old
behavior with an isolated copy of the pre-P48 algorithm and compare both the
reported merge count and the final XML of the body and every header/footer.
They also state explicit expectations for the subtle cases: missing ``w:t``,
empty text, format boundaries, opaque wrappers, and revision ids.

Run:  python -X utf8 -B -m pytest -p no:cacheprovider \
      tests/test_p48_normalize_hardening.py -q
"""
from __future__ import annotations

import hashlib
import io
import json
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

import pytest
from lxml import etree

from _helpers import run_cli

SKILL = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

from docx import Document  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402

import docx_edit  # noqa: E402
from docx_common import iter_all_paragraphs, iter_part_roots  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


# ---------------------------------------------------------------- oracle
def _legacy_format_key(r_el) -> str:
    """Pre-P48 key: exact ``etree.tostring(w:rPr)`` bytes, or empty string."""
    rpr = r_el.find(qn("w:rPr"))
    return "" if rpr is None else etree.tostring(rpr).decode("utf-8")


def _legacy_normalize(doc) -> dict:
    """Isolated copy of the v1.3.13 algorithm (HEAD 6d9c2cc), the oracle."""
    merged = 0
    for para in iter_all_paragraphs(doc):
        prev = None
        for r_el in list(para._p):
            if r_el.tag != qn("w:r"):
                prev = None
                continue
            kids = {c.tag for c in r_el} - {qn("w:rPr"), qn("w:t")}
            if kids:
                prev = None
                continue
            if (prev is not None
                    and _legacy_format_key(prev) == _legacy_format_key(r_el)):
                pt = prev.find(qn("w:t"))
                ct = r_el.find(qn("w:t"))
                if pt is None:
                    pt = prev.makeelement(qn("w:t"), {})
                    prev.append(pt)
                pt.text = (pt.text or "") + ((ct.text or "")
                                             if ct is not None else "")
                pt.set(XML_SPACE, "preserve")
                r_el.getparent().remove(r_el)
                merged += 1
            else:
                prev = r_el
    return {"runs_merged": merged}


# --------------------------------------------------------------- builders
def _p_xml(inner: str) -> str:
    return f'<w:p {nsdecls("w", "r", "m")}>{inner}</w:p>'


def _append_fragment(paragraph, inner: str) -> None:
    wrapper = parse_xml(_p_xml(inner))
    for child in list(wrapper):
        paragraph._p.append(child)


def _doc_from_paragraphs(*inner_paragraphs: str):
    doc = Document()
    for inner in inner_paragraphs:
        _append_fragment(doc.add_paragraph(), inner)
    return doc


def _run(text: str | None = None, rpr: str = "") -> str:
    rpr_xml = f"<w:rPr>{rpr}</w:rPr>" if rpr else ""
    if text is None:
        return f"<w:r>{rpr_xml}</w:r>"
    return f'<w:r>{rpr_xml}<w:t>{escape(text)}</w:t></w:r>'


BOLD = "<w:b/>"
ITALIC = "<w:i/>"


def _assert_matches_legacy(build, expected_merged: int):
    old = build()
    new = build()
    expected = _legacy_normalize(old)
    actual = docx_edit.cmd_normalize(new)
    assert expected == {"runs_merged": expected_merged}
    assert actual == expected
    old_roots = list(iter_part_roots(old))
    new_roots = list(iter_part_roots(new))
    assert len(old_roots) == len(new_roots)
    for old_root, new_root in zip(old_roots, new_roots):
        assert etree.tostring(new_root) == etree.tostring(old_root)
    return new


# --------------------------------------------------- text buffering basics
def test_empty_paragraph_matches_legacy():
    new = _assert_matches_legacy(lambda: _doc_from_paragraphs(""), 0)
    assert len(new.paragraphs) == 1
    assert len(new.paragraphs[0].runs) == 0


def test_plain_chain_preserves_whitespace_specials_and_unicode():
    pieces = [" leading ", "", "& < > \" '", "中文😀", " trailing "]
    inner = "".join(_run(piece) for piece in pieces)
    new = _assert_matches_legacy(lambda: _doc_from_paragraphs(inner), 4)
    runs = new.paragraphs[0].runs
    assert [run.text for run in runs] == ["".join(pieces)]
    t_el = runs[0]._r.find(qn("w:t"))
    assert t_el.text == "".join(pieces)
    assert t_el.get(XML_SPACE) == "preserve"


def test_single_unmerged_runs_are_not_rewritten():
    doc = _doc_from_paragraphs(
        "<w:r/>",
        "<w:r><w:t/></w:r>",
        "<w:r><w:t>solo</w:t></w:r>",
        "<w:r><w:rPr><w:b/></w:rPr></w:r>",
    )
    assert _legacy_normalize(doc) == {"runs_merged": 0}
    before = etree.tostring(doc.element.body)
    assert docx_edit.cmd_normalize(doc) == {"runs_merged": 0}
    assert etree.tostring(doc.element.body) == before
    runs = [p.runs[0]._r for p in doc.paragraphs]
    assert runs[0].find(qn("w:t")) is None
    empty_t = runs[1].find(qn("w:t"))
    assert empty_t is not None and empty_t.get(XML_SPACE) is None
    solo_t = runs[2].find(qn("w:t"))
    assert solo_t.text == "solo" and solo_t.get(XML_SPACE) is None
    assert runs[3].find(qn("w:t")) is None


@pytest.mark.parametrize(
    "inner, expected_merged, expected_text",
    [
        ("<w:r/>" * 3, 2, ""),
        ("<w:r><w:rPr><w:b/></w:rPr></w:r>" * 3, 2, ""),
        ("<w:r><w:t/></w:r>" * 3, 2, ""),
        (_run(None) + _run("tail") + _run("more"), 2, "tailmore"),
        (_run("head") + _run(None) + _run("") + _run("end"), 3,
         "headend"),
        (_run("") + _run("L") + _run(None), 2, "L"),
    ],
    ids=["bare-run-chain", "formatted-bare-chain", "empty-t-chain",
         "missing-t-then-text", "none-and-empty-in-middle",
         "none-after-text"],
)
def test_empty_and_missing_text_groups_flush(inner, expected_merged,
                                             expected_text):
    new = _assert_matches_legacy(
        lambda: _doc_from_paragraphs(inner), expected_merged)
    runs = new.paragraphs[0].runs
    assert len(runs) == 1
    t_el = runs[0]._r.find(qn("w:t"))
    assert t_el is not None
    assert (t_el.text or "") == expected_text
    assert t_el.get(XML_SPACE) == "preserve"
    if "<w:b/>" in inner:
        assert [child.tag for child in runs[0]._r] == [
            qn("w:rPr"), qn("w:t")]


def test_chain_resumes_and_cache_is_invalidated_when_format_changes():
    inner = "".join([
        _run("a", BOLD), _run("b", BOLD),
        _run("c", ITALIC), _run("d", ITALIC),
        _run("e", BOLD), _run("f", BOLD),
    ])
    new = _assert_matches_legacy(lambda: _doc_from_paragraphs(inner), 3)
    runs = new.paragraphs[0].runs
    assert [run.text for run in runs] == ["ab", "cd", "ef"]
    assert [(run.bold, run.italic) for run in runs] == [
        (True, None), (None, True), (True, None)]
    assert [[child.tag for child in run._r.find(qn("w:rPr"))]
            for run in runs] == [[qn("w:b")], [qn("w:i")], [qn("w:b")]]


# ---------------------------------------------------------- rPr equivalence
@pytest.mark.parametrize(
    "left_rpr, right_rpr",
    [
        ("", ""),
        (BOLD, '<w:b w:val="1"/>'),
        ("<w:b/><w:i/>", "<w:i/><w:b/>"),
        ('<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>',
         '<w:rFonts w:hAnsi="Arial" w:ascii="Arial"/>'),
    ],
    ids=["absent-vs-empty-rpr", "b-vs-b-val-one", "child-order",
         "attribute-order"],
)
def test_rpr_exact_byte_variants_stay_separate(left_rpr, right_rpr):
    # left_rpr == "" means no w:rPr; the other empty-string-looking case is
    # covered separately below because _run(rpr="") emits no element.
    if left_rpr == "" and right_rpr == "":
        inner = (_run("left") + "<w:r><w:rPr/>"
                            "<w:t>right</w:t></w:r>")
    else:
        inner = _run("left", left_rpr) + _run("right", right_rpr)
    new = _assert_matches_legacy(lambda: _doc_from_paragraphs(inner), 0)
    assert len(new.paragraphs[0].runs) == 2
    assert [run.text for run in new.paragraphs[0].runs] == ["left", "right"]


def test_identical_explicit_rpr_has_exactly_equal_serialized_keys():
    inner = _run("a", BOLD + ITALIC) + _run("b", BOLD + ITALIC)
    new = _assert_matches_legacy(lambda: _doc_from_paragraphs(inner), 1)
    assert [run.text for run in new.paragraphs[0].runs] == ["ab"]


def test_rpr_change_id_is_part_of_the_exact_key():
    def rpr_with_revision(rev_id: int) -> str:
        return (
            "<w:b/>"
            f'<w:rPrChange w:id="{rev_id}" w:author="Tester" '
            'w:date="2026-01-02T03:04:05Z">'
            "<w:rPr><w:i/></w:rPr></w:rPrChange>"
        )

    runs = [
        ("a", rpr_with_revision(7)), ("b", rpr_with_revision(7)),
        ("c", rpr_with_revision(8)), ("d", rpr_with_revision(8)),
    ]
    inner = "".join(_run(text, rpr) for text, rpr in runs)
    new = _assert_matches_legacy(lambda: _doc_from_paragraphs(inner), 2)
    out_runs = new.paragraphs[0].runs
    assert [run.text for run in out_runs] == ["ab", "cd"]
    ids = [
        run._r.find(qn("w:rPr")).find(qn("w:rPrChange")).get(qn("w:id"))
        for run in out_runs
    ]
    assert ids == ["7", "8"]


# ----------------------------------------------- fields / opaque wrappers
def test_complex_field_order_instruction_and_results_are_preserved():
    pieces = [
        _run("A1", BOLD), _run("A2", BOLD),
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>',
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>',
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>',
        _run("R1"), _run("R2"), _run("B1", ITALIC), _run("B2", ITALIC),
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
        _run("Z1"), _run("Z2"),
    ]
    new = _assert_matches_legacy(
        lambda: _doc_from_paragraphs("".join(pieces)), 4)
    runs = new.paragraphs[0].runs
    assert len(runs) == 8
    assert runs[0].text == "A1A2" and runs[0].bold is True
    assert runs[1]._r.find(qn("w:fldChar")).get(qn("w:fldCharType")) == "begin"
    instr = runs[2]._r.find(qn("w:instrText"))
    assert instr.text == " PAGE "
    assert instr.get(XML_SPACE) == "preserve"
    assert runs[3]._r.find(qn("w:fldChar")).get(qn("w:fldCharType")) == "separate"
    assert runs[4].text == "R1R2" and runs[4].italic is None
    assert runs[5].text == "B1B2" and runs[5].italic is True
    assert runs[6]._r.find(qn("w:fldChar")).get(qn("w:fldCharType")) == "end"
    assert runs[7].text == "Z1Z2"
    assert runs[7]._r.find(qn("w:t")).get(XML_SPACE) == "preserve"
    assert new.paragraphs[0].text == "A1A2R1R2B1B2Z1Z2"


def test_fld_simple_is_opaque_and_resets_previous():
    wrapper = (
        '<w:fldSimple w:instr=" NUMPAGES ">'
        + _run("in1", ITALIC) + _run("in2", ITALIC) +
        "</w:fldSimple>"
    )
    inner = (_run("A1", BOLD) + _run("A2", BOLD) + wrapper
             + _run("B1") + _run("B2"))

    def build():
        return _doc_from_paragraphs(inner)

    new = _assert_matches_legacy(build, 2)
    children = list(new.paragraphs[0]._p)
    assert len(children) == 3
    assert children[1].tag == qn("w:fldSimple")
    assert children[1].get(qn("w:instr")) == " NUMPAGES "
    inside = children[1].findall(qn("w:r"))
    assert len(inside) == 2
    assert [r.find(qn("w:t")).text for r in inside] == ["in1", "in2"]
    assert all(r.find(qn("w:t")).get(XML_SPACE) is None for r in inside)
    expected_wrapper = list(build().paragraphs[0]._p)[2]
    assert etree.tostring(children[1]) == etree.tostring(expected_wrapper)


def test_hyperlink_is_opaque_and_inner_runs_are_not_walked():
    wrapper = (
        '<w:hyperlink r:id="rIdFixture" w:anchor="sec" w:history="1">'
        + _run("L1", ITALIC) + _run("L2", ITALIC) +
        "</w:hyperlink>"
    )
    inner = (_run("A1", BOLD) + _run("A2", BOLD) + wrapper
             + _run("B1") + _run("B2"))

    def build():
        return _doc_from_paragraphs(inner)

    new = _assert_matches_legacy(build, 2)
    children = list(new.paragraphs[0]._p)
    assert len(children) == 3
    link = children[1]
    assert link.tag == qn("w:hyperlink")
    assert link.get(qn("w:anchor")) == "sec"
    assert link.get(qn("r:id")) == "rIdFixture"
    assert link.get(qn("w:history")) == "1"
    inside = link.findall(qn("w:r"))
    assert [r.find(qn("w:t")).text for r in inside] == ["L1", "L2"]
    assert all(r.find(qn("w:t")).get(XML_SPACE) is None for r in inside)
    expected_wrapper = list(build().paragraphs[0]._p)[2]
    assert etree.tostring(link) == etree.tostring(expected_wrapper)


def test_revision_and_content_control_wrappers_are_untouched():
    ins = (
        '<w:ins w:id="11" w:author="Alice" '
        'w:date="2026-01-02T03:04:05Z">'
        + _run("ins1") + _run("ins2") + "</w:ins>"
    )
    delete = (
        '<w:del w:id="12" w:author="Bob" '
        'w:date="2026-02-03T04:05:06Z">'
        + "<w:r><w:delText>del1</w:delText></w:r>" * 2 + "</w:del>"
    )
    sdt = (
        "<w:sdt><w:sdtPr><w:tag w:val=\"kept\"/></w:sdtPr>"
        "<w:sdtContent>" + _run("sdt1") + _run("sdt2")
        + "</w:sdtContent></w:sdt>"
    )
    smart = (
        '<w:smartTag w:uri="urn:fixture" w:element="keep">'
        + _run("st1") + _run("st2") + "</w:smartTag>"
    )
    inner = (_run("A1", BOLD) + _run("A2", BOLD) + ins + delete + sdt
             + smart + _run("B1") + _run("B2"))

    def build():
        return _doc_from_paragraphs(inner)

    new = _assert_matches_legacy(build, 2)
    children = list(new.paragraphs[0]._p)
    assert [child.tag for child in children] == [
        qn("w:r"), qn("w:ins"), qn("w:del"), qn("w:sdt"),
        qn("w:smartTag"), qn("w:r"),
    ]
    assert children[0].find(qn("w:t")).text == "A1A2"
    assert children[-1].find(qn("w:t")).text == "B1B2"
    assert len(children[1].findall(qn("w:r"))) == 2
    assert [t.text for t in children[1].iter(qn("w:t"))] == ["ins1", "ins2"]
    assert children[1].get(qn("w:author")) == "Alice"
    assert len(children[2].findall(qn("w:r"))) == 2
    assert [t.text for t in children[2].iter(qn("w:delText"))] == [
        "del1", "del1"]
    sdt_runs = children[3].find(qn("w:sdtContent")).findall(qn("w:r"))
    assert [r.find(qn("w:t")).text for r in sdt_runs] == ["sdt1", "sdt2"]
    assert children[3].find(qn("w:sdtPr")).find(qn("w:tag")).get(
        qn("w:val")) == "kept"
    assert [t.text for t in children[4].iter(qn("w:t"))] == ["st1", "st2"]
    assert children[4].get(qn("w:uri")) == "urn:fixture"
    fresh = build()
    for index in (1, 2, 3, 4):
        expected = list(fresh.paragraphs[0]._p)[index + 1]
        assert etree.tostring(children[index]) == etree.tostring(expected)


@pytest.mark.parametrize("marker", [
    "<w:r><w:br/></w:r>",
    "<w:r><w:tab/></w:r>",
    "<w:r><w:noBreakHyphen/></w:r>",
    "<w:r><w:softHyphen/></w:r>",
    '<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r>',
    '<w:r><w:footnoteReference w:id="2"/></w:r>',
    '<w:r><w:endnoteReference w:id="3"/></w:r>',
    "<w:r><w:drawing/></w:r>",
    "<w:r><w:object/></w:r>",
    "<w:r><w:t>pre</w:t><w:br/></w:r>",
    "<m:oMath><m:r><m:t>x+y</m:t></m:r></m:oMath>",
    "<m:oMathPara><m:oMath><m:r><m:t>z</m:t></m:r></m:oMath></m:oMathPara>",
], ids=["br", "tab", "noBreakHyphen", "softHyphen", "sym",
         "footnoteReference", "endnoteReference", "drawing", "object",
         "text-plus-break", "oMath", "oMathPara"])
def test_non_text_run_children_and_math_wrappers_are_isolation_barriers(marker):
    inner = (_run("left1", BOLD) + _run("left2", BOLD) + marker
             + _run("right1") + _run("right2"))

    def build():
        return _doc_from_paragraphs(inner)

    new = _assert_matches_legacy(build, 2)
    children = list(new.paragraphs[0]._p)
    assert len(children) == 3
    assert children[0].find(qn("w:t")).text == "left1left2"
    assert children[2].find(qn("w:t")).text == "right1right2"
    assert children[2].find(qn("w:t")).get(XML_SPACE) == "preserve"
    expected_marker = list(build().paragraphs[0]._p)[2]
    assert etree.tostring(children[1]) == etree.tostring(expected_marker)


# ---------------------------------------- comments, bookmarks, checkpoints
def test_comment_and_bookmark_anchors_survive_and_reset_format_cache():
    inner = "".join([
        _run("A1", BOLD), _run("A2", BOLD),
        '<w:bookmarkStart w:id="0" w:name="alpha"/>',
        _run("C1", ITALIC), _run("C2", ITALIC),
        '<w:commentRangeStart w:id="0"/>',
        _run("E1"), _run("E2"),
        '<w:r><w:commentReference w:id="0"/></w:r>',
        '<w:commentRangeEnd w:id="0"/>',
        _run("G1", ITALIC), _run("G2", ITALIC),
        '<w:bookmarkEnd w:id="0"/>',
        _run("K1", BOLD), _run("K2", BOLD),
    ])
    new = _assert_matches_legacy(lambda: _doc_from_paragraphs(inner), 5)
    children = list(new.paragraphs[0]._p)
    assert [child.tag for child in children] == [
        qn("w:r"), qn("w:bookmarkStart"), qn("w:r"),
        qn("w:commentRangeStart"), qn("w:r"), qn("w:r"),
        qn("w:commentRangeEnd"), qn("w:r"), qn("w:bookmarkEnd"), qn("w:r"),
    ]
    texts = [
        child.find(qn("w:t")).text if child.find(qn("w:t")) is not None else ""
        for child in children if child.tag == qn("w:r")
    ]
    assert texts == ["A1A2", "C1C2", "E1E2", "", "G1G2", "K1K2"]
    assert children[1].get(qn("w:id")) == "0"
    assert children[1].get(qn("w:name")) == "alpha"
    assert children[3].get(qn("w:id")) == "0"
    assert children[6].get(qn("w:id")) == "0"
    assert children[5].find(qn("w:commentReference")).get(qn("w:id")) == "0"
    assert children[8].get(qn("w:id")) == "0"
    assert [run.bold for run in new.paragraphs[0].runs] == [
        True, None, None, None, None, True]


def test_non_text_child_inside_a_run_makes_the_whole_run_opaque():
    odd = (
        "<w:r><w:t>pre</w:t>"
        '<w:bookmarkStart w:id="9" w:name="inside"/>'
        "<w:t>post</w:t></w:r>"
    )
    inner = (_run("A", BOLD) + _run("B", BOLD) + odd + _run("C") + _run("D"))
    new = _assert_matches_legacy(lambda: _doc_from_paragraphs(inner), 2)
    children = list(new.paragraphs[0]._p)
    assert len(children) == 3
    assert [t.text for t in children[1].findall(qn("w:t"))] == ["pre", "post"]
    assert children[1].find(qn("w:bookmarkStart")).get(qn("w:name")) == "inside"
    assert children[2].find(qn("w:t")).text == "CD"


def test_real_comment_part_and_anchors_are_not_modified():
    doc = Document()
    para = doc.add_paragraph()
    para.add_run("A")
    para.add_run("B")
    commented = para.add_run("C")
    para.add_run("D")
    doc.add_comment(commented, text="keep this comment", author="Tester",
                    initials="TT")
    buf = io.BytesIO()
    doc.save(buf)
    raw = buf.getvalue()
    old = Document(io.BytesIO(raw))
    new = Document(io.BytesIO(raw))

    def part_blobs(document):
        return {str(part.partname): part.blob
                for part in document.part.package.iter_parts()}

    assert _legacy_normalize(old) == {"runs_merged": 1}
    # Traversing header/footer stories materializes their default parts on
    # first access; warm the same view before snapshotting untouched parts.
    assert len(list(iter_part_roots(new))) >= 1
    before = part_blobs(new)
    assert docx_edit.cmd_normalize(new) == {"runs_merged": 1}
    after = part_blobs(new)
    assert before.keys() == after.keys()
    for name, blob in before.items():
        if name == "/word/document.xml":
            continue
        assert after[name] == blob, name
    assert "/word/comments.xml" in after
    assert etree.tostring(new.element.body) == etree.tostring(old.element.body)
    assert len(new.comments) == 1
    assert [comment.text for comment in new.comments] == ["keep this comment"]
    assert new.paragraphs[0].text == "ABCD"


# ------------------------------------------------- multi-paragraph / parts
def test_paragraphs_are_flushed_independently_and_cache_does_not_leak():
    first = _run("A", BOLD) + _run("B", BOLD)
    second = _run("C") + _run("D")
    third = _run("E", ITALIC) + _run("F", ITALIC)
    new = _assert_matches_legacy(
        lambda: _doc_from_paragraphs(first, second, third), 3)
    assert [p.text for p in new.paragraphs] == ["AB", "CD", "EF"]
    assert [len(p.runs) for p in new.paragraphs] == [1, 1, 1]
    assert [p.runs[0].bold for p in new.paragraphs] == [True, None, None]
    assert [p.runs[0].italic for p in new.paragraphs] == [None, None, True]


def test_nested_tables_and_all_header_footer_stories_are_independent():
    formats = [BOLD, ITALIC, "", BOLD + ITALIC, BOLD, ITALIC, "",
               BOLD + ITALIC, BOLD, ITALIC]

    def seed(paragraph, label, rpr):
        _append_fragment(paragraph, "".join(
            _run(f"{label}-{index}", rpr) for index in range(3)))

    def build():
        doc = Document()
        doc.settings.odd_and_even_pages_header_footer = True
        section = doc.sections[0]
        section.different_first_page_header_footer = True
        stories = [
            ("body-top", doc.add_paragraph()),
        ]
        table = doc.add_table(rows=1, cols=1)
        cell = table.cell(0, 0)
        stories.append(("table-cell", cell.paragraphs[0]))
        nested = cell.add_table(rows=1, cols=1)
        stories.append(("nested-cell", nested.cell(0, 0).paragraphs[0]))
        stories.append(("body-bottom", doc.add_paragraph()))
        for label, story in [
            ("header", section.header), ("footer", section.footer),
            ("first-header", section.first_page_header),
            ("first-footer", section.first_page_footer),
            ("even-header", section.even_page_header),
            ("even-footer", section.even_page_footer),
        ]:
            stories.append((label, story.paragraphs[0]))
        for (label, paragraph), rpr in zip(stories, formats):
            seed(paragraph, label, rpr)
        return doc

    new = _assert_matches_legacy(build, 20)
    got = {}
    for paragraph in iter_all_paragraphs(new):
        if paragraph.text:
            assert len(paragraph.runs) == 1
            got[paragraph.text] = paragraph.runs[0]
    assert len(got) == 10
    labels = ["body-top", "table-cell", "nested-cell", "body-bottom",
              "header", "footer", "first-header", "first-footer",
              "even-header", "even-footer"]
    for label in labels:
        expected_text = "".join(f"{label}-{index}" for index in range(3))
        assert expected_text in got
    # The default and first/even variants must be distinct package parts.
    assert len(list(iter_part_roots(new))) >= 7


# -------------------------------------------------------------- performance guard
@pytest.mark.parametrize("formatted", [False, True], ids=["plain", "formatted"])
def test_key_serialization_count_is_lazy_and_bounded(monkeypatch, formatted):
    rpr = BOLD if formatted else ""
    count = 17
    inner = "".join(_run("x", rpr) for _ in range(count))
    calls = []
    original = docx_edit._run_format_key

    def counting_key(r_el):
        calls.append(r_el)
        return original(r_el)

    monkeypatch.setattr(docx_edit, "_run_format_key", counting_key)
    doc = _doc_from_paragraphs(inner)
    assert docx_edit.cmd_normalize(doc) == {"runs_merged": count - 1}
    # The old loop serialized both ends of every pair: 2 * (n - 1) = 32.
    # Each direct run contributes at most one key here; run 1 is computed
    # lazily when run 2 first compares against it.
    assert len(calls) == count
    assert len(calls) < 2 * (count - 1)
    assert [run.text for run in doc.paragraphs[0].runs] == ["x" * count]


# ---------------------------------------------------------------------- CLI
def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_cli_normalize_rc_json_save_and_finalize_contract(tmp_path: Path):
    doc = Document()
    para = doc.add_paragraph()
    for text_value, bold in [("A", True), ("B", True), ("C", False),
                             ("", False), ("D", False)]:
        run = para.add_run(text_value)
        run.bold = bold or None
    second = doc.add_paragraph()
    second.add_run("尾1")
    second.add_run("尾2")
    src = tmp_path / "normalize_in.docx"
    out = tmp_path / "normalize_out.docx"
    doc.save(str(src))
    before = _sha256(src)
    cp = run_cli(
        "docx_edit.py", "normalize", str(src), "-o", str(out), text=True,
        extra_env={"PYTHONUTF8": "1", "PYTHONDONTWRITEBYTECODE": "1"},
    )
    assert cp.returncode == 0, cp.stderr
    assert cp.stderr == ""
    lines = cp.stdout.splitlines()
    assert len(lines) == 1
    payload = json.loads(lines[0])
    assert payload == {"runs_merged": 4, "ok": True, "output": str(out)}
    assert _sha256(src) == before
    assert out.is_file() and out.stat().st_size > 0
    with zipfile.ZipFile(out) as zf:
        assert zf.testzip() is None
        for name in zf.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                etree.fromstring(zf.read(name))
    got = Document(str(out))
    assert [p.text for p in got.paragraphs] == ["ABCD", "尾1尾2"]
    assert [[r.text for r in p.runs] for p in got.paragraphs] == [
        ["AB", "CD"], ["尾1尾2"]]
    assert [got.paragraphs[0].runs[0].bold,
            got.paragraphs[0].runs[1].bold,
            got.paragraphs[1].runs[0].bold] == [True, None, None]
    assert got.paragraphs[0].runs[0]._r.find(qn("w:t")).get(
        XML_SPACE) == "preserve"
