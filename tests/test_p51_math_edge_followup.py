# -*- coding: utf-8 -*-
"""P51 follow-up: adversarial math extensions, MC branches and comments edges.

Synthetic, offline tests for the independent audit's P2 counterexamples plus
neighbouring no-loss/no-double-count contracts.  No real documents are used.
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

import pytest
from docx import Document
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_math_text as MT  # noqa: E402
import docx_read as R  # noqa: E402

M_NS = MT.M_NS
W_NS = MT.W_NS
O_NS = MT.O_NS
MC_NS = MT.MC_NS
INLINE_OPEN = "\u27e6"
INLINE_CLOSE = "\u27e7"
DISPLAY_OPEN = "\u27e6\u27e6"
DISPLAY_CLOSE = "\u27e7\u27e7"
SUM = "\u2211"
PLACEHOLDER = MT.LEGACY_EQUATION_PLACEHOLDER
EXT_NS = "urn:synthetic:p51-extension"


def _in(body):
    return INLINE_OPEN + body + INLINE_CLOSE


def _r(text):
    return '<m:r><m:t xml:space="preserve">%s</m:t></m:r>' % escape(str(text))


def _omath(inner):
    xml = ('<m:oMath xmlns:m="%s" xmlns:w="%s">%s</m:oMath>'
           % (M_NS, W_NS, inner))
    return etree.fromstring(xml.encode("utf-8"))


def _unknown_m(k):
    return '<m:foo><m:r><m:t>%s</m:t></m:r></m:foo>' % k


def _foreign(k):
    return ('<x:ext xmlns:x="%s"><m:r><m:t>%s</m:t></m:r></x:ext>'
            % (EXT_NS, k))


def _wp(inner):
    xml = ('<w:p xmlns:w="%s" xmlns:m="%s" xmlns:o="%s" xmlns:mc="%s" '
           'xmlns:x="%s">%s</w:p>'
           % (W_NS, M_NS, O_NS, MC_NS, EXT_NS, inner))
    return etree.fromstring(xml.encode("utf-8"))


# ------------------------------------------ P2-1 unknown/foreign extensions
def test_audit_foreign_wrapper_inside_omath_keeps_math_text_only():
    inner = (_r("x")
             + '<x:ext xmlns:x="urn:x">DROPME'
               '<m:r><m:t>KEEP?</m:t></m:r></x:ext>'
             + _r("y"))
    assert MT.omml_content(_omath(inner)) == "xKEEP?y"
    assert MT.linearize_omml(_omath(inner)) == _in("xKEEP?y")

    # Direct foreign prose is outside the contract; nested math text is kept.
    p = _wp('<w:r><w:t>A</w:t></w:r><m:oMath>' + inner
            + '</m:oMath><w:r><w:t>B</w:t></w:r>')
    got = MT.render_paragraph_text(p, "STALE")
    assert got == "A" + _in("xKEEP?y") + "B"
    assert "DROPME" not in got


def test_audit_unknown_m_child_in_known_fraction_keeps_text():
    inner = ('<m:f><m:num>' + _r("a") + '</m:num><m:den>' + _r("b")
             + '</m:den><m:foo><m:r><m:t>KEEP?</m:t></m:r></m:foo></m:f>')
    assert MT.omml_content(_omath(inner)) == r"\frac{a}{b}KEEP?"


def test_audit_foreign_child_in_known_fraction_keeps_text():
    inner = ('<m:f><m:num>' + _r("a") + '</m:num><m:den>' + _r("b")
             + '</m:den>' + _foreign("KEEP?") + '</m:f>')
    assert MT.omml_content(_omath(inner)) == r"\frac{a}{b}KEEP?"
    assert MT.linearize_omml(_omath(inner)) == _in(r"\frac{a}{b}KEEP?")


def test_foreign_wrapper_inside_a_consumed_field_keeps_authored_position():
    inner = ('<m:f><m:num>' + _r("a")
             + '<x:ext xmlns:x="urn:x">DROP' + _r("KEEP?") + '</x:ext>'
             + _r("b") + '</m:num><m:den>' + _r("c") + '</m:den></m:f>')
    assert MT.omml_content(_omath(inner)) == r"\frac{aKEEP?b}{c}"


def test_foreign_wrapper_around_known_fraction_renders_it_once():
    inner = ('<x:ext xmlns:x="urn:x">DROP'
             '<m:f><m:num>' + _r("a") + '</m:num><m:den>' + _r("b")
             + '</m:den></m:f></x:ext>')
    got = MT.omml_content(_omath(inner))
    assert got == r"\frac{a}{b}"
    assert got.count(r"\frac") == 1
    assert "DROP" not in got


def test_foreign_wrapper_inside_run_keeps_nested_mt_in_order():
    inner = ('<m:r><m:t>x</m:t><x:ext xmlns:x="urn:x"><m:t>KEEP?</m:t>'
             '</x:ext><m:t>y</m:t></m:r>')
    assert MT.omml_content(_omath(inner)) == "xKEEP?y"


_HANDLER_CASES = [
    ("f", '<m:f><m:num>' + _r("a") + '</m:num><m:den>' + _r("b")
     + '</m:den></m:f>', r"\frac{a}{b}"),
    ("sSup", '<m:sSup><m:e>' + _r("x") + '</m:e><m:sup>' + _r("2")
     + '</m:sup></m:sSup>', r"{x}^{2}"),
    ("sSub", '<m:sSub><m:e>' + _r("x") + '</m:e><m:sub>' + _r("i")
     + '</m:sub></m:sSub>', r"{x}_{i}"),
    ("sSubSup", '<m:sSubSup><m:e>' + _r("x") + '</m:e><m:sub>' + _r("i")
     + '</m:sub><m:sup>' + _r("2") + '</m:sup></m:sSubSup>',
     r"{x}_{i}^{2}"),
    ("sPre", '<m:sPre><m:sub>' + _r("i") + '</m:sub><m:sup>' + _r("2")
     + '</m:sup><m:e>' + _r("x") + '</m:e></m:sPre>', r"{}_{i}^{2}{x}"),
    ("rad", '<m:rad><m:deg>' + _r("3") + '</m:deg><m:e>' + _r("x")
     + '</m:e></m:rad>', r"\sqrt[3]{x}"),
    ("d", '<m:d><m:e>' + _r("x") + '</m:e><m:e>' + _r("y")
     + '</m:e></m:d>', r"\left(x|y\right)"),
    ("nary", '<m:nary><m:naryPr><m:chr m:val="%s"/></m:naryPr>'
     '<m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:nary>'
     % (SUM, _r("i"), _r("n"), _r("x")), r"\sum_{i}^{n}{x}"),
    ("func", '<m:func><m:fName>' + _r("sin") + '</m:fName><m:e>' + _r("x")
     + '</m:e></m:func>', "sin(x)"),
    ("limLow", '<m:limLow><m:e>' + _r("lim") + '</m:e><m:lim>' + _r("x")
     + '</m:lim></m:limLow>', "{lim}_{x}"),
    ("limUpp", '<m:limUpp><m:e>' + _r("max") + '</m:e><m:lim>' + _r("n")
     + '</m:lim></m:limUpp>', "{max}^{n}"),
    ("acc", '<m:acc><m:e>' + _r("x") + '</m:e></m:acc>', r"\hat{x}"),
    ("bar", '<m:bar><m:e>' + _r("x") + '</m:e></m:bar>', r"\overline{x}"),
    ("groupChr", '<m:groupChr><m:e>' + _r("x") + '</m:e></m:groupChr>',
     r"\underbrace{x}"),
    ("m", '<m:m><m:mr><m:e>' + _r("a") + '</m:e><m:e>' + _r("b")
     + '</m:e></m:mr><m:mr><m:e>' + _r("c") + '</m:e><m:e>' + _r("d")
     + '</m:e></m:mr></m:m>', r"\matrix{a & b \\ c & d}"),
    ("eqArr", '<m:eqArr><m:e>' + _r("a") + '</m:e><m:e>' + _r("b")
     + '</m:e></m:eqArr>', r"\eqarray{a \\ b}"),
    ("box", '<m:box><m:e>' + _r("x") + '</m:e></m:box>', r"\box{x}"),
    ("borderBox", '<m:borderBox><m:e>' + _r("x") + '</m:e></m:borderBox>',
     r"\boxed{x}"),
    ("phant", '<m:phant><m:e>' + _r("x") + '</m:e></m:phant>',
     r"\phantom{x}"),
]


@pytest.mark.parametrize("local, inner, baseline", _HANDLER_CASES)
def test_every_known_handler_appends_unconsumed_math_or_foreign_content_once(
        local, inner, baseline):
    assert len(_HANDLER_CASES) == 19
    variants = (
        _unknown_m("K"),
        _foreign("K"),
    )
    for extension in variants:
        for at_front in (False, True):
            math = _omath(inner)
            node = etree.fromstring(
                ('<root xmlns:m="%s" xmlns:x="%s">%s</root>'
                 % (M_NS, EXT_NS, extension)).encode("utf-8"))[0]
            handler_node = math[0]  # extension is a sibling *inside* the
            # known structure, before or after its standard fields.
            if at_front:
                handler_node.insert(0, node)
            else:
                handler_node.append(node)
            got = MT.omml_content(math)
            assert got == baseline + "K", (local, at_front, extension)
            assert got.count("K") == 1
            assert MT.linearize_omml(math) == _in(baseline + "K")


def test_duplicate_known_field_is_not_double_consumed_but_its_text_is_kept():
    inner = ('<m:f><m:num>' + _r("a") + '</m:num><m:num>' + _r("DUP")
             + '</m:num><m:den>' + _r("b") + '</m:den></m:f>')
    got = MT.omml_content(_omath(inner))
    assert got == r"\frac{a}{b}DUP"
    assert got.count("DUP") == 1


def test_properties_and_attribute_values_are_never_content():
    inner = (
        '<m:f><m:fPr><m:type m:val="LEAK_VALUE"/>'
        '<m:unknownPr>' + _r("LEAK_NESTED_PROPERTY") + '</m:unknownPr></m:fPr>'
        '<m:num>' + _r("a") + '</m:num><m:den>' + _r("b") + '</m:den>'
        '<m:directPr>' + _r("LEAK_DIRECT_PROPERTY") + '</m:directPr>'
        '<m:other><m:attrs m:val="ATTR_IS_NOT_TEXT"/>'
        + _r("K") + '</m:other></m:f>')
    got = MT.omml_content(_omath(inner))
    assert got == r"\frac{a}{b}K"
    for leaked in ("LEAK", "ATTR_IS_NOT_TEXT"):
        assert leaked not in got
    run = _omath('<m:r><m:rPr><m:fooPr>' + _r("RUN_PROPERTY_LEAK")
                 + '</m:fooPr></m:rPr><m:t>x</m:t><x:ext xmlns:x="%s">'
                 'DROP<m:t>KEEP?</m:t></x:ext><m:t>y</m:t></m:r>' % EXT_NS)
    assert MT.omml_content(run) == "xKEEP?y"


def test_matrix_row_and_root_extensions_stay_with_their_own_level():
    inner = ('<m:m><m:mr><m:e>' + _r("a") + '</m:e>' + _unknown_m("ROW")
             + '<m:e>' + _r("b") + '</m:e><m:mrPr/>' + _foreign("ROW2")
             + '</m:mr>' + _unknown_m("ROOT") + '</m:m>')
    got = MT.omml_content(_omath(inner))
    assert got == r"\matrix{a & bROWROW2}ROOT"
    assert got.count("ROW") == 2  # ROW and ROW2, each exactly once
    assert got.count("ROOT") == 1


def test_display_paragraph_extension_text_is_not_lost():
    xml = ('<m:oMathPara xmlns:m="%s" xmlns:w="%s"><m:oMathParaPr/>'
           '<m:oMath>%s</m:oMath>%s</m:oMathPara>'
           % (M_NS, W_NS, _r("x"), _unknown_m("TAIL")))
    display = etree.fromstring(xml.encode("utf-8"))
    assert MT.omml_content(display) == "xTAIL"
    assert MT.linearize_omml(display) == DISPLAY_OPEN + "xTAIL" + DISPLAY_CLOSE


def test_malformed_known_handler_keeps_stray_math_text_after_skeleton():
    inner = '<m:f>' + _r("stray") + '</m:f>'
    got = MT.omml_content(_omath(inner))
    assert got == r"\frac{}{}stray"


# ----------------------------------------------- P2-2 AlternateContent paths
def _alt(choices, fallback=None):
    parts = ['<mc:AlternateContent>']
    for requires, inner in choices:
        parts.append('<mc:Choice Requires="%s">%s</mc:Choice>'
                     % (requires, inner))
    if fallback is not None:
        parts.append('<mc:Fallback>' + fallback + '</mc:Fallback>')
    parts.append('</mc:AlternateContent>')
    return "".join(parts)


def _math(text):
    return '<m:oMath>' + _r(text) + '</m:oMath>'


def _legacy(progid="Equation.3"):
    return ('<w:r><w:object><o:OLEObject ProgID="%s"/></w:object></w:r>'
            % progid)


def test_audit_alt_second_choice_math_wins_after_blank_first_choice():
    alt = _alt([
        ("w99", '<w:r><w:t xml:space="preserve"> </w:t></w:r>'),
        ("w14", _math("C2")),
    ], '<w:r><w:t>FB</w:t></w:r>')
    got = MT.render_paragraph_text(
        _wp('<w:r><w:t>H</w:t></w:r>' + alt), "FALLBACK")
    assert got == "H" + _in("C2")
    for excluded in ("FALLBACK", "FB"):
        assert excluded not in got


@pytest.mark.parametrize("choices, expected", [
    # The first visible Choice wins even when it is prose and later branches
    # contain native math: selection is not "prefer a formula at any cost".
    ([("w99", '<w:r><w:t>PLAIN</w:t></w:r>'), ("w14", _math("C2"))],
     "HPLAIN"),
    # Whitespace/control-only choices are blank, including tabs and breaks.
    ([("w98", ''), ("w97", '<w:r><w:tab/><w:br/></w:r>'),
      ("w14", _math("C3"))], "H" + _in("C3")),
], ids=["first-visible-plain-prose", "third-choice-after-controls-only"])
def test_first_visible_choice_in_authors_order_is_selected(choices, expected):
    alt = _alt(choices, _math("FB"))
    got = MT.render_paragraph_text(
        _wp('<w:r><w:t>H</w:t></w:r>' + alt), "FALLBACK")
    assert got == expected
    assert "FALLBACK" not in got
    assert "FB" not in got


@pytest.mark.parametrize("hidden_choice", [
    '<w:del w:id="1"><w:r><w:t>hidden</w:t></w:r></w:del>',
    '<w:del w:id="1">' + _math("DELETED_MATH") + '</w:del>',
    '<w:moveFrom w:id="2"><w:r><w:t>moved away</w:t></w:r></w:moveFrom>',
    ('<w:drawing><x:outer><w:txbxContent><w:p><w:r><w:t>BOXONLY</w:t>'
     '</w:r>' + _math("BOX_MATH") + '</w:p></w:txbxContent></x:outer>'
     '</w:drawing>'),
    ('<w:pict><x:outer><w:txbxContent><w:p><w:r><w:t>PICT_ONLY</w:t>'
     '</w:r>' + _math("PICT_MATH") + '</w:p></w:txbxContent></x:outer>'
     '</w:pict>'),
    ('<w:r><w:drawing><x:outer>' + _math("DRAWN_MATH")
     + '</x:outer></w:drawing></w:r>'),
], ids=["deleted-text", "deleted-math", "moveFrom-text", "drawing-textbox",
        "pict-textbox", "drawing-math"])
def test_hidden_or_nested_drawing_choice_falls_back_to_native_math(hidden_choice):
    alt = _alt([("w14", '<w:r><w:t xml:space="preserve"> </w:t></w:r>'),
                ("w13", hidden_choice)], _math("FB"))
    got = MT.render_paragraph_text(
        _wp('<w:r><w:t>H</w:t></w:r>' + alt), "FALLBACK")
    assert got == "H" + _in("FB")
    for excluded in ("FALLBACK", "hidden", "moved", "BOX", "PICT", "DRAWN"):
        assert excluded not in got


def test_audit_deleted_text_choice_uses_fallback_formula_ole_once():
    alt = _alt([
        ("w14", '<w:del w:id="1"><w:r><w:t>hidden</w:t></w:r></w:del>'),
    ], _legacy("Equation.3"))
    got = MT.render_paragraph_text(
        _wp('<w:r><w:t>H</w:t></w:r>' + alt), "FALLBACK")
    assert got == "H" + PLACEHOLDER
    assert got.count(PLACEHOLDER) == 1
    assert "FALLBACK" not in got


@pytest.mark.parametrize("visible_choice", [
    '<w:r><w:t>PLAIN</w:t></w:r>',
    '<w:ins w:id="1"><w:r><w:t>INS</w:t></w:r></w:ins>',
    '<w:moveTo w:id="2"><w:r><w:t>MOVED_IN</w:t></w:r></w:moveTo>',
], ids=["plain", "insertion", "moveTo"])
def test_visible_plain_choice_is_emitted_not_stale_caller_fallback(visible_choice):
    alt = _alt([("w14", visible_choice),
                ("w13", _math("LATER"))], _math("FB"))
    got = MT.render_paragraph_text(
        _wp('<w:r><w:t>H</w:t></w:r>' + alt), "FALLBACK")
    assert got in ("HPLAIN", "HINS", "HMOVED_IN")
    assert got != "H" + "FALLBACK"
    assert _in("LATER") not in got and _in("FB") not in got


def test_first_normal_choice_math_or_formula_ole_is_consumed_only_once():
    for choice, expected in (
        (_math("C1"), "H" + _in("C1")),
        (_legacy("Equation.3"), "H" + PLACEHOLDER),
    ):
        alt = _alt([("w14", choice)],
                   _math("FB") + _legacy("Equation.DSMT4")
                   + '<w:r><w:t>FB</w:t></w:r>')
        got = MT.render_paragraph_text(
            _wp('<w:r><w:t>H</w:t></w:r>' + alt), "FALLBACK")
        assert got == expected
        assert got.count(PLACEHOLDER) <= 1
        assert "\u27e6FB\u27e7" not in got


@pytest.mark.parametrize("blank_choice", [
    "",
    '<w:r><w:t xml:space="preserve"> \t\n</w:t></w:r>',
    '<w:r><w:t> </w:t><w:tab/><w:br/><w:cr/></w:r>',
], ids=["empty", "whitespace", "controls"])
def test_blank_choice_falls_back_to_native_math(blank_choice):
    alt = _alt([("w14", blank_choice)], _math("FB"))
    got = MT.render_paragraph_text(
        _wp('<w:r><w:t>H</w:t></w:r>' + alt), "FALLBACK")
    assert got == "H" + _in("FB")


def test_selected_plain_fallback_is_emitted_when_paragraph_has_other_math():
    alt = _alt([
        ("w99", ""),
        ("w14", '<w:r><w:t xml:space="preserve"> </w:t></w:r>'),
    ], '<w:r><w:t>FB-PLAIN</w:t></w:r>')
    got = MT.render_paragraph_text(_wp(_math("Z") + alt), "FALLBACK")
    assert got == _in("Z") + "FB-PLAIN"


def test_all_blank_branches_with_other_math_keep_old_empty_placeholder_shape():
    alt = _alt([("w99", "")], '<w:r><w:t>   </w:t></w:r>')
    got = MT.render_paragraph_text(_wp(_math("Z") + alt), "FALLBACK")
    assert got == _in("Z")


@pytest.mark.parametrize("shape, expected", [
    ("outer-choice", "H" + _in("NEST")),
    ("outer-fallback", "H" + _in("INNER_FB")),
], ids=["nested-inside-choice", "nested-inside-fallback"])
def test_nested_alternate_content_uses_same_visibility_walk_and_terminates(
        shape, expected):
    hidden_inner = '<w:del w:id="3"><w:r><w:t>inner-hidden</w:t></w:r></w:del>'
    if shape == "outer-choice":
        inner_alt = _alt([("w97", hidden_inner), ("w14", _math("NEST"))],
                         _math("INNER_FB"))
        outer = _alt([("w14", inner_alt)], _math("OUTER_FB"))
    else:
        # Its only Choice is invisible, so the nested walk must select this
        # inner AlternateContent's Fallback inside the outer Fallback.
        inner_alt = _alt([("w97", hidden_inner)], _math("INNER_FB"))
        outer = _alt([
            ("w14", '<w:drawing><x:outer><w:txbxContent><w:p><w:r>'
                    '<w:t>OUTER_BOX</w:t></w:r></w:p></w:txbxContent>'
                    '</x:outer></w:drawing>'),
        ], inner_alt)
    got = MT.render_paragraph_text(
        _wp('<w:r><w:t>H</w:t></w:r>' + outer), "FALLBACK")
    assert got == expected
    assert "FALLBACK" not in got
    assert "OUTER_FB" not in got and "outer-hidden" not in got


# ------------------------------------------------------ P2-3 comments edges
XMLDECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def _doc_xml(inner):
    return (XMLDECL + '<w:comments xmlns:w="%s">%s</w:comments>'
            % (W_NS, inner)).encode("utf-8")


REAL_COMMENT_CHILD = ('<w:comment w:id="0" w:author="Reviewer">'
                      '<w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment>')

_COMMENT_PART_MATRIX = [
    ("genuine-direct-comment", _doc_xml(REAL_COMMENT_CHILD), True),
    ("arbitrary-prefix", (XMLDECL + '<w0:comments xmlns:w0="%s">'
                          '<w0:comment w0:id="0"><w0:p/></w0:comment>'
                          '</w0:comments>' % W_NS).encode("utf-8"), True),
    ("genuine-anchors-plus-comment", _doc_xml(
        '<w:commentRangeStart w:id="7"/>' + REAL_COMMENT_CHILD
        + '<w:commentRangeEnd w:id="7"/>'), True),
    ("empty-root", _doc_xml(""), False),
    ("anchors-only-after-delete", _doc_xml(
        '<w:commentRangeStart w:id="0"/><w:commentRangeEnd w:id="0"/>'
        '<w:r><w:commentReference w:id="0"/></w:r>'), False),
    ("comment-as-document-root", (XMLDECL + '<w:comment xmlns:w="%s" '
                                  'w:id="0"/>' % W_NS).encode("utf-8"), False),
    ("foreign-root-wrapper", (XMLDECL + '<w:foo xmlns:w="%s">'
                              '<w:comment w:id="0"/></w:foo>' % W_NS)
     .encode("utf-8"), False),
    ("foreign-vocabulary-root", (XMLDECL + '<x:comments xmlns:x="urn:x">'
                                 '<x:comment x:id="0"/></x:comments>')
     .encode("utf-8"), False),
    ("nested-comment-under-child", _doc_xml(
        '<w:foo>' + REAL_COMMENT_CHILD + '</w:foo>'), False),
    ("foreign-comment-child", _doc_xml(
        '<x:comment xmlns:x="urn:x" x:id="0"/>'), False),
    ("wrong-case-local", _doc_xml(
        '<w:Comment w:id="0"/>'), False),
    ("only-xml-comment-markup", _doc_xml(
        '<!-- <w:comment w:id="0"/> -->'), False),
    ("doctype-in-xml-comment-is-conservative-false", _doc_xml(
        '<!-- <!DOCTYPE x> -->' + REAL_COMMENT_CHILD), False),
    ("escaped-doctype-in-comment-text-is-true", _doc_xml(
        '<w:comment w:id="0"><w:p><w:r><w:t>&lt;!DOCTYPE html&gt;</w:t>'
        '</w:r></w:p></w:comment>'), True),
]


@pytest.mark.parametrize("part, expected", [
    (data, expected) for _, data, expected in _COMMENT_PART_MATRIX
], ids=[name for name, _, _ in _COMMENT_PART_MATRIX])
def test_comments_part_requires_genuine_root_and_direct_comment(part, expected):
    assert R._comments_part_has_comment(part) is expected


def test_utf16_comments_story_is_parsed_safely_and_found():
    text = (XMLDECL.replace('encoding="UTF-8"', 'encoding="UTF-16"')
            + '<w:comments xmlns:w="%s">%s</w:comments>'
            % (W_NS, REAL_COMMENT_CHILD))
    assert R._comments_part_has_comment(text.encode("utf-16")) is True


@pytest.mark.parametrize("name, expected", [
    ("word/comments.xml", True),
    ("word/COMMENTS.XML", True),
    ("word/comments0.xml", True),
    ("word/comments007.xml", True),
    ("word\\comments3.xml", True),
    ("word/comments\u0662.xml", False),
    ("word/comments\uff11\uff12.xml", False),
    ("word/comments\u00b2.xml", False),
    ("word/comments\u2460.xml", False),
    ("word/comments2x.xml", False),
    ("word/comments-1.xml", False),
    ("word/comments.xml.bak", False),
    ("word/comments.xml/evil.xml", False),
    ("word/commentsExtended.xml", False),
    ("word/commentsIds.xml", False),
    ("word/foo/comments.xml", False),
    ("other/comments.xml", False),
], ids=["plain", "upper", "zero", "ascii-padding", "backslash",
        "arabic-indic", "fullwidth", "superscript", "circled",
        "mixed-suffix", "hyphen", "backup", "slash-suffix", "extended",
        "ids", "nested-path", "wrong-directory"])
def test_comments_story_name_uses_only_ascii_number_suffix(name, expected):
    assert R._is_comments_story(name) is expected


def _base_doc(tmp_path):
    doc = Document()
    doc.add_paragraph("Synthetic comments follow-up fixture.")
    base = tmp_path / "base.docx"
    doc.save(str(base))
    return base


def _rewrite_zip(src, dst, updates):
    with zipfile.ZipFile(src) as zin:
        contents = {name: zin.read(name) for name in zin.namelist()}
    contents.update(updates)
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in contents.items():
            zout.writestr(name, data)
    return dst


def _revision_result(comments=False):
    result = {"insertions": False, "deletions": False,
              "format_changes": False, "comments": comments}
    result["has_tracked_changes"] = False
    return result


@pytest.mark.parametrize("story_name, expected", [
    ("word/comments.xml", True),
    ("word/comments12.xml", True),
    ("word/COMMENTS.XML", True),
    ("word/comments\u0662.xml", False),
    ("word/comments\uff12.xml", False),
    ("word/comments\u00b2.xml", False),
], ids=["xml", "ascii-number", "upper", "arabic-indic", "fullwidth",
        "superscript"])
def test_detect_revisions_zip_story_name_matrix(tmp_path, story_name, expected):
    base = _base_doc(tmp_path)
    part = _doc_xml(REAL_COMMENT_CHILD)
    dst = _rewrite_zip(base, tmp_path / "story-case.docx",
                       {story_name: part})
    assert R.detect_revisions(dst) == _revision_result(comments=expected)


@pytest.mark.parametrize("bad_part", [
    (XMLDECL + '<w:comment xmlns:w="%s" w:id="0"/>' % W_NS).encode("utf-8"),
    (XMLDECL + '<w:foo xmlns:w="%s">%s</w:foo>'
     % (W_NS, REAL_COMMENT_CHILD)).encode("utf-8"),
    _doc_xml('<w:foo>' + REAL_COMMENT_CHILD + '</w:foo>'),
], ids=["comment-root", "wrapper-root", "nested-under-genuine-root"])
def test_detect_revisions_rejects_malformed_comments_packages(tmp_path, bad_part):
    base = _base_doc(tmp_path)
    dst = _rewrite_zip(base, tmp_path / "bad-comments.docx",
                       {"word/comments.xml": bad_part})
    assert R.detect_revisions(dst) == _revision_result(comments=False)
