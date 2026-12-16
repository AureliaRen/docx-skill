# -*- coding: utf-8 -*-
"""P51: pure OMML linearization contracts and legacy equation ProgID scope.

These tests are synthetic and offline.  They pin a readable, deterministic
linear notation and conservative fallback behavior, not OMML round-tripping.
"""
from __future__ import annotations

import sys
from pathlib import Path
from xml.sax.saxutils import escape

import pytest
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_math_text as MT  # noqa: E402

M_NS = MT.M_NS
W_NS = MT.W_NS
O_NS = MT.O_NS
INLINE_OPEN = "\u27e6"
INLINE_CLOSE = "\u27e7"
DISPLAY_OPEN = "\u27e6\u27e6"
DISPLAY_CLOSE = "\u27e7\u27e7"
SUM = "\u2211"
PROD = "\u220f"
INT = "\u222b"

MC_NS = MT.MC_NS
W = "{%s}" % W_NS
M = "{%s}" % M_NS
MC = "{%s}" % MC_NS


def _r(text):
    """One ordinary OMML run."""
    return '<m:r><m:t xml:space="preserve">%s</m:t></m:r>' % escape(str(text))


def _styled_r(text):
    """An upright run as Word emits for function names/prose in math."""
    return ('<m:r><m:rPr><m:sty m:val="p"/></m:rPr><w:rPr/>'
            '<m:t xml:space="preserve">%s</m:t></m:r>' % escape(str(text)))


def _omath(inner):
    xml = '<m:oMath xmlns:m="%s" xmlns:w="%s">%s</m:oMath>' % (
        M_NS, W_NS, inner)
    return etree.fromstring(xml.encode("utf-8"))


def _omathpara(maths):
    body = "".join("<m:oMath>%s</m:oMath>" % inner for inner in maths)
    xml = '<m:oMathPara xmlns:m="%s" xmlns:w="%s">%s</m:oMathPara>' % (
        M_NS, W_NS, body)
    return etree.fromstring(xml.encode("utf-8"))


def _frac(num, den, ftype="bar"):
    return ('<m:f><m:fPr><m:type m:val="%s"/></m:fPr>'
            '<m:num>%s</m:num><m:den>%s</m:den></m:f>' % (ftype, num, den))


def _rad(body, degree=None, hide=None):
    pr = ""
    if hide is not None:
        pr = '<m:radPr><m:degHide m:val="%s"/></m:radPr>' % hide
    degree = "" if degree is None else "<m:deg>%s</m:deg>" % degree
    return "<m:rad>%s%s<m:e>%s</m:e></m:rad>" % (pr, degree, body)


# ----------------------------------------------------------- boundaries/shapes
def test_inline_and_display_boundary_markers_are_distinct():
    inline = _omath(_r("a+b"))
    assert MT.linearize_omml(inline) == INLINE_OPEN + "a+b" + INLINE_CLOSE
    assert MT.omml_content(inline) == "a+b"

    display = _omathpara([_frac(_r("a+b"), _r("2"))])
    body = r"\frac{a+b}{2}"
    assert MT.linearize_omml(display) == DISPLAY_OPEN + body + DISPLAY_CLOSE
    assert MT.omml_content(display) == body
    assert MT.linearize_omml(display) != MT.linearize_omml(inline)


def test_display_paragraph_with_two_math_objects_uses_explicit_row_separator():
    display = _omathpara([_r("x=1"), _r("y=2")])
    assert MT.linearize_omml(display) == (
        DISPLAY_OPEN + r"x=1 \\ y=2" + DISPLAY_CLOSE)


def test_none_and_empty_nodes_do_not_raise():
    assert MT.linearize_omml(None) == ""
    assert MT.omml_content(None) == ""
    assert MT.omml_content(_omath("")) == ""
    assert MT.linearize_omml(_omath("")) == INLINE_OPEN + INLINE_CLOSE


# ------------------------------------------------------------- core constructs
@pytest.mark.parametrize("inner, expected", [
    # Fractions always expose both operands, including linear/bar variants.
    (_frac(_r("a+b"), _r("2")), r"\frac{a+b}{2}"),
    (_frac(_r("a+b"), _r("c+d"), "lin"), r"\frac{a+b}{c+d}"),
    (_frac(_frac(_r("1"), _r("2")), _r("3")), r"\frac{\frac{1}{2}}{3}"),
    # Superscripts, subscripts, combined scripts and pre-scripts group bases.
    ("<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>" % (_r("x"), _r("2")),
     r"{x}^{2}"),
    ("<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>" % (_r("AB"), _r("n+1")),
     r"{AB}^{n+1}"),
    ("<m:sSub><m:e>%s</m:e><m:sub>%s</m:sub></m:sSub>" % (_r("x"), _r("i")),
     r"{x}_{i}"),
    ("<m:sSubSup><m:e>%s</m:e><m:sub>%s</m:sub><m:sup>%s</m:sup></m:sSubSup>"
     % (_r("x"), _r("i"), _r("2")), r"{x}_{i}^{2}"),
    ("<m:sPre><m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:sPre>"
     % (_r("i"), _r("2"), _r("x")), r"{}_{i}^{2}{x}"),
    # Grouping a fraction in a script keeps the base distinguishable.
    ("<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>"
     % (_frac(_r("1"), _r("2")), _r("2")), r"{\frac{1}{2}}^{2}"),
    # Radicals: hidden/empty degree means square root; visible degree is indexed.
    (_rad(_r("x+1"), _r(""), "on"), r"\sqrt{x+1}"),
    (_rad(_r("x"), _r("3"), "off"), r"\sqrt[3]{x}"),
    (_rad(_r("y")), r"\sqrt{y}"),
    (_rad(_r("x+1"), _r("   "), None), r"\sqrt{x+1}"),
    # Delimiters: defaults, explicit separators, braces and null delimiters.
    ("<m:d><m:e>%s</m:e><m:e>%s</m:e></m:d>" % (_r("x"), _r("a+b")),
     r"\left(x|a+b\right)"),
    ("<m:d><m:dPr><m:begChr m:val=\"[\"/><m:endChr m:val=\"]\"/>"
     "<m:sepChr m:val=\",\"/></m:dPr><m:e>%s</m:e><m:e>%s</m:e></m:d>"
     % (_r("x"), _r("y")), r"\left[x,y\right]"),
    ("<m:d><m:dPr><m:begChr m:val=\"\"/><m:endChr m:val=\"\"/>"
     "<m:sepChr m:val=\"\"/></m:dPr><m:e>%s</m:e></m:d>"
     % _r("x+1"), r"\left.x+1\right."),
    ("<m:d><m:dPr><m:begChr m:val=\"{\"/><m:endChr m:val=\"}\"/></m:dPr>"
     "<m:e>%s</m:e></m:d>" % _r("x"), r"\left\{x\right\}"),
    # Big operators carry lower/upper bounds and an explicitly grouped operand.
    ("<m:nary><m:naryPr><m:chr m:val=\"%s\"/><m:limLoc m:val=\"undOvr\"/>"
     "<m:subHide m:val=\"0\"/><m:supHide m:val=\"0\"/></m:naryPr>"
     "<m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:nary>"
     % (SUM, _r("i=1"), _r("n"), _r("i")), r"\sum_{i=1}^{n}{i}"),
    ("<m:nary><m:naryPr><m:chr m:val=\"%s\"/><m:limLoc m:val=\"undOvr\"/>"
     "</m:naryPr><m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:nary>"
     % (PROD, _r("k=1"), _r("n"), _r("k")), r"\prod_{k=1}^{n}{k}"),
    ("<m:nary><m:naryPr><m:chr m:val=\"%s\"/><m:limLoc m:val=\"subSup\"/>"
     "<m:subHide m:val=\"0\"/><m:supHide m:val=\"0\"/></m:naryPr>"
     "<m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:nary>"
     % (INT, _r("0"), _r("1"), _r("f(x)dx")), r"\int_{0}^{1}{f(x)dx}"),
    ("<m:nary><m:naryPr><m:chr m:val=\"%s\"/><m:subHide m:val=\"1\"/>"
     "<m:supHide m:val=\"on\"/></m:naryPr><m:sub>%s</m:sub>"
     "<m:sup>%s</m:sup><m:e>%s</m:e></m:nary>"
     % (INT, _r("0"), _r("9"), _r("g(x)dx")), r"\int{g(x)dx}"),
    # No m:chr means the OMML default integral; blank limits are omitted.
    ("<m:nary><m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:nary>"
     % (_r(""), _r(""), _r("dx")), r"\int{dx}"),
    # Function names take an explicit argument group.
    ("<m:func><m:funcPr><m:ctrlPr/></m:funcPr><m:fName>%s</m:fName>"
     "<m:e>%s</m:e></m:func>" % (_styled_r("sin"), _r("x+1")), "sin(x+1)"),
    ("<m:func><m:fName>%s</m:fName><m:e>%s</m:e></m:func>"
     % (_r("log"), _frac(_r("x"), _r("2"))), r"log(\frac{x}{2})"),
    # Limits sit in script positions of an upright operator name.
    ("<m:limLow><m:limLowPr/><m:e>%s</m:e><m:lim>%s</m:lim></m:limLow>"
     % (_styled_r("lim"), _r("x\u21920")), "{lim}_{x\u21920}"),
    ("<m:limUpp><m:limUppPr/><m:e>%s</m:e><m:lim>%s</m:lim></m:limUpp>"
     % (_styled_r("max"), _r("n")), "{max}^{n}"),
    # Accents: default hat, real dot/double-dot/vector chars and unknown char.
    ("<m:acc><m:e>%s</m:e></m:acc>" % _r("x"), r"\hat{x}"),
    ("<m:acc><m:accPr><m:chr m:val=\"\u0307\"/></m:accPr><m:e>%s</m:e></m:acc>"
     % _r("x"), r"\dot{x}"),
    ("<m:acc><m:accPr><m:chr m:val=\"\u0308\"/></m:accPr><m:e>%s</m:e></m:acc>"
     % _r("x"), r"\ddot{x}"),
    ("<m:acc><m:accPr><m:chr m:val=\"\u20d7\"/></m:accPr><m:e>%s</m:e></m:acc>"
     % _r("v"), r"\vec{v}"),
    ("<m:acc><m:accPr><m:chr m:val=\"\u0303\"/></m:accPr><m:e>%s</m:e></m:acc>"
     % _r("x"), r"\tilde{x}"),
    ("<m:acc><m:accPr><m:chr m:val=\"\u25e6\"/></m:accPr><m:e>%s</m:e></m:acc>"
     % _r("x"), "\\acc{" + "\u25e6" + "}{x}"),
    # Bars and group characters preserve their attachment.
    ("<m:bar><m:barPr><m:pos m:val=\"top\"/></m:barPr><m:e>%s</m:e></m:bar>"
     % _r("AB"), r"\overline{AB}"),
    ("<m:bar><m:barPr><m:pos m:val=\"bot\"/></m:barPr><m:e>%s</m:e></m:bar>"
     % _r("AB"), r"\underline{AB}"),
    ("<m:groupChr><m:groupChrPr><m:chr m:val=\"\u23de\"/>"
     "<m:pos m:val=\"top\"/></m:groupChrPr><m:e>%s</m:e></m:groupChr>"
     % _r("a+b"), r"\overbrace{a+b}"),
    ("<m:groupChr><m:groupChrPr><m:chr m:val=\"\u23df\"/>"
     "<m:pos m:val=\"bot\"/></m:groupChrPr><m:e>%s</m:e></m:groupChr>"
     % _r("a+b"), r"\underbrace{a+b}"),
    ("<m:groupChr><m:e>%s</m:e></m:groupChr>" % _r("a+b"),
     r"\underbrace{a+b}"),
    # Transparent boxes, frame boxes and layout-only phantom text.
    ("<m:box><m:e>%s</m:e></m:box>" % _r("x"), r"\box{x}"),
    ("<m:borderBox><m:e>%s</m:e></m:borderBox>" % _r("x+1"), r"\boxed{x+1}"),
    ("<m:phant><m:e>%s</m:e></m:phant>" % _r("h"), r"\phantom{h}"),
])
def test_representative_structures_render_deterministically(inner, expected):
    rendered = MT.linearize_omml(_omath(inner))
    assert rendered == INLINE_OPEN + expected + INLINE_CLOSE
    # Pure content API agrees and repeated calls have no hidden mutable state.
    assert MT.omml_content(_omath(inner)) == expected
    assert MT.linearize_omml(_omath(inner)) == rendered


def test_matrix_rows_and_columns_keep_their_boundaries():
    inner = (
        "<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val=\"2\"/>"
        "<m:mcJc m:val=\"center\"/></m:mcPr></m:mc></m:mcs></m:mPr>"
        "<m:mr><m:e>%s</m:e><m:e>%s</m:e></m:mr>"
        "<m:mr><m:e>%s</m:e><m:e>%s</m:e></m:mr></m:m>"
        % (_r("a"), _frac(_r("1"), _r("2")), _r("c"), _r("d")))
    assert MT.omml_content(_omath(inner)) == (
        r"\matrix{a & \frac{1}{2} \\ c & d}")


def test_equation_array_rows_stay_separate():
    inner = ("<m:eqArr><m:eqArrPr/>"
             "<m:e>%s</m:e><m:e>%s</m:e></m:eqArr>"
             % (_r("x=1"), _frac(_r("y"), _r("2"))))
    assert MT.omml_content(_omath(inner)) == (
        r"\eqarray{x=1 \\ \frac{y}{2}}")


# ------------------------------------------------------------ fallback / text
def test_unknown_nodes_recursively_keep_all_math_text_and_skip_properties():
    inner = (
        "<m:mystery><m:mysteryPr>%s</m:mysteryPr>%s"
        "<m:extension><m:deep>%s</m:deep></m:extension></m:mystery>"
        % (_r("PROPERTY-MUST-NOT-LEAK"), _r("a+b"), _frac(_r("1"), _r("2"))))
    assert MT.linearize_omml(_omath(inner)) == (
        INLINE_OPEN + r"a+b\frac{1}{2}" + INLINE_CLOSE)


def test_unknown_namespace_children_do_not_crash_or_drop_following_t():
    inner = ('<m:r><m:t>u</m:t></m:r><m:unknown><w:foo>ignored</w:foo>'
             '</m:unknown><m:r><m:t>v</m:t></m:r>')
    assert MT.omml_content(_omath(inner)) == "uv"


def test_run_keeps_multiple_text_pieces_and_xml_entities_verbatim():
    inner = ('<m:r><m:rPr><m:sty m:val="p"/></m:rPr>'
             '<w:rPr><w:b/></w:rPr><m:t>a &lt; b</m:t><m:t> = c</m:t></m:r>')
    assert MT.omml_content(_omath(inner)) == "a < b = c"


@pytest.mark.parametrize("inner, expected", [
    ("<m:f/>", r"\frac{}{}"),
    ("<m:sSup/>", r"{}^{}"),
    ("<m:rad/>", r"\sqrt{}"),
    ("<m:unknown/>", ""),
])
def test_malformed_or_empty_structural_nodes_have_stable_safe_output(inner, expected):
    assert MT.omml_content(_omath(inner)) == expected


# --------------------------------------------------------- legacy ProgID scope
@pytest.mark.parametrize("progid, expected", [
    ("Equation.3", True),
    ("Equation.DSMT4", True),
    ("equation.dsmt4", True),
    ("Equation.3.0", True),
    ("Equation", True),
    ("DSMT4", True),
    ("dsmt4.document", True),
    ("MathType", True),
    ("MathType.1", True),
    ("MathType.Document.7", True),
    ("DesignScience.MathType.6", True),
    ("  MathType.1  ", True),
    ("Package", False),
    ("Excel.Sheet.12", False),
    ("Word.Document.12", False),
    ("Visio.Drawing.11", False),
    ("AcroExch.Document.DC", False),
    ("Forms.HTML:TextBox.1", False),
    ("MyMathTypePhoto.Viewer", False),
    ("NotEquation.3", False),
    ("Equationish", False),
    ("", False),
    ("   ", False),
    (None, False),
    (123, False),
])
def test_only_formula_editor_progid_families_are_legacy_equations(progid, expected):
    assert MT.is_legacy_equation_progid(progid) is expected


def _wp(inner):
    return etree.fromstring(('<w:p xmlns:w="%s" xmlns:m="%s" xmlns:o="%s" '
                             'xmlns:mc="%s">%s</w:p>'
                             % (W_NS, M_NS, O_NS, MC_NS, inner)).encode("utf-8"))


def test_plain_paragraph_returns_callers_fallback_without_rewriting():
    p = _wp("<w:r><w:t>Plain text</w:t></w:r>")
    assert MT.render_paragraph_text(p, "CALLER-FALLBACK") == "CALLER-FALLBACK"


def test_ordinary_embedded_object_does_not_trigger_marker_or_walker():
    p = _wp('<w:r><w:t>abc</w:t></w:r><w:r><w:object>'
            '<o:OLEObject ProgID="Package" Type="Embed"/></w:object></w:r>')
    assert MT.render_paragraph_text(p, "unchanged-fallback") == "unchanged-fallback"
    assert MT.LEGACY_EQUATION_PLACEHOLDER not in MT.render_paragraph_text(p, "")
