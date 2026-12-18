# -*- coding: utf-8 -*-
"""Explicit-stack math operations match the ordinary recursive path."""
from __future__ import annotations

import sys
from pathlib import Path

from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_math_text as MT  # noqa: E402

NS_DECL = (
    'xmlns:m="%s" xmlns:w="%s" xmlns:mc="%s" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/'
    'wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/'
    'wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"'
    % (MT.M_NS, MT.W_NS, MT.MC_NS))


def _mr(text):
    return "<m:r><m:t>" + text + "</m:t></m:r>"


def _e(inner):
    return "<m:e>" + inner + "</m:e>"


def _all_handler_math():
    items = [
        "<m:f><m:num>" + _mr("A") + "</m:num><m:den>" + _mr("B")
        + "</m:den><m:foo>" + _mr("TAIL") + "</m:foo></m:f>",
        "<m:sSup>" + _e(_mr("x")) + "<m:sup>" + _mr("2") + "</m:sup></m:sSup>",
        "<m:sSub>" + _e(_mr("x")) + "<m:sub>" + _mr("i") + "</m:sub></m:sSub>",
        "<m:sSubSup>" + _e(_mr("x")) + "<m:sub>" + _mr("i") + "</m:sub>"
        "<m:sup>" + _mr("n") + "</m:sup></m:sSubSup>",
        "<m:sPre><m:sub>" + _mr("p") + "</m:sub><m:sup>" + _mr("q")
        + "</m:sup>" + _e(_mr("X")) + "</m:sPre>",
        "<m:rad><m:radPr><m:degHide m:val=\"0\"/></m:radPr><m:deg>"
        + _mr("n") + "</m:deg>" + _e(_mr("x")) + "</m:rad>",
        "<m:rad>" + _e(_mr("plain")) + "</m:rad>",
        "<m:d><m:dPr><m:begChr m:val=\"[\"/><m:endChr m:val=\"]\"/>"
        "<m:sepChr m:val=\",\"/></m:dPr>" + _e(_mr("u")) + _e(_mr("v"))
        + "</m:d>",
        "<m:d>" + _e(_mr("default")) + "</m:d>",
        "<m:nary><m:naryPr><m:chr m:val=\"∑\"/></m:naryPr><m:sub>"
        + _mr("lo") + "</m:sub><m:sup>" + _mr("hi") + "</m:sup>"
        + _e(_mr("term")) + "</m:nary>",
        "<m:nary><m:naryPr><m:chr m:val=\"∏\"/><m:subHide m:val=\"1\"/>"
        "<m:supHide m:val=\"1\"/></m:naryPr><m:sub>" + _mr("hiddenlo")
        + "</m:sub><m:sup>" + _mr("hiddenhi") + "</m:sup>"
        + _e(_mr("untagged")) + "</m:nary>",
        "<m:func><m:fName>" + _mr("sin") + "</m:fName>" + _e(_mr("arg"))
        + "</m:func>",
        "<m:limLow>" + _e(_mr("base")) + "<m:lim>" + _mr("low")
        + "</m:lim></m:limLow>",
        "<m:limUpp>" + _e(_mr("base")) + "<m:lim>" + _mr("high")
        + "</m:lim></m:limUpp>",
        "<m:acc><m:accPr><m:chr m:val=\"\u0302\"/></m:accPr>" + _e(_mr("hat"))
        + "</m:acc>",
        "<m:acc><m:accPr><m:chr m:val=\"~\"/></m:accPr>" + _e(_mr("custom"))
        + "</m:acc>",
        "<m:bar><m:barPr><m:pos m:val=\"bot\"/></m:barPr>" + _e(_mr("under"))
        + "</m:bar>",
        "<m:bar>" + _e(_mr("over")) + "</m:bar>",
        "<m:groupChr><m:groupChrPr><m:chr m:val=\"\u23df\"/>"
        "<m:pos m:val=\"bot\"/></m:groupChrPr>" + _e(_mr("brace"))
        + "</m:groupChr>",
        "<m:groupChr><m:groupChrPr><m:chr m:val=\"\u23de\"/>"
        "</m:groupChrPr>" + _e(_mr("overbrace")) + "</m:groupChr>",
        "<m:groupChr><m:groupChrPr><m:chr m:val=\"~\"/>"
        "<m:pos m:val=\"top\"/></m:groupChrPr>" + _e(_mr("custom"))
        + "</m:groupChr>",
        "<m:m><m:mr>" + _e(_mr("a")) + _e(_mr("b")) + "<m:foo>"
        + _mr("ROWX") + "</m:foo></m:mr><m:mr>" + _e(_mr("c")) + _e(_mr("d"))
        + "</m:mr></m:m>",
        "<m:eqArr>" + _e(_mr("r1")) + _e(_mr("r2")) + "</m:eqArr>",
        "<m:box>" + _e(_mr("inside")) + "</m:box>",
        "<m:borderBox>" + _e(_mr("framed")) + "</m:borderBox>",
        "<m:phant>" + _e(_mr("hidden-shape")) + "</m:phant>",
        _mr("plain"),
    ]
    return "".join(items)


def _expected_structure_locals():
    return {"f", "sSup", "sSub", "sSubSup", "sPre", "rad", "d", "nary",
            "func", "limLow", "limUpp", "acc", "bar", "groupChr", "m",
            "eqArr", "box", "borderBox", "phant"}


def test_explicit_math_driver_matches_normal_path_for_all_structure_kinds():
    math_xml = ('<m:oMath %s>%s</m:oMath>' % (NS_DECL, _all_handler_math()))
    root = etree.fromstring(math_xml.encode("utf-8"))
    present = {c.tag.rsplit("}", 1)[1] for c in root
               if c.tag.startswith("{%s}" % MT.M_NS)}
    assert _expected_structure_locals() <= present

    normal = MT.omml_content(root)
    with MT._math_render_scope():
        iterative = MT._drive_math(("node", root))
    assert iterative == normal
    for snippet in (r"\frac{A}{B}", "TAIL", r"\sqrt[n]{x}", r"\sqrt{plain}",
                    r"\left[u,v\right]", "_{lo}^{hi}{term}",
                    r"\left(default\right)", r"\hat{hat}",
                    r"\acc{~}{custom}", r"\overline{over}",
                    r"\underline{under}", r"\overbrace{overbrace}",
                    r"\matrix{a & bROWX \\ c & d}", r"\eqarray{r1 \\ r2}",
                    r"\box{inside}", r"\boxed{framed}",
                    r"\phantom{hidden-shape}", "plain"):
        assert snippet in normal
    assert MT._MATH_RENDER_CTX.get() is None


def test_explicit_display_driver_matches_normal_including_extension_tail():
    para = etree.fromstring(
        ('<m:oMathPara %s><m:oMath>%s</m:oMath><m:oMath>%s</m:oMath>'
         '<m:foo>%s</m:foo></m:oMathPara>'
         % (NS_DECL, _mr("first"), _mr("second"), _mr("tail"))
         ).encode("utf-8"))
    normal = MT.omml_content(para)
    with MT._math_render_scope():
        iterative = MT._drive_math(("omathpara", para))
    assert iterative == normal
    assert normal == r"first \\ secondtail"
    assert MT._MATH_RENDER_CTX.get() is None


def test_explicit_mixed_and_selection_driver_matches_normal_helpers():
    p = etree.fromstring(
        ('<w:p %s><w:r><w:t>P</w:t><m:oMath>%s</m:oMath>'
         '<w:tag/><w:t>Q</w:t></w:r>'
         '<mc:AlternateContent><mc:Choice Requires="w56">'
         '<w:ins><w:r><w:t>CH</w:t><w:tab/><w:t>T</w:t></w:r></w:ins>'
         '</mc:Choice><mc:Fallback><w:r><w:t>FB</w:t></w:r></mc:Fallback>'
         '</mc:AlternateContent><w:del><w:r><w:t>BAD</w:t></w:r></w:del>'
         '</w:p>' % (NS_DECL, _all_handler_math())).encode("utf-8"))
    normal = MT._render_children_mixed(p)
    with MT._math_render_scope():
        iterative = MT._drive_math(("mixed", p))
    assert iterative == normal
    assert iterative[0].startswith("P" + MT.INLINE_OPEN)
    assert iterative[0].endswith("QCH\tT")
    assert iterative[1] is True and iterative[2] is True

    alt = p.find(".//" + MT.MC_ALT)
    normal_branch = MT.select_visible_branch(alt)
    with MT._math_render_scope():
        iterative_branch = MT._drive_math(("select_visible_branch", alt))
    assert iterative_branch is normal_branch
    assert normal_branch is alt.find(MT.MC_CHOICE)
    assert MT._MATH_RENDER_CTX.get() is None


def test_explicit_textbox_visibility_and_branch_driver_match_normal_helpers():
    host = etree.fromstring(
        ('<w:p %s><mc:AlternateContent><mc:Choice Requires="wps">'
         '<w:drawing><wps:txbx><w:txbxContent><w:p><w:r>'
         '<m:oMath>%s</m:oMath></w:r></w:p></w:txbxContent></wps:txbx>'
         '</w:drawing></mc:Choice><mc:Fallback><w:r><w:t>FB</w:t></w:r>'
         '</mc:Fallback></mc:AlternateContent></w:p>'
         % (NS_DECL, _all_handler_math())).encode("utf-8"))
    normal = MT._has_visible_box_content(host)
    with MT._math_render_scope():
        iterative = MT._drive_math(("box_visible", host))
    assert normal is True and iterative is True
    alt = host.find(".//" + MT.MC_ALT)
    normal_branch = MT.select_textbox_branch(alt)
    with MT._math_render_scope():
        branch, readable = MT._drive_math(("select_box_alternate", alt))
    assert branch is normal_branch
    assert normal_branch is alt.find(MT.MC_CHOICE)
    assert readable is True
    assert MT._MATH_RENDER_CTX.get() is None
