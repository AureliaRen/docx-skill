# -*- coding: utf-8 -*-
"""AlternateContent nested inside OMML emits one deterministic branch."""
from __future__ import annotations

import sys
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

INLINE_OPEN = "\u27e6"
INLINE_CLOSE = "\u27e7"
NS_DECL = ('xmlns:m="%s" xmlns:w="%s" xmlns:mc="%s" '
           'xmlns:x="urn:p53:foreign"' % (MT.M_NS, MT.W_NS, MT.MC_NS))


def _in(text):
    return INLINE_OPEN + text + INLINE_CLOSE


def _r(text):
    return ('<m:r><m:t xml:space="preserve">%s</m:t></m:r>'
            % escape(str(text)))


def _alt(choices, fallback=None):
    parts = ["<mc:AlternateContent>"]
    for requires, inner in choices:
        parts.append('<mc:Choice Requires="%s">%s</mc:Choice>'
                     % (requires, inner))
    if fallback is not None:
        parts.append('<mc:Fallback>%s</mc:Fallback>' % fallback)
    parts.append("</mc:AlternateContent>")
    return "".join(parts)


def _omath(inner):
    return etree.fromstring(('<m:oMath %s>%s</m:oMath>'
                             % (NS_DECL, inner)).encode("utf-8"))


def _math(inner):
    return MT.linearize_omml(_omath(inner))


# --------------------------------------- nested AlternateContent content cases
def test_alt_inside_math_run_keeps_neighbors_and_emits_one_branch():
    alt = _alt([("w99", "<m:t>CHOICE</m:t>")], "<m:t>FALLBACK</m:t>")
    got = _math("<m:r><m:t>P</m:t>" + alt + "<m:t>Q</m:t></m:r>")
    assert got == _in("PCHOICEQ")
    assert "FALLBACK" not in got


def test_alt_after_fraction_num_den_renders_once_instead_of_both_branches():
    alt = _alt([("w99", _r("C"))], _r("F"))
    got = _math("<m:f><m:num>" + _r("a") + "</m:num><m:den>"
                + _r("b") + "</m:den>" + alt + "</m:f>")
    assert got == _in(r"\frac{a}{b}C")
    assert "F" not in got


def test_alt_inside_fraction_numerator_renders_once_with_denominator_kept():
    alt = _alt([("w99", _r("C"))], _r("F"))
    got = _math("<m:f><m:num>" + _r("a") + alt + "</m:num><m:den>"
                + _r("b") + "</m:den></m:f>")
    assert got == _in(r"\frac{aC}{b}")
    assert "F" not in got


# ------------------------------------------- authored order / readability rules
def test_first_readable_choice_wins_over_later_choice_and_fallback():
    alt = _alt([("w14", _r("FIRST")), ("w14", _r("SECOND"))], _r("FB"))
    got = _math("<m:r><m:t>P</m:t>" + alt + "<m:t>Q</m:t></m:r>")
    assert got == _in("PFIRSTQ")
    assert "SECOND" not in got and "FB" not in got


def test_blank_and_non_math_choices_are_skipped_for_next_readable_choice():
    alt = _alt([
        ("w99", '<m:t xml:space="preserve"> \t</m:t>'),
        ("w99", '<w:r><w:t>PROSE_ONLY</w:t></w:r>'),
        ("w14", _r("SECOND_MATH")),
    ], _r("FB"))
    got = _math("<m:r><m:t>P</m:t>" + alt + "<m:t>Q</m:t></m:r>")
    assert got == _in("PSECOND_MATHQ")
    assert "PROSE_ONLY" not in got and "FB" not in got


def test_whitespace_choice_falls_back_to_readable_math():
    alt = _alt([("w99", '<m:t xml:space="preserve">   </m:t>')],
               "<m:t>FALLBACK</m:t>")
    got = _math("<m:r><m:t>P</m:t>" + alt + "<m:t>Q</m:t></m:r>")
    assert got == _in("PFALLBACKQ")


def test_requires_token_does_not_trigger_namespace_negotiation_or_drop_choice():
    # Requires is not evaluated against a namespace profile: readability only.
    alt = _alt([("w99_future", _r("UNKNOWN_REQUIRES_CHOICE"))], _r("FB"))
    got = _math(alt)
    assert got == _in("UNKNOWN_REQUIRES_CHOICE")


def test_all_blank_branches_conservatively_keep_first_choice():
    alt = _alt([("w99", '<m:t xml:space="preserve"> </m:t>')], "<m:t></m:t>")
    got = _math("<m:r><m:t>P</m:t>" + alt + "<m:t>Q</m:t></m:r>")
    assert got == _in("P Q")  # only the first Choice carries the retained space


# --------------------------------------------------------- nesting and positions
def test_nested_alternate_content_chooses_outer_and_inner_once():
    inner = _alt([("w14", _r("INNER_C")), ("w15", _r("INNER_LATE"))],
                 _r("INNER_F"))
    outer = _alt([("w99", "<m:t>PREFIX</m:t>" + inner + "<m:t>SUFFIX</m:t>")],
                 _r("OUTER_F"))
    got = _math("<m:r><m:t>P</m:t>" + outer + "<m:t>Q</m:t></m:r>")
    assert got == _in("PPREFIXINNER_CSUFFIXQ")
    for excluded in ("INNER_LATE", "INNER_F", "OUTER_F"):
        assert excluded not in got


def test_nested_inner_fallback_makes_outer_choice_readable():
    inner = _alt([("w99", '<m:t xml:space="preserve">  </m:t>')],
                 _r("INNER_F"))
    outer = _alt([("w99", inner)], _r("OUTER_F"))
    got = _math("<m:r><m:t>P</m:t>" + outer + "<m:t>Q</m:t></m:r>")
    assert got == _in("PINNER_FQ")
    assert "OUTER_F" not in got


def test_alt_inside_foreign_wrapper_of_math_run_uses_same_rule():
    alt = _alt([("w14", "<m:t>FOREIGN_CHOICE</m:t>")],
               "<m:t>FOREIGN_FALLBACK</m:t>")
    got = _math("<m:r><m:t>P</m:t><x:ext>" + alt
                + "</x:ext><m:t>Q</m:t></m:r>")
    assert got == _in("PFOREIGN_CHOICEQ")
    assert "FOREIGN_FALLBACK" not in got


def test_alt_directly_under_omath_keeps_surrounding_runs():
    alt = _alt([("w14", _r("PICK"))], _r("OTHER"))
    got = _math(_r("A") + alt + _r("B"))
    assert got == _in("APICKB")


# ---------------------------------------------------------- ordinary/real paths
def test_standard_omml_without_alternate_content_is_unchanged():
    inner = ("<m:f><m:num>" + _r("a") + "</m:num><m:den>" + _r("b")
             + "</m:den></m:f><m:r><m:t>+</m:t></m:r>"
             + "<m:sSup><m:e>" + _r("x") + "</m:e><m:sup>" + _r("2")
             + "</m:sup></m:sSup>")
    assert _math(inner) == _in(r"\frac{a}{b}+{x}^{2}")


def test_mixed_paragraph_keeps_prose_and_neighbors_around_internal_alt():
    alt = _alt([("w99", "<m:t>CHOICE</m:t>")], "<m:t>FALLBACK</m:t>")
    xml = ('<w:p %s><w:r><w:t xml:space="preserve">Before </w:t></w:r>'
           '<m:oMath><m:r><m:t>P</m:t>%s<m:t>Q</m:t></m:r></m:oMath>'
           '<w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>'
           % (NS_DECL, alt))
    p = etree.fromstring(xml.encode("utf-8"))
    assert MT.render_paragraph_text(p, "caller fallback") == (
        "Before " + _in("PCHOICEQ") + " after")


def test_real_docx_read_keeps_one_branch_and_adjacent_prose(tmp_path):
    alt = _alt([("w99", "<m:t>CHOICE</m:t>")], "<m:t>FALLBACK</m:t>")
    doc = Document()
    para = doc.add_paragraph()
    para.add_run("Before ")
    para._p.append(_omath("<m:r><m:t>P</m:t>" + alt + "<m:t>Q</m:t></m:r>"))
    para.add_run(" after")
    path = tmp_path / "p53-math-internal-alt.docx"
    doc.save(str(path))
    reread = Document(str(path))
    expected = "Before " + _in("PCHOICEQ") + " after"
    assert R._paragraph_text(reread.paragraphs[0]) == expected
    assert R.extract_text(reread)["body"] == [expected]
