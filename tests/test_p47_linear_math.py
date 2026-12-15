# -*- coding: utf-8 -*-
"""P47 linear-math regression: minus preference in fractions + combining accents.

Two audit defects are pinned here (see docs/reports/P47-linear-math.md):

* A. ``y=a-b/c`` / ``y=a−b/c`` used to become ``\\frac{a-b}{c}`` because '-'
  was not an operand boundary in the fraction tokenizer.  Binary +/- must stop
  adjacency; a unary minus belongs to the factor right after it (``-b/c`` ->
  numerator ``-b``).
* B. combining marks on bare Unicode Greek letters (``ω⃗`` / ``Δ⃗`` / ``α̂``)
  were silently dropped by the old ASCII-only regex.  Marks now wrap the
  preceding completed math atom/group; orphan or unknown marks stay visible.
"""
from __future__ import annotations

import subprocess
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
TESTS = Path(__file__).resolve().parent
for _p in (str(SCRIPTS), str(TESTS)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import linear_to_latex as L  # noqa: E402
import math_omml  # noqa: E402
from fix_phasor_dot import fix_phasor_dots  # noqa: E402
from _omml import needs_omml  # noqa: E402

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "{" + M_NS + "}"
W = "{" + W_NS + "}"


def conv(s: str) -> str:
    return L.linear_to_latex(s)


def mtext(el) -> str:
    return "".join(t.text or "" for t in el.iter(M + "t"))


def ascii_minus(s: str) -> str:
    """OMML/latex2mathml writes the binary minus as U+2212; normalise for checks."""
    return s.replace("\u2212", "-")


# ===========================================================================
# Defect A — binary minus is an operand boundary; unary minus binds a factor
# ===========================================================================


@pytest.mark.parametrize("src, expected", [
    # the two reported spellings (ASCII hyphen / U+2212)
    ("y=a-b/c", r"y=a-\frac{b}{c}"),
    ("y=a\u2212b/c", r"y=a-\frac{b}{c}"),
    # a fraction on both sides of the subtraction
    ("a/b-c/d", r"\frac{a}{b}-\frac{c}{d}"),
    ("y=a-b/c-d/e", r"y=a-\frac{b}{c}-\frac{d}{e}"),
    ("y=a-b-c/d", r"y=a-b-\frac{c}{d}"),
    # unary minus: numerator is -b, not b with a detached sign
    ("-b/c", r"\frac{-b}{c}"),
    ("x=-b/c", r"x=\frac{-b}{c}"),
    ("-\u03c9/c", r"\frac{-\omega}{c}"),
    # parenthesised groups stay whole
    ("a/(-b)", r"\frac{a}{-b}"),
    ("(a-b)/c", r"\frac{a-b}{c}"),
    ("-(a+b)/c", r"\frac{-(a+b)}{c}"),
    ("a-b/(c-d)", r"a-\frac{b}{c-d}"),
    # binary plus / multiplication still behave as before
    ("a+b/c", r"a+\frac{b}{c}"),
    ("a*b/c", r"a*\frac{b}{c}"),
    ("a\u00d7b/c", r"a\times\frac{b}{c}"),
    ("y=a-b/c\u00d7d", r"y=a-\frac{b}{c}\times d"),
    ("1/2\u00d71/2", r"\frac{1}{2}\times\frac{1}{2}"),
])
def test_fraction_operator_precedence(src, expected):
    assert conv(src) == expected


def test_binary_minus_is_an_op_token():
    assert L._split_atoms("a-b/c") == [
        ("atom", "a"), ("op", "-"), ("atom", "b"),
        ("op", "/"), ("atom", "c"),
    ]


@pytest.mark.parametrize("src, expected", [
    ("-b/c", [("atom", "-b"), ("op", "/"), ("atom", "c")]),
    ("x=-b/c", [("atom", "x"), ("op", "="), ("atom", "-b"),
                ("op", "/"), ("atom", "c")]),
    ("a+ b/c", [("atom", "a"), ("op", "+"), ("space", " "),
                 ("atom", "b"), ("op", "/"), ("atom", "c")]),
])
def test_unary_minus_binds_to_next_factor(src, expected):
    assert L._split_atoms(src) == expected


@needs_omml
@pytest.mark.parametrize("src, expected_num, expected_den", [
    ("y=a-b/c", "b", "c"),
    ("y=a\u2212b/c", "b", "c"),
    ("-b/c", "-b", "c"),
    ("a/(-b)", "a", "-b"),
    ("(a-b)/c", "a-b", "c"),
])
def test_omml_fraction_numerator_and_denominator(src, expected_num, expected_den):
    el = math_omml.latex_to_omml_lxml(conv(src))
    fracs = list(el.iter(M + "f"))
    assert len(fracs) == 1
    assert ascii_minus(mtext(fracs[0].find(M + "num"))) == expected_num
    assert ascii_minus(mtext(fracs[0].find(M + "den"))) == expected_den


@needs_omml
@pytest.mark.parametrize("src", ["y=a-b/c", "y=a\u2212b/c"])
def test_omml_subtraction_stays_outside_the_fraction(src):
    """The a and the minus sign must be sibling runs before m:f, not in m:num."""
    el = math_omml.latex_to_omml_lxml(conv(src))
    children = list(el)
    kinds = [c.tag.rsplit("}", 1)[-1] for c in children]
    assert kinds[-1] == "f"
    outer = "".join(mtext(c) for c in children[:-1])
    assert ascii_minus(outer) == "y=a-", outer
    assert ascii_minus(mtext(list(el.iter(M + "f"))[0].find(M + "num"))) == "b"


# ===========================================================================
# Defect B — combining marks wrap the preceding math atom / complete group
# ===========================================================================

GREEK_BASES = [
    ("\u03c9", r"\omega"),
    ("\u0394", r"\Delta"),
    ("\u03b1", r"\alpha"),
]
MARKS = [
    ("\u20d7", "vec", r"\vec"),
    ("\u0307", "dot", r"\dot"),
    ("\u0302", "hat", r"\hat"),
]


@pytest.mark.parametrize("greek, cmd", GREEK_BASES)
@pytest.mark.parametrize("mark, name, tex", MARKS)
def test_greek_letter_takes_every_combining_mark(greek, cmd, mark, name, tex):
    out = conv(greek + mark + "=x")
    assert out == tex + "{" + cmd + "}=x"
    # no combining codepoint leaks through as an ordinary character
    assert not any(ch in out for ch in L.COMBINING)
    assert name in out


@pytest.mark.parametrize("src, expected", [
    ("x\u20d7=1", r"\vec{x}=1"),          # ASCII behaviour kept
    ("[v]\u20d7", r"\vec{[v]}"),            # whole group, never \vec{}
    ("(a+b)\u20d7", r"\vec{(a+b)}"),
    ("(a+(b))\u20d7=1", r"\vec{(a+(b))}=1"),
    ("\u03c9\u20d7_{0}", r"\vec{\omega}_{0}"),
    ("x\u20d7^{2}", r"\vec{x}^{2}"),
    ("AB\u20d7", r"A\vec{B}"),
    ("\u03c9\u20d7t=1", r"\vec{\omega}t=1"),
    ("\u03c9\u20d7/2", r"\frac{\vec{\omega}}{2}"),
    ("\u03c9\u20d7+\u03b1\u0302", r"\vec{\omega}+\hat{\alpha}"),
])
def test_combining_mark_wraps_whole_atom_or_group(src, expected):
    assert conv(src) == expected


def test_existing_ascii_combine_cases_unchanged():
    assert conv("U\u0307 = U\u2220\u03c8_{u}") == r"\dot{U} = U\angle \psi_{u}"
    assert conv("I\u0308") == r"\ddot{I}"
    assert conv("x\u0304") == r"\bar{x}"
    assert conv("x\u20d7\u0307") == r"\dot{\vec{x}}"


@pytest.mark.parametrize("src", ["\u20d7", "=\u20d7x", "x+́y", "x\u0306y"])
def test_unattached_or_unknown_combining_mark_is_not_swallowed(src):
    """No valid base / outside COMBINING table -> kept verbatim, never dropped."""
    assert conv(src) == src


def test_paren_group_mark_never_produces_empty_vec():
    out = conv("[v]\u20d7")
    assert out == r"\vec{[v]}"
    assert r"\vec{}" not in out
    assert r"\vec{]}" not in out


@needs_omml
@pytest.mark.parametrize("greek, mark", [
    (g, m) for g, _cmd in GREEK_BASES for m, _name, _tex in MARKS
])
def test_omml_has_real_accent_structure_not_scalar_runs(greek, mark):
    el = math_omml.latex_to_omml_lxml(conv(greek + mark + "=x"))
    fix_phasor_dots(el)      # docx_mathify's exit does this for \dot{...}
    if mark == "\u20d7":
        # vector arrow: m:limUpp whose limit is the arrow and whose base is the Greek letter
        ups = list(el.iter(M + "limUpp"))
        assert len(ups) == 1
        assert mtext(ups[0].find(M + "e")) == greek
        assert mtext(ups[0].find(M + "lim")) == "\u2192"
        assert not list(el.iter(M + "acc"))
    else:
        # dot / hat: m:acc carrying the combining glyph over the Greek letter
        accs = list(el.iter(M + "acc"))
        assert len(accs) == 1
        assert not list(el.iter(M + "limUpp"))
        assert mtext(accs[0].find(M + "e")) == greek
        chr_el = accs[0].find(M + "accPr/" + M + "chr")
        assert chr_el is not None and chr_el.get(M + "val") == mark
    # the mark is an accent property, not left behind as a plain m:t character
    assert not any(ch in mtext(el) for ch in L.COMBINING)


@needs_omml
def test_omml_vec_of_bracket_group_wraps_whole_group():
    el = math_omml.latex_to_omml_lxml(conv("[v]\u20d7=1"))
    ups = list(el.iter(M + "limUpp"))
    assert len(ups) == 1
    base = ups[0].find(M + "e")
    # latex2mathml turns [v] into an m:d delimiter object; it must be non-empty
    delim = base.find(M + "d")
    assert delim is not None
    beg = delim.find(M + "dPr/" + M + "begChr")
    end = delim.find(M + "dPr/" + M + "endChr")
    assert beg is not None and beg.get(M + "val") == "["
    assert end is not None and end.get(M + "val") == "]"
    assert mtext(delim) == "v"
    assert mtext(ups[0].find(M + "lim")) == "\u2192"


@needs_omml
def test_omml_ascii_vec_stays_same_structure():
    for src in ("x\u20d7=1",):
        el = math_omml.latex_to_omml_lxml(conv(src))
        ups = list(el.iter(M + "limUpp"))
        assert len(ups) == 1
        assert mtext(ups[0].find(M + "e")) == "x"
        assert mtext(ups[0].find(M + "lim")) == "\u2192"


# ===========================================================================
# End-to-end through the real docx_mathify CLI (actual .docx OMML output)
# ===========================================================================

def _run_mathify(tmp_path: Path, lines: list[str], name: str):
    from docx import Document
    src = tmp_path / (name + ".docx")
    out = tmp_path / (name + ".out.docx")
    rep = tmp_path / (name + ".report.md")
    doc = Document()
    for line in lines:
        doc.add_paragraph(line)
    doc.save(src)
    proc = subprocess.run(
        [sys.executable, "-X", "utf8", str(SCRIPTS / "docx_mathify.py"),
         str(src), "-o", str(out), "--report", str(rep)],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        cwd=str(SCRIPTS.parent),
    )
    assert proc.returncode == 0, proc.stdout + proc.stderr
    assert out.is_file() and rep.is_file()
    root = etree.fromstring(zipfile.ZipFile(out).read("word/document.xml"))
    return root, rep.read_text(encoding="utf-8")


@needs_omml
def test_cli_mathify_docx_subtraction_fractions(tmp_path):
    root, report = _run_mathify(tmp_path, ["y=a\u2212b/c", "y=a-b/c"], "minus")
    assert r"y=a-\frac{b}{c}" in report
    assert r"\frac{a-b}{c}" not in report
    oms = list(root.iter(M + "oMath"))
    assert len(oms) == 2
    for om in oms:
        fracs = list(om.iter(M + "f"))
        assert len(fracs) == 1
        assert mtext(fracs[0].find(M + "num")) == "b"      # not a−b
        assert mtext(fracs[0].find(M + "den")) == "c"
        outer = "".join(mtext(c) for c in om if c.tag != M + "f")
        assert ascii_minus(outer) == "y=a-"


@needs_omml
def test_cli_mathify_docx_greek_marks(tmp_path):
    lines = ["\u03c9\u20d7=1", "\u0394\u20d7=x", "\u03c9\u0307=x",
             "\u03b1\u0302=x", "[v]\u20d7=1", "x\u20d7=1"]
    root, report = _run_mathify(tmp_path, lines, "marks")
    for expected in (r"\vec{\omega}=1", r"\vec{\Delta}=x", r"\dot{\omega}=x",
                     r"\hat{\alpha}=x", r"\vec{[v]}=1", r"\vec{x}=1"):
        assert expected in report
    assert "失败：0" in report
    oms = list(root.iter(M + "oMath"))
    assert len(oms) == len(lines)
    # vec omega / vec Delta / vec [v] / vec x -> limUpp with arrow over the base
    for om, base_text in ((oms[0], "\u03c9"), (oms[1], "\u0394"), (oms[5], "x")):
        ups = list(om.iter(M + "limUpp"))
        assert len(ups) == 1
        assert mtext(ups[0].find(M + "e")) == base_text
        assert mtext(ups[0].find(M + "lim")) == "\u2192"
    delim = oms[4].find(M + "limUpp/" + M + "e/" + M + "d")
    assert delim is not None and mtext(delim) == "v"
    end = delim.find(M + "dPr/" + M + "endChr")
    assert end is not None and end.get(M + "val") == "]"
    # dot omega was converted by the exit's phasor fix into a true accent
    dot_acc = list(oms[2].iter(M + "acc"))
    assert len(dot_acc) == 1
    assert mtext(dot_acc[0].find(M + "e")) == "\u03c9"
    assert dot_acc[0].find(M + "accPr/" + M + "chr").get(M + "val") == "\u0307"
    assert not list(oms[2].iter(M + "limUpp"))
    # hat alpha is m:acc with the hat glyph
    hat_acc = list(oms[3].iter(M + "acc"))
    assert len(hat_acc) == 1
    assert mtext(hat_acc[0].find(M + "e")) == "\u03b1"
    assert hat_acc[0].find(M + "accPr/" + M + "chr").get(M + "val") == "\u0302"
    # no combining mark survives as ordinary OMML text anywhere in the document
    for om in oms:
        assert not any(ch in mtext(om) for ch in L.COMBINING)
