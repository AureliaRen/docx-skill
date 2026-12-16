# -*- coding: utf-8 -*-
r"""A leading closed explicit group is a denominator boundary.

`f_r=1/(2π)√(k/m)` used to become
`\frac{1}{(2\pi)\sqrt{\frac{k}{m}}}`, i.e. the sqrt moved into the denominator
and the value changed.  `_fracify` extended the right operand over every
adjacent atom including the closed group `(2π)`; stripping the outer
parentheses happened only at the very end, when the sqrt was already inside.

The rule pinned here is deliberately narrow: only when the FIRST atom of the
right operand is a non-empty closed `(...)` group (optionally with tightly
attached ^/_ scripts), the scan stops after that first factor.  A closed group
appearing after a leading non-group factor, such as `a/2(b)c` or `a/b(c)d`,
keeps the old whole-denominator behavior byte-for-byte.  Unparenthesized
implicit products with symbolic numerators also keep their old convention.

For unparenthesized denominators, a pure numeric coefficient is the only
exception: `1/2mv^2`, `1/2sin(x)cos(x)` and `1/2cos(x)sin(x)` leave the
adjacent implicit factor outside the numeric denominator (see
test_p49_fraction_binding.py).  These expectations follow the stated rule
rather than any recorded legacy output; non-numeric function arguments such as
`a/\sin(x)y` retain the older grouping.

Additional boundaries: an upstream protected \mathrm{...} / \text{...} script
is an indivisible NUL-delimited atom, so (b)^\mathrm{x} stays a complete
scripted factor and its Roman text never leaks as a broken control sentinel.
Unbraced numeric/signed scripts that the pipeline groups as a whole exponent
(^-1, ^12, ^2.5), stray closing parentheses, apostrophes and malformed/empty
groups conservatively keep the legacy whole-denominator absorption; they do
not acquire a new boundary here.
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

from lxml import etree
import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
TESTS = Path(__file__).resolve().parent
for _p in (str(SCRIPTS), str(TESTS)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import linear_to_latex as L  # noqa: E402
import math_omml  # noqa: E402
from _omml import needs_omml  # noqa: E402

M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


def conv(s: str) -> str:
    return L.linear_to_latex(s)


def _mtext(el) -> str:
    return "".join(t.text or "" for t in el.iter(M + "t"))


# ---------------------------------------------------------------------------
# Pure linear -> LaTeX: the defect and the boundary it closes
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("src, expected", [
    # The full and minimal forms: sqrt is a factor outside the fraction.
    ("1/(2π)√(k/m)", r"\frac{1}{2\pi}\sqrt{\frac{k}{m}}"),
    ("f_r=1/(2π)√(k/m)", r"f_{r}=\frac{1}{2\pi}\sqrt{\frac{k}{m}}"),
    # The general form: closed group ends the denominator; following factors
    # remain attached to the fraction as a whole.
    ("a/(b)c", r"\frac{a}{b}c"),
    ("a/(b)c*d", r"\frac{a}{b}c*d"),
    ("a/ (b)c", r"\frac{a}{b}c"),
    ("1/ (2π)√(k/m)", r"\frac{1}{2\pi}\sqrt{\frac{k}{m}}"),
    ("x=1/(2π)√(k/m)+m", r"x=\frac{1}{2\pi}\sqrt{\frac{k}{m}}+m"),
    ("1/(2π)√(k/m)/m",
     r"\frac{\frac{1}{2\pi}\sqrt{\frac{k}{m}}}{m}"),
    ("a/(b)(c)", r"\frac{a}{b}(c)"),
    ("a/(b)(c)d", r"\frac{a}{b}(c)d"),
    ("a/(b-c)d", r"\frac{a}{b-c}d"),
    ("a/(b)2", r"\frac{a}{b}2"),
    ("a/(b)π", r"\frac{a}{b}\pi"),
    ("a/(b)√c", r"\frac{a}{b}\sqrt{c}"),
    ("a/(b)c(d)e", r"\frac{a}{b}c(d)e"),
    # Whole outer group still owns everything inside its own parentheses;
    # only the implicit factor after the closing paren stays outside.
    ("a/((b)c)d", r"\frac{a}{(b)c}d"),
    ("a/(b(c))d", r"\frac{a}{b(c)}d"),
    ("a/((b)(c))d", r"\frac{a}{(b)(c)}d"),
    ("a/((b)^2 c)d", r"\frac{a}{(b)^{2} c}d"),
    ("(a/(b)c)", r"(\frac{a}{b}c)"),
    ("a/(b)c/d", r"\frac{\frac{a}{b}c}{d}"),
    # Explicit grouping of the denominator, including an explicit nested
    # quotient, remains one denominator and recursion still runs inside it.
    ("a/(b^2)c", r"\frac{a}{b^{2}}c"),
    ("a/(b/c)d", r"\frac{a}{\frac{b}{c}}d"),
    ("a/(b*c)d", r"\frac{a}{b*c}d"),
    # A closed paren group carrying tightly attached scripts is the same
    # factor followed by scripts, so it is a boundary too.
    ("a/(b)^2c", r"\frac{a}{(b)^{2}}c"),
    ("a/(b)^{2}c", r"\frac{a}{(b)^{2}}c"),
    ("a/(b)_ic", r"\frac{a}{(b)_{i}}c"),
    ("a/(b)_{i}c", r"\frac{a}{(b)_{i}}c"),
    ("a/(b)^2_ic", r"\frac{a}{(b)^{2}_{i}}c"),
    ("a/(b)_i^2c", r"\frac{a}{(b)_{i}^{2}}c"),
    ("a/(b)^2c/d", r"\frac{\frac{a}{(b)^{2}}c}{d}"),
    ("a/(2π)^2√(k/m)",
     r"\frac{a}{(2\pi)^{2}}\sqrt{\frac{k}{m}}"),
    ("1/(2π)^{2}√(k/m)",
     r"\frac{1}{(2\pi)^{2}}\sqrt{\frac{k}{m}}"),
])
def test_closed_paren_group_is_hard_right_boundary(src, expected):
    assert conv(src) == expected


# ---------------------------------------------------------------------------
# Narrowness: forms that are NOT first-factor groups keep the older grouping.
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("src, expected", [
    # Leading coefficient/identifier before a closed group: the whole trailing
    # implicit product stays in the denominator, as before.
    ("a/2(b)c", r"\frac{a}{2(b)c}"),
    ("a/b(c)d", r"\frac{a}{b(c)d}"),
    ("a/2(b)(c)d", r"\frac{a}{2(b)(c)d}"),
    ("a/2(b)^2c", r"\frac{a}{2(b)^{2}c}"),
    ("a/2(b/c)d", r"\frac{a}{2(\frac{b}{c})d}"),
    ("a/π(b)c", r"\frac{a}{\pi(b)c}"),
    ("a/x(b)c", r"\frac{a}{x(b)c}"),
    ("a/√(b)c", r"\frac{a}{\sqrt{b}c}"),
    ("a/2(2π)√(b)c", r"\frac{a}{2(2\pi)\sqrt{b}c}"),
    ("a/2(b/c)d+e", r"\frac{a}{2(\frac{b}{c})d}+e"),
    # Whitespace or explicit * already ended these operands before.
    ("a/2(b) c", r"\frac{a}{2(b)} c"),
    ("a/2(b)*c", r"\frac{a}{2(b)}*c"),
])
def test_nonleading_closed_group_keeps_legacy_grouping(src, expected):
    assert conv(src) == expected


@pytest.mark.parametrize("src, expected", [
    # Non-numeric leading atoms are not pure numeric coefficients: their
    # function arguments do not open a new boundary and keep the older grouping.
    (r"a/\sin(x)y", r"\frac{a}{\sin(x)y}"),
    # Pure numeric coefficient: one half times the product of the caller's
    # sin/cos factors. These expectations pin the corrected factor boundary.
    ("1/2sin(x)cos(x)", r"\frac{1}{2}\sin(x)\cos(x)"),
    ("1/2cos(x)sin(x)", r"\frac{1}{2}\cos(x)\sin(x)"),
    (r"a/\cos(x)d", r"\frac{a}{\cos(x)d}"),
    (r"a/\ln(x)y", r"\frac{a}{\ln(x)y}"),
    (r"a/\exp(x)y", r"\frac{a}{\exp(x)y}"),
])
def test_function_argument_group_keeps_legacy_grouping(src, expected):
    assert conv(src) == expected


@pytest.mark.parametrize("src, expected", [
    # Unparenthesized denominators with symbolic numerators still consume the
    # whole adjacent implicit product. A pure numeric coefficient is the only
    # exception: one half times m v squared, with m v squared outside.
    ("1/2mv^2", r"\frac{1}{2}mv^{2}"),
    ("ω_n/2ζ", r"\frac{\omega_{n}}{2\zeta}"),
    ("a/bc", r"\frac{a}{bc}"),
    ("Gm_1m_2/r^2", r"\frac{Gm_{1}m_{2}}{r^{2}}"),
    ("a/x^2 c", r"\frac{a}{x^{2}} c"),
    ("a/x^2c", r"\frac{a}{x^{2}c}"),
    # A sqrt atom is not itself an explicit (...) denominator group.
    ("a/2√(b)c", r"\frac{a}{2\sqrt{b}c}"),
])
def test_unparenthesized_implicit_product_convention_unchanged(src, expected):
    assert conv(src) == expected


@pytest.mark.parametrize("src, expected", [
    # Whole grouped denominators: baseline controls.
    ("1/(2π)", r"\frac{1}{2\pi}"),
    ("c/(2√(km))", r"\frac{c}{2\sqrt{km}}"),
    ("π/(ω_n√(1−ζ²))",
     r"\frac{\pi}{\omega_{n}\sqrt{1-\zeta^{2}}}"),
    ("π/(ω_n√(1-ζ^2))",
     r"\frac{\pi}{\omega_{n}\sqrt{1-\zeta^{2}}}"),
    ("X_C=1/(ωC)", r"X_{C}=\frac{1}{\omega C}"),
    ("T=2π√(L/g)", r"T=2\pi \sqrt{\frac{L}{g}}"),
    ("a/(b/c)", r"\frac{a}{\frac{b}{c}}"),
    ("a/(b*c)", r"\frac{a}{b*c}"),
    ("a/(b)", r"\frac{a}{b}"),
    ("a/(b)/c", r"\frac{\frac{a}{b}}{c}"),
    # Explicit operators/spacing already separate; no change in behaviour.
    ("a/(b)*c", r"\frac{a}{b}*c"),
    ("a/(b) c", r"\frac{a}{b} c"),
    ("a/(b) c+d", r"\frac{a}{b} c+d"),
    ("a/b*c", r"\frac{a}{b}*c"),
    ("a*b/c", r"a*\frac{b}{c}"),
    ("a/b c", r"\frac{a}{b} c"),
    ("a/b", r"\frac{a}{b}"),
    ("a÷b÷c", r"a\div b\div c"),
    # Energy examples: baseline controls.
    ("E_k=(1/2)mv^2", r"E_{k}=(\frac{1}{2})mv^{2}"),
    ("1/2*m*v^2", r"\frac{1}{2}*m*v^{2}"),
    ("1/2 m v^2", r"\frac{1}{2} m v^{2}"),
    (r"\frac{1}{2}mv^2", r"\frac{1}{2}mv^{2}"),
    (r"\frac{a}{(b)c}", r"\frac{a}{(b)c}"),
])
def test_golden_controls_unchanged(src, expected):
    assert conv(src) == expected


@pytest.mark.parametrize("src, expected", [
    # Brace groups are not the explicit round-paren boundary under this rule.
    ("a/{(b)}c", r"\frac{a}{{(b)}c}"),
    ("a/[b]c", r"\frac{a}{[b]c}"),
    ("a/（b）c", r"\frac{a}{（b）c}"),
    # Empty/unbalanced parentheses are malformed input, not a usable boundary:
    # keep the old output rather than producing an empty denominator.
    ("a/()c", r"\frac{a}{()c}"),
    ("a/( )c", r"\frac{a}{()c}"),
    ("a/(b c", r"\frac{a}{(b c}"),
    ("a//b", "a//b"),
])
def test_foreign_or_malformed_grouping_is_not_boundary(src, expected):
    assert conv(src) == expected


@pytest.mark.parametrize("text, expected", [
    ("(2π)", True),
    ("(b)", True),
    ("(b-c)", True),
    ("((b)c)", True),
    ("(b^2)", True),
    ("(b/c)", True),
    ("(b)^2", True),
    ("(b)^{2}", True),
    ("(b)^{(2)}", True),
    ("(b)_i", True),
    ("(b)^{2}_{i}", True),
    ("(b)_{i}^{2}", True),
    # Whole internal placeholders are opaque suffixes, including multi-digit
    # indexes and environment markers; a truncated control delimiter is not.
    ("(b)^\x000\x00", True),
    ("(b)_\x0012\x00", True),
    ("(b)^{\x000\x00}", True),
    (r"(b)^{\mathrm{x}}", True),
    # Not a leading, complete round-paren factor.
    ("", False),
    ("b(c)", False),
    ("2", False),
    ("2(b)", False),
    (r"\sqrt{km}", False),
    (r"\sqrt{b}", False),
    ("{(b)}", False),
    ("(b", False),
    ("(b)c", False),
    ("(b) c", False),
    ("(b)^2 c", False),
    ("(b)^2c", False),
    ("()", False),
    ("( )", False),
    ("(b)^", False),
    ("(b)^{2", False),
    ("(b)^2x", False),
    ("((b)", False),
    ("(b))", False),
    ("(b)^{(}", False),
    ("(b)^{)}", False),
    ("(b)^{[}", False),
    ("(b)^{}", False),
    ("(b)^{ }", False),
    ("(b)^{{}}", False),
    ("(b)^-", False),
    ("(b)^+", False),
    ("(b)^12", False),
    ("(b)_12", False),
    ("(b)^2.5", False),
    ("(b)^'", False),
    ("(b)^*", False),
    ("(b)^\x00", False),
    ("(b)^\x000", False),
    ("[b]", False),
    ("（b）", False),
])
def test_closed_paren_factor_predicate(text, expected):
    assert L._is_closed_paren_factor(text) is expected


# ---------------------------------------------------------------------------
# OMML structure: the sqrt must be a sibling of the fraction, not in m:den
# ---------------------------------------------------------------------------

def _omml(tex: str):
    return math_omml.latex_to_omml_lxml(tex)


def _direct(el, local_name: str):
    return [c for c in el if c.tag == M + local_name]


@needs_omml
@pytest.mark.parametrize("src", [
    "1/(2π)√(k/m)",
    "f_r=1/(2π)√(k/m)",
])
def test_omml_denominator_is_only_two_pi_and_rad_is_outside(src):
    root = _omml(conv(src))
    fracs = _direct(root, "f")
    rads = _direct(root, "rad")
    assert len(fracs) == 1
    assert len(rads) == 1
    outer = fracs[0]
    den = outer.find(M + "den")
    assert _mtext(outer.find(M + "num")) == "1"
    assert _mtext(den) == "2π"
    assert den.find(".//" + M + "rad") is None
    # rad is a direct top-level sibling occurring after the fraction.
    children = list(root)
    assert children.index(outer) < children.index(rads[0])
    # The radical still contains the nested k/m fraction.
    body = rads[0].find(M + "e")
    assert body.find(".//" + M + "f") is not None


@needs_omml
def test_omml_tail_after_closed_group_is_outside_denominator():
    root = _omml(conv("a/(b)c"))
    fracs = _direct(root, "f")
    assert len(fracs) == 1
    outer = fracs[0]
    den = outer.find(M + "den")
    assert _mtext(den) == "b"
    assert "c" not in _mtext(den)
    children = list(root)
    trailing = "".join(_mtext(c) for c in children[children.index(outer) + 1:])
    assert trailing == "c"


@needs_omml
@pytest.mark.parametrize("src, den_chars", [
    ("a/2(b)c", "2bc"),
    ("a/b(c)d", "bcd"),
])
def test_omml_nonleading_group_keeps_tail_in_denominator(src, den_chars):
    root = _omml(conv(src))
    fracs = _direct(root, "f")
    assert len(fracs) == 1
    outer = fracs[0]
    den = outer.find(M + "den")
    text = _mtext(den)
    for ch in den_chars:
        assert ch in text
    children = list(root)
    trailing = "".join(_mtext(c) for c in children[children.index(outer) + 1:])
    assert trailing == ""


@needs_omml
@pytest.mark.parametrize("src", ["a/(b)^2c", "a/(2π)^2√(k/m)"])
def test_omml_scripted_closed_group_stays_one_denominator_factor(src):
    root = _omml(conv(src))
    fracs = _direct(root, "f")
    assert len(fracs) == 1
    outer = fracs[0]
    den = outer.find(M + "den")
    # The power is part of the denominator factor ...
    assert den.find(".//" + M + "sSup") is not None
    assert "c" not in _mtext(den)
    children = list(root)
    trailing = "".join(_mtext(c) for c in children[children.index(outer) + 1:])
    if src == "a/(b)^2c":
        assert trailing == "c"
    else:
        # sqrt is outside the fraction along with the trailing algebraic tail.
        assert len(_direct(root, "rad")) == 1
        assert "√" not in trailing and "c" not in trailing


@needs_omml
@pytest.mark.parametrize("src", [
    "c/(2√(km))",
    "π/(ω_n√(1−ζ²))",
])
def test_omml_whole_grouped_radical_denominators_remain_inside(src):
    root = _omml(conv(src))
    assert _direct(root, "rad") == []
    fracs = _direct(root, "f")
    assert len(fracs) == 1
    den = fracs[0].find(M + "den")
    assert den.find(".//" + M + "rad") is not None
    text = _mtext(den)
    if src.startswith("c/"):
        assert text.startswith("2")
        assert "k" in text and "m" in text
    else:
        assert "ω" in text and "ζ" in text


# ---------------------------------------------------------------------------
# Protected \mathrm/\text scripts remain opaque atoms
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("src, expected", [
    (r"a/(b)^\mathrm{x}", r"\frac{a}{(b)^\mathrm{x}}"),
    (r"a/(b)^\mathrm{x}c", r"\frac{a}{(b)^\mathrm{x}}c"),
    (r"a/(b)^\mathrm{ab}c", r"\frac{a}{(b)^\mathrm{ab}}c"),
    (r"a/(b)_\mathrm{x}c", r"\frac{a}{(b)_\mathrm{x}}c"),
    (r"a/(b)^\mathrm{x}_i c",
     r"\frac{a}{(b)^\mathrm{x}_{i}} c"),
    (r"a/(b)^\mathrm{x}/d",
     r"\frac{\frac{a}{(b)^\mathrm{x}}}{d}"),
    (r"a/(b)^\mathrm{x}y", r"\frac{a}{(b)^\mathrm{x}}y"),
    (r"a/(b)^\mathrm{x}c+d", r"\frac{a}{(b)^\mathrm{x}}c+d"),
    (r"a/(b)^\mathrm{x}√c",
     r"\frac{a}{(b)^\mathrm{x}}\sqrt{c}"),
    (r"a/(b)^\text{x}", r"\frac{a}{(b)^\text{x}}"),
    (r"a/(b)^\text{x}c", r"\frac{a}{(b)^\text{x}}c"),
    (r"a/(b)^\text{ab}c", r"\frac{a}{(b)^\text{ab}}c"),
    (r"a/(b)_\text{x}c", r"\frac{a}{(b)_\text{x}}c"),
    (r"a/(b)^{\mathrm{x}}c",
     r"\frac{a}{(b)^{\mathrm{x}}}c"),
    (r"a/(b)^{\text{x}}c", r"\frac{a}{(b)^{\text{x}}}c"),
    (r"a/((b)^\mathrm{x})c", r"\frac{a}{(b)^\mathrm{x}}c"),
    (r"a/[(b)^\mathrm{x}]c", r"\frac{a}{[(b)^\mathrm{x}]c}"),
    (r"a/(b)^\mathrm{x}_\text{y}c",
     r"\frac{a}{(b)^\mathrm{x}_\text{y}}c"),
])
def test_unbraced_protected_script_keeps_clean_latex(src, expected):
    out = conv(src)
    assert out == expected
    assert not any(ch in out for ch in "\x00\x01\x02")


@pytest.mark.parametrize("marker", ["^", "_"])
@pytest.mark.parametrize("placeholder", [
    "\x000\x00", "\x0012\x00", "\x020\x02",
])
def test_split_atoms_keeps_protected_script_whole(marker, placeholder):
    src = "a/(b)" + marker + placeholder + "c"
    assert L._split_atoms(src) == [
        ("atom", "a"), ("op", "/"),
        ("atom", "(b)" + marker + placeholder), ("atom", "c"),
    ]


# ---------------------------------------------------------------------------
# Conservative fallback: scripts/tails outside the narrow boundary keep legacy output
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("src, expected", [
    # Signed / multi-digit / decimal unbraced exponent: old final normalizer
    # groups the whole run; stopping after the first character would
    # misplace digits and signs outside the exponent.
    ("a/(b)^-1c", r"\frac{a}{(b)^{-1}c}"),
    ("a/(b)^+1c", r"\frac{a}{(b)^{+1}c}"),
    ("a/(b)^-12c", r"\frac{a}{(b)^{-12}c}"),
    ("a/(b)^+12c", r"\frac{a}{(b)^{+12}c}"),
    ("a/(b)^12c", r"\frac{a}{(b)^{12}c}"),
    ("a/(b)_12c", r"\frac{a}{(b)_{12}c}"),
    ("a/(b)^2.5c", r"\frac{a}{(b)^{2.5}c}"),
    ("a/(b)^0.5c", r"\frac{a}{(b)^{0.5}c}"),
    ("a/(b)^-1", r"\frac{a}{(b)^{-1}}"),
    ("a/(b)^+1", r"\frac{a}{(b)^{+1}}"),
    ("a/(b)^12", r"\frac{a}{(b)^{12}}"),
    ("a/(b)^2.5", r"\frac{a}{(b)^{2.5}}"),
    ("a/(b)_12", r"\frac{a}{(b)_{12}}"),
    # Apostrophe and unsupported single-char scripts are not new boundaries.
    ("a/(b)'c", r"\frac{a}{(b)'c}"),
    ("a/(b)''c", r"\frac{a}{(b)''c}"),
    ("a/(b)^'c", r"\frac{a}{(b)^'c}"),
    ("a/(b)^*c", r"\frac{a}{(b)^*c}"),
    ("a/(b)^(c)d", r"\frac{a}{(b)^(c)d}"),
    ("a/(b)^_i c", r"\frac{a}{(b)^_{i}} c"),
    # Empty / structurally unbalanced braced scripts keep the legacy behavior.
    ("a/(b)^{}c", r"\frac{a}{(b)^{}c}"),
    ("a/(b)^{ }c", r"\frac{a}{(b)^{}c}"),
    ("a/(b)^{{}}c", r"\frac{a}{(b)^{{}}c}"),
    ("a/(b)^{(}c", r"\frac{a}{(b)^{(}c}"),
    ("a/(b)^{)}c", r"\frac{a}{(b)^{)}c}"),
    ("a/(b)^{[}c", r"\frac{a}{(b)^{[}c}"),
    ("a/(b)^{[]}c", r"\frac{a}{(b)^{[]}c}"),
    # A stray closer means the input is not a clean closed factor: do not
    # detach it or the following product; preserve old whole absorption.
    ("a/(b))c", r"\frac{a}{(b))c}"),
    ("a/(b)))c", r"\frac{a}{(b)))c}"),
    ("a/(b))", r"\frac{a}{(b))}"),
    ("a/(b))d+e", r"\frac{a}{(b))d}+e"),
    # Pre-existing conservative residuals, deliberately not expanded here.
    (r"a/(b)^\alpha{c}", r"\frac{a}{(b)^\alpha{c}}"),
    (r"a/(b)^\alpha(c)", r"\frac{a}{(b)^\alpha(c)}"),
    ("a/-(b)c", r"\frac{a}{-(b)c}"),
    ("a/+(b)c", r"\frac{a}{+(b)c}"),
    ("a/−((b))c", r"\frac{a}{-((b))c}"),
])
def test_ambiguous_or_malformed_script_tail_keeps_legacy_output(src, expected):
    assert conv(src) == expected


def test_balanced_nonempty_structured_script_keeps_new_boundary():
    assert conv("a/(b)^{(2)}c") == r"\frac{a}{(b)^{(2)}}c"


# ---------------------------------------------------------------------------
# OMML for protected scripts: roman text stays in m:sSup / m:sSub
# ---------------------------------------------------------------------------

@needs_omml
@pytest.mark.parametrize("src, script_tag, den_text, tail", [
    (r"a/(b)^\mathrm{x}", "sSup", "bx", ""),
    (r"a/(b)^\mathrm{x}c", "sSup", "bx", "c"),
    (r"a/(b)_\mathrm{x}c", "sSub", "bx", "c"),
    (r"a/(b)^\text{x}c", "sSup", "bx", "c"),
    (r"a/(b)_\text{x}d", "sSub", "bx", "d"),
    (r"a/(b)^\mathrm{x}_i c", "sSubSup", "bix", "c"),
])
def test_omml_protected_unbraced_script_stays_in_denominator(
        src, script_tag, den_text, tail):
    root = _omml(conv(src))
    fracs = _direct(root, "f")
    assert len(fracs) == 1
    den = fracs[0].find(M + "den")
    assert _mtext(den) == den_text
    assert len(list(den.iter(M + script_tag))) == 1
    children = list(root)
    after = children[children.index(fracs[0]) + 1:]
    assert "".join(_mtext(child) for child in after).strip() == tail


@needs_omml
def test_omml_nested_fraction_retains_script_in_inner_denominator():
    root = _omml(conv(r"a/(b)^\mathrm{x}/d"))
    outer = _direct(root, "f")
    assert len(outer) == 1
    assert _mtext(outer[0].find(M + "den")) == "d"
    inner = outer[0].find(M + "num").find(M + "f")
    assert inner is not None
    den = inner.find(M + "den")
    assert _mtext(den) == "bx"
    assert len(list(den.iter(M + "sSup"))) == 1


@needs_omml
def test_omml_with_phasor_accepts_protected_script_expression():
    import docx_mathify

    tex = conv(r"a/(b)^\mathrm{x}")
    assert tex == r"\frac{a}{(b)^\mathrm{x}}"
    om = docx_mathify._omml_with_phasor(tex)
    assert len(_direct(om, "f")) == 1
    assert _mtext(om) == "abx"


# ---------------------------------------------------------------------------
# Linearize -> mathify DOCX -> OMML regression on a synthetic document
# ---------------------------------------------------------------------------

@needs_omml
def test_synthetic_docx_mathify_keeps_protected_scripts_as_native_omml(tmp_path):
    from docx import Document
    import docx_mathify

    equations = [
        # Minimal synthetic case: a plain fraction followed by a protected-script fraction.
        r"x=\frac{d}{e}+a/(b)^\mathrm{x}c",
        r"x=a/(b)^\mathrm{x}",
        r"x=a/(b)^\mathrm{x}c",
        r"x=a/(b)^\mathrm{ab}c",
        r"x=a/(b)_\mathrm{x}d",
        r"x=a/(b)^\mathrm{x}_i c",
        r"x=a/(b)^\mathrm{x}/d",
        r"x=a/(b)^\mathrm{x}c+d",
        r"x=a/(b)^\mathrm{x}√c",
        r"x=a/(b)^\text{x}",
        r"x=a/(b)^\text{x}c",
        r"x=a/(b)_\text{x}d",
        r"x=a/(b)^{\mathrm{x}}c",
        # Legacy-compatible fallbacks must remain valid native OMML as well.
        r"x=a/(b)^-1c",
        r"x=a/(b))c",
        r"x=a/(b)'c",
        r"x=a/(b)^{}c",
    ]
    src = tmp_path / "protected-in.docx"
    out = tmp_path / "protected-out.docx"
    report = tmp_path / "protected-report.md"
    doc = Document()
    for equation in equations:
        doc.add_paragraph("$" + equation + "$")
    doc.save(src)

    stats = docx_mathify.mathify(src, out, report, None)
    assert stats.get("failed") == []
    assert stats.get("math_segments") == len(equations)
    assert stats.get("text_scripts", 0) == 0
    assert stats.get("plain_no_layout", 0) == 0
    assert out.is_file()

    with zipfile.ZipFile(out) as zf:
        raw = zf.read("word/document.xml")
    assert b"\x00" not in raw and b"\x02" not in raw
    root = etree.fromstring(raw)
    ns = {
        "w": ("http://schemas.openxmlformats.org/"
              "wordprocessingml/2006/main"),
        "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    }
    assert len(root.xpath("//m:oMath", namespaces=ns)) == len(equations)
    outside = root.xpath("//w:t/text()", namespaces=ns)
    assert all(text.strip() in ("", "$") for text in outside)
    math_texts = root.xpath("//m:t/text()", namespaces=ns)
    assert math_texts
    assert all(
        all(ord(ch) >= 32 for ch in text) for text in math_texts
    )
    assert "转换失败" not in report.read_text(encoding="utf-8")
