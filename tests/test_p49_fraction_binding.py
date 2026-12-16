# -*- coding: utf-8 -*-
r"""P49: a pure numeric coefficient fraction does not swallow implicit factors.

Reported defect (P48 corpus bench §7.3 and a live probe):
E_k=1/2mv^2 used to convert to E_{k}=\frac{1}{2mv^{2}}, changing one half
times m v squared into one over two m v squared.  x=1/2at^2 and 1/2ρv² had
the same problem because _NUM_RE glues the first ASCII letter to the numeric
denominator atom and _fracify then extended over every adjacent atom.

Expected values in this file are written independently from the requested
semantics (one half times the product of the trailing factors; explicit
denominators remain whole; symbolic quotients keep the existing convention).
They are not captured by running the new implementation.  The frozen-before
vs after comparison lives outside the shipped tests in the project work area;
the tests themselves pin the intended behavior and conservative boundaries.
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


def _direct(el, local_name: str):
    return [c for c in el if c.tag == M + local_name]


# ---------------------------------------------------------------------------
# Reported physics formulas: the coefficient is 1/2; the factors are outside
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("src, expected", [
    # Kinetic energy, ASCII caret and literal Unicode superscript.
    ("E_k=1/2mv^2", r"E_{k}=\frac{1}{2}mv^{2}"),
    ("E_k=1/2mv²", r"E_{k}=\frac{1}{2}mv^{2}"),
    ("E_k=1/2mv_0^2", r"E_{k}=\frac{1}{2}mv_{0}^{2}"),
    ("E_k=1/2mv_0²", r"E_{k}=\frac{1}{2}mv_{0}^{2}"),
    ("E_k=1/2m_0v^2", r"E_{k}=\frac{1}{2}m_{0}v^{2}"),
    ("E_k=1/2m_0v_0^2", r"E_{k}=\frac{1}{2}m_{0}v_{0}^{2}"),
    ("E_k=1/2m₁v²", r"E_{k}=\frac{1}{2}m_{1}v^{2}"),
    ("W=1/2mv²", r"W=\frac{1}{2}mv^{2}"),
    # Elastic potential energy and Hooke-type factors.
    ("E_p=1/2kx^2", r"E_{p}=\frac{1}{2}kx^{2}"),
    ("E_p=1/2kx²", r"E_{p}=\frac{1}{2}kx^{2}"),
    ("E_p=1/2k(Δx)^2", r"E_{p}=\frac{1}{2}k(\Delta x)^{2}"),
    ("W=1/2kx^2", r"W=\frac{1}{2}kx^{2}"),
    ("1/2kA^2", r"\frac{1}{2}kA^{2}"),
    # Kinematics (including a spaced factor already attached to the coefficient).
    ("x=1/2at^2", r"x=\frac{1}{2}at^{2}"),
    ("x=1/2at²", r"x=\frac{1}{2}at^{2}"),
    ("h=1/2gt^2", r"h=\frac{1}{2}gt^{2}"),
    ("h=1/2gt²", r"h=\frac{1}{2}gt^{2}"),
    ("s=1/2gt_0^2", r"s=\frac{1}{2}gt_{0}^{2}"),
    ("y=1/2at^2+v_0t", r"y=\frac{1}{2}at^{2}+v_{0}t"),
    ("v_t=v_0+1/2at^2", r"v_{t}=v_{0}+\frac{1}{2}at^{2}"),
    ("x=1/2a t^2", r"x=\frac{1}{2}a t^{2}"),
    # Dynamic pressure / energy density, Greek rho normalized to \rho.
    ("p=1/2ρv^2", r"p=\frac{1}{2}\rho v^{2}"),
    ("p=1/2ρv²", r"p=\frac{1}{2}\rho v^{2}"),
    ("p=1/2ρv_0^2", r"p=\frac{1}{2}\rho v_{0}^{2}"),
    ("1/2ρv_0²", r"\frac{1}{2}\rho v_{0}^{2}"),
    ("1/2ρv^2", r"\frac{1}{2}\rho v^{2}"),
    ("1/2ρv²", r"\frac{1}{2}\rho v^{2}"),
    ("1/2ρv²S", r"\frac{1}{2}\rho v^{2}S"),
    ("1/2ρSCv³", r"\frac{1}{2}\rho SCv^{3}"),
    # Other common numeric coefficients: capacitance/inductance, fields,
    # kinetic theory, geometry, triangle/trapezoid average velocity, trig.
    ("E=1/2CV^2", r"E=\frac{1}{2}CV^{2}"),
    ("E=1/2CU²", r"E=\frac{1}{2}CU^{2}"),
    ("E=1/2LI^2", r"E=\frac{1}{2}LI^{2}"),
    ("E=1/2LI²", r"E=\frac{1}{2}LI^{2}"),
    ("1/2Iω²", r"\frac{1}{2}I\omega^{2}"),
    ("U=1/2ε_0E^2", r"U=\frac{1}{2}\varepsilon_{0}E^{2}"),
    ("u=1/2εE^2", r"u=\frac{1}{2}\varepsilon E^{2}"),
    ("u=1/2μ_0B^2", r"u=\frac{1}{2}\mu_{0}B^{2}"),
    ("E=3/2kT", r"E=\frac{3}{2}kT"),
    ("E=3/2nRT", r"E=\frac{3}{2}nRT"),
    ("Ek=3/2k_BT", r"Ek=\frac{3}{2}k_{B}T"),
    ("W=4/3πr^3", r"W=\frac{4}{3}\pi r^{3}"),
    ("V=4/3πR^3", r"V=\frac{4}{3}\pi R^{3}"),
    ("V=4/3πr³", r"V=\frac{4}{3}\pi r^{3}"),
    ("2/3πr^3", r"\frac{2}{3}\pi r^{3}"),
    ("1/3πr^2h", r"\frac{1}{3}\pi r^{2}h"),
    ("1/3ρgh", r"\frac{1}{3}\rho gh"),
    ("S=1/2ah", r"S=\frac{1}{2}ah"),
    ("S=1/2bh", r"S=\frac{1}{2}bh"),
    ("S=1/2bc sinA", r"S=\frac{1}{2}bc \sin A"),
    ("x=1/2(a+b)h", r"x=\frac{1}{2}(a+b)h"),
    ("s=1/2(v_0+v)t", r"s=\frac{1}{2}(v_{0}+v)t"),
    ("E=1/2mω^2A^2", r"E=\frac{1}{2}m\omega^{2}A^{2}"),
    ("1/2mω^2A^2", r"\frac{1}{2}m\omega^{2}A^{2}"),
    ("P=1/2ρAv^3", r"P=\frac{1}{2}\rho Av^{3}"),
    ("P=1/2ρAv³", r"P=\frac{1}{2}\rho Av^{3}"),
    ("1/2BIL", r"\frac{1}{2}BIL"),
    ("1/2mv^2+1/2kx²", r"\frac{1}{2}mv^{2}+\frac{1}{2}kx^{2}"),
    ("E=1/2m_1v_1^2+1/2m_2v_2^2",
     r"E=\frac{1}{2}m_{1}v_{1}^{2}+\frac{1}{2}m_{2}v_{2}^{2}"),
    ("W=1/2mv²−1/2mu²",
     r"W=\frac{1}{2}mv^{2}-\frac{1}{2}mu^{2}"),
    ("W=1/2mv^2-1/2mu^2",
     r"W=\frac{1}{2}mv^{2}-\frac{1}{2}mu^{2}"),
])
def test_numeric_coefficient_leaves_implicit_factors_outside(src, expected):
    assert conv(src) == expected


# ---------------------------------------------------------------------------
# Numeric spellings, signs, explicit operators and whitespace
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("src, expected", [
    ("0.5/2mv^2", r"\frac{0.5}{2}mv^{2}"),
    ("0.5/2mv²", r"\frac{0.5}{2}mv^{2}"),
    ("1/2.5mv^2", r"\frac{1}{2.5}mv^{2}"),
    ("1.0/2.0mv^2", r"\frac{1.0}{2.0}mv^{2}"),
    ("3.0/4.0kx²", r"\frac{3.0}{4.0}kx^{2}"),
    ("1/2.3mv²", r"\frac{1}{2.3}mv^{2}"),
    ("3/4mv^2", r"\frac{3}{4}mv^{2}"),
    ("1/23mv²", r"\frac{1}{23}mv^{2}"),
    ("12/24mv²", r"\frac{12}{24}mv^{2}"),
    ("10/3mv²", r"\frac{10}{3}mv^{2}"),
    # Unary signs belong to the literal numeric token, numerator or denominator.
    ("-1/2mv^2", r"\frac{-1}{2}mv^{2}"),
    ("−1/2mv^2", r"\frac{-1}{2}mv^{2}"),
    ("+1/2mv^2", r"\frac{+1}{2}mv^{2}"),
    ("-3/4kx^2", r"\frac{-3}{4}kx^{2}"),
    ("1/+2mv^2", r"\frac{1}{+2}mv^{2}"),
    ("1/-2mv^2", r"\frac{1}{-2}mv^{2}"),
    ("1/−2mv^2", r"\frac{1}{-2}mv^{2}"),
    ("1/-2.5mv²", r"\frac{1}{-2.5}mv^{2}"),
    ("-1/-2mv^2", r"\frac{-1}{-2}mv^{2}"),
    # Whitespace already separated operands; the binding now also keeps a
    # spaced trailing factor out when the first factor was glued to the number.
    ("1/2 m v^2", r"\frac{1}{2} m v^{2}"),
    ("1/2m v²", r"\frac{1}{2}m v^{2}"),
    ("1/ 2mv^2", r"\frac{1}{2}mv^{2}"),
    ("1 /2mv^2", r"\frac{1}{2}mv^{2}"),
    ("E_k=1/2 m v^2", r"E_{k}=\frac{1}{2} m v^{2}"),
    # Explicit products/divisions were already outside and stay there.
    ("1/2*mv^2", r"\frac{1}{2}*mv^{2}"),
    ("1/2×mv^2", r"\frac{1}{2}\times mv^{2}"),
    ("1/2·mv^2", r"\frac{1}{2}\cdot mv^{2}"),
    ("1/2÷mv^2", r"\frac{1}{2}\div mv^{2}"),
    (r"1/2\,mv^2", r"\frac{1}{2}\,mv^{2}"),
    ("1/2×1/2", r"\frac{1}{2}\times\frac{1}{2}"),
    ("1/2-3mv^2", r"\frac{1}{2}-3mv^{2}"),
    ("1/2+mv^2", r"\frac{1}{2}+mv^{2}"),
    ("1/2=mv^2", r"\frac{1}{2}=mv^{2}"),
    ("1/2,mv^2", r"\frac{1}{2},mv^{2}"),
    # Units: _unitify runs before _fracify, so unit tails remain units.
    ("1/2J", r"\frac{1}{2}\,\text{J}"),
    ("1/2 m/s", r"\frac{1}{2}\,\text{m/s}"),
    ("E_k=(1/2)mv^2", r"E_{k}=(\frac{1}{2})mv^{2}"),
    ("E_k=1/2*m*v^2", r"E_{k}=\frac{1}{2}*m*v^{2}"),
    ("E_k=1/2·m·v^2", r"E_{k}=\frac{1}{2}\cdot m\cdot v^{2}"),
])
def test_numeric_spellings_and_explicit_boundaries(src, expected):
    assert conv(src) == expected


# ---------------------------------------------------------------------------
# Attached scripts on the numeric denominator/numerator and on factor atoms
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("src, expected", [
    # Flat powers on the explicit numeric coefficient stay in its denominator.
    ("1/2^2mv^2", r"\frac{1}{2^{2}}mv^{2}"),
    ("1/2^2mv²", r"\frac{1}{2^{2}}mv^{2}"),
    ("1/2²mv²", r"\frac{1}{2^{2}}mv^{2}"),
    ("1/2^{2}mv^2", r"\frac{1}{2^{2}}mv^{2}"),
    ("3/2^2mv^2", r"\frac{3}{2^{2}}mv^{2}"),
    ("2^3/4mv^2", r"\frac{2^{3}}{4}mv^{2}"),
    ("1/2^{-2}mv^2", r"\frac{1}{2^{-2}}mv^{2}"),
    ("1/2^{n}mv^2", r"\frac{1}{2^{n}}mv^{2}"),
    ("1/2^mv²", r"\frac{1}{2^{m}}v^{2}"),
    ("1/2_0mv^2", r"\frac{1}{2_{0}}mv^{2}"),
    ("1/2_2mv²", r"\frac{1}{2_{2}}mv^{2}"),
    ("1/2_1mv^2", r"\frac{1}{2_{1}}mv^{2}"),
    ("1/2_mv²", r"\frac{1}{2_{m}}v^{2}"),
    ("1/2^1m^2v^2", r"\frac{1}{2^{1}}m^{2}v^{2}"),
    # Balanced structured scripts are accepted as part of the numeric factor.
    ("1/2^{(2)}mv^2", r"\frac{1}{2^{(2)}}mv^{2}"),
    ("1/2^{[2]}mv²", r"\frac{1}{2^{[2]}}mv^{2}"),
    (r"1/2^{\alpha}mv^2", r"\frac{1}{2^{\alpha}}mv^{2}"),
    (r"1/2^\mathrm{x}mv^2", r"\frac{1}{2^\mathrm{x}}mv^{2}"),
    (r"1/2_\mathrm{x}mv^2", r"\frac{1}{2_\mathrm{x}}mv^{2}"),
    (r"1/2^\text{x}mv^2", r"\frac{1}{2^\text{x}}mv^{2}"),
    (r"1/2^{\mathrm{x}}mv^2", r"\frac{1}{2^{\mathrm{x}}}mv^{2}"),
    (r"1/2_{\mathrm{x}}mv^2", r"\frac{1}{2_{\mathrm{x}}}mv^{2}"),
    # A single unbraced letter is that atom's script; the next letter is a
    # factor.  This is the same script token rule used by final normalization.
    ("1/2^ab", r"\frac{1}{2^{a}}b"),
    ("1/2_ab", r"\frac{1}{2_{a}}b"),
    # Scripts on the factor atoms move outside together with those atoms.
    ("1/2mv_0^2", r"\frac{1}{2}mv_{0}^{2}"),
    ("1/2mv^2_0", r"\frac{1}{2}mv^{2}_{0}"),
    ("1/2mv_0²", r"\frac{1}{2}mv_{0}^{2}"),
    ("1/2m_0v_0^2", r"\frac{1}{2}m_{0}v_{0}^{2}"),
    ("1/2m^2v^2", r"\frac{1}{2}m^{2}v^{2}"),
    ("1/2m^{2}v^2", r"\frac{1}{2}m^{2}v^{2}"),
    ("1/2m^n v^2", r"\frac{1}{2}m^{n} v^{2}"),
    ("1/2m^nv^2", r"\frac{1}{2}m^{n}v^{2}"),
    # Unicode subscripts on factor identifiers normalize or survive cleanly.
    ("1/2m₀v²", r"\frac{1}{2}m_{0}v^{2}"),
    ("1/2v₀t", r"\frac{1}{2}v_{0}t"),
    ("1/2gt₀²", r"\frac{1}{2}gt_{0}^{2}"),
    ("1/2mvₓ²", r"\frac{1}{2}mvₓ^{2}"),
    # Greek commands and protected factor atoms.
    ("1/2ω²r", r"\frac{1}{2}\omega^{2}r"),
    ("1/2Δv²", r"\frac{1}{2}\Delta v^{2}"),
    ("1/2αv²", r"\frac{1}{2}\alpha v^{2}"),
    ("1/2μv²", r"\frac{1}{2}\mu v^{2}"),
    ("1/2σv²", r"\frac{1}{2}\sigma v^{2}"),
    (r"1/2\mathrm{x}v^2", r"\frac{1}{2}\mathrm{x}v^{2}"),
    (r"1/2\text{ab}mv^2", r"\frac{1}{2}\text{ab}mv^{2}"),
])
def test_scripts_and_factors_keep_their_binding(src, expected):
    assert conv(src) == expected


@pytest.mark.parametrize("src, expected", [
    # Parenthesized factors: numeric coefficient first, whole following group
    # outside; nested division still groups the coefficient with its factors.
    ("1/2(m)v^2", r"\frac{1}{2}(m)v^{2}"),
    ("1/2(mv²)", r"\frac{1}{2}(mv^{2})"),
    ("1/2[v]^2", r"\frac{1}{2}[v]^{2}"),
    ("1/2{v}^2", r"\frac{1}{2}{v}^{2}"),
    ("1/2√(b)c", r"\frac{1}{2}\sqrt{b}c"),
    ("1/2√b", r"\frac{1}{2}\sqrt{b}"),
    (r"1/2\frac{a}{b}", r"\frac{1}{2}\frac{a}{b}"),
    ("1/2sin(x)cos(x)", r"\frac{1}{2}\sin(x)\cos(x)"),
    ("1/2cos(x)sin(x)", r"\frac{1}{2}\cos(x)\sin(x)"),
    ("1/2sinx cosx", r"\frac{1}{2}\sin x \cos x"),
    ("1/2sin2θ", r"\frac{1}{2}\sin2\theta"),
    ("1/2m/v", r"\frac{\frac{1}{2}m}{v}"),
    ("1/2mv²/x", r"\frac{\frac{1}{2}mv^{2}}{x}"),
    ("x=(1/2mv^2)/s", r"x=\frac{\frac{1}{2}mv^{2}}{s}"),
    ("v=√(1/2mv^2)", r"v=\sqrt{\frac{1}{2}mv^{2}}"),
])
def test_parentheses_functions_and_nested_quotients(src, expected):
    assert conv(src) == expected


# ---------------------------------------------------------------------------
# Non-regression: explicit denominator groups and symbolic quotients
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("src, expected", [
    # Explicit parentheses keep the whole product in the denominator.
    ("1/(2mv^2)", r"\frac{1}{2mv^{2}}"),
    ("1/(2mv²)", r"\frac{1}{2mv^{2}}"),
    ("1/(2mv_0^2)", r"\frac{1}{2mv_{0}^{2}}"),
    ("1/(2 m v^2)", r"\frac{1}{2 m v^{2}}"),
    ("1/(2πfC)", r"\frac{1}{2\pi fC}"),
    ("f=1/(2π√(LC))", r"f=\frac{1}{2\pi \sqrt{LC}}"),
    ("1/(4πε_0)q/r^2",
     r"\frac{\frac{1}{4\pi \varepsilon_{0}}q}{r^{2}}"),
    ("1/(2)^2mv^2", r"\frac{1}{(2)^{2}}mv^{2}"),
    ("1/(2)mv^2", r"\frac{1}{2}mv^{2}"),
    ("1/(2π)√(k/m)", r"\frac{1}{2\pi}\sqrt{\frac{k}{m}}"),
    ("a/(b)c", r"\frac{a}{b}c"),
    # Ordinary symbolic fractions and electrical/power identities are untouched.
    ("a/b", r"\frac{a}{b}"),
    ("v=s/t", r"v=\frac{s}{t}"),
    ("a=Δv/t", r"a=\frac{\Delta v}{t}"),
    ("R=U/I", r"R=\frac{U}{I}"),
    ("P=I^2R", r"P=I^{2}R"),
    ("P=U^2/R", r"P=\frac{U^{2}}{R}"),
    ("P=U²/R", r"P=\frac{U^{2}}{R}"),
    ("ρ=m/V", r"\rho =\frac{m}{V}"),
    ("Gm_1m_2/r^2", r"\frac{Gm_{1}m_{2}}{r^{2}}"),
    ("a/bc", r"\frac{a}{bc}"),
    # Symbolic numerator with a numeric leading denominator factor keeps the
    # old whole-denominator convention; only a pure numeric numerator is in
    # scope for the new coefficient split.
    ("a/2mv^2", r"\frac{a}{2mv^{2}}"),
    ("a/2(b)c", r"\frac{a}{2(b)c}"),
    ("a/2√(b)c", r"\frac{a}{2\sqrt{b}c}"),
    ("a/2(b)(c)d", r"\frac{a}{2(b)(c)d}"),
    ("ω_n/2ζ", r"\frac{\omega_{n}}{2\zeta}"),
    ("π/2mv^2", r"\frac{\pi}{2mv^{2}}"),
    ("2a/2mv^2", r"\frac{2a}{2mv^{2}}"),
    ("v_0/2mv^2", r"\frac{v_{0}}{2mv^{2}}"),
    (r"a/\sin(x)y", r"\frac{a}{\sin(x)y}"),
    (r"a/\cos(x)d", r"\frac{a}{\cos(x)d}"),
    ("λ=ln2/t_{1/2}", r"\lambda =\frac{\ln2}{t_{1/2}}"),
])
def test_explicit_and_symbolic_conventions_do_not_regress(src, expected):
    assert conv(src) == expected


# ---------------------------------------------------------------------------
# Ambiguities and conservative fallbacks (documented, not claimed as CAS)
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("src, expected", [
    # A plain slash before a Greek/product tail is read mechanically as the
    # numeric coefficient first.  Authors who mean the whole tail as a
    # reciprocal must parenthesize it (the explicit controls above stay old).
    ("1/2πfC", r"\frac{1}{2}\pi fC"),
    ("1/4πε_0", r"\frac{1}{4}\pi \varepsilon_{0}"),
    ("k=1/4πε_0", r"k=\frac{1}{4}\pi \varepsilon_{0}"),
    ("F=1/4πε_0·q_1q_2/r^2",
     r"F=\frac{1}{4}\pi \varepsilon_{0}\cdot\frac{q_{1}q_{2}}{r^{2}}"),
])
def test_unparenthesized_greek_tail_follows_coefficient_precedence(src, expected):
    assert conv(src) == expected


@pytest.mark.parametrize("src, expected", [
    # Scientific-looking glued e/E is lexically ambiguous. Keep old grouping.
    ("1/2e3", r"\frac{1}{2e3}"),
    ("1/2e3mv²", r"\frac{1}{2e3mv^{2}}"),
    ("1/2E3", r"\frac{1}{2E3}"),
    ("1/2E3mv²", r"\frac{1}{2E3mv^{2}}"),
    # Legacy tokenizer treats +3/-3 as binary operators, not as an exponent;
    # neither the old nor the new rule turns these into a formatted exponent.
    ("1/2e+3mv²", r"\frac{1}{2e}+3mv^{2}"),
    ("1/2e-3mv²", r"\frac{1}{2e}-3mv^{2}"),
    # A variable e with an explicit power/subscript is not the glued digit guard.
    ("1/2e^3", r"\frac{1}{2}e^{3}"),
    ("1/2e_0v^2", r"\frac{1}{2}e_{0}v^{2}"),
    ("1/2e", r"\frac{1}{2}e"),
    ("1/2e^2", r"\frac{1}{2}e^{2}"),
    ("1/2E^2", r"\frac{1}{2}E^{2}"),
    # Unbraced signed / multi-character numeric exponents: old normalizer
    # groups the whole run, so the coefficient rule declines and preserves it.
    ("1/2^-2mv²", r"\frac{1}{2^{-2}mv^{2}}"),
    ("1/2^+2mv²", r"\frac{1}{2^{+2}mv^{2}}"),
    ("1/2^-1mv²", r"\frac{1}{2^{-1}mv^{2}}"),
    ("1/2^12mv²", r"\frac{1}{2^{12}mv^{2}}"),
    ("1/2_12mv²", r"\frac{1}{2_{12}mv^{2}}"),
    ("1/2^1.5mv²", r"\frac{1}{2^{1.5}mv^{2}}"),
    (r"1/2^\alpha mv^2", r"\frac{1}{2^\alpha} mv^{2}"),
    # Empty/unbalanced script braces are malformed input, not a new boundary.
    ("1/2^{}mv²", r"\frac{1}{2^{}mv^{2}}"),
    ("1/2^{ }mv²", r"\frac{1}{2^{}mv^{2}}"),
    ("1/2^{{}}mv²", r"\frac{1}{2^{{}}mv^{2}}"),
    ("1/2^{(}mv²", r"\frac{1}{2^{(}mv^{2}}"),
    ("1/2^{2]}mv²", r"\frac{1}{2^{2]}mv^{2}}"),
    ("1/2__mv²", r"\frac{1}{2__{m}v^{2}}"),
    ("1/2^^mv²", r"\frac{1}{2^^{m}v^{2}}"),
])
def test_ambiguous_scripts_and_scientific_like_tails_keep_legacy(src, expected):
    assert conv(src) == expected


@pytest.mark.parametrize("src, expected", [
    # Unsupported denominator spellings do not activate the numeric split.
    ("1/[2]mv^2", r"\frac{1}{[2]mv^{2}}"),
    ("1/{2}mv^2", r"\frac{1}{{2}mv^{2}}"),
    ("1/（2）mv^2", r"\frac{1}{（2）mv^{2}}"),
    # Leading-dot decimals are outside the numeric literal contract.
    (".5/2mv^2", r"\frac{.5}{2mv^{2}}"),
    ("1/.5mv^2", r"\frac{1}{.5mv^{2}}"),
    # The implicit-factor start test is ASCII/control-command based; a raw CJK
    # factor is not recognized here and stays under the old convention.
    ("1/2速度²", r"\frac{1}{2速度^{2}}"),
    # Continuous division is left-associative old behavior, not flattened.
    ("1/2/3", r"\frac{\frac{1}{2}}{3}"),
    ("1/2/3mv^2", r"\frac{\frac{1}{2}}{3mv^{2}}"),
    ("1/2/mv^2", r"\frac{\frac{1}{2}}{mv^{2}}"),
    ("1/2^2/mv²", r"\frac{\frac{1}{2^{2}}}{mv^{2}}"),
    # Immediate malformed punctuation does not open a trailing implicit factor.
    ("1/2)", r"\frac{1}{2)}"),
    ("1/2'mv^2", r"\frac{1}{2'mv^{2}}"),
    ("1/2%mv^2", r"\frac{1}{2%mv^{2}}"),
    ("1/2。", r"\frac{1}{2。}"),
    # After a plausible factor atom, trailing visible punctuation is outside;
    # it is neither deleted nor silently treated as part of the denominator.
    ("1/2mv^2)", r"\frac{1}{2}mv^{2})"),
    ("1/2mv^2'", r"\frac{1}{2}mv^{2}'"),
    ("1/2mv^2,", r"\frac{1}{2}mv^{2},"),
    ("1/2mv^2.", r"\frac{1}{2}mv^{2}."),
    ("1/2mv^2。", r"\frac{1}{2}mv^{2}。"),
    ("1/2mv^2，", r"\frac{1}{2}mv^{2}，"),
    ("1/2mv²%", r"\frac{1}{2}mv^{2}%"),
    # Empty delimiter tokens are malformed but remain visible; they are not
    # repaired or validated by this narrow coefficient rule.
    ("1/2()mv²", r"\frac{1}{2}()mv^{2}"),
    ("1/2[ ]mv²", r"\frac{1}{2}[ ]mv^{2}"),
    ("1/2{}mv²", r"\frac{1}{2}{}mv^{2}"),
])
def test_unsupported_and_malformed_forms_are_explicit(src, expected):
    assert conv(src) == expected


# ---------------------------------------------------------------------------
# Narrow helper contracts
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("text, expected", [
    ("2", ("2", "")),
    ("02m", ("02", "m")),
    ("+3x", ("+3", "x")),
    ("-2k", ("-2", "k")),
    ("2.5m", ("2.5", "m")),
    ("2m_0^2", ("2", "m_0^2")),
    ("2^2", ("2^2", "")),
    ("2^{2}", ("2^{2}", "")),
    ("2^a", ("2^a", "")),
    ("2_0", ("2_0", "")),
    ("2^{-2}", ("2^{-2}", "")),
    ("2^{(2)}", ("2^{(2)}", "")),
    ("2^{[2]}", ("2^{[2]}", "")),
    (r"2^{\mathrm{x}}", (r"2^{\mathrm{x}}", "")),
    ("2^\x000\x00", ("2^\x000\x00", "")),
    ("2_\x020\x02", ("2_\x020\x02", "")),
    ("2e", ("2", "e")),
    ("2e^2", ("2", "e^2")),
    ("2\\rho", ("2", "\\rho")),
    ("2sin", ("2", "sin")),
])
def test_numeric_factor_prefix_valid_contract(text, expected):
    assert L._numeric_factor_prefix(text) == expected


@pytest.mark.parametrize("text", [
    "", "abc", ".5m", "−2m", "2^", "2_", "2^-2", "2^+2",
    "2^{}", "2^{ }", "2^{{}}", "2^{(}", "2^{2]}", "2__", "2^^",
    "2^\x00", "2^\x000",
])
def test_numeric_factor_prefix_rejects_incomplete_or_unsupported(text):
    assert L._numeric_factor_prefix(text) is None


@pytest.mark.parametrize("text", [
    "m", "v^{2}", "\\rho", "\\sqrt{b}", "(m)", "[v]", "{v}",
    "\x000\x00", "\x020\x02",
])
def test_implicit_factor_start_accepts_normalized_factor_atoms(text):
    assert L._is_implicit_factor_start(text) is True


@pytest.mark.parametrize("text", [
    "", "2", "2m", "0", "ρ", "速度", "²", ")", "]", "}",
    "'", ",", ".", "。", "%", ":", "=", "×", "·",
])
def test_implicit_factor_start_rejects_numbers_punctuation_and_raw_cjk(text):
    assert L._is_implicit_factor_start(text) is False


def test_split_atoms_still_glues_first_letter_to_denominator_number():
    # This is the lexical premise of the P49 split: the m is inside atom 2m,
    # then detached as the returned suffix while the denominator stays 2.
    assert L._split_atoms("1/2mv^2") == [
        ("atom", "1"), ("op", "/"), ("atom", "2m"), ("atom", "v^2"),
    ]
    assert L._numeric_factor_prefix("2m") == ("2", "m")


# ---------------------------------------------------------------------------
# Native OMML: the fraction denominator contains the number, not the factors
# ---------------------------------------------------------------------------

@needs_omml
@pytest.mark.parametrize("src, num, den, tail_chars", [
    ("1/2mv^2", "1", "2", "mv2"),
    ("1/2mv²", "1", "2", "mv2"),
    ("E_k=1/2mv^2", "1", "2", "mv2"),
    ("x=1/2at^2", "1", "2", "at2"),
    ("h=1/2gt^2", "1", "2", "gt2"),
    ("p=1/2ρv²", "1", "2", "ρv2"),
    ("E_p=1/2k(Δx)^2", "1", "2", "kΔx2"),
    ("3/2kT", "3", "2", "kT"),
    ("-1/2mv^2", "-1", "2", "mv2"),
])
def test_omml_coefficient_denominator_has_only_the_number(
        src, num, den, tail_chars):
    root = math_omml.latex_to_omml_lxml(conv(src))
    fracs = _direct(root, "f")
    assert len(fracs) == 1
    outer = fracs[0]
    assert _mtext(outer.find(M + "num")).replace("\u2212", "-") == num
    den_el = outer.find(M + "den")
    assert _mtext(den_el) == den
    assert den_el.find(".//" + M + "sSup") is None
    children = list(root)
    after = children[children.index(outer) + 1:]
    tail = "".join(_mtext(child) for child in after)
    assert all(ch in tail for ch in tail_chars)
    assert tail
    # The square on v (or t) is a top-level superscript after the fraction.
    # Element.find(".//m:sSup") does not match the context node itself, so a
    # direct m:sSup child must be recognized by tag as well as descendants.
    if "^" in src or "²" in src:
        assert any(child.tag == M + "sSup"
                   or child.find(".//" + M + "sSup") is not None
                   for child in after)


@needs_omml
def test_omml_scripted_numeric_denominator_keeps_script_but_not_factors():
    root = math_omml.latex_to_omml_lxml(conv("1/2^2mv^2"))
    fracs = _direct(root, "f")
    assert len(fracs) == 1
    outer = fracs[0]
    assert _mtext(outer.find(M + "num")) == "1"
    den = outer.find(M + "den")
    assert _mtext(den) == "22"
    assert list(den.iter(M + "sSup"))
    assert "m" not in _mtext(den) and "v" not in _mtext(den)
    after = list(root)[list(root).index(outer) + 1:]
    tail = "".join(_mtext(child) for child in after)
    assert tail == "mv2"
    assert any(child.tag == M + "sSup"
               or child.find(".//" + M + "sSup") is not None
               for child in after)


@needs_omml
@pytest.mark.parametrize("src, num, den", [
    ("1/(2mv^2)", "1", "2mv2"),
    ("a/2mv^2", "a", "2mv2"),
    ("v=s/t", "s", "t"),
    ("P=U²/R", "U2", "R"),
])
def test_omml_explicit_or_symbolic_controls_stay_whole(src, num, den):
    root = math_omml.latex_to_omml_lxml(conv(src))
    fracs = _direct(root, "f")
    assert len(fracs) == 1
    outer = fracs[0]
    assert _mtext(outer.find(M + "num")) == num
    assert _mtext(outer.find(M + "den")) == den
    after = list(root)[list(root).index(outer) + 1:]
    assert "".join(_mtext(child) for child in after) == ""


# ---------------------------------------------------------------------------
# Synthetic physics examples through docx_mathify -> native OMML + TeX manifest
# ---------------------------------------------------------------------------

@needs_omml
def test_synthetic_docx_mathify_keeps_physics_factors_with_the_fraction(tmp_path):
    from docx import Document
    import docx_mathify

    # (linear input, expected LaTeX recorded by mathify, expected native
    # denominator text, expected text after the top-level fraction).
    expected = [
        ("E_k=1/2mv^2", r"E_{k}=\frac{1}{2}mv^{2}", "2", "mv2"),
        ("E_p=1/2kx^2", r"E_{p}=\frac{1}{2}kx^{2}", "2", "kx2"),
        ("x=1/2at^2", r"x=\frac{1}{2}at^{2}", "2", "at2"),
        ("p=1/2ρv²", r"p=\frac{1}{2}\rho v^{2}", "2", "ρv2"),
        ("s=1/2gt_0^2", r"s=\frac{1}{2}gt_{0}^{2}", "2", "gt02"),
        ("x=1/2^2mv^2", r"x=\frac{1}{2^{2}}mv^{2}", "22", "mv2"),
        ("x=1/(2mv^2)", r"x=\frac{1}{2mv^{2}}", "2mv2", ""),
        ("v=s/t", r"v=\frac{s}{t}", "t", ""),
        ("P=U²/R", r"P=\frac{U^{2}}{R}", "R", ""),
        ("x=a/2mv^2", r"x=\frac{a}{2mv^{2}}", "2mv2", ""),
    ]
    src = tmp_path / "frac-binding-in.docx"
    out = tmp_path / "frac-binding-out.docx"
    report = tmp_path / "frac-binding-report.md"
    tex = tmp_path / "frac-binding-formulas.tex"
    doc = Document()
    for equation, _latex, _den, _tail in expected:
        doc.add_paragraph("$" + equation + "$")
    doc.save(src)

    stats = docx_mathify.mathify(src, out, report, tex)
    assert stats.get("failed") == []
    assert stats.get("math_segments") == len(expected)
    assert stats.get("text_scripts", 0) == 0
    assert stats.get("plain_no_layout", 0) == 0
    assert out.is_file() and report.is_file() and tex.is_file()

    tex_text = tex.read_text(encoding="utf-8")
    report_text = report.read_text(encoding="utf-8")
    for _equation, latex, _den, _tail in expected:
        assert "\\[" + latex + "\\]" in tex_text, latex
        assert latex in report_text, latex
    assert r"E_{k}=\frac{1}{2mv^{2}}" not in tex_text
    assert "转换失败" not in report_text

    with zipfile.ZipFile(out) as zf:
        raw = zf.read("word/document.xml")
    assert b"\x00" not in raw and b"\x02" not in raw
    root = etree.fromstring(raw)
    ns = {
        "w": ("http://schemas.openxmlformats.org/"
              "wordprocessingml/2006/main"),
        "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    }
    math_nodes = root.xpath("//m:oMath", namespaces=ns)
    assert len(math_nodes) == len(expected)
    outside = root.xpath("//w:t/text()", namespaces=ns)
    assert all(text.strip() in ("", "$") for text in outside)
    math_texts = root.xpath("//m:t/text()", namespaces=ns)
    assert math_texts
    assert all(all(ord(ch) >= 32 for ch in text) for text in math_texts)

    for node, (equation, _latex, den_text, tail_text) in zip(math_nodes, expected):
        fracs = _direct(node, "f")
        assert len(fracs) == 1, equation
        frac = fracs[0]
        den = frac.find(M + "den")
        assert _mtext(den) == den_text, equation
        after = list(node)[list(node).index(frac) + 1:]
        assert "".join(_mtext(child) for child in after) == tail_text, equation
        if equation in ("E_k=1/2mv^2", "x=1/2at^2"):
            assert _mtext(frac.find(M + "num")) == "1"
            assert den.find(".//" + M + "sSup") is None
            assert any(child.tag == M + "sSup"
                       or child.find(".//" + M + "sSup") is not None
                       for child in after)
        if equation == "x=1/(2mv^2)":
            assert den.find(".//" + M + "sSup") is not None
        if equation == "x=1/2^2mv^2":
            assert den.find(".//" + M + "sSup") is not None
            assert "m" not in _mtext(den) and "v" not in _mtext(den)
    # Final Word package is readable again by python-docx.
    assert len(Document(str(out)).paragraphs) >= len(expected)
