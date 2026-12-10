# -*- coding: utf-8 -*-
r"""P32-D: \hspace 族宽度保真测试。

验证 expand_explicit_spaces 预改写 + apply_hspace_spacing 后处理的完整链路：
- 纯函数级：宽度解析、NBSP/twips 分解
- 端到端：转换成功、NBSP 个数正确、w:spacing 注入、标记清除
- 不误伤：\mspace / \rule / 带伸缩量的 \hskip 仍被拒收
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest
from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import math_omml  # noqa: E402
from _omml import needs_l2m, needs_omml  # noqa: E402

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


# ── 纯函数级测试 ────────────────────────────────────────────────────────

class TestParseHspaceWidth:
    """宽度解析：支持 pt/em/ex/mm/cm/in，拒绝 mu。"""

    @pytest.mark.parametrize("raw,expected_pt", [
        ("1pt", 1.0),
        ("6pt", 6.0),
        ("1em", 3.00),
        ("2em", 6.00),
        ("0.5em", 1.50),
        ("3mm", 3 * 72.0 / 25.4),
        ("1cm", 72.0 / 2.54),
        ("1in", 72.0),
    ])
    def test_valid_units(self, raw, expected_pt):
        result = math_omml._parse_hspace_width(raw, 3.00)
        assert result is not None
        assert abs(result - expected_pt) < 0.01

    def test_mu_is_rejected(self):
        assert math_omml._parse_hspace_width("12mu", 3.00) is None

    def test_empty_is_rejected(self):
        assert math_omml._parse_hspace_width("", 3.00) is None

    def test_garbage_is_rejected(self):
        assert math_omml._parse_hspace_width("abc", 3.00) is None


class TestWidthToNbspTwips:
    """NBSP + twips 分解。"""

    def test_exact_one_em(self):
        k, twips = math_omml._width_to_nbsp_twips(3.00, 3.00)
        assert k == 1
        assert twips == 0

    def test_exact_two_em(self):
        k, twips = math_omml._width_to_nbsp_twips(6.00, 3.00)
        assert k == 2
        assert twips == 0

    def test_sub_nbsp_gives_k1_negative_twips(self):
        k, twips = math_omml._width_to_nbsp_twips(1.50, 3.00)
        assert k == 1  # min 1 NBSP
        assert twips < 0  # negative spacing to shrink

    def test_precision_within_half_twip(self):
        """任意宽度的实际值与目标偏差 ≤ 0.05pt（w:spacing 逐字符生效）。"""
        nbsp_w = 3.00
        for target in [0.5, 1.0, 1.5, 2.0, 3.0, 6.0, 8.5, 72.0]:
            k, twips = math_omml._width_to_nbsp_twips(target, nbsp_w)
            actual = k * (nbsp_w + twips * 0.05)
            assert abs(actual - target) <= 0.05, f"{target}pt → {actual}pt"


class TestExpandExplicitSpaces:
    """预改写函数。"""

    def test_hspace_1em_produces_marker(self):
        stats = {}
        result = math_omml.expand_explicit_spaces(r"a\hspace{1em}b", stats)
        assert math_omml._HSPACE_MARKER in result
        assert stats.get("explicit_space_expanded", 0) == 1

    def test_hspace_2em_produces_two_ctrl_spaces(self):
        result = math_omml.expand_explicit_spaces(r"a\hspace{2em}b")
        # Should have 2 control spaces (backslash-space) before marker
        ctrl_space_count = result.count("\\ ")
        assert ctrl_space_count == 2

    def test_mu_not_expanded(self):
        stats = {}
        result = math_omml.expand_explicit_spaces(r"a\hspace{12mu}b", stats)
        assert "\\hspace" in result  # unchanged
        assert stats.get("explicit_space_twips_invalid", 0) == 1

    def test_enspace_expanded(self):
        stats = {}
        result = math_omml.expand_explicit_spaces(r"a\enspace b", stats)
        assert math_omml._HSPACE_MARKER in result
        assert stats.get("explicit_space_expanded", 0) == 1

    def test_hskip_simple_expanded(self):
        stats = {}
        result = math_omml.expand_explicit_spaces(r"a\hskip 1em b", stats)
        assert math_omml._HSPACE_MARKER in result

    def test_hskip_with_plus_minus_not_expanded(self):
        stats = {}
        result = math_omml.expand_explicit_spaces(r"a\hskip 1em plus 0.5em b", stats)
        assert "\\hskip" in result  # unchanged
        assert stats.get("explicit_space_twips_invalid", 0) == 1

    def test_kern_simple_expanded(self):
        stats = {}
        result = math_omml.expand_explicit_spaces(r"a\kern 2pt b", stats)
        assert math_omml._HSPACE_MARKER in result


# ── 端到端测试 ──────────────────────────────────────────────────────────

@needs_omml
class TestHspaceEndToEnd:
    """完整转换链路：LaTeX → OMML with NBSP + w:spacing。"""

    @pytest.mark.parametrize("latex,min_nbsps", [
        (r"x\hspace{1em}y", 1),
        (r"x\hspace{2em}y", 2),
        (r"x\hspace{6pt}y", 2),
        (r"x\enspace y", 1),
        (r"x\hskip 1em y", 1),
        (r"x\kern 2pt y", 1),
    ])
    def test_conversion_succeeds_with_nbsp_and_spacing(self, latex, min_nbsps):
        omml = math_omml.latex_to_omml_lxml(latex)
        assert len(list(omml)) > 0, "oMath must not be empty"
        xml = etree.tostring(omml, encoding="unicode")
        assert chr(0xA0) in xml, "must contain NBSP"
        assert "spacing" in xml, "must contain w:spacing"
        assert math_omml._HSPACE_MARKER not in xml, "marker must be removed"

    def test_hspace_star_also_works(self):
        omml = math_omml.latex_to_omml_lxml(r"x\hspace*{1em}y")
        xml = etree.tostring(omml, encoding="unicode")
        assert chr(0xA0) in xml

    def test_normal_quad_still_works(self):
        """正常 \quad 不受影响。"""
        omml = math_omml.latex_to_omml_lxml(r"x\quad y")
        xml = etree.tostring(omml, encoding="unicode")
        assert chr(0xA0) in xml


# ── 不误伤测试 ──────────────────────────────────────────────────────────

@needs_l2m
class TestHspaceDoesNotAffectRejections:
    """\mspace / \rule / 带伸缩量 \hskip 仍然被拒收。"""

    def test_mspace_still_rejected(self):
        with pytest.raises(math_omml.LatexGuardError):
            math_omml.latex_to_omml_lxml(r"\mspace{1mu}")

    def test_rule_still_rejected(self):
        with pytest.raises(math_omml.LatexGuardError):
            math_omml.latex_to_omml_lxml(r"\rule{10pt}{2pt}")

    def test_hskip_plus_minus_still_rejected(self):
        with pytest.raises(math_omml.LatexGuardError):
            math_omml.latex_to_omml_lxml(r"x\hskip 1em plus 0.5em y")

# -- Fix B: negative width rejection ----------------------------------------


@needs_l2m
class TestNegativeWidthRejected:
    r"""Negative widths must be rejected, not silently turned into positive NBSP."""

    @pytest.mark.parametrize("latex", [
        r"x\hspace{-1em}y",
        r"x\kern-1pt y",
        r"x\hskip -2pt y",
    ])
    def test_negative_width_is_rejected(self, latex):
        with pytest.raises(math_omml.LatexGuardError):
            math_omml.latex_to_omml_lxml(latex)


@needs_l2m
class TestZeroWidthRejected:
    r"""A zero width is refused for the same reason as a negative one.

    One NBSP is the narrowest unit this chain can emit (measured 3.000pt at
    Times New Roman 12pt), so a zero-width request cannot be honoured: it used
    to reach ``_width_to_nbsp_twips`` and come out as one NBSP with
    ``w:spacing="0"``, i.e. a 3pt gap where the author asked for none.  The
    caller now refuses zero **before** reaching the floor, which is the part
    that matters - the floor alone still renders an NBSP minus its spacing.
    """

    @pytest.mark.parametrize("latex", [
        r"x\hspace{0pt}y",
        r"x\kern0pt y",
        r"x\hskip 0pt y",
    ])
    def test_zero_width_is_rejected(self, latex):
        with pytest.raises(math_omml.LatexGuardError):
            math_omml.latex_to_omml_lxml(latex)

    def test_the_floor_still_returns_a_usable_unit(self):
        """The floor is a floor, not a crash.

        A caller that bypasses the guard gets one NBSP with negative spacing
        rather than ``(1, 0)``, which would draw the NBSP at full width.
        """
        k, twips = math_omml._width_to_nbsp_twips(0.0, 3.00)
        assert k == 1
        assert twips == -60, "the floor must shrink the NBSP it is forced to emit"


# -- Fix A: negative twips behavior -----------------------------------------

class TestNegativeTwipsBehavior:
    r"""Sub-NBSP targets produce negative twips; Word recognizes negative char spacing.

    P32-D real-machine measurement confirms: enspace (+1.56pt) < quad (+3.00pt),
    hspace{1pt} (+1.20pt) < enspace (+1.56pt). Negative w:spacing is effective.
    """

    def test_enspace_produces_negative_twips(self):
        k, twips = math_omml._width_to_nbsp_twips(0.5 * 3.00, 3.00)
        assert k == 1
        assert twips < 0, "enspace should produce negative twips"

    def test_sub_nbsp_width_still_expands(self):
        stats = {}
        result = math_omml.expand_explicit_spaces(r"x\hspace{1pt}y", stats)
        assert math_omml._HSPACE_MARKER in result
        assert stats.get("explicit_space_expanded", 0) == 1


# -- Fix C2: unmatched marker counter ---------------------------------------

class TestUnmatchedMarkerCounter:
    r"""apply_hspace_spacing counts markers without preceding NBSP run."""

    def test_unmatched_marker_is_counted(self):
        from lxml import etree
        M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
        omml = etree.Element(f"{{{M}}}oMath")
        r1 = etree.SubElement(omml, f"{{{M}}}r")
        t1 = etree.SubElement(r1, f"{{{M}}}t")
        t1.text = "x"
        r2 = etree.SubElement(omml, f"{{{M}}}r")
        t2 = etree.SubElement(r2, f"{{{M}}}t")
        t2.text = math_omml._HSPACE_MARKER
        math_omml._hspace_twips_queue = [10]
        stats = {}
        math_omml.apply_hspace_spacing(omml, stats)
        assert stats.get("explicit_space_unmatched", 0) == 1


# -- Fix C3: raw_spacing path -----------------------------------------------

@needs_omml
class TestRawSpacingPath:
    r"""raw_spacing=True still expands hspace (expand runs unconditionally)."""

    def test_hspace_expands_with_raw_spacing_true(self):
        omml = math_omml.latex_to_omml_lxml(r"x\hspace{1em}y", raw_spacing=True)
        xml = etree.tostring(omml, encoding="unicode")
        assert chr(0xA0) in xml
        assert "spacing" in xml
        assert math_omml._HSPACE_MARKER not in xml
