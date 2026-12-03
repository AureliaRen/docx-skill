# -*- coding: utf-8 -*-
r"""P36-A：间距别名（\medspace / \thickspace / 三条 \neg*）+ 裸 ~，两条链同口径。

## 覆盖什么

数学族里照教材抄就会撞上的六种写法：

====================  =============  ======================================
命令                   LaTeX 宽度     本链产物（两条链一致）
====================  =============  ======================================
``\medspace``         3mu            1 个 NBSP
``\thickspace``       5mu            1 个 NBSP
``\negthinspace``     −3mu           1 个 NBSP（与 ``\!`` 同产物）
``\negmedspace``      −4mu           1 个 NBSP（与 ``\!`` 同产物）
``\negthickspace``    −5mu           1 个 NBSP（与 ``\!`` 同产物）
裸 ``~``              不断行空格      1 个 NBSP
====================  =============  ======================================

改动前的实测（P36-A 开工时）：五条命令被 ``keep_spacing()`` 原样放过 → latex2mathml
把 ``\medspaceb`` 整串当 ``<mi>`` 字面量 → MML2OMML 搬进 ``<m:t>`` → 层 2 残留检测
抛 ``LatexGuardError``，**整条公式**炸掉；裸 ``~`` 在批量链 ``_latex_to_pieces()``
里落成字面 ``~``（``_PLAIN_CMD[r"~"]`` 是死映射，分片只认反斜杠命令），在单条链
则由 latex2mathml 顺手转成 NBSP —— 两条链分叉。

## 为什么两条链必须一起改

P30（``\qquad``）与 P35-A（``\!``）都出现过「只改一条链、另一条静止」，同源
文本两种产物。所以本文件的主判据是 **parity**：``keep_spacing()`` 产出的控制
空格展开成 NBSP 之后，必须与 ``docx_mathify._latex_to_pieces()`` 的纯文字产物
逐字节相等。

## 口径（P36-A 定稿，改之前先读报告）

* 三条 ``\neg*`` 与 ``\!`` 同产物（P35-A 已定：OMML 没有负间距原语），stats 记
  ``negspace_as_thin_space``；
* ``\medspace`` / ``\thickspace`` 各落 **1 个** NBSP，不做「NBSP + ``w:spacing``」
  精确宽度。理由两条：① 本链早已把 ``\,``(3mu) / ``\:``(4mu) / ``\;``(5mu) 统一
  标定成 1 个 NBSP（3.0pt @TNR 12pt），只给新别名做精确宽度会让**同一个 LaTeX
  宽度因拼写不同而分叉**；② 批量纯文字链只有字符、没有 ``w:spacing``，精确宽度
  必然破坏 parity。精度损失（3mu@12pt = 40 twips = 2pt 交付成 3pt；5mu = 66.7
  twips = 3.33pt 交付成 3pt）记在 ``docs/reports/P36-A-SPACING-ALIASES.md``。

## 门控

前半（``keep_spacing()`` / ``_latex_to_pieces()``）是纯函数，**零门控**；后半要过
latex2mathml + MML2OMML.XSL，逐条 ``@needs_omml``（单一来源 ``tests/_omml.py``）。
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

import docx_mathify  # noqa: E402
import math_omml  # noqa: E402
from _omml import needs_omml  # noqa: E402

#: 不换行空格：控制空格经 latex2mathml 落成的字符，也是批量链 _PLAIN_CMD 的值。
NBSP = "\u00a0"
#: 控制空格的源码形态（反斜杠 + 空格），keep_spacing 的产物单位。
CTRL = "\\ "

#: 与 \! 同产物的负间距别名（P36-A 按 P35-A 口径扩表）。
NEG_ALIASES = (r"\negthinspace", r"\negmedspace", r"\negthickspace")
#: 正间距别名：medspace 与 \, 同为 3mu，thickspace 与 \; 同为 5mu。
POS_ALIASES = (r"\medspace", r"\thickspace")
#: 五条命令 + 裸 ~：两条链的覆盖全集。
ALL_CASES = NEG_ALIASES + POS_ALIASES + (r"~",)

#: 每条与谁同宽（含裸 ~）—— 用来钉「同一 LaTeX 宽度不因拼写分叉」。
WIDTH_TWIN = {
    r"\negthinspace": r"\!",
    r"\negmedspace": r"\!",
    r"\negthickspace": r"\!",
    r"\medspace": r"\,",
    r"\thickspace": r"\;",
    r"~": r"\,",
}


def _q(tag: str) -> str:
    return "{%s}%s" % (math_omml.M_NS, tag)


def _texts(el) -> list:
    return [t.text or "" for t in el.iter(_q("t"))]


def _spaced(cmd: str) -> str:
    """把命令插进两个标识符之间：拿空格只能靠命令本身。"""
    return "a%sb" % cmd


def _plain(latex: str) -> str:
    """批量入口的纯文字产物（只查 _PLAIN_CMD，不进 XSLT）。"""
    pieces = docx_mathify._latex_to_pieces(latex)
    assert pieces is not None, "_latex_to_pieces 不认识这条输入：%r" % (latex,)
    return "".join(text for text, _vert in pieces)


# ── (1) 单条链：keep_spacing 的改写表（零门控）────────────────────────


@pytest.mark.parametrize("cmd", POS_ALIASES)
def test_keep_spacing_pos_alias_is_one_control_space(cmd):
    r"""\medspace / \thickspace 各落一个控制空格（不是零个、也不是两个）。"""
    out = math_omml.keep_spacing(_spaced(cmd))
    assert out == "a\\ b", "%s 改写结果不对：%r" % (cmd, out)
    assert cmd[1:] not in out, "改写后仍残留命令名：%r" % (out,)


@pytest.mark.parametrize("cmd", NEG_ALIASES)
def test_keep_spacing_neg_alias_is_one_control_space(cmd):
    r"""三条 \neg* 与 \! 同产物：都只落一个控制空格，命令名不残留。"""
    out = math_omml.keep_spacing(_spaced(cmd))
    assert out == "a\\ b", "%s 改写结果不对：%r" % (cmd, out)
    assert cmd[1:] not in out, "改写后仍残留命令名：%r" % (out,)


@pytest.mark.parametrize("cmd", ALL_CASES)
def test_keep_spacing_alias_matches_its_width_twin(cmd):
    r"""同一条 LaTeX 宽度不因拼写分叉：别名与它的等价命令产物逐字节相同。"""
    assert math_omml.keep_spacing(_spaced(cmd)) == math_omml.keep_spacing(
        _spaced(WIDTH_TWIN[cmd])), (
        "%s 与 %s 在单条链上不等价" % (cmd, WIDTH_TWIN[cmd]))


@pytest.mark.parametrize("cmd", NEG_ALIASES)
def test_neg_alias_increments_negspace_stat(cmd):
    r"""每条 \neg* 记一次 negspace_as_thin_space（沿用 P35-A 的键）。"""
    stats: dict = {}
    math_omml.keep_spacing(_spaced(cmd), stats)
    assert stats.get("negspace_as_thin_space", 0) == 1, "stats=%r" % (stats,)
    assert "negspace_dropped" not in stats


def test_neg_alias_stats_accumulate_in_order():
    r"""三条混写：计数 3，且正间距别名不记账。"""
    stats: dict = {}
    src = r"a\negthinspace b\negmedspace c\negthickspace d"
    math_omml.keep_spacing(src, stats)
    assert stats["negspace_as_thin_space"] == 3, "stats=%r" % (stats,)
    pos_stats: dict = {}
    math_omml.keep_spacing(r"a\medspace b\thickspace c", pos_stats)
    assert "negspace_as_thin_space" not in pos_stats, "stats=%r" % (pos_stats,)


def test_keep_spacing_stats_none_does_not_crash():
    r"""旧调用点（stats=None）不炸。

    ``a\negthinspace b`` 里命令后的那个空格是**源文本空格**，keep_spacing 不动它
    （与 ``a\quad b`` 同口径，见 test_keep_spacing_contract.py）—— 所以产物是
    「控制空格 + 源空格」两个空格。
    """
    assert math_omml.keep_spacing(r"a\negthinspace b") == "a\\  b"


# ── (2) 单条链：裸 ~ ────────────────────────────────────────────────


def test_bare_tilde_is_one_control_space():
    r"""裸 ~ 落一个控制空格（= 1 个 NBSP），与 \, 同产物。"""
    assert math_omml.keep_spacing("a~b") == "a\\ b"
    assert math_omml.keep_spacing("a~b") == math_omml.keep_spacing(r"a\,b")


def test_tilde_inside_text_group_is_literal_nbsp():
    r"""``\text{a~b}`` 落**字面** NBSP：latex2mathml 在 mtext 里保留它，
    而 ``\text{a\ b}`` 会把反斜杠一起印出来（实测 ``a\&#xA0;b``）。"""
    out = math_omml.keep_spacing(r"\text{a~b}")
    assert out == "\\text{a" + NBSP + "b}", "组内 ~ 处理不对：%r" % (out,)
    assert CTRL not in out, "组内不该出现控制空格：%r" % (out,)


def test_tilde_accent_is_not_a_space():
    r"""``\~{n}`` 是重音命令，不是空格：一个字符都不许动。"""
    src = r"\~{n}"
    assert math_omml.keep_spacing(src) == src
    assert math_omml.keep_spacing(r"a\~{n}b") == r"a\~{n}b"


# ── (3) 批量链：_PLAIN_CMD 与分词（零门控）───────────────────────────


@pytest.mark.parametrize("cmd", ALL_CASES)
def test_plain_cmd_table_maps_to_nbsp(cmd):
    r"""表里必须有这一条，且值恰好一个 NBSP —— 裸 ~ 的条目这次真可达。"""
    assert docx_mathify._PLAIN_CMD[cmd] == docx_mathify._NBSP == NBSP, (
        "_PLAIN_CMD[%r] 不对：%r" % (cmd, docx_mathify._PLAIN_CMD.get(cmd)))


@pytest.mark.parametrize("cmd", ALL_CASES)
def test_plain_pieces_alias_yields_one_nbsp(cmd):
    r"""分片结果：a<cmd>b 必须展成 [(a + NBSP + b, None)]。"""
    assert docx_mathify._latex_to_pieces(_spaced(cmd)) == [("a" + NBSP + "b", None)]


def test_plain_pieces_tilde_inside_text_group():
    r"""``\text{a~b}`` 的纯文字产物与单条链同形态（组内字面 NBSP）。"""
    assert docx_mathify._latex_to_pieces(r"\text{a~b}") == [("a" + NBSP + "b", None)]


def test_plain_pieces_unknown_command_still_rejected():
    r"""别名容忍不能改宽：未知命令照旧返回 None（交给 OMML 链处理）。"""
    assert docx_mathify._latex_to_pieces(r"a\zzzb") is None
    assert docx_mathify._latex_to_pieces(r"a\newwordb") is None


# ── (4) 两链 parity（主判据，零门控）────────────────────────────────


@pytest.mark.parametrize("cmd", ALL_CASES)
def test_both_chains_agree_byte_for_byte(cmd):
    r"""同源文本：控制空格数 == NBSP 数，展开后与纯文字产物逐字节相等。"""
    latex = _spaced(cmd)
    rewritten = math_omml.keep_spacing(latex)
    plain = _plain(latex)
    assert rewritten.count(CTRL) == plain.count(NBSP), (
        "两链 NBSP 数不一致：keep_spacing=%r（%d） _latex_to_pieces=%r（%d）"
        % (rewritten, rewritten.count(CTRL), plain, plain.count(NBSP)))
    assert rewritten.replace(CTRL, NBSP) == plain, (
        "两链产物形态不一致：keep_spacing=%r 展开后=%r 批量=%r"
        % (rewritten, rewritten.replace(CTRL, NBSP), plain))
    assert plain.count(NBSP) >= 1, "%s 一个空格都没留下：%r" % (cmd, plain)


@pytest.mark.parametrize("cmd", ALL_CASES)
def test_alias_width_parity_with_twin(cmd):
    r"""两条链上别名与它的等价命令都同产物（防止只修一边）。"""
    twin = WIDTH_TWIN[cmd]
    assert _plain(_spaced(cmd)) == _plain(_spaced(twin)), (
        "%s 与 %s 在批量链上不等价" % (cmd, twin))


# ── (5) 成品层：真过 latex2mathml + MML2OMML.XSL ────────────────────


@needs_omml
@pytest.mark.parametrize("cmd", ALL_CASES)
def test_alias_survives_as_nbsp_in_omml(cmd):
    r"""转出来 m:t 里真有 NBSP，两个操作数都在，且没有反斜杠/波浪号泄漏。"""
    texts = _texts(math_omml.latex_to_omml_safe(_spaced(cmd)))
    assert "a" in texts, "%s 丢了左操作数：%r" % (cmd, texts)
    assert "b" in texts, "%s 丢了右操作数：%r" % (cmd, texts)
    assert any(NBSP in t for t in texts), "%s 的间距没活下来：%r" % (cmd, texts)
    assert "".join(texts) != "ab", "%s 的间距被静默删除：%r" % (cmd, texts)
    assert not any("\\" in t or "~" in t for t in texts), (
        "%s 把 LaTeX 源码漏进交付物：%r" % (cmd, texts))


@needs_omml
@pytest.mark.parametrize("cmd", NEG_ALIASES)
def test_neg_alias_omml_matches_bang(cmd):
    r"""成品层逐字节相等：\neg* 与 \! 的 m:t 列表相同。"""
    stats: dict = {}
    alias_texts = _texts(math_omml.latex_to_omml_safe(_spaced(cmd), stats=stats))
    bang_texts = _texts(math_omml.latex_to_omml_safe(_spaced(r"\!")))
    assert alias_texts == bang_texts, (
        "%s 与 \\! 成品不一致：%r vs %r" % (cmd, alias_texts, bang_texts))
    assert stats.get("negspace_as_thin_space", 0) == 1, "stats=%r" % (stats,)


@needs_omml
@pytest.mark.parametrize("cmd", POS_ALIASES)
def test_pos_alias_omml_matches_twin(cmd):
    r"""成品层逐字节相等：\medspace 同 \,、\thickspace 同 \;。"""
    alias_texts = _texts(math_omml.latex_to_omml_safe(_spaced(cmd)))
    twin_texts = _texts(math_omml.latex_to_omml_safe(_spaced(WIDTH_TWIN[cmd])))
    assert alias_texts == twin_texts, (
        "%s 与 %s 成品不一致：%r vs %r" % (cmd, WIDTH_TWIN[cmd], alias_texts, twin_texts))


@needs_omml
def test_bare_tilde_omml_matches_thin_space():
    r"""裸 ~ 的成品与 \, 逐字节相同（两条链、两种入口都一致）。"""
    tilde_texts = _texts(math_omml.latex_to_omml_safe("a~b"))
    comma_texts = _texts(math_omml.latex_to_omml_safe(r"a\,b"))
    assert tilde_texts == comma_texts, "~ 与 \\, 成品不一致：%r vs %r" % (
        tilde_texts, comma_texts)
    assert sum(t.count(NBSP) for t in tilde_texts) == 1, (
        "~ 应恰产 1 个 NBSP：%r" % (tilde_texts,))


@needs_omml
def test_tilde_inside_text_group_omml():
    r"""``\text{a~b}`` 的成品里是字面 NBSP，没有反斜杠。"""
    texts = _texts(math_omml.latex_to_omml_safe(r"\text{a~b}"))
    assert texts == ["a" + NBSP + "b"], "组内 ~ 的成品不对：%r" % (texts,)
