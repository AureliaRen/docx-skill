# -*- coding: utf-8 -*-
r"""P32-C：``\!`` 负细间距被丢弃 + ``stats["negspace_dropped"]`` 计数。

方案 D（lead 拍板）：OMML 没有负间距原语，把 ``\!`` 从 keep_spacing 的正则
改写分支里摘掉，改成删除并在 stats 里计数。本文件覆盖：

* 基本丢弃与计数（单 / 双 / 不误伤正间距）
* ``\text{}`` 内外都不炸
* ``raw_spacing=True`` 路径下 ``\!`` 保持原样（不被删除）
* stats 隔离：两次独立调用计数不串味
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

import math_omml  # noqa: E402
from _omml import needs_omml  # noqa: E402

NBSP = "\u00a0"


def _q(tag: str) -> str:
    return "{%s}%s" % (math_omml.M_NS, tag)


def _texts(el) -> list:
    return [t.text or "" for t in el.iter(_q("t"))]


# ── 纯函数层：keep_spacing 本身 ────────────────────────────────────────


def test_keep_spacing_drops_single_negspace():
    r"""``a\!b`` → ``ab``，计数 1。"""
    stats: dict = {}
    out = math_omml.keep_spacing(r"a\!b", stats)
    assert out == "ab", "keep_spacing 没删干净：%r" % (out,)
    assert stats["negspace_dropped"] == 1


def test_keep_spacing_drops_double_negspace():
    r"""``a\!\!b`` → ``ab``，计数 2。"""
    stats: dict = {}
    out = math_omml.keep_spacing(r"a\!\!b", stats)
    assert out == "ab", "keep_spacing 没删干净：%r" % (out,)
    assert stats["negspace_dropped"] == 2


def test_keep_spacing_does_not_touch_positive_spacing():
    r"""``a\,b`` 仍产一个控制空格，计数 0。"""
    stats: dict = {}
    out = math_omml.keep_spacing(r"a\,b", stats)
    assert out == "a\\ b", "正间距被误伤：%r" % (out,)
    assert stats.get("negspace_dropped", 0) == 0


def test_keep_spacing_stats_none_does_not_crash():
    r"""stats=None（旧调用点）不炸，行为不变。"""
    out = math_omml.keep_spacing(r"a\!b")
    assert out == "ab"


def test_keep_spacing_stats_isolation():
    r"""两个独立 stats dict 计数不串味。"""
    s1: dict = {}
    s2: dict = {}
    math_omml.keep_spacing(r"a\!b", s1)
    math_omml.keep_spacing(r"x\!y\!z", s2)
    assert s1["negspace_dropped"] == 1
    assert s2["negspace_dropped"] == 2


# ── 成品层：需要 OMML ─────────────────────────────────────────────────


@needs_omml
def test_negspace_produces_no_nbsp_in_omml():
    r"""``a\!b`` 转出来 m:t 里没有 NBSP。"""
    stats: dict = {}
    el = math_omml.latex_to_omml_safe(r"a\!b", stats=stats)
    texts = _texts(el)
    assert not any(NBSP in t for t in texts), (
        r"\! 不应产 NBSP：m:t=%r" % (texts,))
    assert stats.get("negspace_dropped", 0) == 1


@needs_omml
def test_negspace_inside_text_does_not_crash():
    r"""``\text{a\!b}`` 不炸，计数正常。"""
    stats: dict = {}
    el = math_omml.latex_to_omml_safe(r"\text{a\!b}", stats=stats)
    # 不要求产物形态，只要求不抛异常、计数到位
    assert stats.get("negspace_dropped", 0) >= 1


@needs_omml
def test_raw_spacing_keeps_negspace_literal():
    r"""``raw_spacing=True`` 时 ``\!`` 不被删除（保持原始 LaTeX）。

    raw_spacing 关掉所有改写，``\!`` 留在源文本里交给 latex2mathml。
    它会被 XSLT 丢掉（这是 raw_spacing 的既有语义），但 keep_spacing
    不应该动它 —— 计数也不该增加。
    """
    stats: dict = {}
    el = math_omml.latex_to_omml_safe(r"a\!b", raw_spacing=True, stats=stats)
    assert stats.get("negspace_dropped", 0) == 0, (
        "raw_spacing 下不该计数：stats=%r" % (stats,))


@needs_omml
def test_mixed_positive_and_negative_spacing():
    r"""``a\,\!b``：正间距存活（1 NBSP），负间距丢弃（计数 1）。"""
    stats: dict = {}
    el = math_omml.latex_to_omml_safe(r"a\,\!b", stats=stats)
    texts = _texts(el)
    nbsp_count = sum(t.count(NBSP) for t in texts)
    assert nbsp_count == 1, "正间距应产 1 NBSP：m:t=%r" % (texts,)
    assert stats.get("negspace_dropped", 0) == 1

# ── P34-1 回归：保持「删除 + 计数」的现状不被误改 ────────────────────────


def test_keep_spacing_negspace_drop_is_stable_after_p34_1_probe():
    r"""P34-1 量测结论：候选实现无法让 delta < 0，故保持 P32-C 删除行为。

    此测试钉住 ``\\!`` 的语义未被后续改动漂移：
    输出必须等于删除后的字符串，且 ``negspace_dropped`` 计数到位。
    """
    stats: dict = {}
    out = math_omml.keep_spacing(r"x\!y\,\!\!z", stats)
    assert out == "xy\\ z", "P34-1 后 \\! 删除语义漂移：%r" % (out,)
    assert stats["negspace_dropped"] == 3


@needs_omml
def test_negspace_drop_remains_no_nbsp_after_p34_1_probe():
    r"""P34-1 确认零宽是下限后，OMML 产物仍不应含 NBSP。"""
    stats: dict = {}
    el = math_omml.latex_to_omml_safe(r"a\!b\!c", stats=stats)
    texts = _texts(el)
    assert not any(NBSP in t for t in texts), (
        "P34-1 后 \\! 不应产 NBSP：m:t=%r" % (texts,))
    assert stats.get("negspace_dropped", 0) == 2