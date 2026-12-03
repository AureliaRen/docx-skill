# -*- coding: utf-8 -*-
r"""P35-A：\! 负细间距映射成 thin space，stats["negspace_as_thin_space"] 计数。

P32-C 曾把 \! 改成「丢弃 + stats["negspace_dropped"]」。P34-1（量宽）与 P34-1B
（五机制）两份独立实测证明 OMML 里做不到真正的「靠拢」—— NBSP 挂负 w:spacing 的
拐点约 −60 twips，而 m:ctrlPr 注入会让 Word 报文件损坏。于是 P35-A 把语义改成
**保留一个细间距标记**：\! 的产物与 \, 逐字节相同（1 个控制空格 → 1 个 NBSP，
TNR 12pt 下约 3.0pt），方向不反、信息不丢。

本文件覆盖：

* keep_spacing("a\!b") 与 keep_spacing("a\,b") 逐字节相等
* 计数（单次 / 双次 / 多次 / 与正间距混排 / 两次调用不串味）
* 产物 OMML 里出现 NBSP（u00a0）的 run，而不是「没有 NBSP」
* \text{a\!b} 之类不崩
* raw_spacing=True 路径仍保留字面 \! 且不计数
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


# ── 纯函数层：keep_spacing 本身（零门控）────────────────────────────────


def test_keep_spacing_negspace_equals_thin_space():
    r"""a\!b 与 a\,b 的产物逐字节相同，计数 1。"""
    neg_stats: dict = {}
    pos_stats: dict = {}
    neg = math_omml.keep_spacing(r"a\!b", neg_stats)
    pos = math_omml.keep_spacing(r"a\,b", pos_stats)
    assert neg == pos == "a\\ b", (
        r"\! 与 \, 产物必须逐字节相同：\!=%r \,=%r" % (neg, pos))
    assert neg_stats["negspace_as_thin_space"] == 1
    assert "negspace_dropped" not in neg_stats
    assert pos_stats == {}


def test_keep_spacing_double_negspace():
    r"""a\!\!b → 两个细间距，计数 2。"""
    stats: dict = {}
    out = math_omml.keep_spacing(r"a\!\!b", stats)
    assert out == "a\\ \\ b", "双负间距产物不对：%r" % (out,)
    assert stats["negspace_as_thin_space"] == 2


def test_keep_spacing_many_negspace():
    r"""x\!y\!z\!w → 三处细间距，计数 3。"""
    stats: dict = {}
    out = math_omml.keep_spacing(r"x\!y\!z\!w", stats)
    assert out == "x\\ y\\ z\\ w", "多负间距产物不对：%r" % (out,)
    assert stats["negspace_as_thin_space"] == 3


def test_keep_spacing_does_not_touch_positive_spacing():
    r"""a\,b 仍产一个控制空格，负间距计数 0。"""
    stats: dict = {}
    out = math_omml.keep_spacing(r"a\,b", stats)
    assert out == "a\\ b", "正间距被误伤：%r" % (out,)
    assert stats.get("negspace_as_thin_space", 0) == 0


def test_keep_spacing_mixed_positive_and_negative():
    r"""a\,\!b → 两个控制空格，负间距计数 1。"""
    stats: dict = {}
    out = math_omml.keep_spacing(r"a\,\!b", stats)
    assert out == "a\\ \\ b", "混排产物不对：%r" % (out,)
    assert stats["negspace_as_thin_space"] == 1


def test_keep_spacing_stats_none_does_not_crash():
    r"""stats=None（旧调用点）不炸，行为不变。"""
    out = math_omml.keep_spacing(r"a\!b")
    assert out == "a\\ b"


def test_keep_spacing_stats_isolation():
    r"""两个独立 stats dict 计数不串味。"""
    s1: dict = {}
    s2: dict = {}
    math_omml.keep_spacing(r"a\!b", s1)
    math_omml.keep_spacing(r"x\!y\!z", s2)
    assert s1["negspace_as_thin_space"] == 1
    assert s2["negspace_as_thin_space"] == 2


def test_keep_spacing_negspace_thin_space_is_stable_after_p35a():
    r"""P35-A 定稿后 \! 语义不再漂移：与 \, 同产物、计数独立。

    x\!y\,\!\!z 里两处 \! 各产一个控制空格，\, 再产一个 ——
    输出是三个控制空格，计数 3。
    """
    stats: dict = {}
    out = math_omml.keep_spacing(r"x\!y\,\!\!z", stats)
    assert out == "x\\ y\\ \\ \\ z", "P35-A 后负间距语义漂移：%r" % (out,)
    assert stats["negspace_as_thin_space"] == 3


# ── 成品层：需要 OMML ─────────────────────────────────────────────────


@needs_omml
def test_negspace_produces_nbsp_in_omml():
    r"""a\!b 转出来的 m:t 里出现 NBSP（不再是「没有 NBSP」）。"""
    stats: dict = {}
    el = math_omml.latex_to_omml_safe(r"a\!b", stats=stats)
    texts = _texts(el)
    assert any(NBSP in t for t in texts), (
        r"\! 应产 NBSP：m:t=%r" % (texts,))
    assert stats.get("negspace_as_thin_space", 0) == 1
    assert "negspace_dropped" not in stats


@needs_omml
def test_negspace_omml_matches_thin_space_omml():
    r"""成品层同样逐字节相等：a\!b 与 a\,b 的 m:t 列表相同。"""
    neg = _texts(math_omml.latex_to_omml_safe(r"a\!b"))
    pos = _texts(math_omml.latex_to_omml_safe(r"a\,b"))
    assert neg == pos, r"\! 与 \, 的 OMML 文本不同：\!=%r \,=%r" % (neg, pos)
    assert any(NBSP in t for t in neg)


@needs_omml
def test_negspace_inside_text_does_not_crash():
    r"""\text{a\!b} 不炸，计数正常。"""
    stats: dict = {}
    math_omml.latex_to_omml_safe(r"\text{a\!b}", stats=stats)
    assert stats.get("negspace_as_thin_space", 0) >= 1


@needs_omml
def test_raw_spacing_keeps_negspace_literal():
    r"""raw_spacing=True 时 \! 不被改写（保持原始 LaTeX），也不计数。"""
    stats: dict = {}
    math_omml.latex_to_omml_safe(r"a\!b", raw_spacing=True, stats=stats)
    assert stats.get("negspace_as_thin_space", 0) == 0, (
        "raw_spacing 下不该计数：stats=%r" % (stats,))
    assert "negspace_dropped" not in stats


@needs_omml
def test_mixed_positive_and_negative_spacing():
    r"""a\,\!b：\, + \! 各一个 NBSP，共 2 个，负间距计数 1。"""
    stats: dict = {}
    el = math_omml.latex_to_omml_safe(r"a\,\!b", stats=stats)
    texts = _texts(el)
    nbsp_count = sum(t.count(NBSP) for t in texts)
    assert nbsp_count == 2, "两处细间距应产 2 NBSP：m:t=%r" % (texts,)
    assert stats.get("negspace_as_thin_space", 0) == 1
