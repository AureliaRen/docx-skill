# -*- coding: utf-8 -*-
r"""显式间距契约（成品侧）：正间距命令（6 条）必须活下来落成 NBSP，\! 同产物（P35-A）。

> 纯函数那一半（`keep_spacing()` 改写表本身，14 条 + 4 条反向）已拆到
> `tests/test_keep_spacing_contract.py`，**不带门控**，因为它在任何机器上都能
> 真跑。本文件剩下的全部要过 `latex2mathml` + `MML2OMML.XSL`，所以整份
> `needs_omml`。

## 为什么需要这条契约

XSLT 会丢弃间距（连普通空格也丢）。实测（`work/p29c/probe_spacing_matrix.py`）：
把改写关掉（`raw_spacing=True`）之后，`a\quad b` 转出来是 `m:t = ['a', 'b']`
—— 间距**静默消失**，整条链路没有任何一处报错，交付物里两个符号直接贴在一起。

所以「哪些间距命令能活下来」完全由 `scripts/math_omml.py` 里 `keep_spacing()`
那一条正则改写表决定：把它改窄（少列一条命令）不会有别的测试变红。改写表本身的
自洽性由 `test_keep_spacing_contract.py` 钉；**本文件钉的是它在成品里的效果** ——
表里列的命令，转出来的 OMML `m:t` 里必须真的出现 NBSP（U+00A0）。

## 判据为什么是「产物里出现 NBSP」

`\ `（控制空格）经 latex2mathml 落成 NBSP；`keep_spacing` 把其余间距命令统一
改写成 `\ `，于是「活下来」的可观测形态就是某个 `m:t` 的文本等于 U+00A0。
普通空格会被 XSLT 丢掉，所以 NBSP 出现在成品文本里 = 这条命令确实被改写、并且
在 XSLT 之后仍然存在。

## 历史修正记录

1. \!（负细间距）**P35-A 定稿**：映射成 thin space，产物与 \, 逐字节相同（1 个
   NBSP），计数 stats["negspace_as_thin_space"]。P32-C 的「丢弃」与更早的「原样改成
   正 NBSP」都已被取代 —— P34-1 / P34-1B 证「靠拢」物理不可行，故保留一个标记。
   用例：test_negative_thin_space_becomes_thin_space。
2. `\qquad` 曾经与 `\quad` 产物**完全相同**（各一个 NBSP）—— **P30 已修正**：
   正则对 `\qquad` 改写两次，产物是两个 NBSP。旧形态留在这里只为可追溯：它一度
   被当成契约定住，正是教训 61/64 说的「把 bug 固化成契约」。`\qquad` 的现行
   契约在 `test_qquad_is_two_nbsp_and_differs_from_quad` 与
   `tests/test_qquad_entry_parity.py`。

实测矩阵见 `docs/reports/P29-C-TESTS.md` 第 2 节。
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

import math_omml  # noqa: E402
from _omml import needs_omml  # noqa: E402

M = math_omml.M_NS

#: 本文件断言的是成品 OMML 文本，没有 XSLT 就只能拿到降级纯文字。
pytestmark = needs_omml

#: 间距命令全集 —— 与 keep_spacing() 正则里的交替完全一致（清单本体在
#: test_keep_spacing_contract.py，这里按同一份语义再列一遍，避免跨文件 import）。
# \! 不在此列：P35-A 起它与 \, 同产物（1 个 NBSP）+ stats["negspace_as_thin_space"]
# 计数，单独由 test_negative_thin_space_becomes_thin_space 与
# tests/test_negspace_thin_space.py 钉住。
SPACING_COMMANDS = (
    r"\quad",
    r"\qquad",
    r"\,",
    r"\;",
    r"\:",
    r"\ ",      # 控制空格：本身就是要改写成的目标形态
)

NBSP = "\u00a0"


def _q(tag: str) -> str:
    return "{%s}%s" % (M, tag)


def _texts(el) -> list:
    return [t.text or "" for t in el.iter(_q("t"))]


def _convert(latex: str):
    return math_omml.latex_to_omml_safe(latex)


def _spaced(cmd: str) -> str:
    """把命令插进两个标识符之间：拿空格就得靠命令本身，不能靠源文本里的空格。"""
    return "a%sb" % cmd


# ── (1) 成品契约：每条间距命令 → 产物里有 NBSP ──────────────────────────


@pytest.mark.parametrize("cmd", SPACING_COMMANDS)
def test_spacing_command_survives_as_nbsp(cmd):
    r"""`a<cmd>b` 转出来，两个标识符之间必须有一个 NBSP。

    这是本文件的主判据。注意「两个标识符都还在」也要一起验证 —— 否则
    「把 b 吃掉」这种回归会让 NBSP 判据假绿。
    """
    latex = _spaced(cmd)
    el = _convert(latex)
    texts = _texts(el)
    assert "a" in texts, "%s 丢了左操作数：%r" % (latex, texts)
    assert "b" in texts, "%s 丢了右操作数：%r" % (latex, texts)
    assert any(NBSP in t for t in texts), (
        "%s 的间距没活下来：m:t=%r（期望含 U+00A0）" % (latex, texts))


@pytest.mark.parametrize("cmd", SPACING_COMMANDS)
def test_spacing_command_is_not_silently_dropped(cmd):
    r"""反面判据：间距不是被「抹平」了，而是真的落成了一个字符。

    与上一条互补 —— 上一条只看「有没有 NBSP」，这一条看「文本节点不是
    a、b 直接相邻」。两条同时绿，才说明命令被处理过而不是被删除。
    """
    texts = _texts(_convert(_spaced(cmd)))
    joined = "".join(texts)
    assert joined != "ab", "%s 的间距被静默删除（m:t=%r）" % (_spaced(cmd), texts)


# ── (2) 现状钉子：负间距落成 thin space（\qquad 已于 P30 修正）────────────────


def test_negative_thin_space_becomes_thin_space():
    r"""P35-A 翻面：\! 落成 thin space，产物与 \, 逐字节相同。

    OMML 没有负间距原语（P34-1 量宽 + P34-1B 五机制两份独立实测已证「靠拢」不可
    行，且 m:ctrlPr 注入会让 Word 报文件损坏），所以 \! 改为与 \, 等价的 1 个
    NBSP，并在 stats["negspace_as_thin_space"] 里计数。本用例断言四件事：
    ① m:t 里出现 NBSP；② 没有凭空插入负号；③ 计数为 1；④ 与 \, 产物逐字节相同。
    """
    neg_stats: dict = {}
    neg_el = math_omml.latex_to_omml_safe(_spaced(r"\!") + " + 1", stats=neg_stats)
    neg_texts = _texts(neg_el)
    assert any(NBSP in t for t in neg_texts), (
        r"\! 应产 NBSP（P35-A 已改为 thin space）：m:t=%r" % (neg_texts,))
    assert not any("-" in t for t in neg_texts), "不该凭空插入负号：%r" % (neg_texts,)
    assert neg_stats.get("negspace_as_thin_space", 0) == 1, (
        r"stats['negspace_as_thin_space'] 应为 1：stats=%r" % (neg_stats,))
    pos_texts = _texts(_convert(_spaced(r"\,") + " + 1"))
    assert neg_texts == pos_texts, (
        r"\! 与 \, 的产物必须逐字节相同：\!=%r \,=%r" % (neg_texts, pos_texts))


def test_qquad_is_two_nbsp_and_differs_from_quad():
    r"""P30 起的契约：`\qquad` 落成**两个** NBSP，与 `\quad` 的单个不再等价。

    历史（可追溯）：P29 时本用例断言 `quad_texts == qquad_texts`，把「两个入口
    产物不一致」的缺陷固化成契约 —— 正则 `(?:qquad|quad|,|;|:|!)` 把 `\qquad`
    与 `\quad` 一视同仁改写成单个控制空格，单条入口因此丢掉 LaTeX 语义
    （`\qquad` ≈ 两个 `\quad`），而批量入口 `docx_mathify._PLAIN_CMD` 一直是
    两个 NBSP。P30 修法后两侧对齐，本用例正面翻面而不是删除。

    ⚠️ 计数必须**字符级**求和：两个 NBSP 会落进**同一个** `m:t` 节点
    （实测 `m:t = ['a', '\xa0\xa0', 'b']`），`texts.count(NBSP)` 数的是
    「整节点恰好等于一个 NBSP」的节点个数，会读成 0。
    """
    quad_texts = _texts(_convert(_spaced(r"\quad")))
    qquad_texts = _texts(_convert(_spaced(r"\qquad")))
    quad_nbsp = sum(t.count(NBSP) for t in quad_texts)
    qquad_nbsp = sum(t.count(NBSP) for t in qquad_texts)
    assert quad_nbsp == 1, r"\quad 应产 1 个 NBSP：m:t=%r" % (quad_texts,)
    assert qquad_nbsp == 2, r"\qquad 应产 2 个 NBSP：m:t=%r" % (qquad_texts,)
    assert quad_texts != qquad_texts, (
        "\\quad 与 \\qquad 产物仍完全相同（P30 修法没生效）：%r"
        % (quad_texts,))


# ── (3) 承重墙证据：关掉改写，间距就没了 ────────────────────────────────


def test_without_the_rewrite_spacing_vanishes():
    r"""`raw_spacing=True` 时 `a\quad b` 的间距直接消失 —— 这是 keep_spacing
    存在的理由，也是「这条契约不是形式主义」的证据。

    这条用例断言的是**当前**降级行为。若哪天 XSLT 或 latex2mathml 开始原生保留
    间距，它会红 —— 那时说明 keep_spacing 可以退休了，属预期变更。
    """
    el = math_omml.latex_to_omml_safe(r"a\quad b", raw_spacing=True)
    texts = _texts(el)
    assert not any(NBSP in t for t in texts), (
        "raw_spacing 下竟然还有 NBSP：%r" % (texts,))
    assert texts == ["a", "b"], "对照组的产物形状变了：%r" % (texts,)
