# -*- coding: utf-8 -*-
r"""两入口 \! 口径一致性（P35-A，仿 P30 钉 \qquad 的同一套路）。

## 为什么需要这份文件

同一条 a\!b，走**单条入口**（math_omml.keep_spacing）与**批量入口**
（docx_mathify 纯文字降级时查 _PLAIN_CMD）曾经给出同样的产物：都没有空格
（P32-C 两边一起丢）。P35-A 把单条改成「1 个 NBSP」之后，批量那张表若不动，
同一份源文本就会一条链有空格、一条链没有 —— 与 P30 修 \qquad 前同一类的
**两入口分叉**。本文件是那根钉子，防止下次只修一边。

## 两层判据（都属纯函数层，零门控）

1. **计数相等**：keep_spacing(src) 里的控制空格个数 == _latex_to_pieces(src)
   里的 NBSP 个数。
2. **逐字节同产物**：把 keep_spacing 产物的控制空格（反斜杠 + 空格）换成 NBSP
   之后，必须与批量链的纯文字产物完全相等 —— 比计数更强，位置错了也会红。

只调 keep_spacing() 与 _latex_to_pieces()，不进 lconv.convert、不进 xslt()，
所以**不加任何门控**（教训 176：加错门控等于让 CI 假装没看见）。
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

import docx_mathify  # noqa: E402
import math_omml  # noqa: E402

#: 不换行空格：控制空格经 latex2mathml 落成的字符，也是批量链 _PLAIN_CMD 的值。
NBSP = "\u00a0"
#: 控制空格的源码形态（反斜杠 + 空格），keep_spacing 的产物单位。
CTRL = "\\ "

CASES = (r"a\!b", r"x\!\!y", r"a\!\,b")


def _plain(latex: str) -> str:
    r"""批量入口的纯文字产物（只查 _PLAIN_CMD，不进 XSLT）。"""
    pieces = docx_mathify._latex_to_pieces(latex)
    assert pieces is not None, "_latex_to_pieces 不认识这条输入：%r" % (latex,)
    return "".join(text for text, _vert in pieces)


@pytest.mark.parametrize("latex", CASES)
def test_both_chains_agree_on_negspace(latex):
    r"""同源文本：单条链的控制空格数 == 批量链的 NBSP 数，且逐字节同产物。"""
    rewritten = math_omml.keep_spacing(latex)
    plain = _plain(latex)
    assert rewritten.count(CTRL) == plain.count(NBSP), (
        "两链 NBSP 数不一致：keep_spacing=%r（%d 个） _latex_to_pieces=%r（%d 个）"
        % (rewritten, rewritten.count(CTRL), plain, plain.count(NBSP)))
    assert rewritten.replace(CTRL, NBSP) == plain, (
        "两链产物形态不一致：keep_spacing=%r 展开后=%r 批量=%r"
        % (rewritten, rewritten.replace(CTRL, NBSP), plain))
    assert plain.count(NBSP) >= 1, "\! 一个空格都没留下：%r" % (plain,)


@pytest.mark.parametrize(
    "neg, thin",
    ((r"a\!b", r"a\,b"), (r"x\!\!y", r"x\,\,y")),
)
def test_negspace_is_as_wide_as_thin_space_in_both_chains(neg, thin):
    r"""\! 与 \, 同宽：两条链各自都必须给出相同产物。"""
    assert math_omml.keep_spacing(neg) == math_omml.keep_spacing(thin), (
        "单条链里 \! 与 \, 不等价：%r vs %r"
        % (math_omml.keep_spacing(neg), math_omml.keep_spacing(thin)))
    assert _plain(neg) == _plain(thin), (
        "批量链里 \! 与 \, 不等价：%r vs %r" % (_plain(neg), _plain(thin)))


def test_plain_cmd_table_maps_negspace_to_nbsp():
    r"""不回退的钉：_PLAIN_CMD 里 \! 必须等于 _NBSP（P35-A，P32-C 的空串不行）。"""
    assert docx_mathify._PLAIN_CMD[r"\!"] == docx_mathify._NBSP == NBSP


def test_keep_spacing_negspace_still_yields_a_control_space():
    r"""单条链产物仍是「控制空格」形态（不是字面 NBSP）：改写只发生在源文本层。"""
    out = math_omml.keep_spacing(r"a\!b")
    assert out.count(CTRL) == 1, "\! 没落成一个控制空格：%r" % (out,)
    assert NBSP not in out, "keep_spacing 不该直接产出 NBSP：%r" % (out,)
