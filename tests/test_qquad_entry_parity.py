# -*- coding: utf-8 -*-
r"""两入口 ``\qquad`` 口径一致性（P30 核心交付）。

## 为什么需要这份文件

同一条 ``x \qquad y``，走**单条入口** ``scripts/insert_formula.py``（间距改写靠
``math_omml.keep_spacing()``）与**批量入口** ``scripts/docx_mathify.py``（文字
降级时靠 ``_PLAIN_CMD`` 查表）曾经给出不同产物：单条 1 个 NBSP、批量 2 个。
单条入口里 ``\qquad`` 与 ``\quad`` 甚至完全等价 —— LaTeX 语义（``\qquad``
约等于两个 ``\quad``）丢失。P30 把 ``keep_spacing`` 修正成「``\qquad`` → 两个
控制空格」，两侧对齐。

「对齐」必须被测试钉住，否则下次只修一边就会重新分叉。本文件是那根钉子。

## 两层，门控不同（教训 176：标反 = CI 四腿全红）

* **纯函数层**：只调 ``keep_spacing()``、查 ``_PLAIN_CMD``、调
  ``_latex_to_pieces`` —— 全是正则与查表，不进 ``lconv.convert``、不进
  ``xslt()`` → **不加任何门控**，任何机器上都真跑。
* **端到端层**：``insert_formula.build_para`` 与
  ``docx_mathify._omml_with_phasor`` 都要过 ``latex2mathml`` +
  ``MML2OMML.XSL`` → ``@needs_omml``（定义在 ``tests/_omml.py:94``；
  ``needs_l2m`` 是 ``tests/test_math_latex_guard.py:63-73`` 的本地定义，
  本文件用不到）。

## 双重放大排查（P30 必查项）

``docx_mathify`` 的文字降级路径（``_latex_to_pieces`` → ``_PLAIN_CMD``，
``:307-308``）与 ``keep_spacing`` 是**两条互斥的路**：前者只服务
``is_pure_script`` 判为真的片段（绕开 OMML），后者只在
``latex_to_omml_lxml`` 内部被调用一次。实测两侧各落 **2** 个 NBSP（不是 4、也
不是 0）；把已展开的串再喂给 ``keep_spacing`` 也不会变多 —— 它只认命令，不认
NBSP。读数见 ``docs/reports/P30-A-FIX.md`` §6。
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

import docx_mathify  # noqa: E402
import insert_formula  # noqa: E402
import math_omml  # noqa: E402
from _omml import needs_omml  # noqa: E402

M = math_omml.M_NS

#: 不换行空格：控制空格 ``\ `` 经 latex2mathml 落成的字符。
NBSP = "\u00a0"
#: 控制空格的源码形态（反斜杠 + 空格），``keep_spacing`` 的产物单位。
CTRL = "\\ "

#: 两个入口都必须遵守的期望：``\qquad`` 是两个，``\quad`` 是一个。
EXPECTED = ((r"\quad", 1), (r"\qquad", 2))


def _nbsp(texts) -> int:
    """**字符级**求和：两个 NBSP 可能落在同一个 ``m:t`` 节点里。"""
    return sum(t.count(NBSP) for t in texts)


def _m_t(el) -> list:
    return [t.text or "" for t in el.iter("{%s}t" % M)]


# ── 纯函数层（零门控）：改写表与批量入口的常量表必须一致 ─────────────────


@pytest.mark.parametrize("cmd, expected", EXPECTED)
def test_keep_spacing_matches_plain_cmd_table(cmd, expected):
    r"""``keep_spacing`` 的控制空格数 == ``_PLAIN_CMD`` 的 NBSP 数。

    这是「口径统一」的字面判据：两条链路各自有一张表，表值不一致就是分叉。
    """
    rewritten = math_omml.keep_spacing(cmd)
    plain = docx_mathify._PLAIN_CMD[cmd]
    assert rewritten.count(CTRL) == expected, (
        "keep_spacing(%r) = %r，控制空格数不是 %d" % (cmd, rewritten, expected))
    assert plain.count(NBSP) == expected, (
        "_PLAIN_CMD[%r] = %r，NBSP 数不是 %d" % (cmd, plain, expected))


@pytest.mark.parametrize("cmd, expected", EXPECTED)
def test_keep_spacing_is_idempotent(cmd, expected):
    r"""改写两次不放大：控制空格本身不被正则命中。

    加倍只发生在**命令 → 空格**这一步；产物再进一次 ``keep_spacing`` 必须一个
    字符都不变，否则两处都调（或重复调用）就会变成 4 个。
    """
    once = math_omml.keep_spacing(cmd)
    twice = math_omml.keep_spacing(once)
    assert twice == once, "keep_spacing 不幂等：%r → %r" % (once, twice)


def test_control_space_source_form_is_returned_unchanged():
    r"""控制空格 ``\ `` 本身不被改写（它就是要落成的目标形态）。"""
    assert math_omml.keep_spacing(CTRL) == CTRL


def test_plain_downgrade_path_is_not_amplified():
    r"""批量入口的文字降级路径：``\qquad`` → 2 个 NBSP，且不经过``keep_spacing``。

    ``_latex_to_pieces`` 是 ``docx_mathify`` 文字降级（``is_pure_script``）的唯一
    展开入口，它只查 ``_PLAIN_CMD``。这条把「2 而不是 4」钉成契约：若哪天它
    又调了一遍 ``keep_spacing``，NBSP 会变成 4，这里立刻红。
    """
    pieces = docx_mathify._latex_to_pieces(r"x\qquad y^{2}")
    assert pieces is not None, "_latex_to_pieces 不认识的命令：探针输入该改成纯文字"
    joined = "".join(text for text, _vert in pieces)
    assert _nbsp([joined]) == 2, "文字降级路径的 NBSP 不是 2：%r" % (joined,)
    # 再喂一遍 keep_spacing 不该继续放大（它只认反斜杠命令）
    assert _nbsp([math_omml.keep_spacing(joined)]) == 2


def test_pure_script_route_returns_text_runs_not_omml():
    r"""带角标的片段走文字降级，``text_scripts`` 计数为 1（不是 OMML 那条路）。"""
    stats: dict = {}
    runs = docx_mathify._om_or_scripts(r"x\qquad y^{2}", None, stats)
    assert runs, "应走文字降级路径（返回 run 列表）"
    assert stats.get("text_scripts") == 1, stats


# ── 端到端层（needs_omml）：两个入口的 OMML 产物必须同口径 ───────────────


@needs_omml
@pytest.mark.parametrize("cmd, expected", EXPECTED)
def test_both_entries_agree_in_omml(cmd, expected):
    r"""同一份源文本，两个入口落到 ``m:t`` 的 NBSP 总数相同（``\qquad`` 2 / ``\quad`` 1）。

    入口 A = ``insert_formula.build_para``（CLI ``--dump`` 用的就是它）；
    入口 B = ``docx_mathify._omml_with_phasor``（批量入口全部 OMML 转换的统一
    出口）。两侧都断言「恰好 expected」，所以 1 或 3 都会红。
    """
    latex = "x %s y" % cmd
    a_texts = _m_t(insert_formula.build_para(latex, display=False))
    b_texts = _m_t(docx_mathify._omml_with_phasor(latex, stats={}))
    assert _nbsp(a_texts) == expected, "单条入口 %r：m:t=%r" % (latex, a_texts)
    assert _nbsp(b_texts) == expected, "批量入口 %r：m:t=%r" % (latex, b_texts)


@needs_omml
def test_batch_omml_route_keeps_two_nbsp_for_qquad():
    r"""批量入口真走 OMML 的那一支（有结构、非纯角标）也必须是 2 个 NBSP。

    ``a = 1 \qquad b = 2`` 被 ``_om_or_scripts`` 判为走 OMML（返回 ``None``），
    因此它不经过 ``_PLAIN_CMD``；这里的 2 只能来自 ``keep_spacing``。两处各测
    一遍，才算排掉「双重放大」与「压根没放大」。
    """
    latex = r"a = 1 \qquad b = 2"
    stats: dict = {}
    assert docx_mathify._om_or_scripts(latex, None, stats) is None, (
        "这条该走 OMML，实际被降级成文字：%r" % (stats,))
    texts = _m_t(docx_mathify._omml_with_phasor(latex, stats=stats))
    assert _nbsp(texts) == 2, "OMML 路线的 NBSP 不是 2：m:t=%r" % (texts,)


@needs_omml
def test_raw_spacing_still_drops_spacing_for_both_entries():
    r"""``--raw-spacing`` 的语义不变：两入口在关掉改写后都不产 NBSP。

    修 ``\qquad`` 的倍率不能顺带改掉「关掉改写 = 间距全丢」这条既有行为。
    批量入口没有这个开关（它压根不调 ``keep_spacing``），所以这里只钉单条侧，
    另一侧用「文字降级/ OMML 两条路各 2」间接覆盖。
    """
    para = insert_formula.build_para(r"x \qquad y", display=False, raw_spacing=True)
    texts = _m_t(para)
    assert _nbsp(texts) == 0, "raw_spacing 下仍有 NBSP：m:t=%r" % (texts,)
    assert texts == ["x", "y"], "raw_spacing 的产物形状变了：%r" % (texts,)