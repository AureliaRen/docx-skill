# -*- coding: utf-8 -*-
r"""失败文案截断的**口径一致性** —— 一条消息，六个出口，一个上限。

## 为什么要这个文件

P30-H 只修了 `docx_create.py:1505` 一处（内层 160 + 外层 200 → 单级 1000），
其余五处仍是旧口径。于是同一台机器、同一份源文本，同一条层 1 文案：

* 从 `docx_create` 出来是完整的（四段：症状 / 成因 / 替代写法 / 怎么做）；
* 从 `docx_mathify` 出来被切成 200 字符，`替代写法` 与 `怎么做` 根本到不了下游。

这不是「有人忘了改」，是**同一个策略写了六份**的必然结果。本文件钉的就是
「六份已经合成一份」这件事，而不是某一次改动的形状。

## 六个出口与两族形状（既有契约，不是本轮新造）

| 出口 | 位置 | 形状 |
|---|---|---|
| `docx_create.formula_failures[].error` | `docx_create.py:1508` | 族 A：`<类名>: <message>` |
| `docx_mathify.stats["phasor_errors"][].error` | `docx_mathify.py:735` | 族 A |
| `stats["phasor_errors"][].error` | `math_omml.py:1271` | 族 A |
| `insert_formula._LAST_PHASOR_ERROR` | `insert_formula.py:142` | 族 A |
| `docx_mathify.stats["failed"][].error` | `:798` / `:951` / `:1011` | 族 B：**无**类名前缀 |

族 B 不带前缀是**既有契约**：类型信息由同一条记录里的 `kind`
（`_classify_failure`）承担。加前缀会让按 `error` 首行做 grep 的下游当场失配，
属 schema 变更 —— 所以这里的用例把「不带前缀」也一起钉住，防止有人顺手统一。

## 门控：本文件除一条外全部零门控

| 用例 | 走到哪 | 标记 |
|---|---|---|
| 身份 / AST / 短消息 / 病态长度 / 真文案 | 纯 Python，连 latex2mathml 都不碰 | **无** |
| 三个族 A 入口的截断 | 把 `latex_to_omml_lxml` 与 `fix_phasor_dots` 换成假货，只跑异常分支 | **无** |
| 三个族 B 站点的截断 | 把 `_omml_with_phasor` 换成假货，只跑 `except` 分支 | **无** |
| `docx_create` CLI 端到端 | 层 1 守卫在 `lconv.convert` / `xslt()` 之前抛 | `needs_l2m` |

`needs_l2m` 从 `tests/_omml.py` 取（P30-D 的单一来源），本文件不本地复制判定。
"""
from __future__ import annotations

import ast
import json
import subprocess
import sys
import types
from pathlib import Path

import pytest

SKILL = Path(__file__).resolve().parents[1]
SCRIPTS = SKILL / "scripts"
sys.path.insert(0, str(SCRIPTS))

import docx_create as dc  # noqa: E402
import docx_mathify as dm  # noqa: E402
import insert_formula as ins  # noqa: E402
import math_omml as mo  # noqa: E402
from _omml import needs_l2m  # noqa: E402

CAP = mo.FAILURE_ERROR_MAX_CHARS
MARK = mo._TRUNCATION_MARK

GUARD_LATEX = r"\rule{10pt}{2pt}"


class Boom(Exception):
    """第三方库的异常：message 长到没有任何预算容得下（3000 字符）。"""


LONG = "x" * (CAP * 3)


def _raise_boom(*args, **kwargs):
    raise Boom(LONG)


def _boom_text(exc=Boom(LONG)):
    return dc._failure_error_text(exc)


# =========================================================== 1) 单一来源本身
def test_family_a_entries_share_one_formatter_and_one_budget():
    """四个族 A 出口拿到的是**同一个函数对象**，不是一个相同的数字。

    只断 `== 1000` 挡不住「两处各写一个 1000」—— 那种分叉在数字改动时才炸。
    """
    assert dc._failure_error_text is mo.failure_error_text
    assert dm.failure_error_text is mo.failure_error_text
    assert ins.failure_error_text is mo.failure_error_text
    assert dc.FAILURE_ERROR_MAX_CHARS is mo.FAILURE_ERROR_MAX_CHARS
    assert dc._TRUNCATION_MARK is mo._TRUNCATION_MARK
    assert CAP == 1000, CAP
    assert MARK == "\u2026", MARK


def test_the_budget_is_defined_once_and_only_in_math_omml():
    """全仓 `scripts/` 里「值是 1000 的常量赋值」恰好一处，且在 math_omml。

    断言的是**定义点唯一**（AST 层），不是「某个字符串出现几次」—— 后者把
    注释和文档里的提及也算进去，既会假绿也会假红。
    """
    hits = []
    for path in sorted(SCRIPTS.glob("*.py")):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Assign):
                targets = node.targets
            elif isinstance(node, ast.AnnAssign):
                targets = [node.target]
            else:
                continue
            value = node.value
            if not (isinstance(value, ast.Constant) and type(value.value) is int):
                continue
            if value.value != CAP:
                continue
            for tgt in targets:
                if isinstance(tgt, ast.Name):
                    hits.append((path.name, tgt.id, node.lineno))
    assert len(hits) == 1, hits
    assert hits[0][:2] == ("math_omml.py", "FAILURE_ERROR_MAX_CHARS"), hits
    # 另外两个入口连常量副本都不该有（它们只 import 函数）。
    assert "FAILURE_ERROR_MAX_CHARS" not in vars(dm)
    assert "FAILURE_ERROR_MAX_CHARS" not in vars(ins)


def test_no_script_still_caps_a_failure_message_with_an_inline_number():
    """旧的 `[...:160]` / `[...:200]` 形状一个都不许留（AST 层，不看注释）。"""
    bad = []
    for path in sorted(SCRIPTS.glob("*.py")):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if not isinstance(node, ast.Subscript):
                continue
            if not isinstance(node.slice, ast.Slice):
                continue
            upper = node.slice.upper
            if isinstance(upper, ast.Constant) and upper.value in (160, 200):
                bad.append((path.name, node.lineno, upper.value))
    assert bad == [], bad


# ============================================ 2) 族 A：同一条消息，四处同一结果
def test_a_real_layer1_diagnosis_survives_intact_in_every_family_a_entry():
    """真实层 1 文案（不是构造的 3000 个 x）四处逐字符相同、四段齐全。

    改前：`docx_create` 给 606 字符，其余三处给 200（差异就是本单要消灭的分叉）。
    """
    caught = None
    try:
        mo.assert_no_unsupported_commands("\\label{x}")
    except Exception as exc:  # 层 1 守卫拒收
        caught = exc
    if caught is None:
        pytest.fail("层 1 守卫没拦住 \\label —— 判据本身变了")

    texts = {
        "docx_create": dc._failure_error_text(caught),
        "math_omml": mo.failure_error_text(caught),
        "docx_mathify": dm.failure_error_text(caught),
        "insert_formula": ins.failure_error_text(caught),
    }
    assert len(set(texts.values())) == 1, {k: len(v) for k, v in texts.items()}
    text = texts["docx_create"]
    assert text.startswith("LatexGuardError: "), text[:40]
    assert not text.endswith(MARK), "短于预算的文案不该被截"
    for section in ("症状", "成因", "替代写法", "怎么做"):
        assert section in text, (section, len(text))


def test_the_math_omml_phasor_entry_truncates_like_the_create_entry(monkeypatch):
    """`latex_to_omml_safe` 的相量点失败分支（`math_omml.py:1271`）。"""
    stub = types.ModuleType("fix_phasor_dot")
    stub.fix_phasor_dots = _raise_boom
    monkeypatch.setitem(sys.modules, "fix_phasor_dot", stub)
    monkeypatch.setattr(mo, "latex_to_omml_lxml", lambda *a, **k: object())
    monkeypatch.setattr(mo, "assert_legal", lambda *a, **k: None)

    stats = {}
    mo.latex_to_omml_safe("x", stats=stats)
    err = stats["phasor_errors"][0]["error"]
    assert err == _boom_text()
    assert len(err) == CAP and err.endswith(MARK), (len(err), err[-8:])
    assert err.startswith("Boom: ")


def test_the_mathify_phasor_entry_truncates_like_the_create_entry(monkeypatch):
    """`docx_mathify._omml_with_phasor` 的相量点失败分支（`:735`）。"""
    monkeypatch.setattr(dm, "latex_to_omml_lxml", lambda *a, **k: object())
    monkeypatch.setattr(dm, "fix_phasor_dots", _raise_boom)

    stats = {}
    dm._omml_with_phasor("x", stats)
    err = stats["phasor_errors"][0]["error"]
    assert err == _boom_text()
    assert len(err) == CAP and err.endswith(MARK)
    assert err.startswith("Boom: ")
    assert stats.get("phasor_fixes", 0) == 0, "失败不该被算成修好了"


def test_the_insert_formula_phasor_entry_truncates_like_the_create_entry(monkeypatch):
    """`insert_formula._omml_stdlib` 的模块级 `_LAST_PHASOR_ERROR`（`:142`）。"""
    from lxml import etree

    omml = ('<m:oMath xmlns:m="%s"><m:r><m:t>x</m:t></m:r></m:oMath>' % mo.M_NS)
    monkeypatch.setattr(ins, "latex_to_omml_lxml", lambda *a, **k: etree.fromstring(omml))
    monkeypatch.setattr(ins, "fix_phasor_dots", _raise_boom)
    monkeypatch.setattr(ins, "_LAST_PHASOR_ERROR", None)

    ins._omml_stdlib("x", False)
    err = ins._LAST_PHASOR_ERROR
    assert err == _boom_text()
    assert len(err) == CAP and err.endswith(MARK)
    assert err.startswith("Boom: ")


# ============================================ 3) 族 B：能装下长消息、且不带前缀
def _family_b_sites(monkeypatch):
    """让三个族 B 站点各走一次失败分支，返回 [(站点, 记录), ...]。"""
    from docx import Document

    monkeypatch.setattr(dm, "_om_or_scripts", lambda *a, **k: None)
    monkeypatch.setattr(dm, "_omml_with_phasor", _raise_boom)

    out = []

    stats = {"failed": [], "latex_guard_hits": []}
    dm._om_or_text("x", "FALLBACK", stats)
    out.append(("_om_or_text", stats["failed"][-1]))

    p_el = Document().add_paragraph()._p
    stats = {"failed": [], "latex_guard_hits": []}
    dm.rebuild(p_el, [], stats,
               eqnum={"latex": "x", "num": "(1)", "orig": "x (1)", "rpr": None})
    out.append(("rebuild/eqnum", stats["failed"][-1]))

    p_el = Document().add_paragraph()._p
    stats = {"failed": [], "latex_guard_hits": []}
    seg = {"kind": "math", "latex": "x", "atoms": [{"rpr": None, "ch": "x"}]}
    dm.rebuild(p_el, [seg], stats)
    out.append(("rebuild/seg", stats["failed"][-1]))
    return out


@pytest.mark.parametrize("site", ["_om_or_text", "rebuild/eqnum", "rebuild/seg"])
def test_family_b_record_holds_more_than_two_hundred_chars(site, monkeypatch):
    """三处 `stats["failed"]` 都按 1000 走，且**不带**类名前缀（既有契约）。"""
    records = dict(_family_b_sites(monkeypatch))
    rec = records[site]
    err = rec["error"]
    assert len(err) == CAP, (site, len(err))
    assert err.endswith(MARK), (site, err[-8:])
    assert not err.startswith("Boom"), (site, err[:20])
    assert "Boom" not in err, site
    assert set(rec) == {"latex", "error", "kind"}, (site, sorted(rec))
    assert rec["kind"] == dm.CONVERT_KIND, (site, rec["kind"])


# ============================================================ 4) 边界：短与病态
def test_a_short_message_is_untouched_in_both_families():
    """短消息一个字符都不动、也不许加尾标（截断记号只能出现在真被截时）。"""
    short = Boom("short")
    assert dc._failure_error_text(short) == "Boom: short"
    assert mo.failure_error_text(short) == "Boom: short"
    assert mo.failure_message_text(short) == "short"
    assert MARK not in mo.failure_error_text(short)
    assert MARK not in mo.failure_message_text(short)


def test_a_pathological_message_lands_exactly_on_the_budget():
    """3000 字符 → 恰好 CAP 个字符、以省略号收尾、前缀还在。"""
    text = mo.failure_error_text(Boom(LONG))
    assert len(text) == CAP, len(text)
    assert text.endswith(MARK)
    assert text.startswith("Boom: " + "x" * 10)
    assert text[:CAP - len(MARK)] == "Boom: " + "x" * (CAP - len(MARK) - 6)
    bare = mo.failure_message_text(Boom(LONG))
    assert len(bare) == CAP and bare.endswith(MARK)


# ================================================ 5) 端到端：真 CLI 的产物字段
@needs_l2m
def test_the_docx_create_cli_reports_the_whole_diagnosis(tmp_path):
    """真子进程：层 1 拒收的 `error` 从 177 字符放宽到 400 以上、四段齐全。"""
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps({"blocks": [{"type": "latex", "latex": GUARD_LATEX}]}),
                    encoding="utf-8")
    out = tmp_path / "out.docx"
    proc = subprocess.run(
        [sys.executable, "-X", "utf8", str(SCRIPTS / "docx_create.py"),
         str(spec), str(out)],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        cwd=str(SKILL))
    assert proc.returncode == 3, (proc.returncode, proc.stderr)
    payload = [line for line in proc.stdout.splitlines() if line.strip().startswith("{")]
    assert payload, proc.stdout
    data = json.loads(payload[-1])
    err = data["formula_failures"][0]["error"]
    assert len(err) > 400, len(err)
    for section in ("症状", "成因", "替代写法", "怎么做"):
        assert section in err, (section, len(err))
    assert "\\rule" in err