# -*- coding: utf-8 -*-
r"""``formula_failures[]`` 的条目 schema —— 下游按字段名读它，改一个键就是静默破坏。

## 为什么单独一个文件

`scripts/docx_create.py` 的 `latex` block 转换失败时，把失败 append 进
`formula_failures`（`docx_create.py:1496-1506`），再由 `main` 打进 stdout JSON
（`:2150-2154`）并决定退出码 `3`（`:2155-2163`）。这个列表的**字段名**此前没有
测试钉住：`tests/test_create_latex_block.py` 只顺手断言了其中几个键**各自的值**，
没钉「集合恰好是这三个」—— 多一个键（下游 schema 校验会拒）或改个名字
（`latex` → `tex`，下游读不到）都不会红。本文件专钉 schema。

## 真 schema（读代码得来，不是印象）

| 键 | 类型 | 出现条件 | 出处 |
|---|---|---|---|
| `block` | `int` | 每次失败都有；spec 里 `blocks` 的下标 | `docx_create.py:1503` |
| `latex` | `str` | 每次失败都有；**原文**，未经 keep_spacing 改写 | `:1504` |
| `error` | `str` | 每次失败都有；`"<异常类名>: <message>"`，整条给出，上限 `docx_create.FAILURE_ERROR_MAX_CHARS`（1000） | `:1505` |

三个键之外**没有**第四个键：没有 `index`、没有 `type`、没有 `message`、没有
`suggestion`。要加键就同时改这里与下游，否则本文件立刻红。

## 退出码实测（不是从文档抄来的）

层 1 硬拒（`\rule` / `\hspace`，`math_omml.assert_no_unsupported_commands`）与
`latex2mathml` 语法错（`\frac`）**都**被 `docx_create.py:1495` 的
`except Exception` 接住，记成 failure 后**照写文档、退 3** —— 不是 `1`。
`1` 是单条入口 `insert_formula` 的口径（那里没有 `formula_failures` 可记），
与模块文档 `:145` / `:160` 的描述一致。实测读数见
`docs/reports/P30-E-FAILURE-SCHEMA.md` §2。

## 门控：按调用链逐条判（教训 176 的反向用法）

| 用例 | 走到哪 | 标记 |
|---|---|---|
| `\rule` / `\hspace` | `:1027` 先 import `latex2mathml`；`:1041` 层 1 守卫在 `lconv.convert`（`:1045`）与 `xslt()`（`:1069`）**之前**抛 `LatexGuardError`，不碰 XSLT | `needs_l2m` |
| `\frac` | 走到 `:1045` 的 `lconv.convert` 才抛 `LatexSyntaxError`，同样在 `xslt()` 之前 | `needs_l2m` |
| 能转的公式 | 真走 `xslt()`，要 `MML2OMML.XSL` | `needs_omml` |
| 没有 `latex` block 的 spec | 完全不碰公式链 | 不加门控 |

在无 Office 的 CI 腿上：`needs_omml` 那两条 skip，其余**照跑** —— schema 契约
本身在 CI 上是真验证的，不靠本机 Office 撑假绿灯。

`needs_l2m` 已由 P30-D 收进 `tests/_omml.py`（`:134`），本文件直接 import，
不再本地复制一份判定（两份判定 = 静默分叉）。
"""
from __future__ import annotations

import json
import re
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

SKILL = Path(__file__).resolve().parents[1]
SCRIPTS = SKILL / "scripts"
CREATE = SCRIPTS / "docx_create.py"
sys.path.insert(0, str(SCRIPTS))

import docx_create as dc  # noqa: E402
from _omml import needs_l2m, needs_omml  # noqa: E402

# 层 1 硬拒的两条（P29 起）：都在 ``keep_spacing`` 与 ``lconv.convert`` 之前抛，
# 所以只要 ``latex2mathml`` 在就能真跑 —— 不需要 Office。
GUARD_LATEX = r"\rule{10pt}{2pt}"
GUARD_HSPACE = r"\hspace{1em}"
# 语法错：要走到 ``lconv.convert``（:1045）才抛 LatexSyntaxError，
# 同样在 ``xslt()``（:1069）之前 —— 也不需要 Office。
SYNTAX_LATEX = r"\frac"

REQUIRED_KEYS = {"block", "latex", "error"}
# 上限从 `docx_create.FAILURE_ERROR_MAX_CHARS` 取单一来源，本文件不再硬编码一个
# 数字（两份判定 = 静默分叉，与 `needs_l2m` 同一个理由）。这个数在 P30-H 之前是
# 「外层 200」，而真正生效的是内层 160：层 1 的四段文案被切在第 2 段，
# `替代写法` / `怎么做` 根本没进字段（实测 `"替代写法" in error == False`）。
ERROR_CAP = dc.FAILURE_ERROR_MAX_CHARS


# ---------------------------------------------------------------- helpers
def _payload(proc):
    """stdout 里那一行 JSON（``docx_create`` 只打一行，成功失败都是）。"""
    text = (proc.stdout or "").strip()
    if not text:
        return None
    for line in reversed(text.splitlines()):
        stripped = line.strip()
        if not stripped.startswith("{"):
            continue
        try:
            return json.loads(stripped)
        except json.JSONDecodeError:
            continue
    return None


def _run_create(tmp_path, blocks, name="spec.json"):
    """真 CLI（subprocess）：schema 是 stdout JSON 的形状，只有子进程测得准。"""
    spec = tmp_path / name
    spec.write_text(json.dumps({"blocks": blocks}, ensure_ascii=False),
                    encoding="utf-8")
    out = tmp_path / (name.replace(".json", ".docx"))
    proc = subprocess.run(
        [sys.executable, "-X", "utf8", str(CREATE), str(spec), str(out)],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        cwd=str(SKILL))
    return proc, _payload(proc), out


def _control_sequence(latex):
    r"""取第一条控制序列（``\\rule{10pt}{2pt}`` → ``\\rule``）。

    不用 ``split("{")[0]``：``a\\hspace{1em}b`` 会切出 ``a\\hspace``，而层 1 文案
    引的是原文的 repr（``'a\\\\hspace{1em}b'``），那个前缀对不上。
    """
    return re.search(r"\\[A-Za-z]+", latex).group(0)


def _stderr_lines(proc):
    return [ln for ln in (proc.stderr or "").splitlines() if ln.strip()]


# ---------------------------------------------------------------- 对照组（无门控）
def test_a_spec_without_any_formula_reports_an_empty_list(tmp_path):
    """没有 ``latex`` block 时完全不碰公式链 —— 这条在无 Office、无 l2m 的腿上也真跑。

    ``formula_failures`` 键**永远在**且永远是 list：下游 ``for`` 循环不会因为
    ``None`` 崩，也不需要 ``.get(..., [])`` 兜底。
    """
    proc, payload, out = _run_create(tmp_path, [
        {"type": "heading", "text": "无公式", "level": 1},
        {"type": "paragraph", "text": "正文"},
    ])
    assert proc.returncode == 0, proc.stderr
    assert payload is not None
    assert payload["ok"] is True
    assert "formula_failures" in payload
    assert isinstance(payload["formula_failures"], list)
    assert payload["formula_failures"] == []
    assert payload["blocks"] == 2
    assert payload["output"] == str(out)


# ---------------------------------------------------------------- 条目 schema
@needs_l2m
def test_a_failed_conversion_is_recorded_as_exactly_one_entry(tmp_path):
    """一次失败 = 一个 dict，键集合**恰好** ``{block, latex, error}``。"""
    proc, payload, _out = _run_create(tmp_path, [
        {"type": "heading", "text": "脏", "level": 1},
        {"type": "paragraph", "text": "前"},
        {"type": "latex", "latex": GUARD_LATEX},
        {"type": "paragraph", "text": "后"},
    ])
    assert proc.returncode == 3, (proc.returncode, proc.stderr)
    failures = payload["formula_failures"]
    assert isinstance(failures, list), failures
    assert len(failures) == 1, failures
    entry = failures[0]
    assert isinstance(entry, dict), entry
    assert set(entry) == REQUIRED_KEYS, sorted(entry)
    # 类型按代码里的字面量：block 是 enumerate 出来的 int（不是 bool、不是 str）
    assert type(entry["block"]) is int, type(entry["block"])
    assert type(entry["latex"]) is str, type(entry["latex"])
    assert type(entry["error"]) is str, type(entry["error"])
    assert entry["block"] == 2, entry["block"]
    assert entry["latex"] == GUARD_LATEX, entry["latex"]


@needs_l2m
@pytest.mark.parametrize("latex,kind", [
    (GUARD_LATEX, "LatexGuardError"),
    (GUARD_HSPACE, "LatexGuardError"),
    (SYNTAX_LATEX, "LatexSyntaxError"),
], ids=["guard-rule", "guard-hspace", "syntax-frac"])
def test_every_failure_branch_produces_the_same_key_set(tmp_path, latex, kind):
    """三个失败分支（层 1 两条 + 语法错一条）必须写同构的条目。

    多一个键 = 下游 schema 校验会拒；少一个 = 下游 KeyError。所以集合**恰好**，
    而不是「至少包含」。分支不同、形状必须相同。
    """
    proc, payload, _out = _run_create(tmp_path, [{"type": "latex", "latex": latex}])
    assert proc.returncode == 3, (proc.returncode, proc.stderr)
    failures = payload["formula_failures"]
    assert len(failures) == 1, failures
    entry = failures[0]
    assert set(entry) == REQUIRED_KEYS, sorted(entry)
    assert (type(entry["block"]), type(entry["latex"]),
            type(entry["error"])) == (int, str, str)
    assert entry["block"] == 0, entry["block"]
    assert entry["latex"] == latex, entry["latex"]
    assert entry["error"].startswith(kind + ": "), entry["error"][:80]


@needs_l2m
def test_block_index_is_the_position_in_the_spec_not_the_nth_failure(tmp_path):
    """``block`` 是 spec 里的下标，不是「第几个失败」—— 下游靠它回指源文件。"""
    proc, payload, _out = _run_create(tmp_path, [
        {"type": "paragraph", "text": "0"},
        {"type": "latex", "latex": GUARD_LATEX},
        {"type": "paragraph", "text": "2"},
    ])
    assert proc.returncode == 3, proc.stderr
    assert [e["block"] for e in payload["formula_failures"]] == [1]


@needs_l2m
def test_the_latex_field_is_the_verbatim_source(tmp_path):
    r"""``a\hspace{1em}b`` 原样入册 —— 写的是 spec 的串，不是改写后的形态。

    ``keep_spacing`` 会把 ``\quad`` 一族改写成控制空格，而层 1 守卫在它**之前**
    跑（`math_omml.py:1041`）；下游拿这条 latex 去 grep 源文件时才找得到。
    """
    src = "a" + GUARD_HSPACE + "b"
    proc, payload, _out = _run_create(tmp_path, [{"type": "latex", "latex": src}])
    assert proc.returncode == 3, proc.stderr
    assert payload["formula_failures"][0]["latex"] == src


@needs_l2m
@pytest.mark.parametrize("latex", [GUARD_LATEX, "a" + GUARD_HSPACE + "b"],
                         ids=["rule", "hspace"])
def test_the_error_text_locates_the_formula_and_names_the_cause(tmp_path, latex):
    """这个字段存在的全部意义：看到它就知**哪一条**、**为什么**。

    所以不满足于「是个非空字符串」：必须带异常类名、命令名、以及诊断正文
    （层 1 的四段文案里的「症状」段），不能是空壳 message。
    """
    proc, payload, _out = _run_create(tmp_path, [{"type": "latex", "latex": latex}])
    assert proc.returncode == 3, proc.stderr
    err = payload["formula_failures"][0]["error"]
    assert err.startswith("LatexGuardError: "), err[:80]
    assert _control_sequence(latex) in err, (latex, err)
    # 层 1 文案用 repr 引原文，反斜杠会加倍（``'a\\\\hspace…'``）—— 两种形态收一种，
    # 但必须能定位到**这一条**公式，不能只给一句泛泛的失败描述。
    assert latex in err or latex.replace("\\", "\\\\") in err, (latex, err)
    assert "症状" in err, err


@needs_l2m
def test_a_syntax_error_names_the_upstream_step_and_the_latex(tmp_path):
    """语法错那一支不能只报「失败了」—— 要点出是哪一跳（latex2mathml）翻的哪条。"""
    proc, payload, _out = _run_create(tmp_path,
                                     [{"type": "latex", "latex": SYNTAX_LATEX}])
    assert proc.returncode == 3, proc.stderr
    err = payload["formula_failures"][0]["error"]
    assert err.startswith("LatexSyntaxError: "), err[:80]
    assert "latex2mathml" in err, err
    assert SYNTAX_LATEX in err, err


@needs_l2m
def test_the_whole_diagnosis_survives_into_the_error_field(tmp_path):
    r"""层 1 的四段文案（症状 / 成因 / 替代写法 / 怎么做）必须**整段**到达 `error`。

    这个字段存在的意义就是让下游直接告诉用户「该改成什么写法」，而层 1 把可执行的
    替代语法写在**最后两段**。P30-H 之前 `:1505` 曾写作
    `f"{cls}: {str(exc)[:160]}"[:200]` —— 内层 160 先生效，字段被截在 177 字符，
    `替代写法` 与 `怎么做` 都没进字段（当时实测 `"替代写法" in error == False`），
    下游只能从 `error` 读到「失败了」。P30-H 已改为单级 1000 + `…`。

    所以这里不满足于「是个长字符串」：四段段名必须在，且必须点出那条命令的**具体
    替代语法**（`\rule` 那条给 `\frac` / `\overline`）。少了替代那段
    就等于这个字段白留。
    """
    proc, payload, _out = _run_create(tmp_path, [{"type": "latex", "latex": GUARD_LATEX}])
    assert proc.returncode == 3, proc.stderr
    err = payload["formula_failures"][0]["error"]
    for section in ("症状", "成因", "替代写法", "怎么做"):
        assert section in err, (section, err)
    assert r"\frac" in err or r"\overline" in err, err
    # 「怎么做」是最后一段：它整句都在，说明消息没有被截在中间。
    assert "按上面的替代写法改掉再转" in err, err
    assert len(err) <= ERROR_CAP, len(err)


@needs_l2m
@pytest.mark.parametrize("latex,alternatives", [
    ("a" + GUARD_HSPACE + "b", [r"\quad"]),
], ids=["hspace"])
def test_the_diagnosis_names_the_replacement_for_that_very_command(tmp_path, latex,
                                                                  alternatives):
    r"""替代清单是**这一条命令**的，不是同一段万能文案：`\hspace` 给的是间距写法。"""
    proc, payload, _out = _run_create(tmp_path, [{"type": "latex", "latex": latex}])
    assert proc.returncode == 3, proc.stderr
    err = payload["formula_failures"][0]["error"]
    assert "替代写法" in err and "怎么做" in err, err
    assert any(alt in err for alt in alternatives), err


def test_the_budget_still_bounds_a_pathological_message():
    """防病态长度的上限还在，且截断留记号 —— 放宽不能变成「不截」。

    P30-H 把两级截断合并成一级：原式外层 200 在「前缀 17-20 固定」的两级结构里
    **永远够不到**，是死代码。合并之后「上限仍然生效」这件事必须单独钉一条，
    否则下一次有人顺手删掉 `[:cap]` 也不会有任何用例变红。
    """
    class Boom(Exception):
        pass

    exc = Boom("x" * (ERROR_CAP * 3))
    text = dc._failure_error_text(exc)
    assert text.startswith("Boom: "), text[:40]
    assert len(text) == ERROR_CAP, len(text)
    assert text.endswith(dc._TRUNCATION_MARK), text[-10:]
    # 短消息一个字符都不动（不引入「总是加省略号」的新形态）
    assert dc._failure_error_text(Boom("short")) == "Boom: short"


@needs_l2m
def test_two_failures_are_listed_in_spec_order(tmp_path):
    """多条失败按 spec 顺序排，不重排、不去重、不合并。"""
    proc, payload, _out = _run_create(tmp_path, [
        {"type": "latex", "latex": GUARD_LATEX},
        {"type": "latex", "latex": GUARD_HSPACE},
    ])
    assert proc.returncode == 3, proc.stderr
    failures = payload["formula_failures"]
    assert [e["block"] for e in failures] == [0, 1]
    assert [e["latex"] for e in failures] == [GUARD_LATEX, GUARD_HSPACE]
    assert all(set(e) == REQUIRED_KEYS for e in failures)


# ---------------------------------------------------------------- 退出码 / 产物
@needs_l2m
def test_exit_three_and_the_product_exists_with_the_latex_left_in_place(tmp_path):
    """D-024 ``3`` = 有产物但公式没转成：文件必须在，LaTeX 原文留在段落里。"""
    proc, payload, out = _run_create(tmp_path, [
        {"type": "paragraph", "text": "正文"},
        {"type": "latex", "latex": GUARD_LATEX},
    ])
    assert proc.returncode == 3, (proc.returncode, proc.stderr)
    assert proc.returncode != 1, "1 是「处理不了」；这里产物已经写盘"
    assert payload["ok"] is False
    assert payload["output"] == str(out)
    assert out.exists(), "退出码 3 的语义是「有产物」"
    with zipfile.ZipFile(out) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    assert GUARD_LATEX in xml, "失败的那条要以 LaTeX 原文留在文档里（:1507）"


@needs_l2m
def test_the_stderr_warning_counts_the_failures_and_never_says_error(tmp_path):
    """stderr 恰好一行 ``warning:``，条数 = 失败条数；``error:`` 是 exit 2 的专属记号。"""
    proc, _payload_json, _out = _run_create(tmp_path, [
        {"type": "latex", "latex": GUARD_LATEX},
        {"type": "latex", "latex": GUARD_HSPACE},
    ])
    assert proc.returncode == 3, proc.stderr
    lines = _stderr_lines(proc)
    warnings = [ln for ln in lines if ln.startswith("warning:")]
    assert len(warnings) == 1, lines
    assert "2 latex block(s) did not convert" in warnings[0], warnings[0]
    assert not any(ln.startswith("error:") for ln in lines), lines
    assert "Traceback" not in proc.stderr


# ---------------------------------------------------------------- 库入口分支
@needs_l2m
def test_the_library_caller_without_a_list_still_gets_the_exception():
    """``formula_failures=None``（默认）时**不**吞异常 —— 库调用方要拿到 traceback。

    ``docx_create.py:1496-1497``。删掉那句 ``raise``，库入口就静默变哑：
    ``add_block`` 会返回一个空段落，调用方以为公式写进去了。
    """
    import math_omml
    from docx import Document

    doc = Document()
    with pytest.raises(math_omml.LatexGuardError):
        dc.add_block(doc, {"type": "latex", "latex": GUARD_LATEX})


# ---------------------------------------------------------------- 真转换（对照组）
@needs_omml
def test_a_convertible_formula_leaves_the_list_empty(tmp_path):
    """对照组（真走 XSLT）：能转的公式一条都不记，``ok`` 才是 true 的实义。"""
    proc, payload, out = _run_create(tmp_path, [
        {"type": "paragraph", "text": "正文"},
        {"type": "latex", "latex": "E = mc^2"},
        {"type": "latex", "latex": "\\frac{a}{b} = c", "display": True},
    ])
    assert proc.returncode == 0, (proc.returncode, proc.stderr)
    assert payload["ok"] is True
    assert payload["formula_failures"] == []
    assert out.exists()


@needs_omml
def test_a_converting_block_is_not_recorded_beside_a_failing_one(tmp_path):
    """一好一坏：只记坏的那条 —— 不许把成功也当失败凑数。"""
    proc, payload, _out = _run_create(tmp_path, [
        {"type": "latex", "latex": "E = mc^2"},
        {"type": "latex", "latex": GUARD_LATEX},
    ])
    assert proc.returncode == 3, (proc.returncode, proc.stderr)
    failures = payload["formula_failures"]
    assert len(failures) == 1, failures
    assert failures[0]["block"] == 1
    assert failures[0]["latex"] == GUARD_LATEX

