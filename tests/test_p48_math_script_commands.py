# -*- coding: utf-8 -*-
r"""纯脚本文本路由必须读完整 LaTeX 控制词，报告不得把文本角标算成 OMML。

合成样例：源文本 PV^γ=C，linear_to_latex 给 PV^\gamma =C。
修复前 _latex_to_pieces 的无花括号分支只取 ^ 后一个字符（反斜杠），
上标 run 是反斜杠，其余 "gamma =C" 落到基线。修复后整个 \gamma 必须在
superscript run 里变成 γ；未知命令必须让纯脚本解析失败并交回 OMML 路径。

同时锁定报告口径：去向计数按实际转换执行单元（普通公式每片段 1 个，对齐表
每个非空左/右单元格各 1 个）= 原生 OMML（m:oMath，本次生成的实际产物）+
text_scripts（普通 run + w:vertAlign）+ plain_no_layout（无角标普通文字）+
失败保留原文；不得拿按行计数的 math_segments 跨单位倒减或用 max(0) 掩盖。
stats 的 JSON 字段契约保持不变。
"""
from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

from docx.oxml.ns import qn  # noqa: E402

import docx_mathify as M  # noqa: E402
from _omml import needs_omml  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_NS = {"w": W_NS, "m": M_NS}


def _direct_runs(p):
    """取段落 direct-child w:r，返回 [(可见文字, vertAlign 或 None)]。"""
    out = []
    for r in p.findall(qn("w:r")):
        text = "".join(t.text or "" for t in r.findall(qn("w:t")))
        if not text:
            continue
        val = None
        rpr = r.find(qn("w:rPr"))
        if rpr is not None:
            va = rpr.find(qn("w:vertAlign"))
            if va is not None:
                val = va.get(qn("w:val"))
        out.append((text, val))
    return out


def _document_root(docx_path):
    with zipfile.ZipFile(str(docx_path)) as z:
        return etree.fromstring(z.read("word/document.xml"))


# ---------------------------------------------------------------- 控制词回退的根因
@pytest.mark.parametrize("latex, expected", [
    (r"PV^\gamma=C", [("PV", None), ("γ", "superscript"), ("=C", None)]),
    (r"PV^\gamma =C", [("PV", None), ("γ", "superscript"), ("=C", None)]),
    (r"x^\alpha=1", [("x", None), ("α", "superscript"), ("=1", None)]),
    (r"x^\alpha =1", [("x", None), ("α", "superscript"), ("=1", None)]),
    (r"x_\beta=1", [("x", None), ("β", "subscript"), ("=1", None)]),
    (r"x_\gamma =2", [("x", None), ("γ", "subscript"), ("=2", None)]),
])
def test_unbraced_control_word_is_read_whole(latex, expected):
    pieces = M._latex_to_pieces(latex)
    assert pieces == expected
    assert M.is_pure_script_detail(latex) == (True, "pure_script")
    # 任何一段都不许把命令名的残片留作可见文字，也不许出现反斜杠。
    for text, _vert in pieces:
        assert not text.startswith("gamma")
        assert "\\" not in text


# ---------------------------------------------------------------- 符号映射与合法反斜杠
@pytest.mark.parametrize("latex, expected", [
    (r"x^\infty", [("x", None), ("∞", "superscript")]),
    (r"x^\times", [("x", None), ("×", "superscript")]),
    (r"x^\circ", [("x", None), ("°", "superscript")]),
    (r"x^\alpha", [("x", None), ("α", "superscript")]),
    (r"x^\backslash", [("x", None), ("\\", "superscript")]),
    (r"x_\backslash", [("x", None), ("\\", "subscript")]),
    (r"x^{\backslash}", [("x", None), ("\\", "superscript")]),
    (r"a\backslash b", [("a\\b", None)]),
])
def test_symbol_control_words_and_literal_backslash(latex, expected):
    r"""合法字符 \backslash 仍可用，不得靠「残留反斜杠一律拒绝」换正确。"""
    assert M._latex_to_pieces(latex) == expected


def test_literal_backslash_script_becomes_vert_align_run():
    runs = M._script_runs(r"x^\backslash", None)
    assert runs is not None and len(runs) == 2
    assert "".join(t.text or "" for t in runs[0].findall(qn("w:t"))) == "x"
    rpr = runs[1].find(qn("w:rPr"))
    assert rpr.find(qn("w:vertAlign")).get(qn("w:val")) == "superscript"
    assert "".join(t.text or "" for t in runs[1].findall(qn("w:t"))) == "\\"


# ---------------------------------------------------------------- 边界不吞后续正文
@pytest.mark.parametrize("latex, expected", [
    (r"x^\gamma y^2",
     [("x", None), ("γ", "superscript"), ("y", None), ("2", "superscript")]),
    (r"x^\gamma+1", [("x", None), ("γ", "superscript"), ("+1", None)]),
    (r"x^\alpha\beta", [("x", None), ("α", "superscript"), ("β", None)]),
    (r"x^\mathrm{ab}+c", [("x", None), ("ab", "superscript"), ("+c", None)]),
    (r"x^\mathrm ab", [("x", None), ("a", "superscript"), ("b", None)]),
    (r"x^\,=1", [("x", None), ("\u00a0", "superscript"), ("=1", None)]),
    (r"a~b^{2}", [("a\u00a0b", None), ("2", "superscript")]),
    (r"PV^{\gamma}=C", [("PV", None), ("γ", "superscript"), ("=C", None)]),
])
def test_command_boundary_and_brace_path_unchanged(latex, expected):
    assert M._latex_to_pieces(latex) == expected


# ---------------------------------------------------------------- 未知命令回退 OMML
@pytest.mark.parametrize("latex", [
    r"x^\unknowncmd",
    r"x_\unknowncmd",
    r"x^\alpha\unknowncmd",
    r"a\unknowncmd^2",
    r"x^\frac{1}{2}",
    r"x^\sqrt{2}",
    r"x^\mathrm",
    r"x^\mathrm{ab",
])
def test_unknown_or_unexpandable_command_returns_none(latex):
    assert M._latex_to_pieces(latex) is None


def test_unknown_script_command_routes_to_omml_without_text_counters():
    for latex in (r"x^\unknowncmd", r"x_\unknowncmd", r"x^\alpha\unknowncmd"):
        ok, why = M.is_pure_script_detail(latex)
        assert ok is False
        assert why == "unexpandable_cmd"
        stats = {}
        assert M._om_or_scripts(latex, None, stats) is None
        assert stats == {}


@needs_omml
def test_unknown_script_command_reaches_omml_guard_not_backslash_text():
    r"""未知词也走 OMML 分支：守卫拒收（记 latex_guard_hits），不落成文本上标。"""
    stats = {"failed": [], "latex_guard_hits": []}
    with pytest.raises(Exception) as ei:
        M._omml_with_phasor(r"x^\unknowncmd", stats)
    assert type(ei.value).__name__ == "LatexGuardError"
    assert "unknowncmd" in str(ei.value)
    assert len(stats["latex_guard_hits"]) == 1
    assert stats["failed"] == []
    assert stats.get("text_scripts", 0) == 0


# ---------------------------------------------------------------- 文本路由计数
def test_text_script_route_counts_and_xml_only_has_gamma_superscript():
    stats = {}
    runs = M._om_or_scripts(r"PV^\gamma =C", None, stats)
    assert runs is not None and len(runs) == 3
    assert stats["text_scripts"] == 1
    assert stats["text_script_rows"] == [r"PV^\gamma =C"]
    assert stats.get("plain_no_layout", 0) == 0
    texts = ["".join(t.text or "" for t in r.findall(qn("w:t"))) for r in runs]
    assert texts == ["PV", "γ", "=C"]
    assert runs[1].find(qn("w:rPr")).find(qn("w:vertAlign")).get(qn("w:val")) == "superscript"
    xml = "".join(etree.tostring(r, encoding="unicode") for r in runs)
    assert 'w:vertAlign w:val="superscript"' in xml
    assert "gamma" not in xml
    assert ">\\<" not in xml


# ---------------------------------------------------------------- 报告计数口径
def test_report_counts_actual_stats_and_does_not_mutate_stats():
    stats = {"math_segments": 125, "text_scripts": 18, "plain_no_layout": 0, "failed": []}
    before = dict(stats)
    counts = M._report_route_counts(stats, [])
    assert counts == {"total": 125, "native_omml": 107, "text_scripts": 18,
                      "plain_no_layout": 0, "failed": 0}
    assert stats == before
    assert "native_omml" not in stats


def test_report_counts_legacy_stats_missing_keys_and_failures():
    stats = {"failed": [{"kind": "guard"}, {"kind": "convert"}]}
    rows = [{"latex": "x^{2}"}] * 5
    counts = M._report_route_counts(stats, rows)
    assert counts == {"total": 5, "native_omml": 3, "text_scripts": 0,
                      "plain_no_layout": 0, "failed": 2}
    assert stats == {"failed": [{"kind": "guard"}, {"kind": "convert"}]}


def test_report_counts_dry_run_preview_uses_rows_not_zero_buckets():
    stats = {"math_segments": 4, "failed": [], "text_scripts": 0, "plain_no_layout": 0}
    rows = [
        {"latex": "s=10km", "no_layout": "plain_quantity"},
        {"latex": r"x^\gamma=1"},
        {"latex": r"\frac{1}{2}"},
        {"latex": r"x^\unknowncmd"},
    ]
    counts = M._report_route_counts(stats, rows, dry_run=True)
    assert counts == {"total": 4, "native_omml": 2, "text_scripts": 1,
                      "plain_no_layout": 1, "failed": 0}
    assert stats["text_scripts"] == 0 and stats["plain_no_layout"] == 0


# ---------------------------------------------------------------- 合成 DOCX 端到端
def _mathify_doc(tmp_path, paragraphs, dry_run=False):
    from docx import Document
    doc = Document()
    for text in paragraphs:
        doc.add_paragraph(text)
    src = tmp_path / "in.docx"
    doc.save(str(src))
    out = None if dry_run else tmp_path / "out.docx"
    report = tmp_path / "report.md"
    stats = M.mathify(src, out, report, None, dry_run=dry_run)
    return stats, out, report


def test_end_to_end_pure_scripts_xml_and_report(tmp_path):
    sources = ["PV^γ=C", "x^α=1", "x^2=1", "s=10km", "K=1.0×10^2", "a=9.8m/s²"]
    expected = [
        [("PV", None), ("γ", "superscript"), ("=C", None)],
        [("x", None), ("α", "superscript"), ("=1", None)],
        [("x", None), ("2", "superscript"), ("=1", None)],
        [("s=10km", None)],
        [("K=1.0×10", None), ("2", "superscript")],
        [("a=9.8\u00a0m/s", None), ("2", "superscript")],
    ]
    stats, out, report_path = _mathify_doc(tmp_path, sources)
    assert stats["failed"] == []
    assert stats["math_segments"] == 6
    assert stats["text_scripts"] == 5
    assert stats["plain_no_layout"] == 1
    assert len(stats["text_script_rows"]) == 5
    assert "native_omml" not in stats

    root = _document_root(out)
    paragraphs = list(root.iter(qn("w:p")))
    assert len(paragraphs) == len(sources)
    for i, (p, runs_expected) in enumerate(zip(paragraphs, expected)):
        assert p.findall(".//{%s}oMath" % M_NS) == [], "paragraph %d unexpectedly OMML" % i
        assert _direct_runs(p) == runs_expected, "paragraph %d" % i
        # 合法落地的文本脚本不能让控制词残片泄漏到任何可见 run。
        for text, _vert in _direct_runs(p):
            assert "gamma" not in text
            assert "\\" not in text

    report = report_path.read_text(encoding="utf-8")
    assert "转换片段：6" in report
    assert "免排版降级：1" in report
    assert "失败：0" in report
    assert ("转换片段去向：转换执行单元总数 6 = 原生 OMML（m:oMath）0 + "
            "文本上下标（text_scripts）5 + 免排版降级（plain_no_layout）1") in report
    assert "text_scripts 是纯上下标落成普通 run + w:vertAlign（不是 OMML" in report
    assert "转换失败" not in report


def test_end_to_end_dry_run_report_previews_routes_without_mutating_stats(tmp_path):
    sources = ["x^2=1", "s=10km", "x^2/16+y^2/9=1"]
    stats, out, report_path = _mathify_doc(tmp_path, sources, dry_run=True)
    assert out is None
    assert stats["math_segments"] == 3
    assert stats["text_scripts"] == 0 and stats["plain_no_layout"] == 0
    report = report_path.read_text(encoding="utf-8")
    assert ("dry-run 预览去向：预计转换执行单元总数 3 = 原生 OMML（m:oMath）1 + "
            "文本上下标（text_scripts）1 + 免排版降级（plain_no_layout）1") in report


@needs_omml
def test_end_to_end_mixed_routes_count_native_omml_separately(tmp_path):
    sources = ["x^2=1", "s=10km", "x^2/16+y^2/9=1"]
    stats, out, report_path = _mathify_doc(tmp_path, sources)
    assert stats["failed"] == []
    assert stats["math_segments"] == 3
    assert stats["text_scripts"] == 1
    assert stats["plain_no_layout"] == 1
    root = _document_root(out)
    assert len(root.findall(".//{%s}oMath" % M_NS)) == 1
    report = report_path.read_text(encoding="utf-8")
    assert ("转换片段去向：转换执行单元总数 3 = 原生 OMML（m:oMath）1 + "
            "文本上下标（text_scripts）1 + 免排版降级（plain_no_layout）1") in report


# ---------------------------------------------------------------- 小型合成 DOCX 端到端
def test_synthetic_docx_unbraced_control_word_xml_and_report_counts(tmp_path):
    """临时目录内合成的 DOCX：控制词读完整，XML 路由与报告账本一致。"""
    sources = ["PV^γ=C", "x^α=1", "s=10km"]
    stats, out, report_path = _mathify_doc(tmp_path, sources)
    assert stats["failed"] == []
    assert stats["math_segments"] == len(sources)
    assert stats["text_scripts"] == 2
    assert stats["plain_no_layout"] == 1
    assert stats["text_script_rows"] == [r"PV^\gamma =C", r"x^\alpha =1"]
    assert "native_omml" not in stats

    root = _document_root(out)
    paragraphs = list(root.iter(qn("w:p")))
    assert len(paragraphs) == len(sources)
    assert root.findall(".//{%s}oMath" % M_NS) == []
    expected_runs = [
        [("PV", None), ("γ", "superscript"), ("=C", None)],
        [("x", None), ("α", "superscript"), ("=1", None)],
        [("s=10km", None)],
    ]
    for p, runs_expected in zip(paragraphs, expected_runs):
        assert _direct_runs(p) == runs_expected
        for text, _vert in _direct_runs(p):
            assert "\\" not in text and "gamma" not in text

    report = report_path.read_text(encoding="utf-8")
    assert "转换片段：3" in report
    assert "免排版降级：1" in report
    assert "失败：0" in report
    assert ("转换片段去向：转换执行单元总数 3 = 原生 OMML（m:oMath）0 + "
            "文本上下标（text_scripts）2 + 免排版降级（plain_no_layout）1") in report
    assert "text_scripts 是纯上下标落成普通 run + w:vertAlign（不是 OMML" in report
    assert "转换失败" not in report

    # 报告逐行回指临时合成文档的段落；按实际 XML 路由核对账本，不依赖外部索引。
    row_re = re.compile(r"^\| (\d+) \| (\d+) \| " + chr(96) + r"(.*)" + chr(96)
                        + r" \| " + chr(96) + r"(.*)" + chr(96) + r" \|")
    routed = {"native": 0, "text": 0, "plain": 0}
    matched = 0
    for line in report.splitlines():
        mo = row_re.match(line)
        if not mo:
            continue
        matched += 1
        p = paragraphs[int(mo.group(2))]
        if p.findall(".//{%s}oMath" % M_NS):
            routed["native"] += 1
        elif any(vert for _text, vert in _direct_runs(p)):
            routed["text"] += 1
        else:
            routed["plain"] += 1
    assert matched == len(sources)
    assert routed == {"native": 0, "text": 2, "plain": 1}

    first_row = next(line for line in report.splitlines() if line.startswith("| 1 |"))
    cells = [c.strip() for c in first_row.strip().strip("|").split("|")]
    bt = chr(96)
    assert cells[0] == "1" and cells[1] == "0"
    assert cells[2] == bt + "PV^γ=C" + bt
    assert cells[3] == bt + r"PV^\gamma =C" + bt


# ================================================================ 健壮性回归：花括号与转义
# ① 不平衡花括号绝不当成纯脚本文本；合法分组、转义花括号仍然成功。
@pytest.mark.parametrize("latex", [
    r"x^{2}}",
    r"PV^\gamma }=C",
    r"x^}",
    r"x_}",
    r"x^\gamma}",
    r"\mathrm{ab}}",
    r"x^\mathrm{ab}}",
    r"x^{\mathrm{ab}}}",
    r"x^{2}}}}",
    r"x^{2",
    r"x^{\gamma",
    r"x^\mathrm{ab",
    r"\mathrm{ab",
])
def test_unbalanced_braces_never_route_to_text_scripts(latex):
    assert M._latex_to_pieces(latex) is None
    assert M.is_pure_script_detail(latex)[0] is False
    stats = {}
    assert M._om_or_scripts(latex, None, stats) is None
    assert stats.get("text_scripts", 0) == 0
    assert stats.get("text_script_rows", []) == []


@pytest.mark.parametrize("latex, expected", [
    (r"x^{2}", [("x", None), ("2", "superscript")]),
    (r"x^{\gamma}=C", [("x", None), ("γ", "superscript"), ("=C", None)]),
    (r"x^{\mathrm{ab}}+c", [("x", None), ("ab", "superscript"), ("+c", None)]),
    (r"x^\mathrm{ab}+c", [("x", None), ("ab", "superscript"), ("+c", None)]),
    (r"x^{\{a\}}", [("x", None), ("{a}", "superscript")]),
    (r"x^{\}}", [("x", None), ("}", "superscript")]),
    (r"\{x\}^2", [("{x}", None), ("2", "superscript")]),
])
def test_balanced_groups_and_escaped_braces_still_text_route(latex, expected):
    assert M._latex_to_pieces(latex) == expected
    assert M.is_pure_script_detail(latex) == (True, "pure_script")


@needs_omml
def test_extra_closing_braces_e2e_route_omml_not_text_scripts(tmp_path):
    sources = [r"$x^{2}}$", r"$PV^\gamma }=C$", r"$x^{\mathrm{ab}}+c$"]
    stats, out, report_path = _mathify_doc(tmp_path, sources)
    assert stats["math_segments"] == 3
    assert stats["text_scripts"] == 1
    assert stats["text_script_rows"] == [r"x^{\mathrm{ab}}+c"]
    assert stats["failed"] == []
    assert stats.get("plain_no_layout", 0) == 0
    assert "native_omml" not in stats

    root = _document_root(out)
    paragraphs = list(root.iter(qn("w:p")))
    assert len(paragraphs) == 3
    for i in (0, 1):
        assert len(paragraphs[i].findall(".//{%s}oMath" % M_NS)) == 1
        assert paragraphs[i].findall(".//" + qn("w:vertAlign")) == []
    assert paragraphs[2].findall(".//{%s}oMath" % M_NS) == []
    assert _direct_runs(paragraphs[2]) == [("$", None), ("x", None), ("ab", "superscript"),
                                           ("+c", None), ("$", None)]

    report = report_path.read_text(encoding="utf-8")
    assert ("转换片段去向：转换执行单元总数 3 = 原生 OMML（m:oMath）2 + "
            "文本上下标（text_scripts）1 + 免排版降级（plain_no_layout）0") in report
    assert "转换失败" not in report


# ② 对齐表合成 DOCX：stats.math_segments 按行，去向账本按实际求值单元格；
# 原生 OMML 由本次实际生成的产物独立计数，不再倒减。
_ALIGN_BOTH_TEXT = r"\begin{align} x^2=1 & s=10km \tag{1} \end{align}"
_ALIGN_MIXED = (r"\begin{align} x^2=1 & s=10km \tag{1} \\ "
                r"y^2=2 & \frac{a}{b} \tag{2} \end{align}")
_ALIGN_ALL_FOUR = (r"\begin{align} x^2=1 & s=10km \tag{1} \\ "
                   r"y^2=2 & \frac{a}{b} \tag{2} \\ "
                   r"z^2=3 & \unknowncmd{abc} \tag{3} \end{align}")
_GATHER_TEXT = r"\begin{align} x^2=1 \tag{1} \\ s=10km \tag{2} \end{align}"


def _route_line(report, actual):
    prefix = "- 转换片段去向：转换执行单元总数 " if actual else "- dry-run 预览去向：预计转换执行单元总数 "
    hits = [ln for ln in report.splitlines() if ln.startswith(prefix)]
    assert len(hits) == 1, report
    return hits[0][2:]                  # 去掉 Markdown 列表前缀 '- '


@pytest.mark.parametrize("equation, segments, units, native, text, plain, failed", [
    (_ALIGN_BOTH_TEXT, 1, 2, 0, 1, 1, 0),
    (_ALIGN_MIXED, 2, 4, 1, 2, 1, 0),
    (_ALIGN_ALL_FOUR, 3, 6, 1, 3, 1, 1),
    (_GATHER_TEXT, 2, 2, 0, 1, 1, 0),
])
@needs_omml
def test_align_actual_report_counts_match_xml_cells(
    tmp_path, equation, segments, units, native, text, plain, failed
):
    stats, out, report_path = _mathify_doc(tmp_path, [equation])
    assert stats["math_segments"] == segments
    assert stats["text_scripts"] == text
    assert stats["plain_no_layout"] == plain
    assert len(stats["failed"]) == failed
    assert not ({"native_omml", "route_counts", "units"} & set(stats))

    root = _document_root(out)
    assert len(root.findall(".//{%s}oMath" % M_NS)) == native
    report = report_path.read_text(encoding="utf-8")
    assert f"转换片段：{segments}　" in report and "含公式段落：1" in report
    expected = (f"原生 OMML（m:oMath）{native} + 文本上下标（text_scripts）{text}"
                f" + 免排版降级（plain_no_layout）{plain}"
                + (f" + 失败保留原文 {failed}" if failed else ""))
    assert _route_line(report, actual=True) == (
        f"转换片段去向：转换执行单元总数 {units} = {expected}")
    assert "计数单位说明" in report and "math_segments" in report
    assert "对齐表每个非空左/右单元格各 1 个" in report
    if failed:
        assert "失败：1（拒收 1，转换 0）" in report
    else:
        assert "转换失败" not in report


@pytest.mark.parametrize("equation, segments, units, native, text, plain", [
    (_ALIGN_BOTH_TEXT, 1, 2, 0, 1, 1),
    (_ALIGN_MIXED, 2, 4, 1, 2, 1),
    (_GATHER_TEXT, 2, 2, 0, 1, 1),
])
@needs_omml
def test_align_dry_run_preview_matches_actual_convertible_units(
    tmp_path, equation, segments, units, native, text, plain
):
    actual_dir = tmp_path / "actual"
    actual_dir.mkdir()
    actual_stats, actual_out, actual_report = _mathify_doc(actual_dir, [equation])
    assert actual_stats["math_segments"] == segments
    assert len(_document_root(actual_out).findall(".//{%s}oMath" % M_NS)) == native

    dry_dir = tmp_path / "dry"
    dry_dir.mkdir()
    dry_stats, dry_out, dry_report = _mathify_doc(dry_dir, [equation], dry_run=True)
    assert dry_out is None
    assert dry_stats["math_segments"] == segments
    assert dry_stats["text_scripts"] == 0 and dry_stats["plain_no_layout"] == 0
    expected = (f"原生 OMML（m:oMath）{native} + 文本上下标（text_scripts）{text}"
                f" + 免排版降级（plain_no_layout）{plain}")
    actual_text = actual_report.read_text(encoding="utf-8")
    dry_text = dry_report.read_text(encoding="utf-8")
    assert _route_line(actual_text, actual=True) == (
        f"转换片段去向：转换执行单元总数 {units} = {expected}")
    assert _route_line(dry_text, actual=False) == (
        f"dry-run 预览去向：预计转换执行单元总数 {units} = {expected}")


def test_report_counts_never_mask_negative_subtraction_with_max():
    # 没有已记录的去向账本时，旧 stats 的正确性前提是同一单位；跨单位倒减为负必须报错。
    stats = {"math_segments": 1, "text_scripts": 1,
             "plain_no_layout": 1, "failed": []}
    with pytest.raises(ValueError, match="统计单位不一致"):
        M._report_route_counts(stats, [])
    with pytest.raises(RuntimeError, match="不一致|不平"):
        M._report_route_counts(
            {"math_segments": 1, "text_scripts": 0,
             "plain_no_layout": 0, "failed": []}, [],
            route_counts={"native_omml": 1, "text_scripts": 1,
                          "plain_no_layout": 0, "failed": 0, "units": 2})
