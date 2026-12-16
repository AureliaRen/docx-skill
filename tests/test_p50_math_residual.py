# -*- coding: utf-8 -*-
r"""公式残余：矩阵内函数、隐式乘积末尾 cos、带简单脚本的矩阵条目。

这里既钉线性串，也回读 math_omml 和临时合成 DOCX 重转后的 OOXML
（OOXML 的矩阵元素名是 m:m，不是 m:matrix）。
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

import docx_mathify as M  # noqa: E402
import linear_to_latex as L  # noqa: E402
import math_omml  # noqa: E402
from _omml import needs_omml  # noqa: E402

M_NS = math_omml.M_NS
W_NS = math_omml.W_NS


def _m(tag: str) -> str:
    return "{%s}%s" % (M_NS, tag)


def _w(tag: str) -> str:
    return "{%s}%s" % (W_NS, tag)


def _runs(el) -> list[tuple[str, str | None]]:
    """元素内 m:r 的 (文本, m:sty@val) 序列；无 sty 即继承数学默认斜体。"""
    out = []
    for run in el.iter(_m("r")):
        text = "".join(t.text or "" for t in run.iter(_m("t")))
        rpr = run.find(_m("rPr"))
        sty = None if rpr is None or rpr.find(_m("sty")) is None else rpr.find(_m("sty")).get(_m("val"))
        out.append((text, sty))
    return out


def _matrix_parts(paragraph):
    mats = list(paragraph.iter(_m("m")))
    assert len(mats) == 1
    mat = mats[0]
    rows = mat.findall(_m("mr"))
    cells = [row.findall(_m("e")) for row in rows]
    return mat, rows, cells


# ------------------------------------------------------------ 三个基础矩阵与乘积样例
@pytest.mark.parametrize("source, expected", [
    ("R=[cosθ,-sinθ;sinθ,cosθ]",
     r"R=\begin{bmatrix}\cos\theta & -\sin\theta \\ \sin\theta & \cos\theta \end{bmatrix}"),
    ("W=Fscosθ", r"W=Fs\cos\theta"),
    ("C=[a_{1},b_{1};a_{2},b_{2}]",
     r"C=\begin{bmatrix}a_{1} & b_{1} \\ a_{2} & b_{2}\end{bmatrix}"),
])
def test_residual_sources_linearize_to_expected_latex(source, expected):
    assert L.linear_to_latex(source) == expected


@pytest.mark.parametrize("source, expected", [
    ("(cosθ,-sinθ;sinθ,cosθ)",
     r"\begin{pmatrix}\cos\theta & -\sin\theta \\ \sin\theta & \cos\theta \end{pmatrix}"),
])
def test_pmatrix_uses_same_matrix_function_boundary(source, expected):
    assert L.linear_to_latex(source) == expected


# ------------------------------------------------------------ 函数名与边界
@pytest.mark.parametrize("source, expected", [
    ("sinhθ", r"\sinh\theta"),
    ("coshθ", r"\cosh\theta"),
    ("tanhθ", r"\tanh\theta"),
    ("sinhα+coshβ", r"\sinh\alpha +\cosh\beta"),
    ("cosh(x)", r"\cosh(x)"),
    ("sinh x", r"\sinh x"),
    ("tanh(x)", r"\tanh(x)"),
    (r"\coshθ", r"\cosh\theta"),
])
def test_longer_hyperbolic_names_are_not_split_into_shorter_function(source, expected):
    assert L.linear_to_latex(source) == expected


@pytest.mark.parametrize("source, expected", [
    ("Fscosθ", r"Fs\cos\theta"),
    ("Fcosθ", r"F\cos\theta"),
    ("Gcosθ", r"G\cos\theta"),
    ("Fsinθ", r"F\sin\theta"),
    ("Fscos(θ)", r"Fs\cos(\theta)"),
    ("Fscoshθ", r"Fs\cosh\theta"),
    ("Fssinhθ", r"Fs\sinh\theta"),
])
def test_bounded_implicit_product_trailing_trig(source, expected):
    assert L.linear_to_latex(source) == expected


@pytest.mark.parametrize("source, expected", [
    # 空格 / 显式乘号：本来就能识别，结果保持。
    ("Fs cosθ", r"Fs \cos\theta"),
    ("Fs*cosθ", r"Fs*\cos\theta"),
    ("Fs·cosθ", r"Fs\cdot \cos\theta"),
    # 已有 \cos / 正体 / 文本命令：不二次加反斜杠，也不改其内容。
    (r"Fs\cosθ", r"Fs\cos\theta"),
    (r"\cosθ", r"\cos\theta"),
    (r"Fs\mathrm{cos}θ", r"Fs\mathrm{cos}\theta"),
    (r"Fs\text{cos}θ", r"Fs\text{cos}\theta"),
    # 含 sin/cos 字母的普通变量名与未纳入的小写乘积保持原输出。
    ("basinθ", r"basin\theta"),
    ("basin(x)", "basin(x)"),
    ("Basinθ", r"Basin\theta"),
    ("Fbasinθ", r"Fbasin\theta"),
    ("asinine", "asinine"),
    ("xcosθ", r"xcos\theta"),
    ("xcos(x)", "xcos(x)"),
    ("mgsinθ", r"mgsin\theta"),
    ("mvcosθ", r"mvcos\theta"),
    ("Fscosineθ", r"Fscosine\theta"),
    ("Fscost", "Fscost"),
    ("Fscosx", "Fscosx"),
])
def test_implicit_product_counterexamples_stay_on_old_side(source, expected):
    assert L.linear_to_latex(source) == expected


# ------------------------------------------------------------ 简单脚本矩阵条目
@pytest.mark.parametrize("source, expected", [
    ("[a_{1},b_{1};a_{2},b_{2}]",
     r"\begin{bmatrix}a_{1} & b_{1} \\ a_{2} & b_{2}\end{bmatrix}"),
    ("(x_{1}, 0; 0, x_{2})",
     r"\begin{pmatrix}x_{1} & 0 \\ 0 & x_{2}\end{pmatrix}"),
    ("[a_{n},b_{0};c_{1},d]",
     r"\begin{bmatrix}a_{n} & b_{0} \\ c_{1} & d\end{bmatrix}"),
    ("[x^{2},0;0,y^{2}]",
     r"\begin{bmatrix}x^{2} & 0 \\ 0 & y^{2}\end{bmatrix}"),
    ("[R₁, 0; 0, R₂]",
     r"\begin{bmatrix}R_{1} & 0 \\ 0 & R_{2}\end{bmatrix}"),
    ("[a_{2},b;c,d]", r"\begin{bmatrix}a_{2} & b \\ c & d\end{bmatrix}"),
    ("prefix[a_{1},b;c,d]suffix",
     r"prefix\begin{bmatrix}a_{1} & b \\ c & d\end{bmatrix}suffix"),
])
def test_simple_attached_scripts_keep_complete_native_matrix(source, expected):
    assert L.linear_to_latex(source) == expected


@pytest.mark.parametrize("source", [
    "[a_{1},b_{1};c_{2}]",          # 行列不齐
    "[a_{1},b_{1};c,]",              # 空单元
    "[a_{i,j},b;c,d]",              # 脚本内有逗号，分组语义不猜
    r"[a_{\alpha},b;c,d]",          # 脚本内有命令，沿用保守拒绝
    "[a_{1},b;c,d",                  # 括号不闭合
    "[x_{n}^{2},0;0,1]",            # 带花括号的混合上下标保守回退（旧式无花括号见下）
    "[(a),b;c,d]",                   # 圆括号分组保持旧拒绝
])
def test_complex_or_malformed_matrix_entries_fall_back_unchanged(source):
    assert L.linear_to_latex(source) == source


# 带花括号的新路径从严：剥离完整的 _{alnum}/^{alnum} 后仍有 _/^、残留
# 定界符或外层闭合后的多余右定界，一律不生成矩阵环境。部分式子旧管线会
# 规范化脚本花括号，所以和旧管线基线（而不是输入原字节）逐条比照。
@pytest.mark.parametrize("source, legacy", [
    ("[a_{1}_2,b;c,d]", "[a_{1}_{2},b;c,d]"),       # 同一底数重复下标
    ("[a_{1}},b;c,d]", "[a_{1}},b;c,d]"),           # 脚本后多余右花括号
    ("[a_{1}}},b;c,d]", "[a_{1}}},b;c,d]"),
    ("[a_{{1}},b;c,d]", "[a_{{1}},b;c,d]"),         # 嵌套花括号
    ("[a^{2}_1,b;c,d]", "[a^{2}_{1},b;c,d]"),       # 同底数混合脚本：从严回退
    ("[a_{1}^2,b;c,d]", "[a_{1}^{2},b;c,d]"),
    ("[a_{1}b_2,c;d,e]", "[a_{1}b_{2},c;d,e]"),     # 加括号与裸脚本混写
    ("[a_{1},b;c,d]]", "[a_{1},b;c,d]]"),           # 外层闭合后的多余右定界
    ("[a_{1},b;c,d])", "[a_{1},b;c,d])"),
    ("[a_{1},b;c,d]}", "[a_{1},b;c,d]}"),
    ("[a_{1},b;c,d] ]", "[a_{1},b;c,d] ]"),
    ("(a_{1},b;c,d])", "(a_{1},b;c,d])"),           # 内文失配残留右方括号
    ("(a_{1},b;c,d]]", "(a_{1},b;c,d]]"),
    ("(a_{1},b;c,d))", "(a_{1},b;c,d))"),
    ("[a_{1},b;c,d)", "[a_{1},b;c,d)"),             # 外层未闭合
    ("[a_{1},b;c,d}])", "[a_{1},b;c,d}])"),
    ("([a_{1},b;c,d]))", "([a_{1},b;c,d]))"),   # 合法闭合外层后再多一个右圆括号
    ("([a_{1},b;c,d]]", "([a_{1},b;c,d]]"),       # 右方括号与外层圆括号失配
])
def test_braced_script_malformed_matrix_preserves_legacy_fallback(source, legacy):
    got = L.linear_to_latex(source)
    assert got == legacy
    assert "\\begin{" not in got and "\\end{" not in got


@pytest.mark.parametrize("source, expected", [
    # 不加花括号的旧式脚本原本就由旧管线接受：保持逐字等价，不能顺手收紧。
    ("[a_1,b;c,d]", r"\begin{bmatrix}a_{1} & b \\ c & d\end{bmatrix}"),
    ("[x^2,0;0,y^2]", r"\begin{bmatrix}x^{2} & 0 \\ 0 & y^{2}\end{bmatrix}"),
    ("[a_1^2,b;c,d]", r"\begin{bmatrix}a_{1}^{2} & b \\ c & d\end{bmatrix}"),
    ("[a^2_1,b;c,d]", r"\begin{bmatrix}a^{2}_{1} & b \\ c & d\end{bmatrix}"),
    ("[2^10,3;4,5]", r"\begin{bmatrix}2^{10} & 3 \\ 4 & 5\end{bmatrix}"),
    ("[10^-3,2;3,4]", r"\begin{bmatrix}10^{-3} & 2 \\ 3 & 4\end{bmatrix}"),
    # 新路允许多个底数各带一个完整简单组（不是同底数叠两个脚本）。
    ("[a_{1}b^{2},c;d,e]",
     r"\begin{bmatrix}a_{1}b^{2} & c \\ d & e\end{bmatrix}"),
    ("[a_1,b;c,d]x[y,z;u,v]",
     r"\begin{bmatrix}a_{1} & b \\ c & d\end{bmatrix}x"
     r"\begin{bmatrix}y & z \\ u & v\end{bmatrix}"),
    # 尾随右定界若与矩阵前方的未配左定界成对，是合法外层，不能被误杀。
    ("([a_{1},b;c,d])",
     r"(\begin{bmatrix}a_{1} & b \\ c & d\end{bmatrix})"),
    ("[x+[a_{1},b;c,d]]",
     r"[x+\begin{bmatrix}a_{1} & b \\ c & d\end{bmatrix}]"),
])
def test_legacy_unbraced_and_newly_valid_matrix_boundaries(source, expected):
    assert L.linear_to_latex(source) == expected


# ------------------------------------------------------------ 直接 OMML 结构
@needs_omml
def test_omml_matrix_cells_have_upright_trig_runs():
    latex = L.linear_to_latex("R=[cosθ,-sinθ;sinθ,cosθ]")
    el = math_omml.latex_to_omml_lxml(latex)
    mat, rows, cells = _matrix_parts(el)
    assert len(rows) == 2 and [len(row) for row in cells] == [2, 2]
    assert [int(c.get(_m("val"))) for c in mat.findall(".//" + _m("count"))] == [2]
    got = [[_runs(cell) for cell in row] for row in cells]
    assert got == [
        [[("cos", "p"), ("θ", None)], [("−", "p"), ("sin", "p"), ("θ", None)]],
        [[("sin", "p"), ("θ", None)], [("cos", "p"), ("θ", None)]],
    ]
    math_omml.assert_legal(el, latex)


@needs_omml
def test_omml_trailing_cos_is_upright_while_f_and_s_remain_italic():
    latex = L.linear_to_latex("W=Fscosθ")
    el = math_omml.latex_to_omml_lxml(latex)
    assert _runs(el) == [
        ("W", None), ("=", "p"), ("F", None), ("s", None), ("cos", "p"), ("θ", None),
    ]
    assert len(list(el.iter(_m("m")))) == 0
    math_omml.assert_legal(el, latex)


@needs_omml
def test_omml_native_matrix_has_four_complete_subscripts():
    latex = L.linear_to_latex("C=[a_{1},b_{1};a_{2},b_{2}]")
    el = math_omml.latex_to_omml_lxml(latex)
    mat, rows, cells = _matrix_parts(el)
    assert len(rows) == 2 and [len(row) for row in cells] == [2, 2]
    assert [int(c.get(_m("val"))) for c in mat.findall(".//" + _m("count"))] == [2]
    got = []
    for row in cells:
        out_row = []
        for cell in row:
            subs = list(cell.iter(_m("sSub")))
            assert len(subs) == 1
            base = "".join(t.text or "" for t in subs[0].find(_m("e")).iter(_m("t")))
            sub = "".join(t.text or "" for t in subs[0].find(_m("sub")).iter(_m("t")))
            out_row.append((base, sub))
        got.append(out_row)
    assert got == [[("a", "1"), ("b", "1")], [("a", "2"), ("b", "2")]]
    math_omml.assert_legal(el, latex)


# ------------------------------------------------------------ 合成 DOCX 端到端
@needs_omml
def test_malformed_matrix_mathify_routes_stay_on_legacy_fallback(tmp_path):
    """坏脚本/多右定界不得被矩阵化，也不得由旧路由跌入 failed。"""
    from docx import Document
    sources = [
        "[a_{1}_2,b;c,d]", "[a_{1}},b;c,d]", "[a^{2}_1,b;c,d]",
        "[a_{1}^2,b;c,d]", "[x_{n}^{2},0;0,1]", "[a_{1},b;c,d]]",
        "[a_{1},b;c,d])", "[a_{1},b;c,d]}", "[a_{1}}},b;c,d]",
        "[a_{{1}},b;c,d]", "(a_{1},b;c,d])", "(a_{1},b;c,d]]",
        "(a_{1},b;c,d))", "[a_{1},b;c,d] ]", "[a_{1},b;c,d)",
        "[a_{1},b;c,d}])", "[a_{1}b_2,c;d,e]",
    ]
    doc = Document()
    for source in sources:
        doc.add_paragraph(source)
    src, out, report = tmp_path / "malformed.docx", tmp_path / "out.docx", tmp_path / "report.md"
    doc.save(str(src))
    stats = M.mathify(src, out, report, None)
    # 与旧路由基线一致：13 条仍为旧文本脚本，4 条原生 OMML，0 失败。
    assert stats["failed"] == []
    assert stats["math_segments"] == 17
    assert stats["text_scripts"] == 13 and stats["plain_no_layout"] == 0
    assert stats["text_script_rows"] == [
        "[a_{1}_{2},b;c,d]", "[a^{2}_{1},b;c,d]", "[a_{1}^{2},b;c,d]",
        "[x_{n}^{2},0;0,1]", "[a_{1},b;c,d]]", "[a_{1},b;c,d])",
        "[a_{{1}},b;c,d]", "(a_{1},b;c,d])", "(a_{1},b;c,d]]",
        "(a_{1},b;c,d))", "[a_{1},b;c,d] ]", "[a_{1},b;c,d)",
        "[a_{1}b_{2},c;d,e]",
    ]
    with zipfile.ZipFile(str(out)) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    assert len(root.findall(".//" + _m("oMath"))) == 4
    xml_text = "".join(t.text or "" for t in root.iter(_m("t"))) + "".join(
        t.text or "" for t in root.iter(_w("t")))
    assert "\\begin{" not in xml_text and "bmatrix" not in xml_text and "pmatrix" not in xml_text
    md = report.read_text(encoding="utf-8")
    assert "失败：0" in md
    assert "原生 OMML（m:oMath）4 + 文本上下标（text_scripts）13 + 免排版降级（plain_no_layout）0" in md
    assert "\\begin{bmatrix}" not in md and "\\begin{pmatrix}" not in md


@needs_omml
def test_synthetic_docx_matrix_scripts_and_trig_runs_stay_native(tmp_path):
    """临时目录内合成 DOCX：带脚本矩阵、三角函数直立与文本路由守恒。"""
    from docx import Document
    sources = [
        "C=[a_{1},b_{1};a_{2},b_{2}]",
        "R=[cosθ,-sinθ;sinθ,cosθ]",
        "W=Fscosθ",
        "PV^γ=C",
    ]
    src = tmp_path / "matrix-in.docx"
    out = tmp_path / "matrix-out.docx"
    report = tmp_path / "matrix-report.md"
    doc = Document()
    for source in sources:
        doc.add_paragraph(source)
    doc.save(str(src))
    stats = M.mathify(src, out, report, None)
    assert stats["failed"] == []
    assert stats["math_segments"] == len(sources)
    assert stats["text_scripts"] == 1
    assert stats["plain_no_layout"] == 0
    with zipfile.ZipFile(str(out)) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    paras = list(root.iter(_w("p")))
    assert len(paras) == len(sources)
    assert len(root.findall(".//" + _m("oMath"))) == 3

    # 带脚本矩阵：整段为原生 OMML，四个下标各有 m:sSub。
    scripted_matrix = paras[0]
    assert len(scripted_matrix.findall(".//" + _m("oMath"))) == 1
    visible_plain = ["".join(t.text or "" for t in r.iter(_w("t"))).strip("\u200b")
                     for r in scripted_matrix.findall(_w("r"))]
    assert [txt for txt in visible_plain if txt] == []
    assert scripted_matrix.findall(".//" + _w("vertAlign")) == []
    _, rows, cells = _matrix_parts(scripted_matrix)
    assert len(rows) == 2 and [len(row) for row in cells] == [2, 2]
    script_subs = [
        [
            (text_of(ss.find(_m("e"))), text_of(ss.find(_m("sub"))))
            for ss in cell.iter(_m("sSub"))
        ]
        for row in cells for cell in row
    ]
    assert script_subs == [[("a", "1")], [("b", "1")], [("a", "2")], [("b", "2")]]
    matrix_el = rows[0].getparent()
    assert [int(c.get(_m("val"))) for c in matrix_el.findall(".//" + _m("count"))] == [2]

    # 含三角函数的矩阵：逐格核 m:sty；sin/cos 直立、θ 斜体、负号直立。
    trig_matrix = paras[1]
    assert len(trig_matrix.findall(".//" + _m("oMath"))) == 1
    _, rows, cells = _matrix_parts(trig_matrix)
    assert len(rows) == 2 and [len(row) for row in cells] == [2, 2]
    assert [[_runs(cell) for cell in row] for row in cells] == [
        [[("cos", "p"), ("θ", None)], [("−", "p"), ("sin", "p"), ("θ", None)]],
        [[("sin", "p"), ("θ", None)], [("cos", "p"), ("θ", None)]],
    ]

    # 隐式乘积末尾的 cos：cos 直立，F/s/θ 保持数学斜体默认。
    trig_product = paras[2]
    assert len(trig_product.findall(".//" + _m("oMath"))) == 1
    assert _runs(trig_product) == [
        ("W", None), ("=", "p"), ("F", None), ("s", None), ("cos", "p"), ("θ", None),
    ]

    # 纯脚本文本段落仍走普通 run + w:vertAlign，不计入原生 OMML。
    text_script = paras[3]
    assert text_script.findall(".//" + _m("oMath")) == []
    script_runs = []
    for run in text_script.findall(_w("r")):
        txt = "".join(t.text or "" for t in run.iter(_w("t")))
        if not txt:
            continue
        rpr = run.find(_w("rPr"))
        va = None if rpr is None else rpr.find(_w("vertAlign"))
        script_runs.append((txt, None if va is None else va.get(_w("val"))))
    assert script_runs == [("PV", None), ("γ", "superscript"), ("=C", None)]

    md = report.read_text(encoding="utf-8")
    assert "失败：0" in md
    assert ("转换片段去向：转换执行单元总数 4 = 原生 OMML（m:oMath）3 + "
            "文本上下标（text_scripts）1 + 免排版降级（plain_no_layout）0") in md


def text_of(el) -> str:
    return "" if el is None else "".join(t.text or "" for t in el.iter(_m("t")))
