# -*- coding: utf-8 -*-
r"""P47 mathify 回归：编号误剥、前向引用、align 前后缀、输出角色路径冲突。

缺陷 A-D 各有正例与反例；关键断言做过变异验证（见 docs/reports/P47-mathify.md）。
测试尽量不依赖 Office：需要 m:oMath 的用例挂 needs_omml；路径冲突用例只用纯文字
DOCX，在无 XSL 的机器上也照跑。
"""
from __future__ import annotations

import hashlib
import os
import re
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

TESTS = Path(__file__).resolve().parent
SCRIPTS = TESTS.parent / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))
if str(TESTS) not in sys.path:
    sys.path.insert(0, str(TESTS))

import docx_mathify as M  # noqa: E402
from _helpers import one_error_line, run_cli  # noqa: E402
from _omml import needs_omml  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_T = "{" + W_NS + "}t"
M_T = "{" + M_NS + "}t"
W_TAB = "{" + W_NS + "}tab"
M_OMATH = "{" + M_NS + "}oMath"
ZW = "\u200b"


# ------------------------------------------------------------------ 工具
def _make_doc(path: Path, paragraphs: list[str]) -> Path:
    """用真实 python-docx 写一份源文档（路径父目录由调用方保证存在）。"""
    doc = Document()
    for text in paragraphs:
        doc.add_paragraph(text)
    doc.save(str(path))
    return path


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _snapshot(root: Path) -> dict[str, tuple[str, str | None]]:
    """目录树快照：文件看内容哈希，符号链接看指向，目录也入账（零写盘要连目录都不建）。"""
    out: dict[str, tuple[str, str | None]] = {}
    for p in root.rglob("*"):
        rel = p.relative_to(root).as_posix()
        if p.is_symlink():
            out[rel] = ("link", os.readlink(p))
        elif p.is_dir():
            out[rel] = ("dir", None)
        elif p.is_file():
            out[rel] = ("file", _sha(p))
    return out


def _omml_texts(element) -> list[str]:
    """按文档顺序取每个 m:oMath 的可见文字（lxml 元素的 itertext）。"""
    return ["".join(om.itertext()) for om in element.iter(M_OMATH)]


def _projection(element) -> str:
    """把 w:t / m:t / w:tab 按文档顺序摊平，去掉 cell 防提升用的 U+200B。"""
    parts: list[str] = []
    for node in element.iter():
        if node.tag in (W_T, M_T):
            parts.append(node.text or "")
        elif node.tag == W_TAB:
            parent = node.getparent()
            if parent is None or parent.tag != qn("w:tabs"):
                parts.append("\t")
    return "".join(parts).replace(ZW, "")


def _w_text(element) -> str:
    """只取 w:t 并去掉 U+200B（用于表格编号列、书签附近文字）。"""
    return "".join((t.text or "") for t in element.iter(W_T)).replace(ZW, "")


def _tabs_alignment(p) -> list[str] | None:
    ppr = p._p.pPr
    tabs = ppr.find(qn("w:tabs")) if ppr is not None else None
    if tabs is None:
        return None
    return [t.get(qn("w:val")) for t in tabs.findall(qn("w:tab"))]


def _report_numbers(report_text: str) -> list[str]:
    """从报告明细表抽编号列，按明细行顺序返回（不带括号）。"""
    return re.findall(r"\| \((\d+)\) \|", report_text)


def _link_or_skip(link: Path, target: Path) -> None:
    try:
        os.link(target, link)
    except (OSError, NotImplementedError) as exc:  # 文件系统不支持硬链接
        pytest.skip(f"hardlink unavailable: {exc}")


def _symlink_or_skip(link: Path, target: Path, *, is_dir: bool = False) -> None:
    try:
        os.symlink(target, link, target_is_directory=is_dir)
        return
    except (OSError, NotImplementedError) as exc:  # Windows 未开符号链接权限
        first_error = exc
    if not (is_dir and os.name == "nt"):
        pytest.skip(f"symlink unavailable: {first_error}")
    # Windows 普通用户建不了符号链接，但目录联接（junction）不需要特权，
    # 同样由 os.path.realpath 解析，可真实演练「目录别名 + 未落盘尾部」。
    try:
        made = subprocess.run(
            ["cmd", "/c", "mklink", "/J", str(link), str(target)],
            capture_output=True, text=True, timeout=20,
        )
    except (OSError, NotImplementedError, subprocess.SubprocessError) as exc:
        pytest.skip(f"symlink/junction unavailable: {first_error}; {exc}")
    if made.returncode != 0 or not link.exists():
        pytest.skip(f"symlink/junction unavailable: {first_error}; {made.stdout} {made.stderr}")


# ================================================================== A: 编号误剥
@pytest.mark.parametrize(
    "expr, full_math",
    [
        ("y=sin(2)", "y=sin(2)"),
        ("f(x)=log(2)", "f(x)=log(2)"),
        ("y=2(3)", "y=2(3)"),
        ("x=x(2)", "x=x(2)"),
    ],
)
@needs_omml
def test_p47_eqnum_false_positive_keeps_whole_formula(tmp_path, expr, full_math):
    """紧贴操作数/函数名的括号是表达式本体：不得当编号剥掉，输出仍是完整 OMML。"""
    src = _make_doc(tmp_path / "in.docx", [expr])
    out = tmp_path / "out.docx"
    stats = M.mathify(src, out, None, None)
    assert stats["failed"] == []
    assert stats["eqnum"] == 0, f"{expr} 被误判成了编号公式"
    assert stats["math_segments"] == 1
    doc = Document(str(out))
    assert len(doc.paragraphs) == 1
    assert _omml_texts(doc.paragraphs[0]._p) == [full_math]
    assert _tabs_alignment(doc.paragraphs[0]) is None


@pytest.mark.parametrize(
    "expr, num, math_text",
    [
        ("E=mc^2 (1)", "1", "E=mc2"),
        ("x=1\t(2)", "2", None),  # 免排版路径：x=1 落文字 run，不产 OMML
        ("y=sin(2) (1)", "1", "y=sin(2)"),  # 只剥最后一个独立编号，sin(2) 原样留下
        ("E=mc^2\u3000(3)", "3", "E=mc2"),  # 全角空格也是明确分隔
        ("E=mc^2\xa0(4)", "4", "E=mc2"),    # NBSP 在数学 span 内
    ],
)
@needs_omml
def test_p47_eqnum_true_separated_number_still_right_aligned(tmp_path, expr, num, math_text):
    """真正独立编号（制表符/空格/全角/NBSP 分隔）仍识别并右对齐。"""
    src = _make_doc(tmp_path / "in.docx", [expr])
    out = tmp_path / "out.docx"
    stats = M.mathify(src, out, None, None)
    assert stats["failed"] == []
    assert stats["eqnum"] == 1
    doc = Document(str(out))
    assert len(doc.paragraphs) == 1
    p = doc.paragraphs[0]
    assert _tabs_alignment(p) == ["center", "right"]
    shown = math_text if math_text is not None else "x=1"
    assert _projection(p._p) == f"\t{shown}\t({num})"
    # 简单幂式可能走文字上标降级（既有行为）；这里只钉编号/对齐/内容不丢。


@pytest.mark.parametrize(
    "expr, math_texts",
    [
        ("sin^2(2)", []),
        ("f(g(2))", []),
        ("y=f(g(2))", ["y=f(g(2))"]),
    ],
)
@needs_omml
def test_p47_eqnum_power_and_nested_call_not_stripped(tmp_path, expr, math_texts):
    """sin^2(2)、f(g(2)) 与带嵌套调用的公式都保留完整尾巴。"""
    src = _make_doc(tmp_path / "in.docx", [expr])
    out = tmp_path / "out.docx"
    stats = M.mathify(src, out, None, None)
    assert stats["failed"] == [] and stats["eqnum"] == 0
    doc = Document(str(out))
    p = doc.paragraphs[0]
    assert _projection(p._p) == expr
    assert _omml_texts(p._p) == math_texts


@pytest.mark.parametrize("prose", ["这是一句普通正文 (2)", "见附录说明，结论成立 (12)"])
def test_p47_eqnum_ordinary_prose_ending_number_untouched(tmp_path, prose):
    """普通正文句尾 (2) 不转公式、不改文字、不设编号制表位。"""
    src = _make_doc(tmp_path / "in.docx", [prose])
    out = tmp_path / "out.docx"
    stats = M.mathify(src, out, None, None)
    assert stats["eqnum"] == 0 and stats["math_segments"] == 0
    doc = Document(str(out))
    p = doc.paragraphs[0]
    assert _projection(p._p) == prose
    assert _omml_texts(p._p) == []
    assert _tabs_alignment(p) is None


@pytest.mark.parametrize(
    "paragraph, prefix",
    [("设 x=1 (2)", "设 "), ("前文 x=1\t(2)", "前文 ")],
)
@needs_omml
def test_p47_eqnum_prose_before_formula_is_never_swallowed(tmp_path, paragraph, prefix):
    """旧版会整段替换成公式+编号，连带吞掉前缀。前面有非空正文时不进入编号重建，
    前缀、公式（含尾部括号）与尾部编号文字都在。
    """
    src = _make_doc(tmp_path / "in.docx", [paragraph])
    out = tmp_path / "out.docx"
    stats = M.mathify(src, out, None, None)
    assert stats["failed"] == []
    assert stats["eqnum"] == 0
    doc = Document(str(out))
    assert len(doc.paragraphs) == 1
    p = doc.paragraphs[0]
    projected = _projection(p._p)
    assert projected.startswith(prefix), projected
    assert "(2)" in projected, projected
    assert _tabs_alignment(p) is None


@pytest.mark.parametrize(
    "rest, ok",
    [
        ("E=mc^2", True),
        ("y=sin(2)", True),
        ("x=1", True),
        (r"\frac{a}{b}=1", True),
        ("", False),
        ("   ", False),
        ("y=", False),
        ("a+", False),
        ("=+", False),
        ("abc", False),
        ("(x+1", False),
        ("x+1)", False),
    ],
)
def test_p47_complete_formula_guard(rest, ok):
    """剥编号后的残余必须非空、有操作数、有运算/关系符、括号配对、不以悬空运算符结尾。"""
    assert M._is_complete_formula(rest) is ok


def test_p47_extract_eqnum_unit_requires_separator_and_complete_rest():
    def seg(text: str, latex: str) -> dict:
        return {"atoms": [{"ch": ch} for ch in text], "latex": latex}

    assert M._extract_eqnum(seg("E=mc^2 (1)", r"E=mc^{2}(1)")) == ("1", r"E=mc^{2}")
    assert M._extract_eqnum(seg("y=sin(2) (1)", r"y=\sin(2)(1)")) == ("1", r"y=\sin(2)")
    assert M._extract_eqnum(seg("y=sin(2)", r"y=\sin(2)")) is None
    assert M._extract_eqnum(seg("y=2(3)", "y=2(3)")) is None
    assert M._extract_eqnum(seg("y= (1)", "y=(1)")) is None
    assert M._extract_eqnum(seg("E=mc^2 (1)", "E=mc^{2}")) is None
    assert M._extract_eqnum(seg(r"y=\sin(2)", r"y=\sin(2)")) is None


# ================================================================== B: 前向引用
@needs_omml
def test_p47_number_align_forward_back_refs_resolve_without_bad_refs(tmp_path):
    src = _make_doc(
        tmp_path / "in.docx",
        [
            r"前向 \eqref{eq:a} 与 \ref{eq:a}。",
            r"\begin{align} a &= b \label{eq:a} \end{align}",
            r"后向 \eqref{eq:a} 与 \ref{eq:a}。",
        ],
    )
    out = tmp_path / "out.docx"
    report = tmp_path / "report.md"
    stats = M.mathify(src, out, report, None, number_align=True)
    assert stats["failed"] == []
    assert stats["bad_refs"] == []
    assert stats["refs"] == 4
    assert stats["align_seq"] == 1
    report_text = report.read_text(encoding="utf-8")
    assert "未解析的引用" not in report_text and "缺少" not in report_text
    assert _report_numbers(report_text) == ["1"]
    doc = Document(str(out))
    assert [_projection(p._p) for p in doc.paragraphs] == [
        "前向 (1) 与 (1)。", "后向 (1) 与 (1)。",
    ]
    with zipfile.ZipFile(out) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    assert "(?)" not in xml
    instr = [el.text or "" for el in doc.element.body.iter(qn("w:instrText"))]
    assert len(instr) == 4 and all("REF eq_eq_a" in s for s in instr)

    # 同一个样本走 CLI：退出码 0、stderr 无缺标签警告、stdout 统计引用域 4。
    out_cli = tmp_path / "out_cli.docx"
    rep_cli = tmp_path / "report_cli.md"
    proc = run_cli("docx_mathify.py", src, "--number-align", "-o", out_cli,
                   "--report", rep_cli, text=True)
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    assert "引用域 4" in proc.stdout and "失败 0" in proc.stdout
    assert "未解析的引用" not in rep_cli.read_text(encoding="utf-8")


@needs_omml
def test_p47_number_align_multiple_align_gather_blocks_continuous(tmp_path):
    src = _make_doc(
        tmp_path / "in.docx",
        [
            r"前引 \eqref{eq:a} \ref{eq:b} \eqref{eq:ga} \ref{eq:gb} \eqref{eq:z}。",
            r"\begin{align} a &= b \label{eq:a} \\ c &= d \label{eq:b} \end{align}",
            r"\begin{gather} x+y=z \label{eq:ga} \\ e=mc^2 \label{eq:gb} \end{gather}",
            r"\begin{align} u &= v \label{eq:z} \end{align}",
            r"后引 \eqref{eq:a} \ref{eq:b} \eqref{eq:ga} \ref{eq:gb} \eqref{eq:z}。",
        ],
    )
    out = tmp_path / "out.docx"
    report = tmp_path / "report.md"
    stats = M.mathify(src, out, report, None, number_align=True)
    assert stats["failed"] == []
    assert stats["bad_refs"] == []
    assert stats["refs"] == 10
    assert stats["align_seq"] == 5
    assert stats["align_tables"] == 3
    report_text = report.read_text(encoding="utf-8")
    assert _report_numbers(report_text) == ["1", "2", "3", "4", "5"]
    assert "未解析的引用" not in report_text
    doc = Document(str(out))
    assert len(doc.tables) == 2
    assert [_w_text(r.cells[2]._tc) for r in doc.tables[0].rows] == ["(1)", "(2)"]
    assert [_w_text(r.cells[2]._tc) for r in doc.tables[1].rows] == ["(5)"]
    # gather 两行转成逐行编号段落，插在首尾引用段之间。
    texts = [_projection(p._p) for p in doc.paragraphs]
    assert texts[0] == "前引 (1) (2) (3) (4) (5)。"
    assert texts[-1] == "后引 (1) (2) (3) (4) (5)。"
    assert len(texts) == 4
    assert "(3)" in texts[1] and "(4)" in texts[2]
    with zipfile.ZipFile(out) as z:
        assert "(?)" not in z.read("word/document.xml").decode("utf-8")


@needs_omml
def test_p47_number_align_mixed_explicit_tags_and_auto_labels(tmp_path):
    src = _make_doc(
        tmp_path / "in.docx",
        [
            r"引 \eqref{eq:one} \ref{eq:two} \eqref{eq:three} \ref{eq:four}。",
            r"\begin{align} a &= b \tag{3} \label{eq:one} \\ "
            r"c &= d \label{eq:two} \\ "
            r"e &= f \tag{7} \label{eq:three} \\ "
            r"g &= h \label{eq:four} \end{align}",
        ],
    )
    out = tmp_path / "out.docx"
    report = tmp_path / "report.md"
    stats = M.mathify(src, out, report, None, number_align=True)
    assert stats["failed"] == [] and stats["bad_refs"] == []
    assert stats["refs"] == 4 and stats["align_seq"] == 2
    assert _report_numbers(report.read_text(encoding="utf-8")) == ["3", "1", "7", "2"]
    doc = Document(str(out))
    assert [_projection(p._p) for p in doc.paragraphs] == ["引 (3) (1) (7) (2)。"]
    assert [_w_text(r.cells[2]._tc) for r in doc.tables[0].rows] == ["(3)", "(1)", "(7)", "(2)"]
    with zipfile.ZipFile(out) as z:
        assert "(?)" not in z.read("word/document.xml").decode("utf-8")


@needs_omml
def test_p47_number_align_missing_label_still_flagged_and_reported(tmp_path):
    src = _make_doc(
        tmp_path / "in.docx",
        [
            r"见式 \eqref{eq:nope} 与 \eqref{eq:a}。",
            r"\begin{align} a &= b \label{eq:a} \end{align}",
        ],
    )
    out = tmp_path / "out.docx"
    report = tmp_path / "report.md"
    stats = M.mathify(src, out, report, None, number_align=True)
    assert stats["refs"] == 1
    assert stats["bad_refs"] == ["eq:nope"]
    assert stats["align_seq"] == 1
    doc = Document(str(out))
    assert doc.paragraphs[0].text == "见式 (?) 与 (1)。"
    report_text = report.read_text(encoding="utf-8")
    assert "未解析的引用" in report_text
    assert "eq:nope" in report_text and "缺少" in report_text


# ================================================================== C: align 前后缀
def test_p47_splice_math_preserves_spacing_and_token_boundaries():
    assert M._splice_math("E = ", "a") == "E = a"
    assert M._splice_math("=b", " + F") == "=b + F"
    assert M._splice_math("E=", "a") == "E=a"
    assert M._splice_math("c+d=e", "+Q") == "c+d=e+Q"
    assert M._splice_math(r"\alpha", "a") == r"\alpha a"
    assert M._splice_math("1", "2") == "1 2"
    assert M._splice_math("", "a") == "a" and M._splice_math("x", "") == "x"


def test_p47_parse_align_unit_prefix_suffix_and_gather():
    rows = M._parse_align(r"E=\begin{align} a&=b \tag{1} \end{align}")
    assert rows == [{"left": "E=a", "right": "=b", "tag": "1", "label": None}]

    rows = M._parse_align(r"\begin{align} a&=b \tag{1} \end{align}+F")
    assert rows == [{"left": "a", "right": "=b+F", "tag": "1", "label": None}]

    rows = M._parse_align(r"E = \begin{align} a &= b \tag{1} \end{align} + F")
    assert rows == [{"left": "E = a", "right": "= b + F", "tag": "1", "label": None}]

    rows = M._parse_align(
        r"P=\begin{gather} a=b \label{eq:ga} \\ c+d=e \label{eq:gb} \end{gather}+Q"
    )
    assert rows == [
        {"left": "P=a=b", "right": "", "tag": None, "label": "eq:ga"},
        {"left": "c+d=e+Q", "right": "", "tag": None, "label": "eq:gb"},
    ]

    rows = M._parse_align(
        r"\begin{align} a&=b \label{eq:a} \\ c&=d \label{eq:b} \end{align}+F"
    )
    assert [(r["left"], r["right"]) for r in rows] == [("a", "=b"), ("c", "=d+F")]


@pytest.mark.parametrize(
    "expr, left, right, linear",
    [
        (r"E=\begin{align} a&=b \tag{1} \end{align}", "E=a", "=b", "E=a & =b"),
        (r"\begin{align} a&=b \tag{1} \end{align}+F", "a", "=b+F", "a & =b+F"),
        (r"E=\begin{align} a&=b \tag{1} \end{align}+F", "E=a", "=b+F", "E=a & =b+F"),
    ],
)
@needs_omml
def test_p47_align_prefix_suffix_preserved_end_to_end(tmp_path, expr, left, right, linear):
    src = _make_doc(tmp_path / "in.docx", [expr])
    out = tmp_path / "out.docx"
    report = tmp_path / "report.md"
    stats = M.mathify(src, out, report, None)
    assert stats["failed"] == []
    assert stats["align_tables"] == 1 and stats["eqnum"] == 0
    doc = Document(str(out))
    assert len(doc.tables) == 1 and len(doc.paragraphs) == 0
    table = doc.tables[0]
    assert len(table.rows) == 1 and len(table.columns) == 3
    cells = table.rows[0].cells
    assert _omml_texts(cells[0]._tc) == [left]
    assert _omml_texts(cells[1]._tc) == [right]
    assert _w_text(cells[2]._tc) == "(1)"
    report_text = report.read_text(encoding="utf-8")
    assert linear in report_text
    assert _report_numbers(report_text) == ["1"]


@needs_omml
def test_p47_align_boundary_spaces_kept_in_generated_linear_form(tmp_path):
    src = _make_doc(
        tmp_path / "in.docx",
        [r"E = \begin{align} a &= b \tag{1} \end{align} + F"],
    )
    out = tmp_path / "out.docx"
    report = tmp_path / "report.md"
    stats = M.mathify(src, out, report, None)
    assert stats["failed"] == [] and stats["align_tables"] == 1
    report_text = report.read_text(encoding="utf-8")
    assert "E = a & = b + F" in report_text
    doc = Document(str(out))
    cells = doc.tables[0].rows[0].cells
    # OMML 自身会去掉部分空白，但字符一个不少，且仍分居左/右两列。
    assert "".join(_omml_texts(cells[0]._tc)[0].split()) == "E=a"
    assert _omml_texts(cells[1]._tc) == ["=b+F"]
    assert _w_text(cells[2]._tc) == "(1)"


@needs_omml
def test_p47_gather_suffix_joins_last_left_and_prefix_first_left(tmp_path):
    src = _make_doc(
        tmp_path / "in.docx",
        [r"P=\begin{gather} a=b \tag{1} \\ c+d=e \tag{2} \end{gather}+Q"],
    )
    out = tmp_path / "out.docx"
    report = tmp_path / "report.md"
    stats = M.mathify(src, out, report, None)
    assert stats["failed"] == [] and stats["align_tables"] == 1
    doc = Document(str(out))
    assert len(doc.tables) == 0 and len(doc.paragraphs) == 2
    assert _omml_texts(doc.paragraphs[0]._p) == ["P=a=b"]
    assert _omml_texts(doc.paragraphs[1]._p) == ["c+d=e+Q"]
    assert _projection(doc.paragraphs[0]._p).endswith("\t(1)")
    assert _projection(doc.paragraphs[1]._p).endswith("\t(2)")
    report_text = report.read_text(encoding="utf-8")
    assert "P=a=b" in report_text and "c+d=e+Q" in report_text
    assert _report_numbers(report_text) == ["1", "2"]


@needs_omml
def test_p47_pure_align_table_tags_labels_and_refs_unchanged(tmp_path):
    src = _make_doc(
        tmp_path / "in.docx",
        [
            r"前引 \eqref{eq:a} 与 \ref{eq:b}。",
            r"\begin{align} a &= b \label{eq:a} \tag{1} \\ c &= d \label{eq:b} \tag{2} \end{align}",
        ],
    )
    out = tmp_path / "out.docx"
    stats = M.mathify(src, out, None, None)
    assert stats["failed"] == [] and stats["bad_refs"] == []
    assert stats["refs"] == 2 and stats["align_tables"] == 1
    assert stats.get("align_seq", 0) == 0  # 没开 --number-align：不凭空自动编号
    doc = Document(str(out))
    assert [_projection(p._p) for p in doc.paragraphs] == ["前引 (1) 与 (2)。"]
    assert len(doc.tables) == 1
    rows = doc.tables[0].rows
    assert len(rows) == 2 and len(doc.tables[0].columns) == 3
    expect = [("a", "=b", "(1)", "eq:a"), ("c", "=d", "(2)", "eq:b")]
    for row, (left, right, num, label) in zip(rows, expect):
        cells = row.cells
        assert _omml_texts(cells[0]._tc) == [left]
        assert _omml_texts(cells[1]._tc) == [right]
        assert _w_text(cells[2]._tc) == num
        names = [b.get(qn("w:name")) for b in cells[2]._tc.iter(qn("w:bookmarkStart")) if b.get(qn("w:name"))]
        assert names == [M._bookmark_name(label)]


@needs_omml
def test_p47_plain_paragraph_without_align_unaffected(tmp_path):
    src = _make_doc(tmp_path / "in.docx", ["前文 E=mc^2 后文，不是对齐环境。"])
    out = tmp_path / "out.docx"
    stats = M.mathify(src, out, None, None)
    assert stats["failed"] == [] and stats["align_tables"] == 0
    assert stats.get("align_seq", 0) == 0
    doc = Document(str(out))
    assert len(doc.tables) == 0 and len(doc.paragraphs) == 1
    projected = _projection(doc.paragraphs[0]._p)
    assert projected.startswith("前文 ") and projected.endswith(" 后文，不是对齐环境。")
    assert "E=mc2" in projected
    assert _tabs_alignment(doc.paragraphs[0]) is None


# ================================================================== D: 输出角色路径冲突
def _plain_source(tmp_path: Path) -> Path:
    return _make_doc(tmp_path / "in.docx", ["冲突测试正文，不含公式。"])


@pytest.mark.parametrize(
    "case, tokens",
    [
        ("src-report", ("源文件", "--report")),
        ("src-tex", ("源文件", "--tex")),
        ("out-src", ("源文件", "--out")),
        ("out-report", ("--out", "--report")),
        ("out-tex", ("--out", "--tex")),
        ("report-tex", ("--report", "--tex")),
        ("report-backup", ("--report", "备份")),
        ("tex-backup", ("--tex", "备份")),
        ("dryrun-src-report", ("源文件", "--report")),
    ],
)
def test_p47_conflicting_roles_exit2_before_any_write(tmp_path, case, tokens):
    """每对同路径角色：exit 2、单行中文 error、stdout 空、整棵目录树逐字节不动。"""
    src = _plain_source(tmp_path)
    out = tmp_path / "out.docx"
    shared = tmp_path / "same.bin"
    bak = src.with_suffix(".bak.docx")
    if case == "src-report":
        args = (src, "-o", out, "--report", src)
    elif case == "src-tex":
        args = (src, "-o", out, "--tex", src)
    elif case == "out-src":
        args = (src, "-o", src)
    elif case == "out-report":
        args = (src, "-o", shared, "--report", shared)
    elif case == "out-tex":
        args = (src, "-o", shared, "--tex", shared)
    elif case == "report-tex":
        args = (src, "-o", out, "--report", shared, "--tex", shared)
    elif case == "report-backup":
        args = (src, "--inplace", "--report", bak)
    elif case == "tex-backup":
        args = (src, "--inplace", "--tex", bak)
    elif case == "dryrun-src-report":
        args = (src, "--dry-run", "--report", src)
    else:  # pragma: no cover
        pytest.fail(f"unknown case {case}")
    before = _snapshot(tmp_path)
    proc = run_cli("docx_mathify.py", *args, text=True)
    assert proc.returncode == 2, (proc.returncode, proc.stdout, proc.stderr)
    assert proc.stdout == "", proc.stdout
    line = one_error_line(proc.stderr)
    assert line.startswith("error: 输出路径冲突："), line
    for token in tokens:
        assert token in line, (token, line)
    assert "↔" in line and "独立路径" in line, line
    assert not bak.exists(), "冲突判定必须早于 --inplace 的备份 copy2"
    assert _snapshot(tmp_path) == before


@pytest.mark.parametrize("role", ["report", "tex"])
def test_p47_relative_and_absolute_nonexistent_alias_detected(tmp_path, role, monkeypatch):
    """相对路径与绝对路径写法不同、目标尚不存在，仍按规范化后的同一落点拦截。"""
    src = _plain_source(tmp_path)
    monkeypatch.chdir(tmp_path)
    new_dir = tmp_path / "new_artifacts"
    out_abs = new_dir / "artifact.bin"
    rel = os.path.relpath(out_abs, tmp_path)
    assert os.path.isabs(rel) is False
    before = _snapshot(tmp_path)
    args = [src, "-o", out_abs, f"--{role}", rel]
    proc = run_cli("docx_mathify.py", *args, text=True)
    assert proc.returncode == 2, proc.stderr
    assert proc.stdout == ""
    line = one_error_line(proc.stderr)
    assert line.startswith("error: 输出路径冲突：")
    assert "--out" in line and f"--{role}" in line, line
    assert not new_dir.exists()
    assert _snapshot(tmp_path) == before


@pytest.mark.parametrize("role", ["report", "tex"])
def test_p47_relative_input_vs_absolute_sink_alias_detected(tmp_path, role, monkeypatch):
    """命令行给相对输入路径、落点给绝对路径，也属同一源文件。"""
    src = _plain_source(tmp_path)
    monkeypatch.chdir(tmp_path)
    rel_src = os.path.relpath(src, tmp_path)
    before = _snapshot(tmp_path)
    args = [rel_src, "-o", tmp_path / "out.docx", f"--{role}", src]
    proc = run_cli("docx_mathify.py", *args, text=True)
    assert proc.returncode == 2, proc.stderr
    assert proc.stdout == ""
    line = one_error_line(proc.stderr)
    assert line.startswith("error: 输出路径冲突：")
    assert "源文件" in line and f"--{role}" in line, line
    assert _snapshot(tmp_path) == before


@pytest.mark.parametrize(
    "case, tokens",
    [
        ("report-alias-src", ("源文件", "--report")),
        ("tex-alias-src", ("源文件", "--tex")),
        ("out-alias-src", ("源文件", "--out")),
        ("report-alias-out", ("--out", "--report")),
        ("tex-alias-out", ("--out", "--tex")),
        ("out-report-alias-out", ("--out", "--report")),
        ("report-alias-backup", ("备份", "--report")),
        ("tex-alias-backup", ("备份", "--tex")),
        ("backup-alias-src", ("--inplace", "备份")),
    ],
)
def test_p47_hardlink_aliases_detected_and_sentinels_intact(tmp_path, case, tokens):
    """硬链接路径不同、inode 相同：必须按同一文件拦截，已有文件一字节不改。"""
    src = _plain_source(tmp_path)
    out = tmp_path / "out.docx"
    bak = src.with_suffix(".bak.docx")
    sentinel_out = b"pre-existing out sentinel bytes"
    sentinel_bak = b"pre-existing backup sentinel bytes"
    if case in ("report-alias-src", "tex-alias-src"):
        role = "report" if case.startswith("report") else "tex"
        alias = tmp_path / "alias.bin"
        _link_or_skip(alias, src)
        args = (src, "-o", out, f"--{role}", alias)
    elif case == "out-alias-src":
        alias = tmp_path / "alias.bin"
        _link_or_skip(alias, src)
        args = (src, "-o", alias)
    elif case in ("report-alias-out", "tex-alias-out", "out-report-alias-out"):
        out.write_bytes(sentinel_out)
        alias = tmp_path / "alias.bin"
        _link_or_skip(alias, out)
        if case == "report-alias-out":
            args = (src, "-o", out, "--report", alias)
        elif case == "tex-alias-out":
            args = (src, "-o", out, "--tex", alias)
        else:
            args = (src, "-o", out, "--report", alias, "--tex", alias)
    elif case in ("report-alias-backup", "tex-alias-backup"):
        bak.write_bytes(sentinel_bak)
        alias = tmp_path / "alias.bin"
        _link_or_skip(alias, bak)
        role = "report" if case.startswith("report") else "tex"
        args = (src, "--inplace", f"--{role}", alias)
    elif case == "backup-alias-src":
        _link_or_skip(bak, src)
        args = (src, "--inplace")
    else:  # pragma: no cover
        pytest.fail(f"unknown case {case}")
    before = _snapshot(tmp_path)
    proc = run_cli("docx_mathify.py", *args, text=True)
    assert proc.returncode == 2, (proc.returncode, proc.stdout, proc.stderr)
    assert proc.stdout == "", proc.stdout
    line = one_error_line(proc.stderr)
    assert line.startswith("error: 输出路径冲突：")
    for token in tokens:
        assert token in line, (token, line)
    assert _snapshot(tmp_path) == before
    if case in ("report-alias-out", "tex-alias-out", "out-report-alias-out"):
        assert out.read_bytes() == sentinel_out
    if case in ("report-alias-backup", "tex-alias-backup"):
        assert bak.read_bytes() == sentinel_bak


@pytest.mark.parametrize("role", ["report", "tex"])
def test_p47_symlink_file_alias_of_source_detected(tmp_path, role):
    """已有符号链接指向源文件：realpath 解析后与源同路径。"""
    src = _plain_source(tmp_path)
    link = tmp_path / "link_to_source.bin"
    _symlink_or_skip(link, src)
    before = _snapshot(tmp_path)
    proc = run_cli("docx_mathify.py", src, "-o", tmp_path / "out.docx",
                   f"--{role}", link, text=True)
    assert proc.returncode == 2, proc.stderr
    assert proc.stdout == ""
    line = one_error_line(proc.stderr)
    assert line.startswith("error: 输出路径冲突：")
    assert "源文件" in line and f"--{role}" in line, line
    assert _snapshot(tmp_path) == before


def test_p47_symlink_dir_alias_for_nonexistent_leaf_detected(tmp_path):
    """父目录一条走真实路径、一条走目录符号链接，尾部文件尚不存在也解析为同一落点。"""
    src = _plain_source(tmp_path)
    real_dir = tmp_path / "real_output_dir"
    real_dir.mkdir()
    link_dir = tmp_path / "link_output_dir"
    _symlink_or_skip(link_dir, real_dir, is_dir=True)
    out = real_dir / "same_target.bin"
    report = link_dir / "same_target.bin"
    before = _snapshot(tmp_path)
    proc = run_cli("docx_mathify.py", src, "-o", out, "--report", report, text=True)
    assert proc.returncode == 2, proc.stderr
    assert proc.stdout == ""
    line = one_error_line(proc.stderr)
    assert line.startswith("error: 输出路径冲突：")
    assert "--out" in line and "--report" in line, line
    assert list(real_dir.iterdir()) == []
    assert _snapshot(tmp_path) == before


@pytest.mark.skipif(os.name != "nt", reason="大小写不敏感文件系统的别名属于 Windows 行为")
def test_p47_windows_case_variant_nonexistent_output_alias_detected(tmp_path):
    """Windows 上仅大小写不同的两个未落盘路径最终会写成同一个文件。"""
    src = _plain_source(tmp_path)
    out = tmp_path / "case_output.bin"
    report = tmp_path / "CASE_OUTPUT.BIN"
    before = _snapshot(tmp_path)
    proc = run_cli("docx_mathify.py", src, "-o", out, "--report", report, text=True)
    assert proc.returncode == 2, proc.stderr
    assert proc.stdout == ""
    line = one_error_line(proc.stderr)
    assert line.startswith("error: 输出路径冲突：")
    assert "--out" in line and "--report" in line, line
    assert _snapshot(tmp_path) == before


def test_p47_mathify_api_direct_report_source_clash_raises_before_writing(tmp_path):
    """绕过 CLI 直接调 API：同一道兜底闸门抛 OutputPathConflict，不写输出。"""
    src = _plain_source(tmp_path)
    out = tmp_path / "out.docx"
    before = _snapshot(tmp_path)
    with pytest.raises(M.OutputPathConflict) as excinfo:
        M.mathify(src, out, src, None)
    msg = str(excinfo.value)
    assert msg.startswith("输出路径冲突：")
    assert "源文件" in msg and "报告" in msg and "↔" in msg
    assert "独立路径" in msg
    assert _snapshot(tmp_path) == before


# ---------------------------------------------------- D 正例：独立路径与原地成功
@pytest.mark.parametrize("mode", ["out", "inplace"])
def test_p47_distinct_roles_succeed_and_preserve_source_or_backup(tmp_path, mode):
    """角色互不冲突的正常路径仍能跑通：显式 -o 时源不动；--inplace 先备份再改，
    报告/TeX 真正写到各自指定位置。公式本身用免 XSL 的文字上下标路径，便于跨机。"""
    src = _make_doc(tmp_path / "in.docx", [r"功率 $P = I^{2}R$ 结束"])
    src_hash = _sha(src)
    original_bytes = src.read_bytes()
    artifacts = tmp_path / "artifacts"
    report = artifacts / "report.md"
    tex = artifacts / "formula_list.tex"
    if mode == "out":
        out = tmp_path / "build" / "out.docx"
        args = [src, "-o", out, "--report", report, "--tex", tex]
    else:
        out = src
        args = [src, "--inplace", "--report", report, "--tex", tex]
    proc = run_cli("docx_mathify.py", *args, text=True)
    assert proc.returncode == 0, (proc.stdout, proc.stderr)
    assert proc.stderr == "", proc.stderr
    assert "失败 0" in proc.stdout, proc.stdout
    if mode == "out":
        assert _sha(src) == src_hash, "只读输入不得被改动"
        assert src.read_bytes() == original_bytes
    else:
        bak = src.with_suffix(".bak.docx")
        assert bak.is_file(), "原地模式必须先留下备份"
        assert bak.read_bytes() == original_bytes
        assert _sha(src) != src_hash, "原地模式应生成改写后的输出"
        assert "备份:" in proc.stdout and "输出:" in proc.stdout, proc.stdout
    assert out.is_file() and report.is_file() and tex.is_file()
    with zipfile.ZipFile(out) as z:
        assert z.testzip() is None
        xml = z.read("word/document.xml").decode("utf-8")
    assert 'w:val="superscript"' in xml, "可降级公式应以文字上标写出"
    doc = Document(str(out))
    assert len(doc.paragraphs) == 1
    projected = _projection(doc.paragraphs[0]._p).replace("$", "")
    assert projected.startswith("功率") and projected.endswith("结束"), projected
    assert "P = I" in projected and "2" in projected and "R" in projected, projected
    report_text = report.read_text(encoding="utf-8")
    assert report_text.startswith("# 公式 → LaTeX 转换报告")
    assert "失败：0" in report_text
    assert "P = I^{2}R" in report_text
    tex_text = tex.read_text(encoding="utf-8")
    assert tex_text.startswith("% 段落 0")
    assert r"\[P = I^{2}R\]" in tex_text, tex_text
