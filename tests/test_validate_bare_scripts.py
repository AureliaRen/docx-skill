# -*- coding: utf-8 -*-
r"""`docx_validate` 的 **正文裸 `_` / `^`** 检查（P43-B）。

## 本文件存在的理由

`docx_create` 的 `text` 字段**不走** `docx_mathify`：字符串原样灌进 run。于是
正文里会留下**字面**下划线和脱字符——Word 里就是 `_` 和 `^` 两个普通字符，不是
上下标。这类文档仍然 `{"ok": true, "issues": []}` + exit 0，因为包是合法的、
每个引用都解析得开、`w:rPr` 里也没有越界值：**上面所有检查看的都是包和结构，
没有一条读 run 说了什么**。

这是**检查缺口**，不是能力缺口——`docx_mathify` 的 plain-script tier 能把 `^` /
`_` 落成 `w:vertAlign`。所以修法刻意不放在这里：把 `_` 自动转成下标会毁掉
`snake_case`、`BEFORE_MARKER` 与所有代码片段，项目已定案（PLAN §3.2）。

## 判据：`^` 全算，`_` 看两侧是不是标识符

`_` 和 `^` 在正文里也有**合法用途**（`snake_case`、`BEFORE_MARKER`、URL、
正则 `^abc`）。全都报等于给每份提到 Python 标识符的文档挂一条 warning，而
常驻噪音会教人忽略整份报告。判据问三个问题，三个都得是「是」：

1. **贴不贴基底**——上标下标是画在前一个字形上的，所以标记前面必须有字，且
   不能是空白 / `(` `[` `{` / 另一个下划线。`正则 ^abc`（脱字符在词首锚行首）与
   `__init__`（dunder 名）因此出局：它们前面没有东西可抬。
2. **这个词是不是 URL**——`https://example.com/a_b_c` 里的下划线属于路径。
   词里含 `://` 或以 `www.` 开头的整个跳过；判在**词**上而不是标记的邻居上，
   因为 URL 的分隔符会让任何「标识符」判据失效。
3. **下划线在不在标识符里**——两侧各 ≥2 个 ASCII 字母数字。`keep_together` /
   `width_frac` / `user_id` 因此被放过，而 `U_0` / `R_1` / `x_1`（一侧只有一个
   字符）仍然进报告：单字符一侧正是真下标的样子。

`^` 过了 (1)(2) 就算：一旦有基底，正文散文没有别的理由用一个脱字符。`_` 后紧跟
`{` 也算（LaTeX 脚本组 `i_{L}` / `U_{R}`），不再问 (3)。

只带豁免形态的 run **不会被静默丢掉**：单独计数并在 `detail` 里点名，让读者
知道扫描看见了它、并且有意不报。

## 四条不许松动的性质

1. **只报不拒收**：severity 是 `warning`，`ok` 仍 `True`、CLI 仍 exit 0。
2. **`m:oMath` 里的不算**：公式内部 `^` / `_` 是源文本的写法，不是读者看到的
   东西，而且那半边已由三条 OMML 扫描管着。
3. **干净正文不出键**：不含裸标记的文档里连 `bare-script-marker` 这个字符串
   都不该出现——不是空列表、不是 `count: 0`。
4. **五个部件都扫**：与同文件三条 OMML 扫描共用一张部件表。

## 夹具零门控

夹具一律 python-docx 造包 + `zipfile` 手术 + 手写 XML，不碰 Office / XSLT，
CI runner 没有 Office 也照跑。

Run:  python -m pytest tests/test_validate_bare_scripts.py -q
"""
from __future__ import annotations

import json
import os
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

SKILL = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL / "scripts"
SCRIPT = SCRIPTS / "docx_validate.py"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

from docx import Document  # noqa: E402

from _helpers import BARE_SCRIPT_MARKER, KNOWN_FIXTURE_WARNINGS  # noqa: E402

CODE = BARE_SCRIPT_MARKER
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"

ROOT_TAG = {
    "word/header1.xml": "w:hdr",
    "word/footer1.xml": "w:ftr",
    "word/footnotes.xml": "w:footnotes",
    "word/endnotes.xml": "w:endnotes",
}


# ---- helpers ----------------------------------------------------------------

def run_validate(path) -> subprocess.CompletedProcess:
    """真子进程：退出码是 CLI 契约的一部分，in-process 测不到。"""
    env = dict(os.environ, LC_ALL="C", PYTHONIOENCODING="utf-8",
               PYTHONUTF8="1")
    return subprocess.run(
        [sys.executable, str(SCRIPT), str(path)],
        capture_output=True, text=True, encoding="utf-8", env=env,
        check=False,
    )


def validate_inproc(path) -> dict:
    import docx_validate
    return docx_validate.validate(str(path))


def _escape(text: str) -> str:
    return (text.replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;"))


def para(text: str) -> str:
    """一段正文 run；`xml:space="preserve"` 保住首尾空格（取样会有空白）。"""
    return (f'<w:p><w:r><w:t xml:space="preserve">{_escape(text)}'
            f'</w:t></w:r></w:p>')


def math_para(*texts: str) -> str:
    """一段里每条文本各占一个 `m:t`（转换器真实产出的形状）。"""
    runs = "".join(f"<m:r><m:t>{_escape(t)}</m:t></m:r>" for t in texts)
    return f"<w:p><m:oMath>{runs}</m:oMath></w:p>"


def part_xml(part: str, body: str) -> str:
    """把 *body* 包成该部件的合法根元素（自带的 `m:` 声明留在正文侧）。"""
    tag = ROOT_TAG[part]
    if part.endswith("footnotes.xml"):
        body = f'<w:footnote w:id="1">{body}</w:footnote>'
    elif part.endswith("endnotes.xml"):
        body = f'<w:endnote w:id="1">{body}</w:endnote>'
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<{tag} xmlns:w="{W}" xmlns:m="{M}">{body}</{tag}>')


def build(tmp_path: Path, name: str, *, body: str = "",
          parts: dict | None = None) -> Path:
    """python-docx 造包 + zip 手术：正文追加 *body*，另按需塞辅助部件。

    辅助部件刻意不挂 rels、不进 `[Content_Types].xml`：扫描按成员名选部件，
    不靠 document.xml 的引用——这正是「部件存在就要扫」的判据。
    """
    base = tmp_path / "_base.docx"
    d = Document()
    d.add_paragraph("body text")
    d.save(str(base))

    dst = tmp_path / name
    with zipfile.ZipFile(base) as zin, \
            zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml" and body:
                data = data.replace(
                    b"</w:body>",
                    (body + "</w:body>").encode("utf-8"), 1)
            zout.writestr(item, data)
        for part, xml in (parts or {}).items():
            zout.writestr(part, xml.encode("utf-8"))
    base.unlink()
    return dst


def hits(rep: dict) -> list:
    return [i for i in rep["issues"] if i["code"] == CODE]


def other_issues(rep: dict) -> list:
    """除本检查与已知的 fixture 常驻 warning 之外的 issue。"""
    return [i for i in rep["issues"]
            if i["code"] not in KNOWN_FIXTURE_WARNINGS]


# ===========================================================================
# 判据 1：命中 → warning + count + samples + parts，且 ok 仍 True
# ===========================================================================
def test_bare_caret_is_reported_as_warning(tmp_path: Path):
    r"""正文 `E=mc^2` → `bare-script-marker`，warning，`count == 1`。

    这条钉四件事，任何一件错就红：键出现、severity 是 warning（不是 error）、
    `count` 数的是命中的 `w:t` 个数、`ok` 仍是 True。只测「有没有这个键」
    会让一个判成 error 的实现也过。
    """
    src = build(tmp_path, "caret.docx", body=para("E=mc^2"))

    rep = validate_inproc(src)
    got = hits(rep)
    assert len(got) == 1, rep["issues"]
    hit = got[0]
    assert hit["severity"] == "warning", "能打开的文件不许判 error"
    assert hit["count"] == 1
    assert hit["parts"] == ["word/document.xml"]
    assert "E=mc^2" in hit["samples"][0], hit["samples"]
    assert rep["ok"] is True, "有裸标记不等于文档不合法"


def test_bare_underscore_is_reported_as_warning(tmp_path: Path):
    r"""正文 `dL_O/dt` → 同上。

    与上一条成对：只测 `^` 的话，一个「只查脱字符」的实现会全绿。
    `O` 是单个字母，两侧不构成标识符，所以这条下划线算脚本标记。
    """
    src = build(tmp_path, "underscore.docx", body=para("dL_O/dt=0"))

    rep = validate_inproc(src)
    got = hits(rep)
    assert len(got) == 1, rep["issues"]
    assert got[0]["severity"] == "warning"
    assert got[0]["count"] == 1
    assert "dL_O/dt" in got[0]["samples"][0], got[0]["samples"]
    assert rep["ok"] is True


def test_detail_says_it_is_not_a_conversion_error(tmp_path: Path):
    """`detail` 必须点明这是写入侧直灌、不是转换错误，并给两条修法。

    这条钉的是**可操作性**：一份只说「有 3 处下划线」的报告，读者下一步要
    自己猜是谁弄坏的。`detail` 因此必须出现 `docx_mathify`、`latex`（block
    修法）、`superscript` / `subscript`（runs 修法）三个词。
    """
    src = build(tmp_path, "detail.docx", body=para("(m0-qt)^(-f/q)"))

    detail = hits(validate_inproc(src))[0]["detail"]
    assert "not" in detail and "conversion error" in detail, detail
    assert "docx_mathify" in detail, detail
    assert "latex" in detail, detail
    assert "superscript" in detail and "subscript" in detail, detail
    assert "word/document.xml" in detail, "定位信息不带部件名"


# ===========================================================================
# 判据 2：`m:oMath` 内部不算
# ===========================================================================
def test_markers_inside_omath_are_not_reported(tmp_path: Path):
    r"""`<m:oMath>` 里的 `^` / `_` → **不报**。

    公式内部的 `^` / `_` 是源文本的写法，读者看到的是排版后的样子；那半边
    已经由三条 OMML 扫描负责。把公式一起扫会给出「公式里有个脱字符」这种
    毫无意义的 warning。

    `m:oMath` 里是否真的有 `w:t` 先说清：实测 1800 份语料**零个**——OMML 用
    `m:t`，只有在 `mc:AlternateContent` 的降级分支里才可能见到 `w:t`。所以
    这条用例手写的就是那种形态，判据是「按祖先而不是按命名空间」排除。
    """
    src = build(tmp_path, "in_math.docx",
                body=math_para("E=mc^2") + math_para("U_R"))

    rep = validate_inproc(src)
    assert hits(rep) == [], rep["issues"]
    assert CODE not in json.dumps(rep), "公式里的标记不许出这个键"
    assert rep["ok"] is True


def test_wt_inside_omath_is_excluded_by_ancestry(tmp_path: Path):
    r"""`<m:oMath>` 里嵌一个 `w:t`（AlternateContent 降级分支的形态）→ 不报。

    这条比上一条更严：文本元素**就是** `w:t`，只有按祖先排除才挡得住。
    一个「只看元素名是 `w:t`」的实现会在这里红，而那种实现会在每份带
    数学降级分支的文档上误报。
    """
    body = ('<w:p><m:oMath><m:r><m:t>E=mc</m:t></m:r>'
            '<w:r><w:t>x^2</w:t></w:r></m:oMath></w:p>')
    src = build(tmp_path, "wt_in_math.docx", body=body)

    rep = validate_inproc(src)
    assert hits(rep) == [], rep["issues"]


# ===========================================================================
# 判据 3：干净正文一条都不出（本文件最重要的护栏）
# ===========================================================================
def test_clean_body_reports_nothing(tmp_path: Path):
    """纯文字正文（无 `_` / `^`）→ 连 `count: 0` 都不出现。

    断言的是 `CODE not in json.dumps(rep)`，不是「列表为空」：后者放过
    `count: 0` 那种常驻噪音，而正是那种噪音让人学会忽略报告。
    """
    src = build(tmp_path, "clean.docx",
                body=para("一阶线性方程，积分因子取指数形式：")
                + para("轴承反力沿转轴方向为零。"))

    rep = validate_inproc(src)
    assert rep["ok"] is True
    assert other_issues(rep) == [], rep["issues"]
    assert CODE not in json.dumps(rep), "干净的正文不许出现这个键"


@pytest.mark.parametrize("text", [
    "snake_case 与 BEFORE_MARKER 都是合法标识符",
    "keep_together / width_frac / user_id",
    "见 https://example.com/a_b_c 这个链接",
    "正则 ^abc 匹配行首",
    "类里的 __init__ 与 __str__ 都不该被当成下标",
    "见 www.example.com/a_b 页面",
])
def test_identifier_like_underscores_stay_quiet(tmp_path: Path, text: str):
    r"""标识符形态的下划线 → **不报**（本判据的误报防线）。

    `_` 在正文里的合法用途真实存在。把 `snake_case` 报出来，等于给每份
    提到 Python 标识符的文档挂一条 warning——1800 份语料实测里这类形态占
    71/310 个 run，全是自己造的 fixture 与项目文档里的真标识符。

    这四条同时覆盖四种误报来源：Python 标识符、`docs/` 里的文件名、URL、
    正则片段。
    """
    src = build(tmp_path, "ident.docx", body=para(text))

    rep = validate_inproc(src)
    assert hits(rep) == [], rep["issues"]
    assert CODE not in json.dumps(rep)


def test_identifier_like_runs_are_counted_and_named(tmp_path: Path):
    """只有标识符形态的 run 也**不是静默丢掉**：`detail` 里点名它被看见了。

    这条是「沉默的放行」与「被记录下来的放行」的分界。前者让读者无法判断
    扫描到底有没有看这段文字；后者把选择权交回去。所以：既有真命中、又有
    标识符 run 时，`detail` 必须出现那两个数字。
    """
    body = para("E=mc^2") + para("snake_case") + para("BEFORE_MARKER")
    src = build(tmp_path, "mixed.docx", body=body)

    hit = hits(validate_inproc(src))[0]
    assert hit["count"] == 1, "标识符 run 不进 count"
    assert "2 further run(s)" in hit["detail"], hit["detail"]
    assert "not" in hit["detail"] and "counted" in hit["detail"]


def test_only_identifier_runs_means_no_issue(tmp_path: Path):
    """整份文档只有标识符形态 → **不出键**，也不留 `count: 0`。

    上一条证明「被看见了」；这一条证明「看见了不等于出 issue」。两条必须
    成对，否则「点名」会退化成「换一个地方报警」。
    """
    src = build(tmp_path, "ident_only.docx",
                body=para("snake_case") + para("BEFORE_MARKER"))

    rep = validate_inproc(src)
    assert hits(rep) == []
    assert CODE not in json.dumps(rep)


# ===========================================================================
# 判据 4：`ok` 与退出码一个字都不动
# ===========================================================================
def test_cli_exit_code_stays_zero(tmp_path: Path):
    """CLI 层：`ok:true` + **exit 0** + stderr 空。

    退出码契约只有 2/1/3 三档（D-024），这条检查一档都不许动。在
    `validate()` 里断言 `ok is True` 还不够——真正被下游消费的是退出码。
    """
    src = build(tmp_path, "cli.docx", body=para("E=mc^2"))

    proc = run_validate(src)
    assert proc.returncode == 0, (proc.returncode, proc.stderr, proc.stdout)
    assert proc.stderr == "", "warning 不该往 stderr 写东西"
    rep = json.loads(proc.stdout)
    assert rep["ok"] is True
    assert [i["code"] for i in hits(rep)] == [CODE]
    assert other_issues(rep) == [], rep["issues"]


def test_ok_and_exit_code_are_identical_before_and_after(tmp_path: Path):
    """同一份文档加这条 warning 前后，`ok` 与退出码**逐位相同**。

    上一条测「带标记的文档仍是 0」；这一条测「标记本身没有改变判定」——
    两份文档唯一的差别就是那几个字符，除本检查外其余 issue 集合必须一致。
    """
    clean = build(tmp_path, "before.docx", body=para("面积等于长乘宽。"))
    marked = build(tmp_path, "after.docx", body=para("面积 A=L·W，x^2 项。"))

    proc_clean = run_validate(clean)
    proc_marked = run_validate(marked)
    rep_clean = json.loads(proc_clean.stdout)
    rep_marked = json.loads(proc_marked.stdout)

    assert proc_clean.returncode == proc_marked.returncode == 0
    assert rep_clean["ok"] is rep_marked["ok"] is True
    assert hits(rep_clean) == []
    assert len(hits(rep_marked)) == 1
    remaining = [i for i in rep_marked["issues"]
                 if i["code"] not in KNOWN_FIXTURE_WARNINGS
                 and i["code"] != CODE]
    assert other_issues(rep_clean) == remaining, \
        "除本检查外，两份文档的 issue 集合必须一致"


# ===========================================================================
# 判据 5：count / parts / samples 三个读数
# ===========================================================================
def test_count_is_runs_not_markers(tmp_path: Path):
    r"""一个 run 里四个标记 → `count == 1`（按 run 计），不给四条样本。

    `count` 的口径是**要改几段文字**，不是有几个字符：`i_{L}(0^{+}) =
    i_{L}(0^{-})` 那一段里有 4 个标记，但作者只需要改这一处。样本按 run 取，
    否则一条句子的三个窗口占满 `samples`。
    """
    src = build(tmp_path, "four.docx",
                body=para("i_{L}(0^{+}) = i_{L}(0^{-})"))

    hit = hits(validate_inproc(src))[0]
    assert hit["count"] == 1, "count 数的是 run"
    assert "4 marker(s)" in hit["detail"], hit["detail"]
    assert len(hit["samples"]) == 1, hit["samples"]


def test_samples_are_capped_at_three(tmp_path: Path):
    """五段各自坏掉的正文 → `count == 5`，`len(samples) == 3`。

    `count` 与 `samples` 是两个不同问题：「坏了几处」要对得上，「坏的是哪些」
    只要给个开头——否则一份 29 段的文档会把报告淹掉（PLAN §3.2 的实例）。
    """
    body = "".join(para(f"公式 {i}：x^{i} 结束") for i in range(1, 6))
    src = build(tmp_path, "five.docx", body=body)

    hit = hits(validate_inproc(src))[0]
    assert hit["count"] == 5
    assert len(hit["samples"]) == 3, hit["samples"]
    assert "公式 1" in hit["samples"][0], "样本按文档序取"


# 判据 5b：五个部件都扫（与三条 OMML 扫描同一张部件表）
@pytest.mark.parametrize("part", sorted(ROOT_TAG))
def test_every_carrier_part_is_scanned(tmp_path: Path, part: str):
    """页眉 / 页脚 / 脚注 / 尾注里的裸标记 → 同样命中，且 `parts` 点名。

    与三条 OMML 扫描同一条理由：论文页眉带章节式、脚注里放式子都是日常，
    只开 `document.xml` 的报告对「页眉里那个脱字符」答的是「没问题」——
    它压根没打开那个部件。
    """
    body = para("E=mc^2")
    src = build(tmp_path, f"{Path(part).stem}.docx",
                parts={part: part_xml(part, body)})

    hit = hits(validate_inproc(src))[0]
    assert hit["count"] == 1
    assert hit["parts"] == [part], hit
    assert part in hit["detail"], "定位信息不带部件名"


def test_parts_and_count_split_across_body_and_header(tmp_path: Path):
    """正文两段 + 页眉一段 → `count == 3`，`parts` 两个名字按扫描序。

    分部件计数是可操作性的前提：修法是**按文件**改的，一个「3 处」不给
    部件名，读者得自己翻五个文件。
    """
    src = build(
        tmp_path, "split.docx",
        body=para("E=mc^2") + para("dL_O/dt=0"),
        parts={"word/header1.xml": part_xml("word/header1.xml",
                                            para("x_1 与 x_2"))},
    )

    hit = hits(validate_inproc(src))[0]
    assert hit["count"] == 3, hit
    assert hit["parts"] == ["word/document.xml", "word/header1.xml"], hit
    assert "word/document.xml (2)" in hit["detail"], hit["detail"]
    assert "word/header1.xml (1)" in hit["detail"], hit["detail"]


# ===========================================================================
# 判据 6：判据本身 —— 分类规则逐条钉住
# ===========================================================================
@pytest.mark.parametrize("text,expected", [
    ("E=mc^2", 1),
    ("(m0-qt)^(-f/q)", 1),
    (r"\sigma_x^2", 2),
    ("U_{R}=I_{R}", 2),
    ("dL_O/dt=0", 1),
    ("x 与 x_1", 1),
    ("snake_case", 0),
    ("BEFORE_MARKER", 0),
    ("user_id 与 order_id", 0),
    ("正则 ^abc 匹配行首", 0),
    ("纯文字，没有标记", 0),
])
def test_classifier_counts_markers(text: str, expected: int):
    r"""直接对分类函数断言，逐形态钉住 `^` 全算、`_` 看两侧。

    为什么要单独测函数：上面所有用例都是端到端的，判据放宽（比如把
    标识符豁免改成「只要两侧有字母就放过」）仍然能让它们全绿——`x_1` 那条
    会红，但 `U_0` 与 `R_1` 的差别就没人钉了。这里把边界一次列清。
    """
    import docx_validate

    assert len(docx_validate._bare_script_offsets(text)) == expected, text


def test_identifier_needs_two_characters_on_both_sides():
    """`_` 的豁免门槛是**两侧各 ≥2 个 ASCII 字母数字**，不是「两侧有东西」。

    门槛放在 2 而不是 1，是为了让 `x_1` / `U_0` / `R_1` 留在报告里——单字符
    一侧正是真实下标的样子。放低到 1 会把它们一起豁免，而它们是本检查
    最该抓的形态之一。
    """
    import docx_validate

    assert docx_validate._identifier_underscore("ab_cd", 2) is True
    assert docx_validate._identifier_underscore("a_bc", 1) is False
    assert docx_validate._identifier_underscore("ab_c", 2) is False
    assert docx_validate._identifier_underscore("U_R", 1) is False
    # CJK 不算 ASCII 标识符字符：中文夹下标是本检查**该报**的形态
    assert docx_validate._identifier_underscore("惯性积I_ξz", 5) is False


def test_scan_is_reachable_from_validate():
    """`validate()` 的源码里必须有这次扫描（防「写了函数没接上」）。

    所有用例都走 `validate()`，所以这条严格来说冗余；留着是因为实现刻意
    **不抽成独立函数**（就地扫，与相邻三条 OMML 扫描同形）。一旦有人把它
    抽走却忘了调用，`hits(rep) == []` 那些断言仍然全绿。
    """
    import inspect

    import docx_validate

    src = inspect.getsource(docx_validate.validate)
    assert "bare-script-marker" in src, "扫描没接进 validate()"
    assert "_bare_script_offsets" in src, "判据函数没被用到"
    assert "_inside_math" in src, "m:oMath 排除没被用到"


def test_helper_is_not_an_import_from_math_omml():
    """判据是本文件的本地实现，不 import `math_omml`。

    `math_omml` 顶层拉 `latex2mathml`、运行时还要 Office 的
    `MML2OMML.XSL`；体检脚本必须在一台转换依赖不全的机器上照常可用。
    """
    import docx_validate

    assert getattr(docx_validate, "math_omml", None) is None


# ===========================================================================
# 判据 7：已知边界（如实钉住，不假装它不存在）
# ===========================================================================
def test_known_boundary_single_underscore_between_words(tmp_path: Path):
    """**已知边界**：`A_B`（两侧各一个字符）→ 报。

    它和 `x_1` 在字符层面不可区分，所以判据**选择报**。代价是「两个单词用
    一个下划线连起来」这种写法也会进报告——但那种写法在中文技术文档里比
    真下标罕见得多，而且只是一条 warning。
    """
    src = build(tmp_path, "A_B.docx", body=para("A_B"))

    assert hits(validate_inproc(src))[0]["count"] == 1


def test_known_boundary_long_identifier_is_quiet(tmp_path: Path):
    """**已知边界**：超长标识符 `some_very_long_name_here` → 不报。

    判据只看两侧字符数，不看整体长度或词表——所以任何两侧 ≥2 的下划线都
    被豁免。这是刻意的：加词表会让判据依赖语言与领域，而误报方向必须是
    「少报」（这是一条 warning，不是 error）。
    """
    src = build(tmp_path, "long.docx", body=para("some_very_long_name_here"))

    rep = validate_inproc(src)
    assert hits(rep) == []


def test_known_boundary_caret_inside_url_is_quiet(tmp_path: Path):
    """**已知边界**：URL 里带 `^` → 不报（判在词上，不判在邻居上）。

    `http://example.com/a^b` 的脱字符属于路径，和 `a^b` 这种正文里的写法在
    字符层面不可区分——所以判据退到「整个词是不是 URL」。代价是「一个 URL 里
    的脱字符」这种极罕见情况会漏；收益是任何链接都不会因为判据而误报，而漏报
    方向本来就是 warning 该选的那一边。
    """
    src = build(tmp_path, "url_caret.docx",
                body=para("见 http://example.com/a^b 这个地址"))

    rep = validate_inproc(src)
    assert hits(rep) == [], rep["issues"]
    assert rep["ok"] is True
