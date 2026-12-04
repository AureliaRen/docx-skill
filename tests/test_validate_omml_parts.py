# -*- coding: utf-8 -*-
r"""``docx_validate`` 三条 OMML 扫描的**范围**：正文之外还有 header / footer / footnotes / endnotes。

## 本文件存在的理由

``docx_validate`` 的三条 OMML 体检项 —— ``omml_empty_slot``（定界组空槽）、
``omml_empty_omath``（整条公式空着）、``omml_latex_residue``（命令变成字面量
文字）—— 原先都只扫 ``word/document.xml``。但公式并不只住在正文里：论文页眉
带章节公式、期刊模板页脚带卷期公式、脚注里放公式都是日常场景。于是这份报告
对「页眉里那条坏公式」的答案是「没问题」—— 它压根没打开那个部件。

本文件钉的就是这条范围：**同一个坏公式，放在四个部件里都必须被抓到，而且报告
里必须带得出部件名。**

## 三条一起改，不许只改一条

只扩一条会造出「同族三种范围」：用户看到 ``omml_latex_residue`` 连页眉都查，
而 ``omml_empty_omath`` 不查，他会以为后者坏公式在页眉里是合法的。所以
``CASES`` 是 3 个 code × 4 个部件 = 12 条，任一条没扩到就红。

## 夹具全是手写 OMML，零门控

``docx_validate`` 用 stdlib ``zipfile`` + ``lxml`` 读包，**不跑 XSLT**，也不用
Office COM；夹具是 python-docx 造包 + zip 手术 + 手写 ``<m:oMath>``（这正是
「历史产物 / 别的工具留下」的形态，写入 API 反而造不出来）。所以整份文件
**不需要 ``needs_omml``**，没有 Office 的 CI 腿上也真跑。

## 语义不变

三条仍是 **warning**：``ok`` 与退出码一个字都不动（D-024 的 ``1`` 只留给
error），干净文档不长这三个键。这四条性质在下面各自有用例。

Run:  python -m pytest tests/test_validate_omml_parts.py -q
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
from _helpers import clean_issues  # noqa: E402

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

SLOT = "omml_empty_slot"
OMATH = "omml_empty_omath"
RESIDUE = "omml_latex_residue"
CODES = (SLOT, OMATH, RESIDUE)

# 每条体检项对应的**坏公式**，手写：修好的转换链造不出来的那种形状。
BAD = {
    # 定界组里第一格空着（开头一个一元符号就会让 XSL 把它读成分隔符)
    SLOT: ("<m:oMath><m:d><m:dPr/><m:e/>"
           "<m:e><m:r><m:t>x</m:t></m:r></m:e></m:d></m:oMath>"),
    # 整条公式零子元素（\rule / \hspace 被 XSL 丢掉之后的样子）
    OMATH: "<m:oMath/>",
    # 命令名变成字面量文字（latex2mathml 不认识的控制序列）
    RESIDUE: "<m:oMath><m:r><m:t>\\eqno</m:t></m:r></m:oMath>",
}

ROOT_TAG = {
    "word/header1.xml": "w:hdr",
    "word/header2.xml": "w:hdr",
    "word/footer1.xml": "w:ftr",
    "word/footnotes.xml": "w:footnotes",
    "word/endnotes.xml": "w:endnotes",
}

# (标签, 部件名)：正文 + 三个辅助部件。``endnotes`` 不在四份必测里，
# 单独一条用例覆盖（它和 footnotes 同一条代码路径，但名字不同）。
PLACEMENTS = [
    ("body", "word/document.xml"),
    ("header", "word/header1.xml"),
    ("footer", "word/footer1.xml"),
    ("footnote", "word/footnotes.xml"),
]


# ---- helpers -----------------------------------------------------------------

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


def part_xml(part: str, math: str) -> str:
    """把一个 ``<m:oMath>`` 包成该部件的合法根元素。

    ``m:`` 前缀必须在部件自己的根上声明：``document.xml`` 由 python-docx 声明
    好了，页眉/页脚/脚注这几份是手写的，必须自带 xmlns。
    """
    para = f"<w:p>{math}</w:p>"
    if part.endswith("footnotes.xml"):
        body = f'<w:footnote w:id="1">{para}</w:footnote>'
    elif part.endswith("endnotes.xml"):
        body = f'<w:endnote w:id="1">{para}</w:endnote>'
    else:
        body = para
    tag = ROOT_TAG[part]
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<{tag} xmlns:w="{W}" xmlns:m="{M}">{body}</{tag}>')


def build(tmp_path: Path, name: str, *, body_math: str = "",
          parts: dict | None = None) -> Path:
    """python-docx 造包 + zip 手术：正文注入 OMML，另按需塞辅助部件。

    写进包里的 ``header1.xml`` / ``footer1.xml`` 刻意**不挂 rels、不进
    [Content_Types].xml** —— 扫描按成员名选部件，不靠 document.xml 的引用，
    这正是「部件存在就要扫」的判据；也让夹具保持最小。
    """
    base = tmp_path / "_base.docx"
    d = Document()
    d.add_paragraph("body text")
    d.save(str(base))

    dst = tmp_path / name
    extra = dict(parts or {})
    with zipfile.ZipFile(base) as zin, \
            zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml" and body_math:
                data = data.replace(
                    b"</w:body>",
                    f"<w:p>{body_math}</w:p></w:body>".encode("utf-8"), 1)
            zout.writestr(item, data)
        for part, xml in extra.items():
            zout.writestr(part, xml.encode("utf-8"))
    base.unlink()
    return dst


def hits_of(rep: dict, code: str) -> list:
    return [i for i in rep["issues"] if i["code"] == code]


def put(tmp_path: Path, name: str, part: str, code: str) -> Path:
    """把 *code* 的坏公式放进 *part*（正文走另一条路径）。"""
    if part == "word/document.xml":
        return build(tmp_path, name, body_math=BAD[code])
    return build(tmp_path, name, parts={part: part_xml(part, BAD[code])})


# ===========================================================================
# 判据 1：3 个 code × 4 个部件，一个都不许漏
# ===========================================================================
CASES = [(code, label, part) for code in CODES for label, part in PLACEMENTS]


@pytest.mark.parametrize("code,label,part", CASES,
                         ids=[f"{c}-{lbl}" for c, lbl, _ in CASES])
def test_bad_formula_is_found_in_every_part(tmp_path, code, label, part):
    """同一个坏公式放进四个部件，都必须被对应体检项抓到，且带部件名。

    这条同时钉五件事：键出现、severity 是 warning、``count`` 是对的、
    ``parts`` 指出部件、``detail`` 里也印着部件名。只测「有没有这个键」
    会让一个不知道部件名、或把 warning 判成 error 的实现也过。
    """
    src = put(tmp_path, f"{code}-{label}.docx", part, code)

    rep = validate_inproc(src)
    hits = hits_of(rep, code)
    assert len(hits) == 1, rep["issues"]
    hit = hits[0]
    assert hit["severity"] == "warning", "能打开的文件不许判 error"
    assert hit["count"] == 1
    assert hit["parts"] == [part], hit
    assert part in hit["detail"], "定位信息不带部件名 = 拿到报告也不知道去哪修"
    assert rep["ok"] is True


# ===========================================================================
# 判据 2：对照组 —— 干净文档（含 header/footer）三条键都不出现
# ===========================================================================
def test_clean_header_and_footer_report_nothing(tmp_path):
    """有页眉页脚、里面没有公式 → 三条键不出现，``ok`` true，exit 0。

    钉的是 P29-B 立的规矩：**键常驻等于教人忽略它**。不是 ``count: 0``，
    是连这个字符串都不该出现。
    """
    src = build(tmp_path, "clean.docx", parts={
        "word/header1.xml": part_xml("word/header1.xml", ""),
        "word/footer1.xml": part_xml("word/footer1.xml", ""),
    })

    proc = run_validate(src)
    assert proc.returncode == 0, (proc.returncode, proc.stderr, proc.stdout)
    assert proc.stderr == ""
    rep = json.loads(proc.stdout)
    assert rep["ok"] is True, rep
    assert clean_issues(rep) == [], rep
    for code in CODES:
        assert code not in proc.stdout, f"干净文档不该出现 {code}"


def test_header_with_plain_text_math_free_is_clean(tmp_path):
    """页眉里有字（常见）、有 ``<w:t>`` 里的反斜杠路径，但不是公式 → 不误报。

    页眉里 ``C:\\Users\\me`` 这种正文文本是合法内容，扫描只认 ``m:`` 命名
    空间 —— 扩范围时最容易砸掉的就是这条边界。
    """
    hdr = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           f'<w:hdr xmlns:w="{W}" xmlns:m="{M}">'
           "<w:p><w:r><w:t>第 3 章 C:\\Users\\me</w:t></w:r></w:p>"
           "</w:hdr>")
    src = build(tmp_path, "plain-header.docx",
                parts={"word/header1.xml": hdr})

    rep = validate_inproc(src)
    assert [i for i in rep["issues"] if i["code"] in CODES] == [], rep
    assert rep["ok"] is True


# ===========================================================================
# 判据 3：缺部件 —— 最简文档不报错、不误报
# ===========================================================================
def test_document_without_any_auxiliary_part(tmp_path):
    """没有 header/footer/footnotes 的文档：不报错，也不长出任何 OMML 键。"""
    src = build(tmp_path, "bare.docx")

    proc = run_validate(src)
    assert proc.returncode == 0, (proc.returncode, proc.stderr, proc.stdout)
    rep = json.loads(proc.stdout)
    assert rep["ok"] is True, rep
    assert clean_issues(rep) == [], rep


# ===========================================================================
# 判据 4：多部件 —— count 累加，不是只报第一个
# ===========================================================================
def test_two_headers_accumulate_the_count(tmp_path):
    """``header1`` + ``header2`` 各一条坏公式 → 一条 issue、``count`` 2。

    钉两件事：按部件逐个扫（不是「找到第一个就收工」），以及仍然**一份文档
    一条 issue**（不是一部件一条）。
    """
    src = build(tmp_path, "two-headers.docx", parts={
        "word/header1.xml": part_xml("word/header1.xml", BAD[RESIDUE]),
        "word/header2.xml": part_xml("word/header2.xml", BAD[RESIDUE]),
    })

    rep = validate_inproc(src)
    hits = hits_of(rep, RESIDUE)
    assert len(hits) == 1, "一份文档一条 issue，不许按部件拆"
    hit = hits[0]
    assert hit["count"] == 2, "第二个页眉被吞了"
    assert hit["parts"] == ["word/header1.xml", "word/header2.xml"], hit
    assert "word/header1.xml (1)" in hit["detail"]
    assert "word/header2.xml (1)" in hit["detail"]
    assert rep["ok"] is True


def test_body_and_header_counts_add_up(tmp_path):
    """正文一条 + 页眉一条 → ``count`` 2，正文排在前面（阅读顺序）。"""
    src = build(tmp_path, "body-and-header.docx",
                body_math=BAD[SLOT],
                parts={"word/header1.xml":
                       part_xml("word/header1.xml", BAD[SLOT])})

    rep = validate_inproc(src)
    hits = hits_of(rep, SLOT)
    assert len(hits) == 1
    assert hits[0]["count"] == 2
    assert hits[0]["parts"] == ["word/document.xml", "word/header1.xml"]


def test_three_codes_stay_independent_across_parts(tmp_path):
    """三条各命中一个**不同**部件 → 三条都在，各自只认自己那个部件。

    这是「同族三种范围」的判据：谁只扩了一条，这张用例就会有一条找不到。
    """
    src = build(tmp_path, "three-parts.docx", parts={
        "word/header1.xml": part_xml("word/header1.xml", BAD[SLOT]),
        "word/footer1.xml": part_xml("word/footer1.xml", BAD[OMATH]),
        "word/footnotes.xml": part_xml("word/footnotes.xml", BAD[RESIDUE]),
    })

    rep = validate_inproc(src)
    found = {i["code"]: i for i in rep["issues"] if i["code"] in CODES}
    assert set(found) == set(CODES), rep["issues"]
    assert found[SLOT]["parts"] == ["word/header1.xml"]
    assert found[OMATH]["parts"] == ["word/footer1.xml"]
    assert found[RESIDUE]["parts"] == ["word/footnotes.xml"]
    assert all(i["count"] == 1 for i in found.values())


def test_endnotes_are_scanned_too(tmp_path):
    """尾注（``word/endnotes.xml``）同样在范围里 —— 与脚注同一条路径、不同名字。"""
    src = build(tmp_path, "endnote.docx", parts={
        "word/endnotes.xml":
            part_xml("word/endnotes.xml", BAD[RESIDUE]),
    })

    rep = validate_inproc(src)
    hits = hits_of(rep, RESIDUE)
    assert len(hits) == 1, rep["issues"]
    assert hits[0]["parts"] == ["word/endnotes.xml"]


# ===========================================================================
# 判据 5：退出码不变 —— warning 不升级成 error
# ===========================================================================
@pytest.mark.parametrize("label,part", PLACEMENTS,
                         ids=[lbl for lbl, _ in PLACEMENTS])
def test_cli_exit_code_stays_zero(tmp_path, label, part):
    """四个部件各跑一次 CLI：``ok:true`` + **exit 0** + stderr 空。

    退出码契约 D-024 只有 2/1/3 三档。在 ``validate()`` 里断言 ``ok is True``
    还不够 —— 真正被下游消费的是退出码；有人顺手把 warning 改成 error，
    这条会红而 in-process 的用例不一定红。
    """
    src = put(tmp_path, f"exit-{label}.docx", part, RESIDUE)

    proc = run_validate(src)
    assert proc.returncode == 0, (proc.returncode, proc.stderr, proc.stdout)
    assert proc.stderr == "", "warning 不该往 stderr 写东西"
    rep = json.loads(proc.stdout)
    assert rep["ok"] is True
    assert [i["code"] for i in clean_issues(rep)] == [RESIDUE]


# ===========================================================================
# 判据 6：坏的辅助部件 —— 一条 warning，不吞报告、不抛栈
# ===========================================================================
def test_unreadable_auxiliary_part_warns_instead_of_raising(tmp_path):
    """``header1.xml`` 不是良构 XML → ``omml-part-unreadable`` warning。

    这是本文件既有的「包读得动、某个部件读不动」口径（同
    ``footer-part-unreadable``）：收成一条 warning，报告照样出，JSON 不被栈帧
    顶掉，而且**不**把能打开的文档判死。
    """
    src = build(tmp_path, "broken-header.docx", parts={
        "word/header1.xml":
            "<?xml version='1.0'?><w:hdr xmlns:w='" + W + "'><unclosed>",
    })

    proc = run_validate(src)
    assert proc.stderr == "", proc.stderr
    assert proc.returncode == 0, (proc.returncode, proc.stdout)
    rep = json.loads(proc.stdout)
    hits = [i for i in rep["issues"] if i["code"] == "omml-part-unreadable"]
    assert len(hits) == 1, rep["issues"]
    assert hits[0]["severity"] == "warning"
    assert "word/header1.xml" in hits[0]["detail"]
    assert rep["ok"] is True


# ===========================================================================
# 判据 7：部件按**真名**选，不硬编码 header1.xml
# ===========================================================================
def test_part_selection_is_by_name_and_covers_named_family():
    """``_OMML_PARTS``：命中正文 + 任意编号的 header/footer + 脚注尾注，

    且**不**碰 ``styles.xml`` / ``numbering.xml`` / ``theme1.xml`` / 别的 rels。
    钉这条是因为写死 ``header1.xml`` 也能过前面所有用例（夹具恰好用它），
    但真实文档里 ``header2.xml`` 一样存在。
    """
    import docx_validate

    for name in ("word/document.xml", "word/header1.xml", "word/header12.xml",
                 "word/footer1.xml", "word/footer9.xml",
                 "word/footnotes.xml", "word/endnotes.xml"):
        assert docx_validate._OMML_PARTS.match(name), name
    for name in ("word/styles.xml", "word/numbering.xml",
                 "word/settings.xml", "word/comments.xml",
                 "word/theme/theme1.xml",
                 "word/_rels/header1.xml.rels"):
        assert not docx_validate._OMML_PARTS.match(name), name


def test_gate_free_by_design():
    """本文件一条 ``needs_omml`` 都不用 —— 钉住「体检不跑 XSLT」这条设计。

    ``docx_validate`` 用 stdlib ``zipfile`` + ``lxml`` 读包，夹具是手写 OMML，
    整条链不碰 ``MML2OMML.XSL``。哪天有人给这里挂了门控，无 Office 的 CI 腿
    就会白白 skip 掉一整层范围判据 —— 这条把那个改动钉成红的。
    """
    src = Path(__file__).read_text(encoding="utf-8")
    # 拼着写：这条断言自己的源码里就带着这些字样，整串写会匹配到自己
    needles = ("@" + "needs_omml", "marks=" + "needs_omml",
               "from _omml " + "import")
    for needle in needles:
        assert needle not in src, f"这份文件不该出现 {needle}"

