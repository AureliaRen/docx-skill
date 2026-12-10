# -*- coding: utf-8 -*-
"""``docx_validate`` 的 CJK 字体跳变检查（``font-eastern-asia-mismatch``）。

判据的核心不是「这份文档用了不止一种字体」——标题雅黑 + 正文宋体正是
``fix_fonts`` 的分派方式，报它会是满地误报。问的是「**某个部件**画的
中文与正文不是同一种」：比较发生在 parts 之间，不在同一个 part 内部。

公式 run 两侧都跳过：``math_omml.apply_math_font`` 给每个 ``m:r`` 写
``eastAsia=Times New Roman``，公式多的文档里它们会压过散文，把正文的众数
拉到 TNR —— 实测本仓语料正是如此。归属按**祖先链**判，不按 ``id()``
（代理在两次访问间会重建；PLAN 3.1）。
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
sys.path.insert(0, str(SCRIPTS))

from lxml import etree  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"

docx = pytest.importorskip("docx", reason="需要 python-docx 造 fixture")

CODE = "font-eastern-asia-mismatch"


def q(tag: str) -> str:
    return f"{{{W}}}{tag}"


def run_validate(path: Path) -> tuple[int, dict]:
    env = dict(os.environ, LC_ALL="C", PYTHONIOENCODING="utf-8")
    proc = subprocess.run(
        [sys.executable, str(SCRIPTS / "docx_validate.py"), str(path)],
        capture_output=True, env=env, check=False,
    )
    return proc.returncode, json.loads(proc.stdout.decode("utf-8"))


def parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def rewrite(path: Path, mutate) -> None:
    blobs = parts(path)
    mutate(blobs)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, blob in blobs.items():
            zout.writestr(name, blob)


def set_body_face(path: Path, face: str) -> None:
    """把正文每个非公式 run 的 ``rFonts/@eastAsia`` 全设成 ``face``。"""
    def mutate(blobs: dict) -> None:
        root = etree.fromstring(blobs["word/document.xml"])
        for r in root.iter(q("r")):
            node = r.getparent()
            while node is not None and node.tag != f"{{{M}}}oMath":
                node = node.getparent()
            if node is not None:
                continue
            rpr = r.find(q("rPr"))
            if rpr is None:
                rpr = etree.Element(q("rPr"))
                r.insert(0, rpr)
            for old in rpr.findall(q("rFonts")):
                rpr.remove(old)
            rf = etree.Element(q("rFonts"))
            for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                rf.set(q(attr), face)
            rpr.insert(0, rf)
        blobs["word/document.xml"] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True)
    rewrite(path, mutate)


def add_header(path: Path, face: str) -> str:
    """加一个页眉，字体设成 ``face``；返回部件名。"""
    d = docx.Document(str(path))
    sec = d.sections[0]
    hdr = sec.header
    para = hdr.paragraphs[0] if hdr.paragraphs else hdr.add_paragraph()
    para.add_run("页眉 Header")
    d.save(str(path))

    blobs = parts(path)
    name = next(n for n in blobs if n.startswith("word/header"))
    root = etree.fromstring(blobs[name])
    for r in root.iter(q("r")):
        rpr = r.find(q("rPr"))
        if rpr is None:
            rpr = etree.Element(q("rPr"))
            r.insert(0, rpr)
        for old in rpr.findall(q("rFonts")):
            rpr.remove(old)
        rf = etree.Element(q("rFonts"))
        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
            rf.set(q(attr), face)
        rpr.insert(0, rf)
    blobs[name] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, blob in blobs.items():
            zout.writestr(n, blob)
    return name


def make_doc(path: Path) -> None:
    d = docx.Document()
    d.add_paragraph("正文第一段 body text")
    d.add_paragraph("正文第二段 more text")
    d.save(str(path))


def codes(rep: dict) -> list[str]:
    return [i["code"] for i in rep["issues"]]


def finding(rep: dict) -> dict | None:
    for issue in rep["issues"]:
        if issue["code"] == CODE:
            return issue
    return None


# ------------------------------------------------------------------ 正面用例
def test_header_in_another_face_is_reported(tmp_path: Path):
    """正文宋体 + 页眉楷体 → warning，且点名是哪个部件、各是什么字体。"""
    f = tmp_path / "mismatch.docx"
    make_doc(f)
    set_body_face(f, "宋体")
    part = add_header(f, "楷体")

    rc, rep = run_validate(f)
    assert rc == 0, "warning 不该改退出码"
    assert rep["ok"] is True, "warning 不该把 ok 翻成 False"
    issue = finding(rep)
    assert issue is not None, f"页眉楷体没被报出来：{rep['issues']}"
    assert issue["severity"] == "warning"
    assert part in issue["parts"]
    assert "楷体" in issue["detail"], "detail 没点名页眉用的字体"
    assert "宋体" in issue["detail"], "detail 没点名正文的字体"


def test_footer_mismatch_is_reported_too(tmp_path: Path):
    """页脚同页眉：证明四类辅助部件都覆盖，不是只盯 header。"""
    f = tmp_path / "footer.docx"
    make_doc(f)
    set_body_face(f, "宋体")
    d = docx.Document(str(f))
    para = d.sections[0].footer.paragraphs[0]
    para.add_run("页脚 Footer")
    d.save(str(f))

    blobs = parts(f)
    name = next(n for n in blobs if n.startswith("word/footer"))
    root = etree.fromstring(blobs[name])
    for r in root.iter(q("r")):
        rpr = r.find(q("rPr"))
        if rpr is None:
            rpr = etree.Element(q("rPr"))
            r.insert(0, rpr)
        for old in rpr.findall(q("rFonts")):
            rpr.remove(old)
        rf = etree.Element(q("rFonts"))
        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
            rf.set(q(attr), "仿宋")
        rpr.insert(0, rf)
    blobs[name] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, blob in blobs.items():
            zout.writestr(n, blob)

    rc, rep = run_validate(f)
    issue = finding(rep)
    assert issue is not None, f"页脚仿宋没被报：{rep['issues']}"
    assert name in issue["parts"]


# ------------------------------------------------------------------ 反面用例
def test_uniform_faces_produce_nothing(tmp_path: Path):
    """全文一个字体 → 一条都不出（不是 count: 0 的空壳）。"""
    f = tmp_path / "uniform.docx"
    make_doc(f)
    set_body_face(f, "宋体")
    add_header(f, "宋体")

    _rc, rep = run_validate(f)
    assert finding(rep) is None, f"全文宋体却报了：{rep['issues']}"
    assert CODE not in json.dumps(rep), "干净文档里不该出现这个 code 的字样"


def test_heading_over_body_is_not_a_mismatch(tmp_path: Path):
    """标题雅黑 + 正文宋体 = ``fix_fonts`` 的正常分派 → **不报**。

    这条是防误报的核心：把判据写成「字体值不止一个就报」会立刻在这里红。
    比较必须发生在 parts 之间，不是 part 内部。
    """
    f = tmp_path / "heading.docx"
    d = docx.Document()
    d.add_paragraph("正文 body")
    d.add_paragraph("正文 body 2")
    head = d.add_paragraph()
    head.add_run("标题 Heading").bold = True
    d.save(str(f))

    def mutate(blobs: dict) -> None:
        root = etree.fromstring(blobs["word/document.xml"])
        paragraphs = list(root.iter(q("p")))
        for index, para in enumerate(paragraphs):
            face = "微软雅黑" if index == len(paragraphs) - 1 else "宋体"
            for r in para.iter(q("r")):
                rpr = r.find(q("rPr"))
                if rpr is None:
                    rpr = etree.Element(q("rPr"))
                    r.insert(0, rpr)
                for old in rpr.findall(q("rFonts")):
                    rpr.remove(old)
                rf = etree.Element(q("rFonts"))
                for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                    rf.set(q(attr), face)
                rpr.insert(0, rf)
        blobs["word/document.xml"] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True)

    rewrite(f, mutate)

    _rc, rep = run_validate(f)
    assert finding(rep) is None, (
        f"标题雅黑 + 正文宋体是正常分派，不该报：{rep['issues']}")


def test_w_run_inside_a_formula_does_not_drag_the_body_mode(tmp_path: Path):
    """嵌在 ``m:oMath`` 里的 ``w:r`` 不计入正文基线。

    这段代码是**防御性**的：OMML 自己的 run 是 ``m:r``，遍历 ``w:r`` 本来就
    碰不到它们。真正会撞上的是 ``mc:AlternateContent`` 的降级分支——那里
    Word 会把公式的前身写成普通 ``w:r``。这类 run 的字体是公式字体，不是
    正文字体，混进众数会把基线拉到 ``Times New Roman``。

    （第一版这条测试只塞了 ``m:r``，变异「不排除 oMath」**打不红**——因为那
    时遍历到的根本不含公式内容，测试是假绿。改成塞 ``w:r`` 才真的钉住了这段
    防御。）
    """
    f = tmp_path / "alt.docx"
    d = docx.Document()
    d.add_paragraph("正文 body")
    d.add_paragraph("正文 body 2")
    d.save(str(f))

    def mutate(blobs: dict) -> None:
        root = etree.fromstring(blobs["word/document.xml"])
        paragraphs = list(root.iter(q("p")))
        # 正文两段都是宋体
        for para in paragraphs:
            for r in para.iter(q("r")):
                rpr = r.find(q("rPr"))
                if rpr is None:
                    rpr = etree.Element(q("rPr"))
                    r.insert(0, rpr)
                for old in rpr.findall(q("rFonts")):
                    rpr.remove(old)
                rf = etree.Element(q("rFonts"))
                for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                    rf.set(q(attr), "宋体")
                rpr.insert(0, rf)
        # 第二段里放一个带 w:r 的 m:oMath（AlternateContent 降级形状）
        om = etree.SubElement(paragraphs[-1], f"{{{M}}}oMath")
        for txt in ("a", "b", "c", "d", "e", "f"):
            wr = etree.SubElement(om, q("r"))
            rpr = etree.SubElement(wr, q("rPr"))
            rf = etree.SubElement(rpr, q("rFonts"))
            for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                rf.set(q(attr), "Times New Roman")
            etree.SubElement(wr, q("t")).text = txt
        blobs["word/document.xml"] = etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True)

    rewrite(f, mutate)
    add_header(f, "宋体")

    _rc, rep = run_validate(f)
    assert finding(rep) is None, (
        f"oMath 里的 w:r 把正文基线拉到 TNR 了：{rep['issues']}")


def test_empty_header_does_not_shift_the_baseline(tmp_path: Path):
    """空壳页眉（没有 run）既不报、也不影响基线。"""
    f = tmp_path / "empty_header.docx"
    make_doc(f)
    set_body_face(f, "宋体")
    d = docx.Document(str(f))
    d.sections[0].header.paragraphs[0].add_run("")
    d.save(str(f))

    _rc, rep = run_validate(f)
    assert finding(rep) is None, f"空页眉被当成跳变：{rep['issues']}"


def test_clean_body_earns_no_key_at_all(tmp_path: Path):
    """正文没有任何显式 ``eastAsia`` 时，连比较的基准都没有 → 不出键。"""
    f = tmp_path / "nobody.docx"
    make_doc(f)
    add_header(f, "楷体")

    _rc, rep = run_validate(f)
    assert finding(rep) is None, (
        f"正文无基线却报了：{rep['issues']}")
