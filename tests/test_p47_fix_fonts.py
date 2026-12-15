# -*- coding: utf-8 -*-
"""P47 regression: fix_fonts must reach runs inside inline wrappers.

Defect (P47 audit, validate #4): the run layer used plain p.findall(w:r),
so only direct-child runs were changed and counted. Runs inside
w:hyperlink / w:ins / w:sdt / w:smartTag / w:fldSimple stayed Arial/楷体
while the CLI exited 0 and reported only the direct runs.

Contract pinned here:
  * a w:r belongs to its nearest w:p, whatever inline wrapper sits between;
  * each run is processed exactly once -- runs inside nested paragraphs
    (w:txbxContent/w:p) belong to the inner paragraph, not the outer one;
  * body/head/manual counts are accumulated across parts as before;
  * formula m:r keeps its own rule (ascii/hAnsi/cs -> TNR, existing
    eastAsia preserved, missing eastAsia filled with TNR) and never
    enters the body-run counters;
  * a plain direct-run document keeps the exact old output line.
"""
from __future__ import annotations

import os
import re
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
V = "urn:schemas-microsoft-com:vml"
TNR = "Times New Roman"
SONG = "宋体"
YAHEI = "微软雅黑"
DIRTY = ("Arial", "Arial", "Arial", "楷体")
GOOD_BODY = (TNR, TNR, TNR, SONG)

docx = pytest.importorskip("docx", reason="需要 python-docx 造 fixture")


def q(tag: str) -> str:
    return "{" + W + "}" + tag


# ---------------------------------------------------------------- helpers
DIRTY_FONTS = (
    '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" '
    'w:eastAsia="楷体"/>'
)
DOC_NS = (
    'xmlns:w="' + W + '" xmlns:m="' + M + '" xmlns:v="' + V + '"'
)


def run(text: str, *, sz=None, extra_rpr: str = "",
        with_rpr: bool = True) -> str:
    """A text run whose explicit font is the dirty probe Arial/楷体."""
    props = ""
    if with_rpr:
        size = '<w:sz w:val="%s"/>' % sz if sz is not None else ""
        props = "<w:rPr>" + DIRTY_FONTS + size + extra_rpr + "</w:rPr>"
    return "<w:r>" + props + '<w:t xml:space="preserve">' + text + "</w:t></w:r>"


def hyperlink(inner: str, anchor: str = "intro") -> str:
    return ('<w:hyperlink w:anchor="%s" w:history="1">%s</w:hyperlink>'
            % (anchor, inner))


def ins(inner: str) -> str:
    return ('<w:ins w:id="7" w:author="A" '
            'w:date="2026-12-15T00:00:00Z">%s</w:ins>' % inner)


def sdt(inner: str) -> str:
    return ('<w:sdt><w:sdtPr><w:id w:val="101"/></w:sdtPr>'
            '<w:sdtContent>%s</w:sdtContent></w:sdt>' % inner)


def smarttag(inner: str) -> str:
    return ('<w:smartTag w:uri="urn:p47:test" w:element="probe">%s'
            '</w:smartTag>' % inner)


def fldsimple(inner: str) -> str:
    return '<w:fldSimple w:instr=" PAGE ">%s</w:fldSimple>' % inner


def paras(*inner: str) -> str:
    return "".join("<w:p>" + x + "</w:p>" for x in inner)


def blobs_of(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def write_blobs(path: Path, blobs: dict[str, bytes]) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, blob in blobs.items():
            zout.writestr(name, blob)


def replace_document_xml(path: Path, body_xml: str) -> None:
    blobs = blobs_of(path)
    xml = ('<w:document ' + DOC_NS + '><w:body>' + body_xml +
           '<w:sectPr/></w:body></w:document>')
    root = etree.fromstring(xml.encode("utf-8"))
    blobs["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)
    write_blobs(path, blobs)


def make_docx(path: Path, body_xml: str):
    """python-docx supplies a valid package skeleton; body XML is ours."""
    d = docx.Document()
    d.add_paragraph("seed")
    d.save(str(path))
    replace_document_xml(path, body_xml)
    return path


def run_fix_fonts(path: Path, *extra) -> subprocess.CompletedProcess:
    env = dict(os.environ, LC_ALL="C", PYTHONIOENCODING="utf-8",
               PYTHONUTF8="1")
    return subprocess.run(
        [sys.executable, str(SCRIPTS / "fix_fonts.py"), str(path),
         *map(str, extra)],
        capture_output=True, env=env, check=False)


COUNT_RE = re.compile(
    "正文 (\\d+)  标题 (\\d+)  手动大标题 (\\d+)  "
    "公式 (\\d+) 处（(\\d+) 个 run）")


def run_counts(proc: subprocess.CompletedProcess) -> tuple[int, ...]:
    out = proc.stdout.decode("utf-8", "replace")
    m = COUNT_RE.search(out)
    assert m, f"count line not found in stdout: {out!r}"
    return tuple(int(g) for g in m.groups())


def ok(proc: subprocess.CompletedProcess) -> str:
    assert proc.returncode == 0, (
        f"exit {proc.returncode}: " + proc.stderr.decode("utf-8", "replace"))
    assert proc.stderr == b"", (
        "unexpected stderr: " + proc.stderr.decode("utf-8", "replace"))
    return proc.stdout.decode("utf-8", "replace")


def doc_root(path: Path):
    return etree.fromstring(blobs_of(path)["word/document.xml"])


def run_text(r) -> str:
    return "".join(t.text or "" for t in r.findall(q("t")))


def run_fonts(r):
    rpr = r.find(q("rPr"))
    assert rpr is not None, f"run {run_text(r)!r} has no rPr"
    rf = rpr.find(q("rFonts"))
    assert rf is not None, f"run {run_text(r)!r} has no rFonts"
    return tuple(rf.get(q(k)) for k in ("ascii", "hAnsi", "cs", "eastAsia"))


def find_run(path: Path, text: str):
    hits = [r for r in doc_root(path).iter(q("r")) if run_text(r) == text]
    assert len(hits) == 1, (
        f"expected exactly one w:r with text {text!r}, got {len(hits)}")
    return hits[0]


def assert_body_fonts(path: Path, texts) -> None:
    for text in texts:
        got = run_fonts(find_run(path, text))
        assert got == GOOD_BODY, f"run {text!r}: fonts {got} != {GOOD_BODY}"


def assert_rpr_shape(path: Path) -> None:
    """rFonts unique and first in every rPr that carries one."""
    for rpr in doc_root(path).iter(q("rPr")):
        rfs = rpr.findall(q("rFonts"))
        assert len(rfs) <= 1, "duplicate rFonts"
        if rfs:
            assert rpr.index(rfs[0]) == 0, "rFonts is not the first rPr child"


# ---------------------------------------------------------------- wrappers
def test_hyperlink_run_fonts_and_count(tmp_path: Path):
    f = tmp_path / "hyperlink.docx"
    make_docx(f, paras(
        run("普通") + hyperlink(run(
            "链接", extra_rpr='<w:color w:val="0563C1"/><w:u w:val="single"/>')),
    ))
    assert run_fonts(find_run(f, "链接")) == DIRTY, "fixture not dirty"

    proc = run_fix_fonts(f)
    ok(proc)

    assert run_counts(proc) == (2, 0, 0, 0, 0)
    assert_body_fonts(f, ("普通", "链接"))
    assert_rpr_shape(f)
    links = list(doc_root(f).iter(q("hyperlink")))
    assert len(links) == 1 and run_text(links[0].find(q("r"))) == "链接"
    rpr = links[0].find(q("r")).find(q("rPr"))
    color = rpr.find(q("color"))
    assert color is not None and color.get(q("val")) == "0563C1", (
        "hyperlink character formatting was dropped")
    assert rpr.find(q("u")) is not None
    docx.Document(str(f))


def test_ins_wrapped_run_fonts_and_count(tmp_path: Path):
    f = tmp_path / "ins.docx"
    make_docx(f, paras(run("普通") + ins(run("修订插入"))))
    assert run_fonts(find_run(f, "修订插入")) == DIRTY, "fixture not dirty"

    proc = run_fix_fonts(f)
    ok(proc)

    assert run_counts(proc) == (2, 0, 0, 0, 0)
    assert_body_fonts(f, ("普通", "修订插入"))
    assert_rpr_shape(f)
    inserted = list(doc_root(f).iter(q("ins")))
    assert len(inserted) == 1
    assert inserted[0].get(q("author")) == "A"
    assert run_text(inserted[0].find(q("r"))) == "修订插入"
    docx.Document(str(f))


def test_sdt_wrapped_run_fonts_and_count(tmp_path: Path):
    f = tmp_path / "sdt.docx"
    make_docx(f, paras(run("普通") + sdt(run("控件文字"))))
    assert run_fonts(find_run(f, "控件文字")) == DIRTY, "fixture not dirty"

    proc = run_fix_fonts(f)
    ok(proc)

    assert run_counts(proc) == (2, 0, 0, 0, 0)
    assert_body_fonts(f, ("普通", "控件文字"))
    assert_rpr_shape(f)
    controls = list(doc_root(f).iter(q("sdt")))
    assert len(controls) == 1
    assert run_text(next(controls[0].iter(q("r")))) == "控件文字"
    docx.Document(str(f))


def test_other_inline_wrappers_and_nested_composition(tmp_path: Path):
    """smartTag / fldSimple, and a wrapper inside another wrapper."""
    f = tmp_path / "others.docx"
    make_docx(f, paras(
        run("普通") + smarttag(run("智能标记")) + fldsimple(run("1")) +
        ins(smarttag(run("层叠包装"))),
    ))
    for text in ("智能标记", "1", "层叠包装"):
        assert run_fonts(find_run(f, text)) == DIRTY, "fixture not dirty"

    proc = run_fix_fonts(f)
    ok(proc)

    assert run_counts(proc) == (4, 0, 0, 0, 0)
    assert_body_fonts(f, ("普通", "智能标记", "1", "层叠包装"))
    assert_rpr_shape(f)
    docx.Document(str(f))


def test_incident_mixed_wrappers_same_paragraph(tmp_path: Path):
    """The audited incident: plain + hyperlink + ins + sdt in one paragraph."""
    f = tmp_path / "mixed.docx"
    make_docx(f, paras(
        run("普通") + hyperlink(run("链接")) + ins(run("修订插入")) +
        sdt(run("控件")),
    ))
    proc = run_fix_fonts(f)
    ok(proc)

    assert run_counts(proc) == (4, 0, 0, 0, 0)
    assert_body_fonts(f, ("普通", "链接", "修订插入", "控件"))
    assert_rpr_shape(f)


def test_wrapper_run_without_rpr_gets_one_at_index_zero(tmp_path: Path):
    f = tmp_path / "norpr.docx"
    make_docx(f, paras(hyperlink(run("裸链接", with_rpr=False))))
    assert find_run(f, "裸链接").find(q("rPr")) is None, "fixture not dirty"

    proc = run_fix_fonts(f)
    ok(proc)

    assert run_counts(proc) == (1, 0, 0, 0, 0)
    r = find_run(f, "裸链接")
    rpr = r.find(q("rPr"))
    assert rpr is not None and r.index(rpr) == 0
    assert run_fonts(r) == GOOD_BODY


# ---------------------------------------------------------------- dispatch
def test_wrapper_runs_follow_paragraph_heading_and_manual_dispatch(
        tmp_path: Path):
    f = tmp_path / "dispatch.docx"
    make_docx(f, paras(
        '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>' +
        hyperlink(run("标题链接", sz=24)),
        ins(run("手动大标题", sz=32)),
        sdt(run("正文控件", sz=20)),
    ))

    proc = run_fix_fonts(f)
    ok(proc)

    assert run_counts(proc) == (1, 1, 1, 0, 0)
    assert run_fonts(find_run(f, "标题链接")) == (TNR, TNR, TNR, YAHEI)
    assert run_fonts(find_run(f, "手动大标题")) == (TNR, TNR, TNR, YAHEI)
    assert run_fonts(find_run(f, "正文控件")) == (TNR, TNR, TNR, SONG)
    assert_rpr_shape(f)


# ---------------------------------------------------------------- text box
TEXTBOX_HOST = (
    "<w:r><w:rPr>" + DIRTY_FONTS + "</w:rPr>"
    '<w:pict><v:shape id="tb1" style="width:100pt;height:40pt">'
    "<v:textbox><w:txbxContent>"
    "<w:p>" + run("框内正文") + hyperlink(run("框内链接"), "inner") + "</w:p>"
    "</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
)


def test_nested_textbox_runs_not_double_counted(tmp_path: Path):
    f = tmp_path / "textbox.docx"
    make_docx(f, paras(run("外层正文") + TEXTBOX_HOST))

    before = list(doc_root(f).iter(q("r")))
    assert [run_text(r) for r in before] == ["外层正文", "", "框内正文", "框内链接"]
    assert all(run_fonts(r) == DIRTY for r in before), "fixture not dirty"

    proc = run_fix_fonts(f)
    ok(proc)

    # outer p owns the visible run + the drawing host run (2);
    # inner text-box p owns its own run + wrapped hyperlink run (2) -> 4 total.
    # Naive p.iter(w:r) without the nested-p guard would report 6.
    assert run_counts(proc) == (4, 0, 0, 0, 0), (
        "nested text-box runs were double-counted or skipped")
    assert_body_fonts(f, ("外层正文", "框内正文", "框内链接"))
    host = find_run(f, "")
    assert run_fonts(host) == GOOD_BODY
    assert host.find(q("pict")) is not None, "drawing host content lost"
    after = list(doc_root(f).iter(q("r")))
    assert [run_text(r) for r in after] == [
        "外层正文", "", "框内正文", "框内链接"]
    assert_rpr_shape(f)
    docx.Document(str(f))


# ---------------------------------------------------------------- formula
MATH_PROBE = (
    "<m:oMath>"
    '<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" '
    'w:cs="Cambria Math" w:eastAsia="楷体"/></w:rPr><m:t>x</m:t></m:r>'
    '<m:r><m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:rFonts '
    'w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Cambria Math"/>'
    "</w:rPr><m:t>y</m:t></m:r>"
    "</m:oMath>"
)


def test_math_runs_keep_independent_rule_next_to_wrapped_runs(tmp_path: Path):
    f = tmp_path / "math.docx"
    make_docx(f, paras(run("正文") + hyperlink(run("链接")) + MATH_PROBE))

    proc = run_fix_fonts(f)
    ok(proc)

    # Only w:r enter the run counters; formula counts come from m:oMath/m:r.
    assert run_counts(proc) == (2, 0, 0, 1, 2)
    assert_body_fonts(f, ("正文", "链接"))

    root = doc_root(f)
    w_runs = list(root.iter(q("r")))
    assert len(w_runs) == 2, (
        "formula m:r leaked into the w:r run layer: %r" %
        [run_text(r) for r in w_runs])
    oms = list(root.iter("{" + M + "}oMath"))
    assert len(oms) == 1
    mrs = list(oms[0].iter("{" + M + "}r"))
    assert len(mrs) == 2
    for i, mr in enumerate(mrs):
        props = list(mr.iter(q("rPr")))
        assert props, f"m:r #{i} lost its w:rPr"
        for rpr in props:
            rf = rpr.find(q("rFonts"))
            assert rf is not None, f"m:r #{i} rPr has no rFonts"
            assert rpr.index(rf) == 0, f"m:r #{i} rFonts not first"
            assert rf.get(q("ascii")) == TNR
            assert rf.get(q("hAnsi")) == TNR
            assert rf.get(q("cs")) == TNR
        tags = [c.tag for c in mr]
        assert tags.index(q("rPr")) < tags.index("{" + M + "}t"), (
            f"m:r #{i} w:rPr moved after m:t")
        if "{" + M + "}rPr" in tags:
            assert tags.index("{" + M + "}rPr") < tags.index(q("rPr"))

    first_rf = mrs[0].find(q("rPr")).find(q("rFonts"))
    assert first_rf.get(q("eastAsia")) == "楷体", (
        "formula rule must preserve existing eastAsia, got %r" %
        first_rf.get(q("eastAsia")))
    second_rf = mrs[1].find(q("rPr")).find(q("rFonts"))
    assert second_rf.get(q("eastAsia")) == TNR, (
        "formula rule must fill a missing eastAsia with TNR, got %r" %
        second_rf.get(q("eastAsia")))
    docx.Document(str(f))


# ---------------------------------------------------------------- parts
def test_header_wrapper_runs_fixed_and_counted_across_parts(tmp_path: Path):
    f = tmp_path / "hdr.docx"
    d = docx.Document()
    d.add_paragraph("seed")
    d.sections[0].header.paragraphs[0].add_run("h")
    d.save(str(f))
    replace_document_xml(f, paras(run("正文一") + hyperlink(run("正文链接"))))

    blobs = blobs_of(f)
    headers = sorted(n for n in blobs if n.startswith("word/header"))
    assert len(headers) == 1, f"expected one header part: {headers}"
    hname = headers[0]
    hdr = etree.fromstring(
        ('<w:hdr ' + DOC_NS + "><w:p>" + run("页眉普通") +
         hyperlink(run("页眉链接")) + ins(run("页眉修订")) +
         "</w:p></w:hdr>").encode("utf-8"))
    blobs[hname] = etree.tostring(
        hdr, xml_declaration=True, encoding="UTF-8", standalone=True)
    write_blobs(f, blobs)
    assert run_fonts(find_run(f, "正文链接")) == DIRTY, "fixture not dirty"

    proc = run_fix_fonts(f)
    out = ok(proc)

    assert run_counts(proc) == (5, 0, 0, 0, 0)
    assert "页眉页脚 1 处" in out and Path(hname).stem in out, out
    assert_body_fonts(f, ("正文一", "正文链接"))
    hroot = etree.fromstring(blobs_of(f)[hname])
    for text in ("页眉普通", "页眉链接", "页眉修订"):
        hits = [r for r in hroot.iter(q("r")) if run_text(r) == text]
        assert len(hits) == 1, f"header run {text!r} missing"
        got = run_fonts(hits[0])
        assert got == GOOD_BODY, f"header run {text!r}: {got} != {GOOD_BODY}"
        rpr = hits[0].find(q("rPr"))
        assert rpr.index(rpr.find(q("rFonts"))) == 0
    docx.Document(str(f))


# ---------------------------------------------------------------- plain
def test_plain_direct_run_document_output_line_unchanged(tmp_path: Path):
    """No wrappers: stdout must stay the exact pre-fix count line."""
    f = tmp_path / "plain.docx"
    d = docx.Document()
    d.add_paragraph("第一段 one")
    p = d.add_paragraph()
    p.add_run("第二段 ")
    p.add_run("two runs")
    d.save(str(f))

    proc = run_fix_fonts(f)
    out = ok(proc)

    expected = ("  正文 3  标题 0  手动大标题 0  公式 0 处（0 个 run）"
                "   [plain.docx]")
    assert out.rstrip("\r\n") == expected, out
    root = doc_root(f)
    runs = list(root.iter(q("r")))
    assert len(runs) == 3
    for r in runs:
        assert run_fonts(r) == GOOD_BODY
    assert "页眉页脚" not in out and "跳过" not in out
