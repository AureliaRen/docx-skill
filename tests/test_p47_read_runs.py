#!/usr/bin/env python3
# MIT License. Part of the Hermes docx skill.
"""P47 regression: `docx_read --runs` lists every visible text run.

The old inventory walked ``para.runs`` (python-docx's direct ``w:r``
children only) while the paragraph ``text`` also contained hyperlink text.
A bold body run followed by an Arial/blue hyperlink therefore came out as one
plain-looking run and ``mixed_format: false`` -- a trap for anyone about to
overwrite the cell with a flat string.

These tests build real .docx packages whose ``word/document.xml`` carries
raw WordprocessingML wrappers (hyperlinks, field codes, tracked revisions,
inline content controls, text boxes) and assert through the CLI that:

* every visible run is reported in XML order with its own formatting;
* paragraph ``text`` equals the concatenation of the reported run texts;
* ``mixed_format`` is computed from that same complete list;
* ``w:instrText``, tracked deletions and nested text boxes do not leak in;
* ``--text`` / ``--blocks`` keep their existing view of hyperlink text.
"""
from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "scripts"
READ = SCRIPTS / "docx_read.py"

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
V = "urn:schemas-microsoft-com:vml"

NSDECL = (
    'xmlns:w="%s" xmlns:r="%s" xmlns:wp="%s" xmlns:a="%s" '
    'xmlns:wps="%s" xmlns:mc="%s" xmlns:v="%s"' % (W, R, WP, A, WPS, MC, V)
)

RUN_KEYS = ("text", "vert_align", "bold", "italic", "size_pt", "font",
            "highlight", "color", "is_field", "is_drawing")

RPR_BOLD = "<w:rPr><w:b/></w:rPr>"
RPR_ITALIC = "<w:rPr><w:i/></w:rPr>"
RPR_KAI = '<w:rPr><w:rFonts w:ascii="KaiTi"/></w:rPr>'
RPR_LINK = ('<w:rPr><w:rFonts w:ascii="Arial"/>'
            '<w:color w:val="0563C1"/></w:rPr>')
RPR_SUB = '<w:rPr><w:vertAlign w:val="subscript"/></w:rPr>'
RPR_SUP = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'


def _r(text: str, rpr: str = "") -> str:
    """One raw run; xml:space keeps leading/trailing spaces intact."""
    return ('<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>'
            % (rpr, text))


def _drawing_run(content_xml: str, shape_id: int) -> str:
    """A run holding a DrawingML floating text box whose body is *content_xml*."""
    return (
        '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" '
        'simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" '
        'layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="line"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        '<wp:extent cx="2000000" cy="700000"/>'
        '<wp:wrapNone/><wp:docPr id="%d" name="Box%d"/>'
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<wps:wsp><wps:cNvSpPr txBox="1"/>'
        '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="700000"/></a:xfrm></wps:spPr>'
        '<wps:txbx><w:txbxContent>%s</w:txbxContent></wps:txbx>'
        '<wps:bodyPr rot="0" vert="horz" wrap="none"/>'
        '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
        % (shape_id, shape_id, content_xml)
    )


def _append_raw(paragraph, xml: str) -> None:
    """Append raw inline XML children to *paragraph* (real lxml nodes)."""
    wrap = parse_xml(("<w:wrap %s>%s</w:wrap>" % (NSDECL, xml)).encode("utf-8"))
    for child in list(wrap):
        paragraph._p.append(child)


def _write_doc(path: Path, inner_xml: str) -> Path:
    """A one-paragraph document holding raw inline children *inner_xml*."""
    doc = Document()
    _append_raw(doc.add_paragraph(), inner_xml)
    doc.save(str(path))
    return path


def _json(path: Path, mode: str) -> dict:
    cp = subprocess.run(
        [sys.executable, "-X", "utf8", str(READ), str(path), mode],
        capture_output=True, text=True, encoding="utf-8", errors="replace")
    assert cp.returncode == 0, cp.stderr
    return json.loads(cp.stdout)


def _para(path: Path) -> dict:
    paras = _json(path, "--runs")["paragraphs"]
    assert len(paras) == 1
    return paras[0]


def _reconciles(para: dict) -> None:
    """The core invariant: paragraph text == concatenation of run texts."""
    assert para["text"] == "".join(r["text"] for r in para["runs"])


# ---------------------------------------------------------------------------
# 1. Regression points from the audit: pure link, bold body + link, sub/sup
# ---------------------------------------------------------------------------
def test_pure_hyperlink_paragraph_reports_its_visible_run(tmp_path):
    src = _write_doc(
        tmp_path / "pure_link.docx",
        '<w:hyperlink w:anchor="intro">%s</w:hyperlink>'
        % _r("链接文字", RPR_LINK))
    para = _para(src)
    assert para["text"] == "链接文字"
    assert [r["text"] for r in para["runs"]] == ["链接文字"]
    run = para["runs"][0]
    assert run["font"] == "Arial"
    assert run["color"] == "0563C1"
    assert run["bold"] is None and run["italic"] is None
    assert para["mixed_format"] is False, "one visible run is not mixed"
    for key in RUN_KEYS:
        assert key in run, "existing run key disappeared: %s" % key
    _reconciles(para)
    # --text and --blocks already saw hyperlink text; that must stay true.
    assert _json(src, "--text")["body"][0] == "链接文字"
    assert _json(src, "--blocks")["blocks"][0]["text"] == "链接文字"


def test_bold_body_plus_hyperlink_is_two_runs_and_mixed(tmp_path):
    src = _write_doc(
        tmp_path / "bold_link.docx",
        '%s<w:hyperlink w:anchor="x">%s</w:hyperlink>'
        % (_r("粗体正文 ", RPR_BOLD), _r("链接文字", RPR_LINK)))
    para = _para(src)
    assert para["text"] == "粗体正文 链接文字"
    assert [r["text"] for r in para["runs"]] == ["粗体正文 ", "链接文字"]
    body, link = para["runs"]
    assert body["bold"] is True and body["font"] is None and body["color"] is None
    assert link["bold"] is None and link["italic"] is None
    assert link["font"] == "Arial"
    assert link["color"] == "0563C1"
    assert link["is_field"] is False and link["is_drawing"] is False
    assert para["mixed_format"] is True
    _reconciles(para)
    # --text / --blocks still carry the complete sentence, unchanged.
    assert _json(src, "--text")["body"] == ["粗体正文 链接文字"]
    blocks = _json(src, "--blocks")["blocks"]
    assert blocks[0]["type"] == "paragraph"
    assert blocks[0]["text"] == "粗体正文 链接文字"


def test_uniform_plain_run_and_hyperlink_are_not_flagged_mixed(tmp_path):
    src = _write_doc(
        tmp_path / "uniform_link.docx",
        '%s<w:hyperlink w:anchor="a">%s</w:hyperlink>'
        % (_r("普通 "), _r("链接")))
    para = _para(src)
    assert [r["text"] for r in para["runs"]] == ["普通 ", "链接"]
    assert para["mixed_format"] is False, (
        "two runs whose formatting agrees are not mixed; presence of a link alone"
        " must not trip the flag")
    _reconciles(para)


def test_hyperlink_runs_report_subscript_and_superscript(tmp_path):
    src = _write_doc(
        tmp_path / "link_scripts.docx",
        '<w:hyperlink w:anchor="formula">%s%s%s</w:hyperlink>'
        % (_r("x", RPR_SUB), _r("2", RPR_SUP), _r("尾")))
    para = _para(src)
    assert [r["text"] for r in para["runs"]] == ["x", "2", "尾"]
    assert [r["vert_align"] for r in para["runs"]] == [
        "subscript", "superscript", None]
    assert para["mixed_format"] is True
    assert para["text"] == "x2尾"
    _reconciles(para)


# ---------------------------------------------------------------------------
# 2. The same complete inventory inside tables and text boxes
# ---------------------------------------------------------------------------
def test_hyperlink_inside_table_cell_is_reported_with_cell_path(tmp_path):
    doc = Document()
    table = doc.add_table(rows=1, cols=2)
    _append_raw(
        table.cell(0, 0).paragraphs[0],
        _r("格内粗体 ", RPR_BOLD)
        + '<w:hyperlink w:anchor="cell">%s</w:hyperlink>' % _r("格内链接", RPR_LINK))
    table.cell(0, 1).paragraphs[0].add_run("右列")
    src = tmp_path / "table_link.docx"
    doc.save(str(src))

    records = _json(src, "--runs")["paragraphs"]
    rows = [p for p in records if p["path"] == "table[0].r0.c0"]
    assert len(rows) == 1
    row = rows[0]
    assert row["text"] == "格内粗体 格内链接"
    assert [r["text"] for r in row["runs"]] == ["格内粗体 ", "格内链接"]
    assert row["runs"][0]["bold"] is True
    assert row["runs"][1]["font"] == "Arial"
    assert row["runs"][1]["color"] == "0563C1"
    assert row["mixed_format"] is True
    assert row["table_path"] == [[0, 0, 0]]
    _reconciles(row)
    # --text's table view still has the hyperlink text as before.
    assert _json(src, "--text")["tables"][0][0][0] == "格内粗体 格内链接"


def test_hyperlink_inside_textbox_is_reported_and_nested_box_does_not_leak(tmp_path):
    inner = "<w:p>%s</w:p>" % _r("内层")
    outer = (
        "<w:p>%s"
        '<w:hyperlink w:anchor="box">%s</w:hyperlink>%s</w:p>'
        % (_r("框内粗体 ", RPR_BOLD), _r("框内链接", RPR_LINK),
           _drawing_run(inner, 2)))
    src = _write_doc(
        tmp_path / "box_link.docx",
        _r("宿主正文 ", RPR_BOLD) + _drawing_run(outer, 1))

    records = _json(src, "--runs")["paragraphs"]
    host = records[0]
    assert host["textbox"] is None
    assert host["text"] == "宿主正文 "
    assert [r["text"] for r in host["runs"] if r["text"]] == ["宿主正文 "]
    assert host["mixed_format"] is False
    _reconciles(host)

    boxes = [p for p in records if p["textbox"] is not None]
    assert [b["textbox"] for b in boxes] == [0, 1]
    outer_rec, inner_rec = boxes
    assert outer_rec["path"] == "body textbox[0]"
    assert outer_rec["text"] == "框内粗体 框内链接"
    assert [r["text"] for r in outer_rec["runs"] if r["text"]] == [
        "框内粗体 ", "框内链接"]
    assert outer_rec["runs"][0]["bold"] is True
    assert outer_rec["runs"][1]["font"] == "Arial"
    assert outer_rec["runs"][1]["color"] == "0563C1"
    assert outer_rec["mixed_format"] is True
    assert "内层" not in outer_rec["text"]
    _reconciles(outer_rec)

    assert inner_rec["text"] == "内层"
    assert [r["text"] for r in inner_rec["runs"] if r["text"]] == ["内层"]
    assert inner_rec["mixed_format"] is False
    _reconciles(inner_rec)


# ---------------------------------------------------------------------------
# 3. Other visible-run wrappers; field instructions and deletions stay out
# ---------------------------------------------------------------------------
def test_inline_wrappers_are_enumerated_in_xml_order(tmp_path):
    xml = (
        _r("甲", RPR_BOLD)
        + '<w:ins w:id="1" w:author="P47" w:date="2026-01-01T00:00:00Z">%s</w:ins>'
        % _r("乙", RPR_ITALIC)
        + "<w:sdt><w:sdtPr/><w:sdtContent>%s</w:sdtContent></w:sdt>"
        % _r("丙", RPR_KAI)
        + '<w:fldSimple w:instr=" PAGE ">%s</w:fldSimple>' % _r("1", RPR_ITALIC)
        + '<w:smartTag w:uri="urn:p47" w:element="tag">%s</w:smartTag>'
        % _r("丁", RPR_BOLD)
        + '<w:customXml w:uri="urn:p47" w:element="x">%s</w:customXml>'
        % _r("戊", RPR_ITALIC)
        + '<w:moveTo w:id="2" w:author="P47" w:date="2026-01-01T00:00:00Z">%s</w:moveTo>'
        % _r("己", RPR_BOLD)
    )
    src = _write_doc(tmp_path / "wrappers.docx", xml)
    para = _para(src)
    assert [r["text"] for r in para["runs"]] == [
        "甲", "乙", "丙", "1", "丁", "戊", "己"]
    assert para["text"] == "甲乙丙1丁戊己"
    runs = para["runs"]
    assert runs[0]["bold"] is True
    assert runs[1]["italic"] is True and runs[1]["text"] == "乙"
    assert runs[2]["font"] == "KaiTi"
    assert runs[3]["italic"] is True, "formatting inside w:fldSimple is read"
    assert runs[4]["bold"] is True
    assert runs[5]["italic"] is True
    assert runs[6]["bold"] is True
    assert "PAGE" not in para["text"]
    assert all("PAGE" not in r["text"] for r in runs)
    assert para["mixed_format"] is True
    _reconciles(para)


def test_complex_field_instruction_is_not_text_but_result_run_is(tmp_path):
    xml = (
        _r("见：", RPR_BOLD)
        + '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        + '<w:r><w:instrText xml:space="preserve"> REF _Ref1 </w:instrText></w:r>'
        + '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        + _r("1.2")
        + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        + _r("。")
    )
    src = _write_doc(tmp_path / "complex_field.docx", xml)
    para = _para(src)
    assert [r["text"] for r in para["runs"]] == [
        "见：", "", "", "", "1.2", "", "。"]
    assert [r["is_field"] for r in para["runs"]] == [
        False, True, True, True, False, True, False]
    assert para["text"] == "见：1.2。"
    assert "REF" not in para["text"] and "_Ref1" not in para["text"]
    assert para["mixed_format"] is True
    _reconciles(para)


def test_deleted_and_moved_from_revisions_are_excluded(tmp_path):
    deleted = (
        '<w:del w:id="9" w:author="P47" w:date="2026-01-01T00:00:00Z">'
        '<w:r><w:rPr><w:b/></w:rPr>'
        '<w:delText xml:space="preserve">已删除</w:delText></w:r></w:del>')
    moved = (
        '<w:moveFrom w:id="10" w:author="P47" w:date="2026-01-01T00:00:00Z">'
        '<w:r><w:rPr><w:i/></w:rPr>'
        '<w:delText xml:space="preserve">移走</w:delText></w:r></w:moveFrom>')
    xml = _r("保留", RPR_BOLD) + deleted + moved + _r("尾", RPR_BOLD)
    src = _write_doc(tmp_path / "deleted.docx", xml)
    para = _para(src)
    assert [r["text"] for r in para["runs"]] == ["保留", "尾"]
    assert para["text"] == "保留尾"
    assert "已删除" not in para["text"] and "移走" not in para["text"]
    flat = json.dumps(para, ensure_ascii=False)
    assert "已删除" not in flat and "移走" not in flat
    # Both surviving runs are bold: excluded revisions must not make it mixed.
    assert para["mixed_format"] is False
    _reconciles(para)
