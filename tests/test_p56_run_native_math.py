# -*- coding: utf-8 -*-
"""Native OMML inside visible runs uses the shared mixed walk."""
from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path
from xml.sax.saxutils import escape

import pytest
from docx import Document
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_math_text as MT  # noqa: E402
import docx_read as R  # noqa: E402

IN = MT.INLINE_OPEN
OUT = MT.INLINE_CLOSE
NS_DECL = (
    'xmlns:m="%s" xmlns:w="%s" xmlns:mc="%s" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/'
    'wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/'
    'wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"'
    % (MT.M_NS, MT.W_NS, MT.MC_NS))
R_SCRIPT = SCRIPTS / "docx_read.py"


def _in(text):
    return IN + text + OUT


def _mr(text):
    return ('<m:r><m:t xml:space="preserve">%s</m:t></m:r>'
            % escape(str(text)))


def _omath(inner):
    return "<m:oMath>" + inner + "</m:oMath>"


def _persist_body(tmp_path, body_xml, name="p56-runs.docx"):
    doc = Document()
    body = doc.element.body
    for child in list(body):
        if child.tag != R.qn("w:sectPr"):
            body.remove(child)
    frag = etree.fromstring(
        ('<w:body %s>%s</w:body>' % (NS_DECL, body_xml)).encode("utf-8"))
    sect = body.find(R.qn("w:sectPr"))
    for child in list(frag):
        if sect is not None:
            sect.addprevious(child)
        else:
            body.append(child)
    path = tmp_path / name
    doc.save(str(path))
    return path, Document(str(path))


def _cli(path, *args):
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1",
               PYTHONDONTWRITEBYTECODE="1")
    cp = subprocess.run([sys.executable, "-B", "-X", "utf8",
                         str(R_SCRIPT), str(path), *args],
                        capture_output=True, text=True, encoding="utf-8",
                        env=env, check=False)
    assert cp.returncode == 0, (cp.returncode, cp.stderr, cp.stdout)
    return json.loads(cp.stdout)


_ALT_IN_RUN = ("<m:r><m:t>X</m:t><mc:AlternateContent>"
               "<mc:Choice Requires=\"w56\"><m:t>CH</m:t></mc:Choice>"
               "<mc:Fallback><m:t>FB</m:t></mc:Fallback>"
               "</mc:AlternateContent></m:r>")


def _run_from_inner(inner):
    return etree.fromstring(
        ('<w:r %s>%s</w:r>' % (NS_DECL, inner)).encode("utf-8"))


@pytest.mark.parametrize("inner,expected", [
    ("<w:t>P</w:t>" + _omath(_mr("x+1")) + "<w:t>Q</w:t>",
     "P" + _in("x+1") + "Q"),
    ("<w:t>P</w:t>" + _omath("<m:f><m:num>" + _mr("a")
     + "</m:num><m:den>" + _mr("b") + "</m:den></m:f>")
     + "<w:t>Q</w:t>", "P" + _in(r"\frac{a}{b}") + "Q"),
    ("<w:t>P</w:t><m:oMathPara>" + _omath(_mr("x")) + "</m:oMathPara>"
     + "<w:t>Q</w:t>", "P" + MT.DISPLAY_OPEN + "x" + MT.DISPLAY_CLOSE + "Q"),
    ("<w:t>P</w:t><w:smartTag><w:customXml>" + _omath(_mr("nested"))
     + "</w:customXml></w:smartTag><w:t>Q</w:t>",
     "P" + _in("nested") + "Q"),
    ("<w:t>P</w:t><w:sdt><w:sdtContent>" + _omath(_mr("sdt"))
     + "</w:sdtContent></w:sdt><w:t>Q</w:t>", "P" + _in("sdt") + "Q"),
    ("<w:t>P</w:t>" + _omath(_ALT_IN_RUN) + "<w:t>Q</w:t>",
     "P" + _in("XCH") + "Q"),
    ("<w:t>P</w:t><w:moveFrom><m:oMath><m:r><m:t>HIDDEN</m:t></m:r>"
     "</m:oMath></w:moveFrom><w:t>Q</w:t>", "PQ"),
])
def test_render_run_text_native_omml_signals_and_hidden_wrapper(inner, expected):
    run = _run_from_inner(inner)
    assert MT.render_run_text(run, "FALLBACK-MUST-NOT-APPEAR") == expected


def test_native_math_inside_run_is_shared_by_document_table_boxes_and_cli(
        tmp_path):
    rich_expected = "B " + _in("y+1") + " E"
    plain_expected = "Plain\tTab\nLine-End"
    rich = ('<w:r><w:rPr><w:b/><w:i/><w:color w:val="112233"/>'
            '<w:sz w:val="32"/><w:rFonts w:ascii="Arial"/></w:rPr>'
            '<w:t xml:space="preserve">B </w:t>'
            + _omath(_mr("y+1"))
            + '<w:t xml:space="preserve"> E</w:t></w:r>')
    controls = ('<w:r><w:rPr><w:b/></w:rPr><w:t>Plain</w:t><w:tab/>'
                '<w:t>Tab</w:t><w:br/><w:t>Line</w:t><w:noBreakHyphen/>'
                '<w:t>End</w:t></w:r>')
    body_p = "<w:p>" + rich + controls + "</w:p>"
    table_math = "<m:f><m:num>" + _mr("x") + "</m:num><m:den>" + _mr("2")
    table_math += "</m:den></m:f>"
    table_run = ('<w:r><w:rPr><w:i/></w:rPr><w:t>T</w:t>'
                 + _omath(table_math) + "</w:r>")
    table = ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'
             '<w:tr><w:tc><w:p>' + table_run
             + "</w:p></w:tc></w:tr></w:tbl>")
    table_expected = "T" + _in(r"\frac{x}{2}")

    draw_run = ('<w:r><w:t>D</w:t>' + _omath(_mr("d")) + "<w:t>Z</w:t></w:r>")
    draw_expected = "D" + _in("d") + "Z"
    draw_inner = "<w:p>" + draw_run + "</w:p>"
    draw_box = ('<mc:AlternateContent><mc:Choice Requires="wps"><wps:txbx>'
                "<w:txbxContent>" + draw_inner
                + "</w:txbxContent></wps:txbx></mc:Choice></mc:AlternateContent>")
    draw_host = ('<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData '
                 'uri="urn:p56:box">' + draw_box
                 + "</a:graphicData></a:graphic></wp:inline></w:drawing>"
                 "</w:r></w:p>")

    vml_run = ('<w:r><w:t>V</w:t>' + _omath(_mr("v")) + "<w:t>M</w:t></w:r>")
    vml_expected = "V" + _in("v") + "M"
    vml_host = ("<w:p><w:r><w:pict><v:shape><v:textbox><w:txbxContent>"
                "<w:p>" + vml_run + "</w:p></w:txbxContent></v:textbox>"
                "</v:shape></w:pict></w:r></w:p>")

    path, doc = _persist_body(
        tmp_path, body_p + table + draw_host + vml_host,
        "native-run-all-entries.docx")
    rich_el = doc.paragraphs[0].runs[0]._r
    before = etree.tostring(rich_el)
    rpr_before = etree.tostring(rich_el.find(R.qn("w:rPr")))

    text = R.extract_text(doc)
    assert text["body"][0] == rich_expected + plain_expected
    assert text["tables"] == [[[table_expected]]]
    assert text["textboxes"] == [draw_expected, vml_expected]
    assert R.textbox_texts(doc.element.body, doc) == [
        draw_expected, vml_expected]
    blocks = R.textbox_blocks(doc.element.body, doc)
    assert [b["text"] for b in blocks] == [draw_expected, vml_expected]
    assert [b["flavor"] for b in blocks] == ["drawing-inline", "vml"]
    assert [b["paragraphs"] for b in blocks] == [[draw_expected], [vml_expected]]

    rich_info = R.describe_run(doc.paragraphs[0].runs[0])
    assert rich_info["text"] == rich_expected
    assert rich_info["bold"] is True and rich_info["italic"] is True
    assert rich_info["color"] == "112233"
    assert rich_info["size_pt"] == 16.0
    assert rich_info["font"] == "Arial"
    assert rich_info["is_field"] is False
    assert rich_info["is_drawing"] is False
    plain_info = R.describe_run(doc.paragraphs[0].runs[1])
    assert plain_info["text"] == plain_expected
    assert plain_info["bold"] is True
    table_run_obj = doc.tables[0].cell(0, 0).paragraphs[0].runs[0]
    assert R.describe_run(table_run_obj)["text"] == table_expected
    assert R.describe_run(table_run_obj)["italic"] is True
    # The host drawing run must not absorb math owned by its nested text box.
    assert R.describe_run(doc.paragraphs[1].runs[0])["text"] == ""
    assert R.describe_run(doc.paragraphs[1].runs[0])["is_drawing"] is True
    assert R.describe_run(doc.paragraphs[2].runs[0])["text"] == ""
    assert R.describe_run(doc.paragraphs[2].runs[0])["is_drawing"] is True

    inventory = R.extract_runs(doc)
    records = inventory["paragraphs"]
    body_rec = next(p for p in records if p["textbox"] is None
                    and not p["table_path"] and p["text"])
    assert body_rec["text"] == rich_expected + plain_expected
    assert [r["text"] for r in body_rec["runs"]] == [
        rich_expected, plain_expected]
    table_rec = next(p for p in records if p["table_path"])
    assert table_rec["text"] == table_expected
    assert table_rec["runs"][0]["text"] == table_expected
    box_records = [p for p in records if p["textbox"] is not None]
    assert [p["text"] for p in box_records] == [draw_expected, vml_expected]
    assert [p["textbox"] for p in box_records] == [0, 1]
    assert all(len(p["runs"]) == 1 for p in box_records)

    md = R.to_markdown(doc)
    assert rich_expected in md
    assert table_expected.replace("\\", "\\\\") in md
    assert "> " + draw_expected in md and "> " + vml_expected in md

    assert etree.tostring(rich_el) == before
    assert etree.tostring(rich_el.find(R.qn("w:rPr"))) == rpr_before
    assert len(doc.paragraphs[0].runs) == 2
    assert _cli(path, "--text") == text
    assert _cli(path, "--blocks")["blocks"] == R.extract_blocks(doc)
    assert _cli(path, "--runs") == inventory
    target = tmp_path / "native-run.md"
    assert _cli(path, "--md", str(target))["ok"] is True
    written = target.read_text(encoding="utf-8")
    assert draw_expected in written and rich_expected in written

    # A second real save/reopen keeps both the original run/rPr and texts.
    output = tmp_path / "native-run-resaved.docx"
    doc.save(str(output))
    again = Document(str(output))
    assert R.extract_runs(again) == inventory
    assert etree.tostring(again.paragraphs[0].runs[0]._r) == before
    assert MT._MATH_RENDER_CTX.get() is None


def test_no_math_legacy_or_alt_run_keeps_python_docx_text_and_field_flags(
        tmp_path):
    plain = ('<w:r><w:t>Plain</w:t><w:tab/><w:t>Tab</w:t><w:ptab/>'
             '<w:t>P</w:t><w:cr/><w:t>R</w:t><w:noBreakHyphen/>'
             '<w:t>N</w:t></w:r>')
    field = ('<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>'
             " HYPERLINK example </w:instrText>"
             '<w:fldChar w:fldCharType="end"/></w:r>')
    drawing = ('<w:r><w:drawing><wp:inline><a:graphic><a:graphicData '
               'uri="urn:p56:empty"/></a:graphic></wp:inline>'
               '</w:drawing></w:r>')
    legacy = ('<w:r><w:t>L</w:t><w:object><v:shape/></w:object>'
              '<w:t>E</w:t></w:r>')
    path, doc = _persist_body(tmp_path, "<w:p>" + plain + field + drawing
                              + legacy + "</w:p>", "no-native-math.docx")
    runs = doc.paragraphs[0].runs
    assert len(runs) == 4
    expected = [run.text for run in runs]
    assert expected[0] == "Plain\tTab\tP\nR-N"
    assert expected[1] == ""
    assert expected[2] == ""
    assert expected[3] == "LE"
    for run, native in zip(runs, expected):
        info = R.describe_run(run)
        assert info["text"] == native
        assert MT.render_run_text(run._r, native) == native
        assert MT.render_run_text(run._r, "sentinel") == "sentinel"
    infos = [R.describe_run(run) for run in runs]
    assert [item["is_field"] for item in infos] == [False, True, False, False]
    assert [item["is_drawing"] for item in infos] == [
        False, False, True, False]
    inventory = R.extract_runs(doc)
    assert [r["text"] for r in inventory["paragraphs"][0]["runs"]] == expected
    assert _cli(path, "--runs") == inventory
    assert MT._MATH_RENDER_CTX.get() is None


def _header_footer_run(kind, math_text):
    return ('<w:r %s><w:rPr><w:u w:val="single"/></w:rPr>'
            '<w:t>%s</w:t><m:oMath>%s</m:oMath><w:t>!</w:t></w:r>'
            % (NS_DECL, kind, _mr(math_text)))


def test_header_and_footer_native_math_share_paragraph_and_run_readers(
        tmp_path):
    head_expected = "HEAD" + _in("h") + "!"
    foot_expected = "FOOT" + _in("f") + "!"
    doc = Document()
    section = doc.sections[0]
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    head_p = section.header.paragraphs[0]._p
    foot_p = section.footer.paragraphs[0]._p
    head_p.append(etree.fromstring(
        _header_footer_run("HEAD", "h").encode("utf-8")))
    foot_p.append(etree.fromstring(
        _header_footer_run("FOOT", "f").encode("utf-8")))
    path = tmp_path / "header-footer-math.docx"
    doc.save(str(path))
    reopened = Document(str(path))
    section = reopened.sections[0]
    extracted = R.extract_text(reopened)
    assert extracted["headers"] == [head_expected, "", ""]
    assert extracted["footers"] == [foot_expected, "", ""]
    head_run = section.header.paragraphs[0].runs[0]
    foot_run = section.footer.paragraphs[0].runs[0]
    assert R.describe_run(head_run)["text"] == head_expected
    assert R.describe_run(foot_run)["text"] == foot_expected
    assert MT.render_run_text(head_run._r, head_run.text) == head_expected
    assert MT.render_run_text(foot_run._r, foot_run.text) == foot_expected
    assert R._paragraph_text(section.header.paragraphs[0]) == head_expected
    assert R._paragraph_text(section.footer.paragraphs[0]) == foot_expected
    cli_text = _cli(path, "--text")
    assert cli_text["headers"] == [head_expected, "", ""]
    assert cli_text["footers"] == [foot_expected, "", ""]
    # extract_runs keeps its documented body/table/textbox-only scope.
    assert R.extract_runs(reopened)["paragraphs"] == []
    assert MT._MATH_RENDER_CTX.get() is None
