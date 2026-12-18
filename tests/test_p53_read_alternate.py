# -*- coding: utf-8 -*-
"""Text-box and run AlternateContent selection shares visibility."""
from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_math_text as MT  # noqa: E402
import docx_read as R  # noqa: E402

WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
V_NS = "urn:schemas-microsoft-com:vml"
NS = ('xmlns:w="%s" xmlns:m="%s" xmlns:mc="%s" xmlns:wp="%s" '
      'xmlns:a="%s" xmlns:wps="%s" xmlns:v="%s"'
      % (MT.W_NS, MT.M_NS, MT.MC_NS, WP_NS, A_NS, WPS_NS, V_NS))
R_SCRIPT = SCRIPTS / "docx_read.py"


def _in(text):
    return MT.INLINE_OPEN + text + MT.INLINE_CLOSE


def _txbx_para(inner):
    return "<w:txbxContent><w:p>" + inner + "</w:p></w:txbxContent>"


def _box_alt(choices, fallback):
    """DrawingML/VML text-box pair wrapped in mc:AlternateContent."""
    parts = ["<mc:AlternateContent>"]
    for requires, inner in choices:
        parts.append('<mc:Choice Requires="%s"><wps:txbx>%s</wps:txbx></mc:Choice>'
                     % (requires, _txbx_para(inner)))
    if fallback is not None:
        parts.append('<mc:Fallback><w:pict><v:shape><v:textbox>%s</v:textbox>'
                     '</v:shape></w:pict></mc:Fallback>' % _txbx_para(fallback))
    parts.append("</mc:AlternateContent>")
    return "".join(parts)


def _host_body(alt_xml):
    return ('<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="urn:p53:box">'
            + alt_xml
            + '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')


def _persist(tmp_path, body_xml, name):
    """Append synthetic paragraphs to a real python-docx package, save and reopen."""
    doc = Document()
    body = doc.element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)
    frag = etree.fromstring(('<w:body %s>%s</w:body>' % (NS, body_xml)).encode("utf-8"))
    sect = body.find(qn("w:sectPr"))
    for child in list(frag):
        if sect is not None:
            sect.addprevious(child)
        else:
            body.append(child)
    path = tmp_path / name
    doc.save(str(path))
    return path, Document(str(path))


def _paragraph_run_text(p_el, doc):
    para = Paragraph(p_el, doc)
    return "".join(R.describe_run(Run(r_el, para))["text"]
                   for r_el in R._iter_visible_runs(p_el))


def _probe_box(tmp_path, alt_xml, expected, flavor, *, check_runs=True):
    _path, doc = _persist(tmp_path, _host_body(alt_xml), "p53-textbox.docx")
    body = doc.element.body
    boxes = R.iter_textboxes(body)
    texts = R.textbox_texts(body, doc)
    blocks = R.textbox_blocks(body, doc)
    assert len(boxes) == 1
    assert R._box_flavor(boxes[0]) == flavor
    assert texts == [expected]
    assert blocks == [{"index": 0, "flavor": flavor,
                       "text": expected, "paragraphs": [expected]}]
    assert R.extract_text(doc)["textboxes"] == [expected]
    if check_runs:
        # The same selected box paragraphs feed _iter_visible_runs (--runs).
        assert [_paragraph_run_text(p_el, doc)
                for p_el in R._own_paragraphs(boxes[0])] == [expected]
    return doc, boxes, blocks


# -------------------------------------- text-box visibility call-chain cases
def test_movefrom_only_choice_falls_back_to_visible_vml_box(tmp_path):
    alt = _box_alt([
        ("wps", '<w:moveFrom w:id="1" w:author="p53"><w:r>'
                '<w:t>HIDDEN_MOVED</w:t></w:r></w:moveFrom>'),
    ], '<w:r><w:t>FB_VISIBLE</w:t></w:r>')
    _probe_box(tmp_path, alt, "FB_VISIBLE", "vml")


def test_blank_first_choice_then_visible_second_choice_wins(tmp_path):
    alt = _box_alt([
        ("w99", '<w:r><w:t xml:space="preserve">   </w:t></w:r>'),
        ("wps", '<w:r><w:t>SECOND_CHOICE_VISIBLE</w:t></w:r>'),
    ], '<w:r><w:t>FB_VISIBLE</w:t></w:r>')
    _probe_box(tmp_path, alt, "SECOND_CHOICE_VISIBLE", "drawing-inline")


@pytest.mark.parametrize("hidden", [
    '<w:del w:id="2" w:author="p53"><w:r><w:delText>HIDDEN_DEL</w:delText></w:r></w:del>',
    # Non-canonical stress witness: deleted run wrongly hand-written with w:t.
    '<w:del w:id="2" w:author="p53"><w:r><w:t>HIDDEN_DEL</w:t></w:r></w:del>',
], ids=["canonical-delText", "noncanonical-wt-pressure"])
def test_deleted_choice_never_wins_over_visible_fallback(tmp_path, hidden):
    alt = _box_alt([("wps", hidden)], '<w:r><w:t>FB_VISIBLE</w:t></w:r>')
    _probe_box(tmp_path, alt, "FB_VISIBLE", "vml")


def test_native_math_only_choice_is_content_signal_in_textbox(tmp_path):
    alt = _box_alt([
        ("w14", '<m:oMath><m:r><m:t>x+1</m:t></m:r></m:oMath>'),
    ], '<w:r><w:t>x+1</w:t></w:r>')
    # Choice is readable native OMML, so its box is read; the plain fallback is
    # not preferred just because it is expressible as w:t.
    _probe_box(tmp_path, alt, _in("x+1"), "drawing-inline", check_runs=False)


def test_all_blank_textbox_branches_keep_first_choice_conservatively(tmp_path):
    alt = _box_alt([
        ("w99", '<w:r><w:t xml:space="preserve">   </w:t></w:r>'),
    ], '<w:r><w:t xml:space="preserve"> </w:t></w:r>')
    _path, doc = _persist(tmp_path, _host_body(alt), "p53-blank-box.docx")
    body = doc.element.body
    boxes = R.iter_textboxes(body)
    texts = R.textbox_texts(body, doc)
    blocks = R.textbox_blocks(body, doc)
    assert len(boxes) == 1
    assert R._box_flavor(boxes[0]) == "drawing-inline"
    assert texts == [""]
    assert len(blocks) == 1 and blocks[0]["flavor"] == "drawing-inline"
    assert blocks[0]["text"] == ""
    assert len(blocks[0]["paragraphs"]) == 1
    assert not blocks[0]["paragraphs"][0].strip()


# ------------------------------------------------------------- runs / --runs API
def _p(xml):
    # docx.oxml.parse_xml registers python-docx's element classes, so Run.text
    # behaves exactly as on a paragraph reopened from a real package.
    return parse_xml(('<w:p %s>%s</w:p>' % (NS, xml)).encode("utf-8"))


def _raw_alt(choices, fallback):
    parts = ["<mc:AlternateContent>"]
    for requires, inner in choices:
        parts.append('<mc:Choice Requires="%s">%s</mc:Choice>' % (requires, inner))
    if fallback is not None:
        parts.append('<mc:Fallback>%s</mc:Fallback>' % fallback)
    parts.append("</mc:AlternateContent>")
    return "".join(parts)


def _run_texts(p_el):
    doc = Document()
    para = Paragraph(p_el, doc)
    return [R.describe_run(Run(r_el, para))["text"]
            for r_el in R._iter_visible_runs(p_el)]


def test_iter_visible_runs_prunes_movefrom_choice_and_yields_fallback_runs():
    alt = _raw_alt([
        ("wps", '<w:moveFrom w:id="1" w:author="p53"><w:r>'
                '<w:t>HIDDEN_MOVED</w:t></w:r></w:moveFrom>'),
    ], '<w:r><w:t>FB_VISIBLE</w:t></w:r>')
    p = _p('<w:r><w:t xml:space="preserve">HEAD </w:t></w:r>' + alt
           + '<w:r><w:t xml:space="preserve"> TAIL</w:t></w:r>')
    texts = _run_texts(p)
    assert "".join(texts) == "HEAD FB_VISIBLE TAIL"
    assert "HIDDEN_MOVED" not in "".join(texts)


def test_iter_visible_runs_skips_blank_first_choice_and_uses_second_choice_runs():
    alt = _raw_alt([
        ("w99", '<w:r><w:t xml:space="preserve">   </w:t></w:r>'),
        ("wps", '<w:r><w:t>SECOND</w:t></w:r><w:r><w:t>_RUN</w:t></w:r>'),
    ], '<w:r><w:t>FB_RUN</w:t></w:r>')
    p = _p('<w:r><w:t xml:space="preserve">HEAD </w:t></w:r>' + alt
           + '<w:r><w:t xml:space="preserve"> TAIL</w:t></w:r>')
    texts = _run_texts(p)
    assert "".join(texts) == "HEAD SECOND_RUN TAIL"
    assert "FB_RUN" not in "".join(texts)


def test_iter_visible_runs_treats_native_omml_choice_as_visible_paragraph_content():
    alt = _raw_alt([
        ("w14", '<m:oMath><m:r><m:t>MATH_ONLY</m:t></m:r></m:oMath>'),
    ], '<w:r><w:t>FB_PLAIN</w:t></w:r>')
    p = _p('<w:r><w:t xml:space="preserve">HEAD </w:t></w:r>' + alt
           + '<w:r><w:t xml:space="preserve"> TAIL</w:t></w:r>')
    doc = Document()
    para = Paragraph(p, doc)
    # Native OMML is visible paragraph content (mixed walk chooses the Choice),
    # so the plain-text Fallback run must not be emitted by the run walker.
    assert R._paragraph_text(para) == "HEAD " + _in("MATH_ONLY") + " TAIL"
    assert _run_texts(p) == ["HEAD ", " TAIL"]


def test_iter_visible_runs_matches_mixed_walk_for_drawing_only_choice():
    alt = _raw_alt([
        ("wps", '<w:r><w:drawing><wps:txbx><w:txbxContent><w:p><w:r>'
                '<w:t>BOX_ONLY</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
                '</w:drawing></w:r>'),
    ], '<w:r><w:t>FB_RUN</w:t></w:r>')
    p = _p('<w:r><w:t xml:space="preserve">HEAD </w:t></w:r>' + alt
           + '<w:r><w:t xml:space="preserve"> TAIL</w:t></w:r>'
           + '<m:oMath><m:r><m:t>Z</m:t></m:r></m:oMath>')
    para = Paragraph(p, Document())
    assert R._paragraph_text(para) == "HEAD FB_RUN TAIL" + _in("Z")
    texts = _run_texts(p)
    assert "".join(texts) == "HEAD FB_RUN TAIL"
    assert "BOX_ONLY" not in "".join(texts)


# ----------------------------------------------------- real extract_runs / CLI
def test_extract_runs_textbox_record_matches_fallback_box_text(tmp_path):
    alt = _box_alt([
        ("wps", '<w:moveFrom w:id="1" w:author="p53"><w:r>'
                '<w:t>HIDDEN_MOVED</w:t></w:r></w:moveFrom>'),
    ], '<w:r><w:t>FB_VISIBLE</w:t></w:r>')
    doc, _boxes, _blocks = _probe_box(tmp_path, alt, "FB_VISIBLE", "vml")
    records = [rec for rec in R.extract_runs(doc)["paragraphs"]
               if rec["textbox"] is not None]
    assert len(records) == 1
    record = records[0]
    assert record["textbox"] == 0
    assert record["text"] == "FB_VISIBLE"
    assert [run["text"] for run in record["runs"]] == ["FB_VISIBLE"]
    assert all("HIDDEN_MOVED" not in run["text"] for run in record["runs"])


def test_cli_runs_reports_selected_box_run_and_not_hidden_move(tmp_path):
    alt = _box_alt([
        ("wps", '<w:moveFrom w:id="1" w:author="p53"><w:r>'
                '<w:t>HIDDEN_MOVED</w:t></w:r></w:moveFrom>'),
    ], '<w:r><w:t>FB_VISIBLE</w:t></w:r>')
    path, _doc = _persist(tmp_path, _host_body(alt), "p53-runs-cli.docx")
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1",
               PYTHONDONTWRITEBYTECODE="1")
    cp = subprocess.run(
        [sys.executable, "-B", "-X", "utf8", str(R_SCRIPT), str(path), "--runs"],
        capture_output=True, text=True, encoding="utf-8", env=env, check=False)
    assert cp.returncode == 0, (cp.returncode, cp.stderr, cp.stdout)
    data = json.loads(cp.stdout)
    records = [rec for rec in data["paragraphs"] if rec["textbox"] is not None]
    assert len(records) == 1
    assert records[0]["text"] == "FB_VISIBLE"
    assert [run["text"] for run in records[0]["runs"]] == ["FB_VISIBLE"]
    assert "HIDDEN_MOVED" not in cp.stdout
