# -*- coding: utf-8 -*-
"""Plain-text AlternateContent follows the paragraph visibility walk."""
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


def _alt(choices, fallback=None):
    parts = ["<mc:AlternateContent>"]
    for requires, inner in choices:
        parts.append('<mc:Choice Requires="%s">%s</mc:Choice>'
                     % (requires, inner))
    if fallback is not None:
        parts.append("<mc:Fallback>%s</mc:Fallback>" % fallback)
    parts.append("</mc:AlternateContent>")
    return "".join(parts)


def _wr(text, preserve=False):
    space = ' xml:space="preserve"' if preserve else ''
    return "<w:r><w:t%s>%s</w:t></w:r>" % (space, text)


def _moved_hidden(text):
    return ('<w:moveFrom w:id="1" w:author="p53"><w:r><w:t>%s</w:t></w:r>'
            '</w:moveFrom>' % text)


def _txbx_para(inner):
    return "<w:txbxContent><w:p>" + inner + "</w:p></w:txbxContent>"


def _outer_box_alt(inner_para, outer_fallback):
    choice = '<wps:txbx>%s</wps:txbx>' % _txbx_para(inner_para)
    fallback = ('<w:pict><v:shape><v:textbox>%s</v:textbox></v:shape>'
                '</w:pict>' % _txbx_para(outer_fallback))
    return _alt([("wps", choice)], fallback)


def _host_box(alt_xml):
    return ('<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData uri="urn:p53:box">'
            + alt_xml + '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')


def _persist(tmp_path, body_xml, name):
    """Create a real python-docx package, save it, then reopen from disk."""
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


def _cli_runs(path):
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1",
               PYTHONDONTWRITEBYTECODE="1")
    cp = subprocess.run(
        [sys.executable, "-B", "-X", "utf8", str(R_SCRIPT), str(path), "--runs"],
        capture_output=True, text=True, encoding="utf-8", env=env, check=False)
    assert cp.returncode == 0, (cp.returncode, cp.stderr, cp.stdout)
    return json.loads(cp.stdout)


def _assert_absent(records, excluded):
    blob = json.dumps(records, ensure_ascii=False)
    for token in excluded:
        assert token not in blob


# ---------------------------------------- nested AlternateContent inside boxes
NESTED_BOX_CASES = [
    pytest.param(
        _alt([("wps", _moved_hidden("HIDDEN_INNER_MOVED"))],
             _wr("INNER_FALLBACK_ONLY")),
        "INNER_FALLBACK_ONLY", ["INNER_FALLBACK_ONLY"],
        ["HIDDEN_INNER_MOVED", "OUTER_FB_NEVER"],
        id="alt-only-movefrom-to-fallback"),
    pytest.param(
        _wr("HEAD ", True)
        + _alt([("wps", _moved_hidden("HIDDEN_INNER_MOVED"))],
               _wr("INNER_FALLBACK_VISIBLE"))
        + _wr(" TAIL", True),
        "HEAD INNER_FALLBACK_VISIBLE TAIL", ["HEAD ", "INNER_FALLBACK_VISIBLE", " TAIL"],
        ["HIDDEN_INNER_MOVED", "OUTER_FB_NEVER"],
        id="neighbors-survive-movefrom-to-fallback"),
    pytest.param(
        _wr("HEAD ", True)
        + _alt([("wps", _wr("INNER_CHOICE_WINS"))],
               _wr("INNER_FALLBACK_LOSES"))
        + _wr(" TAIL", True),
        "HEAD INNER_CHOICE_WINS TAIL", ["HEAD ", "INNER_CHOICE_WINS", " TAIL"],
        ["INNER_FALLBACK_LOSES", "OUTER_FB_NEVER"],
        id="plain-both-visible-textbox-takes-first-choice"),
]


@pytest.mark.parametrize("inner_para,expected,run_texts,excluded", NESTED_BOX_CASES)
def test_textbox_inner_plain_alt_reopen_matches_all_text_and_run_apis(
        tmp_path, inner_para, expected, run_texts, excluded):
    path, _opened = _persist(
        tmp_path, _host_box(_outer_box_alt(inner_para, _wr("OUTER_FB_NEVER"))),
        "p53-inner-plain-alt.docx")
    doc = Document(str(path))
    body = doc.element.body
    boxes = R.iter_textboxes(body)
    assert len(boxes) == 1
    assert R._box_flavor(boxes[0]) == "drawing-inline"
    expected_blocks = [{"index": 0, "flavor": "drawing-inline",
                        "text": expected, "paragraphs": [expected]}]
    assert R.textbox_texts(body, doc) == [expected]
    assert R.textbox_blocks(body, doc) == expected_blocks
    extracted = R.extract_text(doc)
    assert extracted["body"] == [""]
    assert extracted["tables"] == []
    assert extracted["textboxes"] == [expected]
    blocks = R.extract_blocks(doc)
    assert [b for b in blocks if b["type"] == "textbox"] == [
        {"type": "textbox", "index": 0, "flavor": "drawing-inline",
         "text": expected, "paragraphs": [expected]}]
    assert [b["text"] for b in blocks if b["type"] != "textbox"] == [""]
    runs = R.extract_runs(doc)
    body_records = [r for r in runs["paragraphs"] if r["textbox"] is None]
    box_records = [r for r in runs["paragraphs"] if r["textbox"] == 0]
    assert len(body_records) == 1 and body_records[0]["text"] == ""
    assert len(box_records) == 1
    assert box_records[0]["path"] == "body textbox[0]"
    assert box_records[0]["text"] == expected
    assert [run["text"] for run in box_records[0]["runs"]] == run_texts
    cli = _cli_runs(path)
    assert cli == runs
    assert [r for r in cli["paragraphs"] if r["textbox"] == 0][0]["text"] == expected
    _assert_absent(runs, excluded)
    _assert_absent(cli, excluded)


# ------------------------------------------------ plain body paragraphs
PLAIN_BODY_CASES = [
    pytest.param(
        _alt([("wps", _moved_hidden("HIDDEN_MOVED_OUT"))], _wr("FB_VISIBLE")),
        "HEAD FB_VISIBLE TAIL",
        ["HIDDEN_MOVED_OUT"], id="movefrom-falls-back"),
    pytest.param(
        _alt([("wps", '<w:del w:id="2" w:author="p53"><w:r><w:delText>'
                                'HIDDEN_DELETED</w:delText></w:r></w:del>')],
             _wr("FB_VISIBLE")),
        "HEAD FB_VISIBLE TAIL",
        ["HIDDEN_DELETED"], id="canonical-del-falls-back"),
    pytest.param(
        _alt([("wps", _wr("CHOICE_TEXT"))], _wr("FALLBACK_TEXT")),
        "HEAD CHOICE_TEXT TAIL",
        ["FALLBACK_TEXT"], id="plain-both-visible-takes-choice"),
    pytest.param(
        _alt([("w99", '<w:r><w:t xml:space="preserve">   </w:t></w:r>'),
              ("wps", _wr("SECOND_VISIBLE"))], _wr("FB_LOSES")),
        "HEAD SECOND_VISIBLE TAIL",
        ["FB_LOSES"], id="blank-first-then-second-choice"),
]


@pytest.mark.parametrize("alt_xml,expected,excluded", PLAIN_BODY_CASES)
def test_body_plain_alt_reopen_matches_text_blocks_runs_and_cli(
        tmp_path, alt_xml, expected, excluded):
    body_xml = ("<w:p>" + _wr("HEAD ", True) + alt_xml
                + _wr(" TAIL", True) + "</w:p>")
    path, _opened = _persist(tmp_path, body_xml, "p53-body-plain-alt.docx")
    doc = Document(str(path))
    paragraphs = doc.paragraphs
    assert len(paragraphs) == 1
    assert R._paragraph_text(paragraphs[0]) == expected
    extracted = R.extract_text(doc)
    assert extracted["body"] == [expected]
    assert extracted["tables"] == []
    assert extracted["textboxes"] == []
    blocks = R.extract_blocks(doc)
    assert len(blocks) == 1
    assert blocks[0]["type"] == "paragraph" and blocks[0]["text"] == expected
    runs = R.extract_runs(doc)
    assert len(runs["paragraphs"]) == 1
    record = runs["paragraphs"][0]
    assert record["path"] == "body" and record["textbox"] is None
    assert record["text"] == expected
    assert "".join(run["text"] for run in record["runs"]) == expected
    cli = _cli_runs(path)
    assert cli == runs
    _assert_absent(runs, excluded)
    _assert_absent(cli, excluded)


def test_table_cell_plain_alt_reopen_reaches_table_text_blocks_and_runs(tmp_path):
    alt_xml = _alt([("wps", _wr("CELL_CHOICE"))], _wr("CELL_FALLBACK_LOSES"))
    cell_para = "<w:p>" + _wr("CELL_HEAD ", True) + alt_xml + _wr(" CELL_TAIL", True) + "</w:p>"
    table_xml = ('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr> '
                 '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>'
                 '<w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>'
                 + cell_para + '</w:tc></w:tr></w:tbl>')
    path, _opened = _persist(tmp_path, table_xml, "p53-table-plain-alt.docx")
    doc = Document(str(path))
    expected = "CELL_HEAD CELL_CHOICE CELL_TAIL"
    assert R.cell_text(doc.tables[0].cell(0, 0)) == expected
    extracted = R.extract_text(doc)
    assert extracted["body"] == []
    assert extracted["tables"] == [[[expected]]]
    blocks = R.extract_blocks(doc)
    assert len(blocks) == 1 and blocks[0]["type"] == "table"
    assert blocks[0]["rows"] == [[expected]]
    runs = R.extract_runs(doc)
    assert len(runs["paragraphs"]) == 1
    record = runs["paragraphs"][0]
    assert record["path"] == "table[0].r0.c0"
    assert record["text"] == expected
    cli = _cli_runs(path)
    assert cli == runs
    _assert_absent(runs, ["CELL_FALLBACK_LOSES"])


def _story_alt_inner(prefix):
    return (_wr(prefix + "_HEAD ", True)
            + _alt([("wps", _moved_hidden(prefix + "_HIDDEN"))],
                   _wr(prefix + "_FB"))
            + _wr(" TAIL", True))


def test_header_and_footer_plain_alt_use_the_same_selection(tmp_path):
    doc = Document()
    prefix_for_story = ((doc.sections[0].header, "HEADER"),
                        (doc.sections[0].footer, "FOOTER"))
    for story, prefix in prefix_for_story:
        p_el = story.paragraphs[0]._p
        fragment = ('<w:p %s>%s</w:p>'
                    % (NS, _story_alt_inner(prefix)))
        for child in list(etree.fromstring(fragment.encode("utf-8"))):
            p_el.append(child)
    path = tmp_path / "p53-header-footer-plain-alt.docx"
    doc.save(str(path))
    reopened = Document(str(path))
    extracted = R.extract_text(reopened)
    assert [x for x in extracted["headers"] if x] == [
        "HEADER_HEAD HEADER_FB TAIL"]
    assert [x for x in extracted["footers"] if x] == [
        "FOOTER_HEAD FOOTER_FB TAIL"]
    _assert_absent(extracted, ["HEADER_HIDDEN", "FOOTER_HIDDEN"])


def test_plain_paragraph_without_alternate_or_math_keeps_caller_fallback():
    p = parse_xml(('<w:p %s><w:r><w:t>MIXED_WALK_ONLY</w:t></w:r></w:p>' % NS).encode("utf-8"))
    assert MT.render_paragraph_text(p, "CALLER_FALLBACK_FAST_PATH") == "CALLER_FALLBACK_FAST_PATH"
