# -*- coding: utf-8 -*-
"""P51: math-aware docx_read integration on synthetic, offline DOCX files.

Covered surfaces: extract_text (body, top-level/nested tables, header/footer
paragraphs and tables, textboxes), extract_structure outline, extract_blocks,
to_markdown, the CLI --text/--md JSON and artifacts, plus legacy OLE markers.
"""
from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path
from xml.sax.saxutils import escape

import pytest
from docx import Document
from docx.shared import Inches
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_math_text as MT  # noqa: E402
import docx_read as R  # noqa: E402

R_SCRIPT = SCRIPTS / "docx_read.py"
W_NS = MT.W_NS
M_NS = MT.M_NS
O_NS = MT.O_NS
MC_NS = MT.MC_NS
INLINE_OPEN = "\u27e6"
INLINE_CLOSE = "\u27e7"
DISPLAY_OPEN = "\u27e6\u27e6"
DISPLAY_CLOSE = "\u27e7\u27e7"
PLACEHOLDER = MT.LEGACY_EQUATION_PLACEHOLDER
SUM = "\u2211"


def _in(body):
    return INLINE_OPEN + body + INLINE_CLOSE


def _disp(body):
    return DISPLAY_OPEN + body + DISPLAY_CLOSE


def _r(text):
    return '<m:r><m:t xml:space="preserve">%s</m:t></m:r>' % escape(str(text))


def _omath_xml(inner, display=False):
    if display:
        return ('<m:oMathPara xmlns:m="%s" xmlns:w="%s"><m:oMath>%s</m:oMath>'
                '</m:oMathPara>' % (M_NS, W_NS, inner))
    return ('<m:oMath xmlns:m="%s" xmlns:w="%s">%s</m:oMath>'
            % (M_NS, W_NS, inner))


def _append_math(paragraph, inner, display=False):
    paragraph._p.append(etree.fromstring(
        _omath_xml(inner, display).encode("utf-8")))


def _append_raw(paragraph, xml):
    paragraph._p.append(etree.fromstring(xml.encode("utf-8")))


def _frac(num, den):
    return ("<m:f><m:fPr><m:type m:val=\"bar\"/></m:fPr>"
            "<m:num>%s</m:num><m:den>%s</m:den></m:f>" % (num, den))


def _sqrt(body):
    return ("<m:rad><m:radPr><m:degHide m:val=\"on\"/></m:radPr><m:deg/>"
            "<m:e>%s</m:e></m:rad>" % body)


def _abs_expr(body):
    return ("<m:d><m:dPr><m:begChr m:val=\"|\"/><m:endChr m:val=\"|\"/>"
            "<m:sepChr m:val=\"\"/></m:dPr><m:e>%s</m:e></m:d>" % body)


def _sum_i():
    return ("<m:nary><m:naryPr><m:chr m:val=\"%s\"/><m:limLoc m:val=\"undOvr\"/>"
            "<m:subHide m:val=\"0\"/><m:supHide m:val=\"off\"/></m:naryPr>"
            "<m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:nary>"
            % (SUM, _r("i=1"), _r("n"), _r("i")))


def _ole_run_xml(progid):
    return ('<w:r xmlns:w="%s" xmlns:o="%s"><w:object>'
            '<o:OLEObject Type="Embed" ProgID="%s" ShapeID="_x0000_i1025"/>'
            '</w:object></w:r>' % (W_NS, O_NS, progid))


def _append_legacy(paragraph, progid):
    _append_raw(paragraph, _ole_run_xml(progid))


def _alternate_xml(choice_inner, fallback_inner):
    return ('<mc:AlternateContent xmlns:mc="%s" xmlns:w="%s" xmlns:m="%s" '
            'xmlns:o="%s"><mc:Choice Requires="m">%s</mc:Choice>'
            '<mc:Fallback>%s</mc:Fallback></mc:AlternateContent>'
            % (MC_NS, W_NS, M_NS, O_NS, choice_inner, fallback_inner))


def _vml_box_xml(paragraphs):
    return ('<w:pict xmlns:w="%s" xmlns:v="urn:schemas-microsoft-com:vml">'
            '<v:shape id="P51SyntheticBox" style="width:120pt;height:36pt">'
            '<v:textbox><w:txbxContent>%s</w:txbxContent></v:textbox>'
            '</v:shape></w:pict>' % (W_NS, "".join(paragraphs)))


# --------------------------------------------------------------- rich fixture
def _build_rich_doc():
    """Build one synthetic document exercising every P51 read surface."""
    doc = Document()

    # Heading: extract_structure outline and Markdown heading carry the formula.
    h = doc.add_paragraph(style="Heading 1")
    h.add_run("Result ")
    _append_math(h, _r("E=mc^2"))

    # Inline OMML, prose, display OMML and more prose in authored XML order.
    p = doc.add_paragraph()
    p.add_run("Before ")
    _append_math(p, _frac(_r("a+b"), _r("2")))
    p.add_run(" then ")
    _append_math(p, _sum_i(), display=True)
    p.add_run(" end.")

    # Two legacy equation families: unresolved placeholders at authored spots.
    p = doc.add_paragraph()
    p.add_run("Legacy ")
    _append_legacy(p, "Equation.3")
    p.add_run(" and ")
    _append_legacy(p, "Equation.DSMT4")
    p.add_run(" done.")

    # Native OMML adjacent to a legacy object: neither replaces or swallows the other.
    p = doc.add_paragraph()
    p.add_run("Mix ")
    _append_math(p, _sqrt(_r("x")))
    _append_legacy(p, "Equation.DSMT4")
    p.add_run(" tail.")

    # An ordinary embedded Package object is not an equation and adds no marker.
    p = doc.add_paragraph()
    p.add_run("Ordinary")
    _append_legacy(p, "Package")
    p.add_run(" kept.")

    # A math-bearing paragraph still ignores an ordinary object silently.
    p = doc.add_paragraph()
    p.add_run("Object+math ")
    _append_legacy(p, "Package")
    _append_math(p, _r("x"))
    p.add_run(".")

    # AlternateContent: native Choice wins; Fallback equation object is not also read.
    p = doc.add_paragraph()
    p.add_run("Alt ")
    _append_raw(p, _alternate_xml(_omath_xml(_r("y")),
                                  _ole_run_xml("Equation.3")))
    p.add_run(" tail")

    # AlternateContent: a content-free drawing Choice falls back to the formula OLE,
    # once only.  This is the legacy-object fallback shape Word/WPS can produce.
    p = doc.add_paragraph()
    p.add_run("AltOle ")
    _append_raw(p, _alternate_xml("<w:r><w:drawing/></w:r>",
                                  _ole_run_xml("Equation.3")))
    p.add_run(" tail")

    # VML textbox with its own math paragraph and legacy-object paragraph.  Its
    # content belongs to textboxes / textbox blocks, never to the host paragraph.
    host = doc.add_paragraph()
    host.add_run("Host only")
    box_p1 = ('<w:p><w:r><w:t xml:space="preserve">Box start </w:t></w:r>'
              + _omath_xml(_frac(_r("p"), _r("q")))
              + '<w:r><w:t xml:space="preserve">box end.</w:t></w:r></w:p>')
    box_p2 = ('<w:p><w:r><w:t xml:space="preserve">Box old </w:t></w:r>'
              + _ole_run_xml("Equation.3") + "</w:p>")
    host.add_run()._r.append(etree.fromstring(
        _vml_box_xml([box_p1, box_p2]).encode("utf-8")))

    # Top-level table: inline math in a cell, a nested table inside that same
    # cell (its formula is display OMML), and a legacy object in the other cell.
    table = doc.add_table(rows=1, cols=2)
    outer = table.cell(0, 0)
    outer.text = "Cell "
    _append_math(outer.paragraphs[0], _frac(_r("x"), _r("2")))
    outer.paragraphs[0].add_run(" norm ")
    _append_math(outer.paragraphs[0], _abs_expr(_r("x")))
    inner = outer.add_table(rows=1, cols=1)
    nested = inner.cell(0, 0)
    nested.text = "Nested "
    _append_math(nested.paragraphs[0], _sqrt(_r("y")), display=True)
    other = table.cell(0, 1)
    other.text = "Old "
    _append_legacy(other.paragraphs[0], "Equation.DSMT4")
    other.paragraphs[0].add_run(" cell.")

    doc.add_paragraph("Plain closing.")

    # Headers/footers: a direct paragraph and a table cell each carry math.
    section = doc.sections[0]
    hp = section.header.paragraphs[0]
    hp.add_run("Header note ")
    _append_math(hp, _r("E=mc^2"))
    htable = section.header.add_table(rows=1, cols=1, width=Inches(2))
    hcell = htable.cell(0, 0)
    hcell.text = "Header cell "
    _append_math(hcell.paragraphs[0], _frac(_r("h"), _r("2")))

    fp = section.footer.paragraphs[0]
    fp.add_run("Footer note ")
    _append_math(fp, _sqrt(_r("z")))
    ftable = section.footer.add_table(rows=1, cols=1, width=Inches(2))
    fcell = ftable.cell(0, 0)
    fcell.text = "Footer cell "
    _append_math(fcell.paragraphs[0], _r("k=1"))
    return doc


def _expected():
    body = [
        "Result " + _in("E=mc^2"),
        "Before " + _in(r"\frac{a+b}{2}") + " then " + _disp(r"\sum_{i=1}^{n}{i}") + " end.",
        "Legacy " + PLACEHOLDER + " and " + PLACEHOLDER + " done.",
        "Mix " + _in(r"\sqrt{x}") + PLACEHOLDER + " tail.",
        "Ordinary kept.",
        "Object+math " + _in("x") + ".",
        "Alt " + _in("y") + " tail",
        "AltOle " + PLACEHOLDER + " tail",
        "Host only",
        "Plain closing.",
    ]
    box_p1 = "Box start " + _in(r"\frac{p}{q}") + "box end."
    box_p2 = "Box old " + PLACEHOLDER
    textbox_text = box_p1 + "\n" + box_p2
    cell0 = ("Cell " + _in(r"\frac{x}{2}") + " norm "
             + _in(r"\left|x\right|") + "\nNested " + _disp(r"\sqrt{y}"))
    cell1 = "Old " + PLACEHOLDER + " cell."
    header_paragraph = "Header note " + _in("E=mc^2")
    header_cell = "Header cell " + _in(r"\frac{h}{2}")
    footer_paragraph = "Footer note " + _in(r"\sqrt{z}")
    footer_cell = "Footer cell " + _in("k=1")
    return {
        "body": body,
        "box_paragraphs": [box_p1, box_p2],
        "textbox_text": textbox_text,
        "table_rows": [[cell0, cell1]],
        # The two trailing empties are the existing first-page and even-page
        # header/footer proxies on a one-section python-docx document; they are
        # pre-existing output shape, not formula-related entries.
        "headers": [header_paragraph,
                    json.dumps([[header_cell]], ensure_ascii=False), "", ""],
        "footers": [footer_paragraph,
                    json.dumps([[footer_cell]], ensure_ascii=False), "", ""],
    }


def _md_cell(text):
    # Same escaping contract the pre-existing markdown renderer applies to every
    # table cell: backslash, pipe and newline.  New formula text is not exempt.
    return text.replace("\\", "\\\\").replace("|", "\\|").replace("\n", "<br>")


def test_rich_native_math_merges_in_order_across_all_extract_text_surfaces():
    doc = _build_rich_doc()
    expected = _expected()
    got = R.extract_text(doc)
    assert list(got) == ["body", "tables", "headers", "footers", "textboxes"]
    assert got["body"] == expected["body"]
    assert got["tables"] == [expected["table_rows"]]
    assert got["headers"] == expected["headers"]
    assert got["footers"] == expected["footers"]
    assert got["textboxes"] == [expected["textbox_text"]]

    # Explicitly pin the unresolved marker; no MathType binary was decoded.
    assert PLACEHOLDER == "[legacy equation: MathType OLE]"
    assert sum(t.count(PLACEHOLDER) for t in got["body"]) == 4
    assert got["body"][2].count(PLACEHOLDER) == 2
    assert got["body"][3].count(PLACEHOLDER) == 1
    assert got["tables"][0][0][1].count(PLACEHOLDER) == 1
    assert got["textboxes"][0].count(PLACEHOLDER) == 1


def test_structure_outline_and_blocks_include_math_without_new_block_keys():
    doc = _build_rich_doc()
    expected = _expected()
    structure = R.extract_structure(doc)
    assert structure == {
        "outline": [{"index": 0, "level": 1,
                     "text": expected["body"][0]}],
        "paragraph_count": 10,
        "table_count": 1,
        "tables": [{"rows": 1, "cols": 2}],
        "section_count": 1,
    }

    blocks = R.extract_blocks(doc)
    assert [b["type"] for b in blocks] == (
        ["heading"] + ["paragraph"] * 8 + ["textbox", "table", "paragraph"])
    assert [b["text"] for b in blocks[:9]] == expected["body"][:9]
    assert set(blocks[0]) == {"type", "style", "level", "text", "images"}
    assert blocks[1]["images"] == []
    assert blocks[9] == {
        "type": "textbox",
        "index": 0,
        "flavor": "vml",
        "text": expected["textbox_text"],
        "paragraphs": expected["box_paragraphs"],
    }
    assert blocks[10]["type"] == "table"
    assert blocks[10]["rows"] == expected["table_rows"]
    assert blocks[11] == {
        "type": "paragraph",
        "style": "Normal",
        "level": None,
        "text": "Plain closing.",
        "images": [],
    }


def test_markdown_body_tables_and_textboxes_carry_math_and_escape_as_before():
    doc = _build_rich_doc()
    e = _expected()
    b = e["body"]
    box_lines = ["> " + line for line in e["textbox_text"].split("\n")]
    table_head = ("| " + _md_cell(e["table_rows"][0][0]) + " | "
                  + _md_cell(e["table_rows"][0][1]) + " |")
    expected_md = "\n".join([
        "# " + b[0], "",
        b[1], "",
        b[2], "",
        b[3], "",
        b[4], "",
        b[5], "",
        b[6], "",
        b[7], "",
        b[8], "",
        box_lines[0],
        box_lines[1], "",
        table_head,
        "|---|---|", "",
        b[9], "",
    ]).rstrip() + "\n"
    assert R.to_markdown(doc) == expected_md

    # Decision: Markdown tables are plain text and keep the pre-existing
    # _md_cell escaping unchanged.  Backslashes are doubled and every vertical
    # bar (including a delimiter inside a formula) is escaped so it cannot end
    # the table cell.  Markdown unescapes these to the same readable formula as
    # --text/--blocks; raw Markdown source therefore deliberately differs there.
    assert r"\\frac{x}{2}" in table_head
    assert r"\\left\|x\\right\|" in table_head
    assert table_head.count("|") == 5  # 4 delimiters + 1 escaped formula bar
    assert "<br>" in table_head
    assert PLACEHOLDER in table_head
    # Markdown remains a body stream: headers/footers are --text content only.
    assert "Header note" not in expected_md
    assert "Footer note" not in expected_md


def _run_cli(*argv):
    env = os.environ.copy()
    env.update({"PYTHONDONTWRITEBYTECODE": "1", "PYTHONUTF8": "1",
                "PYTHONIOENCODING": "utf-8"})
    return subprocess.run(
        [sys.executable, "-B", "-X", "utf8", str(R_SCRIPT)]
        + [str(a) for a in argv],
        capture_output=True, text=True, encoding="utf-8", env=env, timeout=60)


def test_cli_text_reports_merged_body_headers_footers_tables_and_textboxes(tmp_path):
    doc = _build_rich_doc()
    path = tmp_path / "p51-rich.docx"
    doc.save(str(path))
    proc = _run_cli(path, "--text")
    assert proc.returncode == 0, proc.stderr
    payload = json.loads(proc.stdout)
    expected = _expected()
    assert list(payload) == ["body", "tables", "headers", "footers", "textboxes"]
    assert payload["body"] == expected["body"]
    assert payload["tables"] == [expected["table_rows"]]
    assert payload["headers"] == expected["headers"]
    assert payload["footers"] == expected["footers"]
    assert payload["textboxes"] == [expected["textbox_text"]]
    # Same document reopened from disk yields identical API output.
    assert payload == R.extract_text(Document(str(path)))


def test_cli_md_writes_formula_text_and_reports_existing_json_shape(tmp_path):
    doc = _build_rich_doc()
    path = tmp_path / "p51-rich.docx"
    doc.save(str(path))
    md_path = tmp_path / "p51-rich.md"
    proc = _run_cli(path, "--md", md_path)
    assert proc.returncode == 0, proc.stderr
    payload = json.loads(proc.stdout)
    md = md_path.read_text(encoding="utf-8")
    assert payload == {
        "ok": True,
        "markdown": str(md_path),
        "chars": len(md),
        "blocks": 12,
        "tables": 1,
        "headings": 1,
        "textboxes": 1,
        "images": 0,
    }
    assert md == R.to_markdown(Document(str(path)))
    assert _in(r"\frac{a+b}{2}") in md
    assert _disp(r"\sum_{i=1}^{n}{i}") in md
    for expected in _expected()["body"]:
        if "Mix " in expected:
            assert expected in md
        elif expected.startswith("Legacy"):
            assert expected in md
    assert "AltOle " + PLACEHOLDER in md
    assert "> Box old " + PLACEHOLDER in md


def test_plain_document_without_math_keeps_existing_outputs_exactly():
    doc = Document()
    doc.add_paragraph("Plain first.")
    doc.add_paragraph("Plain second.")
    text = R.extract_text(doc)
    assert list(text) == ["body", "tables", "headers", "footers", "textboxes"]
    # Default/odd/even header/footer proxies are blank paragraphs on a fresh
    # python-docx document; these lists are the pre-existing extract_text shape.
    assert text == {"body": ["Plain first.", "Plain second."], "tables": [],
                    "headers": ["", "", ""], "footers": ["", "", ""],
                    "textboxes": []}
    blocks = R.extract_blocks(doc)
    assert blocks == [
        {"type": "paragraph", "style": "Normal", "level": None,
         "text": "Plain first.", "images": []},
        {"type": "paragraph", "style": "Normal", "level": None,
         "text": "Plain second.", "images": []},
    ]
    assert R.to_markdown(doc) == "Plain first.\n\nPlain second.\n"
    assert R.extract_structure(doc) == {
        "outline": [], "paragraph_count": 2, "table_count": 0,
        "tables": [], "section_count": 1,
    }
    for para in doc.paragraphs:
        assert MT.render_paragraph_text(para._p, "SENTINEL") == "SENTINEL"
