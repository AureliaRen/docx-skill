# -*- coding: utf-8 -*-
"""Explicit-stack deep math, mixed text, runs and text boxes."""
from __future__ import annotations

import json
import os
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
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
    'wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" '
    'xmlns:x="urn:p56:foreign"'
    % (MT.M_NS, MT.W_NS, MT.MC_NS))
R_SCRIPT = SCRIPTS / "docx_read.py"


def _in(text):
    return IN + text + OUT


def _r(text):
    return ('<m:r><m:t xml:space="preserve">%s</m:t></m:r>'
            % escape(str(text)))


def _alt(choices, fallback=None):
    parts = ["<mc:AlternateContent>"]
    for requires, inner in choices:
        parts.append('<mc:Choice Requires="%s">%s</mc:Choice>'
                     % (requires, inner))
    if fallback is not None:
        parts.append("<mc:Fallback>" + fallback + "</mc:Fallback>")
    parts.append("</mc:AlternateContent>")
    return "".join(parts)


def _persist_body(tmp_path, body_xml, name="p56.docx"):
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


def _m_el(local):
    return etree.Element(MT._m(local))


def _m_run(text):
    run = _m_el("r")
    node = etree.SubElement(run, MT.M_T)
    node.text = str(text)
    return run


def _wrap_omath(inner):
    root = etree.Element(MT.M_OMATH)
    root.append(inner)
    return root


def _fraction_el(depth):
    inner = _m_run(str(depth))
    for i in range(depth - 1, -1, -1):
        frac = _m_el("f")
        num = etree.SubElement(frac, MT.M_NUM)
        num.append(_m_run(str(i)))
        den = etree.SubElement(frac, MT.M_DEN)
        den.append(inner)
        inner = frac
    return inner


def _fraction_text(depth):
    inner = str(depth)
    for i in range(depth - 1, -1, -1):
        inner = r"\frac{" + str(i) + "}{" + inner + "}"
    return inner


def _script_el(tag, depth):
    side = "sup" if tag == "sSup" else "sub"
    inner = _m_run("x0")
    for i in range(depth):
        node = _m_el(tag)
        base = etree.SubElement(node, MT.M_E)
        base.append(inner)
        script = etree.SubElement(node, MT._m(side))
        script.append(_m_run(str(i)))
        inner = node
    return inner


def _script_text(tag, depth):
    inner = "x0"
    mark = "^" if tag == "sSup" else "_"
    for i in range(depth):
        inner = "{" + inner + "}" + mark + "{" + str(i) + "}"
    return inner


def _delimiter_el(depth):
    inner = _m_run("z")
    for _ in range(depth):
        node = _m_el("d")
        body = etree.SubElement(node, MT.M_E)
        body.append(inner)
        inner = node
    return inner


def _delimiter_text(depth):
    return r"\left(" * depth + "z" + r"\right)" * depth


def _nested_run_alt(depth):
    inner = _m_run("0")
    for i in range(1, depth):
        alt = etree.Element(MT.MC_ALT)
        choice = etree.SubElement(alt, MT.MC_CHOICE)
        choice.set("Requires", "w56")
        run = etree.SubElement(choice, MT.M_R)
        text = etree.SubElement(run, MT.M_T)
        text.text = str(i)
        run.append(inner)
        fallback = etree.SubElement(alt, MT.MC_FALLBACK)
        fallback.append(_m_run("BAD%d" % i))
        inner = alt
    return inner


def _deep_slot_alt(depth):
    slot = _m_el("num")
    slot.append(_m_run("N"))
    for _ in range(depth):
        alt = etree.Element(MT.MC_ALT)
        choice = etree.SubElement(alt, MT.MC_CHOICE)
        choice.set("Requires", "w56")
        choice.append(slot)
        fallback = etree.SubElement(alt, MT.MC_FALLBACK)
        bad = etree.SubElement(fallback, MT._m("num"))
        bad.append(_m_run("BAD"))
        slot = alt
    frac = _m_el("f")
    frac.append(slot)
    den = etree.SubElement(frac, MT.M_DEN)
    den.append(_m_run("D"))
    return frac


@pytest.mark.parametrize("api", ["omml_content", "linearize_omml"])
def test_deep_fraction_chain_is_exact_without_process_limit_change(api):
    depth = 500
    expected = _fraction_text(depth)
    root = _wrap_omath(_fraction_el(depth))
    out = getattr(MT, api)(root)
    if api == "linearize_omml":
        expected = IN + expected + OUT
    assert out == expected
    assert MT._MATH_RENDER_CTX.get() is None


def test_deep_display_fraction_public_apis_and_para_children():
    depth = 500
    body = _fraction_text(depth)
    para = etree.Element(MT.M_OMATHPARA)
    para.append(_wrap_omath(_fraction_el(depth)))
    assert MT.omml_content(para) == body
    assert MT.linearize_omml(para) == MT.DISPLAY_OPEN + body + MT.DISPLAY_CLOSE
    assert MT._MATH_RENDER_CTX.get() is None


@pytest.mark.parametrize("tag", ["sSup", "sSub"])
@pytest.mark.parametrize("api", ["omml_content", "linearize_omml"])
def test_deep_script_chain_exact(tag, api):
    depth = 420
    expected = _script_text(tag, depth)
    root = _wrap_omath(_script_el(tag, depth))
    out = getattr(MT, api)(root)
    if api == "linearize_omml":
        expected = IN + expected + OUT
    assert out == expected
    assert MT._MATH_RENDER_CTX.get() is None


@pytest.mark.parametrize("api", ["omml_content", "linearize_omml"])
def test_deep_delimiters_exact(api):
    depth = 420
    expected = _delimiter_text(depth)
    root = _wrap_omath(_delimiter_el(depth))
    out = getattr(MT, api)(root)
    if api == "linearize_omml":
        expected = IN + expected + OUT
    assert out == expected
    assert MT._MATH_RENDER_CTX.get() is None


def test_deep_nested_run_alternates_pick_only_authored_readable_choices():
    depth = 260
    expected = "".join(str(i) for i in range(depth - 1, -1, -1))
    root = _wrap_omath(_nested_run_alt(depth))
    assert MT.omml_content(root) == expected
    assert MT.linearize_omml(root) == _in(expected)
    assert "BAD" not in MT.omml_content(root)
    assert MT._MATH_RENDER_CTX.get() is None


def test_deep_nested_alternates_in_named_slot_do_not_become_extensions():
    root = _wrap_omath(_deep_slot_alt(220))
    expected = r"\frac{N}{D}"
    assert MT.omml_content(root) == expected
    assert MT.linearize_omml(root) == _in(expected)
    assert "BAD" not in MT.omml_content(root)
    assert MT._MATH_RENDER_CTX.get() is None


def test_deep_native_math_inside_run_survives_real_save_reopen(tmp_path):
    # A persisted package is still bounded by lxml's default parser depth.
    depth = 110
    expected = "PRE" + _in(_fraction_text(depth)) + "POST"
    run_xml = ('<w:r><w:rPr><w:b/><w:color w:val="112233"/></w:rPr>'
               '<w:t>PRE</w:t><m:oMath>'
               + _fraction_xml_for_doc(depth)
               + '</m:oMath><w:t>POST</w:t></w:r>')
    path, doc = _persist_body(tmp_path, "<w:p>" + run_xml + "</w:p>",
                              "deep-run-math.docx")
    assert R.extract_text(doc)["body"] == [expected]
    para = doc.paragraphs[0]
    assert MT.render_run_text(para._p.find(R.qn("w:r")),
                              para.runs[0].text) == expected
    records = R.extract_runs(doc)["paragraphs"]
    assert len(records) == 1
    assert records[0]["text"] == expected
    assert records[0]["runs"][0]["text"] == expected
    assert records[0]["runs"][0]["bold"] is True
    assert R.to_markdown(doc).strip() == expected
    assert MT._MATH_RENDER_CTX.get() is None
    reopened = Document(str(path))
    assert reopened.paragraphs[0].runs[0].bold is True
    assert R.extract_text(reopened)["body"] == [expected]


def _fraction_xml_for_doc(depth):
    inner = _r(str(depth))
    for i in range(depth - 1, -1, -1):
        inner = ("<m:f><m:num>" + _r(str(i)) + "</m:num><m:den>"
                 + inner + "</m:den></m:f>")
    return inner


def _deep_mixed_body():
    deep = "<w:r><w:t>DEEP</w:t></w:r>"
    for i in range(180):
        deep = ('<w:ins w:id="%d" w:author="t">' % i) + deep + "</w:ins>"
    first = ("<w:p><w:r><w:t>PRE</w:t></w:r>"
             + _alt([("w56", deep)], "<w:r><w:t>BADFALLBACK</w:t></w:r>")
             + "<w:r><w:t>POST</w:t></w:r></w:p>")
    hidden = ('<w:moveFrom w:id="185" w:author="t">'
              "<w:r><w:t>SECRET</w:t></w:r></w:moveFrom>")
    for i in range(180):
        hidden = ('<w:ins w:id="%d" w:author="t">' % i) + hidden + "</w:ins>"
    second = ("<w:p>"
              + _alt([("w56", hidden)], "<w:r><w:t>FALL</w:t></w:r>")
              + "</w:p>")
    deleted = ('<w:r><w:del w:id="6" w:author="t"><w:t>DELSECRET</w:t>'
               "</w:del></w:r>")
    third = ("<w:p>"
             + _alt([("w56", deleted), ("w56", "<w:r><w:t>SECOND</w:t></w:r>")],
                    "<w:r><w:t>FB</w:t></w:r>")
             + "</w:p>")
    return first + second + third


def test_nested_mixed_document_api_and_cli_share_exact_visibility(tmp_path):
    expected = ["PREDEEPPOST", "FALL", "SECOND"]
    path, doc = _persist_body(tmp_path, _deep_mixed_body(),
                              "deep-mixed.docx")
    assert R.extract_text(doc)["body"] == expected
    blocks = [b for b in R.extract_blocks(doc) if b["type"] == "paragraph"]
    assert [b["text"] for b in blocks] == expected
    md = R.to_markdown(doc)
    for text in expected:
        assert text in md
    assert "SECRET" not in md and "BADFALLBACK" not in md
    records = R.extract_runs(doc)["paragraphs"]
    assert [p["text"] for p in records] == expected
    assert [r["text"] for r in records[0]["runs"]] == ["PRE", "DEEP", "POST"]
    assert R.extract_text(Document(str(path)))["body"] == expected
    assert _cli(path, "--text")["body"] == expected
    cli_blocks = [b for b in _cli(path, "--blocks")["blocks"]
                  if b["type"] == "paragraph"]
    assert [b["text"] for b in cli_blocks] == expected
    assert [p["text"] for p in _cli(path, "--runs")["paragraphs"]] == expected
    target = tmp_path / "deep-mixed.md"
    result = _cli(path, "--md", str(target))
    assert result["ok"] is True
    written = target.read_text(encoding="utf-8")
    for text in expected:
        assert text in written
    assert MT._MATH_RENDER_CTX.get() is None


def _box_snippet(flavor, inner_paras):
    if flavor == "drawing-inline":
        return ("<w:p><w:r><w:drawing><wp:inline><a:graphic>"
                "<a:graphicData><wps:wsp><wps:txbx>"
                "<w:txbxContent>" + inner_paras + "</w:txbxContent>"
                "</wps:txbx></wps:wsp></a:graphicData></a:graphic>"
                "</wp:inline></w:drawing></w:r></w:p>")
    return ("<w:p><w:r><w:pict><v:shape><v:textbox>"
            "<w:txbxContent>" + inner_paras + "</w:txbxContent>"
            "</v:textbox></v:shape></w:pict></w:r></w:p>")


def _deep_box_body(flavor):
    deep = "<w:r><w:t>BOXDEEP</w:t></w:r>"
    for i in range(60):
        deep = ('<w:ins w:id="%d" w:author="t">' % i) + deep + "</w:ins>"
    inner = ("<w:p><w:r><w:t>BOX</w:t></w:r></w:p><w:p>"
             + _alt([("w56", deep)], "<w:r><w:t>BOXBADS</w:t></w:r>")
             + "</w:p>")
    wrapped = _box_snippet(flavor, inner)
    for _ in range(100):
        wrapped = "<x:w>" + wrapped + "</x:w>"
    outer = _alt([("w56", wrapped)], "<w:r><w:t>FBHOST</w:t></w:r>")
    return "<w:p>" + outer + "</w:p>"


@pytest.mark.parametrize("flavor,flavor_label", [
    ("drawing-inline", "drawing-inline"),
    ("vml", "vml"),
])
def test_nested_textboxes_and_inside_mixed_paragraphs(tmp_path, flavor, flavor_label):
    expected_box = "BOX\nBOXDEEP"
    path, doc = _persist_body(tmp_path, _deep_box_body(flavor),
                              "deep-box-%s.docx" % flavor)
    root = doc.element.body
    assert R.textbox_texts(root, doc) == [expected_box]
    blocks = R.textbox_blocks(root, doc)
    assert len(blocks) == 1
    assert blocks[0]["flavor"] == flavor_label
    assert blocks[0]["text"] == expected_box
    assert blocks[0]["paragraphs"] == ["BOX", "BOXDEEP"]
    assert R.extract_text(doc)["body"] == ["FBHOST"]
    assert R.extract_text(doc)["textboxes"] == [expected_box]
    records = R.extract_runs(doc)["paragraphs"]
    assert [p["text"] for p in records] == ["FBHOST", "BOX", "BOXDEEP"]
    assert [p["textbox"] for p in records] == [None, 0, 0]
    md = R.to_markdown(doc)
    assert "> BOX" in md and "> BOXDEEP" in md
    assert "BOXBADS" not in md
    if flavor == "drawing-inline":
        assert _cli(path, "--text")["textboxes"] == [expected_box]
        cli_blocks = _cli(path, "--blocks")["blocks"]
        box_blocks = [b for b in cli_blocks if b["type"] == "textbox"]
        assert [b["text"] for b in box_blocks] == [expected_box]
        cli_records = _cli(path, "--runs")["paragraphs"]
        assert [p["text"] for p in cli_records] == [
            "FBHOST", "BOX", "BOXDEEP"]
        target = tmp_path / "deep-box.md"
        assert _cli(path, "--md", str(target))["ok"] is True
        written = target.read_text(encoding="utf-8")
        assert "> BOX" in written and "> BOXDEEP" in written
    assert MT._MATH_RENDER_CTX.get() is None


def _w_el(local):
    return etree.Element("{%s}%s" % (MT.W_NS, local))


def _w_run(text):
    run = _w_el("r")
    node = etree.SubElement(run, MT.W_T)
    node.text = text
    node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return run


def test_very_deep_mixed_helpers_and_hidden_alternates_in_memory():
    depth = 1150
    para = _w_el("p")
    para.append(_w_run("PRE"))
    alt = etree.SubElement(para, MT.MC_ALT)
    choice = etree.SubElement(alt, MT.MC_CHOICE)
    nested = _w_run("DEEP")
    for i in range(depth):
        wrapper = _w_el("ins")
        wrapper.set("{%s}id" % MT.W_NS, str(i))
        wrapper.set("{%s}author" % MT.W_NS, "t")
        wrapper.append(nested)
        nested = wrapper
    choice.append(nested)
    fallback = etree.SubElement(alt, MT.MC_FALLBACK)
    fallback.append(_w_run("BAD"))
    para.append(_w_run("POST"))
    assert MT.render_paragraph_text(para, "PREPOST") == "PREDEEPPOST"
    runs = list(R._iter_visible_runs(para))
    assert len(runs) == 3
    assert [run.findtext("{%s}t" % MT.W_NS) for run in runs] == [
        "PRE", "DEEP", "POST"]
    hidden_para = _w_el("p")
    hidden_alt = etree.SubElement(hidden_para, MT.MC_ALT)
    hidden_choice = etree.SubElement(hidden_alt, MT.MC_CHOICE)
    hidden = _w_el("moveFrom")
    hidden.append(_w_run("SECRET"))
    for i in range(depth):
        wrapper = _w_el("ins")
        wrapper.set("{%s}id" % MT.W_NS, str(i))
        wrapper.set("{%s}author" % MT.W_NS, "t")
        wrapper.append(hidden)
        hidden = wrapper
    hidden_choice.append(hidden)
    hidden_fb = etree.SubElement(hidden_alt, MT.MC_FALLBACK)
    hidden_fb.append(_w_run("FALL"))
    assert MT.render_paragraph_text(hidden_para, "") == "FALL"
    assert [run.findtext("{%s}t" % MT.W_NS)
            for run in R._iter_visible_runs(hidden_para)] == ["FALL"]
    assert MT._MATH_RENDER_CTX.get() is None


def test_very_deep_textbox_probe_and_discovery_in_memory():
    depth = 1150
    snippet = _box_snippet(
        "drawing-inline", "<w:p><w:r><w:t>DEEPBOX</w:t></w:r></w:p>")
    frag = etree.fromstring(
        ('<w:body %s>%s</w:body>' % (NS_DECL, snippet)).encode("utf-8"))
    wrapped = frag[0]
    for _ in range(depth):
        parent = etree.Element("{urn:p56:foreign}w")
        parent.append(wrapped)
        wrapped = parent
    doc = Document()
    body = doc.element.body
    for child in list(body):
        if child.tag != R.qn("w:sectPr"):
            body.remove(child)
    para = _w_el("p")
    alt = etree.SubElement(para, MT.MC_ALT)
    choice = etree.SubElement(alt, MT.MC_CHOICE)
    choice.append(wrapped)
    fb = etree.SubElement(alt, MT.MC_FALLBACK)
    fb.append(_w_run("FBHOST"))
    body.insert(0, para)
    assert MT.select_textbox_branch(alt) is choice
    assert R.textbox_texts(body, doc) == ["DEEPBOX"]
    assert R.textbox_blocks(body, doc)[0]["text"] == "DEEPBOX"
    assert R.extract_text(doc)["textboxes"] == ["DEEPBOX"]
    assert MT._MATH_RENDER_CTX.get() is None


def test_iterative_probe_exception_resets_scoped_context(monkeypatch):
    node = etree.fromstring(
        ('<w:txbxContent %s><w:r><w:t>X</w:t></w:r></w:txbxContent>'
         % NS_DECL).encode("utf-8"))
    original = MT._text_piece

    def boom(_child):
        raise RuntimeError("probe boom")

    monkeypatch.setattr(MT, "_text_piece", boom)
    with pytest.raises(RuntimeError, match="probe boom"):
        MT._has_visible_box_content(node)
    assert MT._MATH_RENDER_CTX.get() is None
    monkeypatch.setattr(MT, "_text_piece", original)
    assert MT._has_visible_box_content(node) is True
    assert MT._MATH_RENDER_CTX.get() is None


def test_iterative_paths_have_no_cross_thread_or_cross_call_state():
    def worker(depth):
        root = _wrap_omath(_fraction_el(depth))
        out = MT.omml_content(root)
        return (out == _fraction_text(depth)
                and MT._MATH_RENDER_CTX.get() is None)

    with ThreadPoolExecutor(max_workers=3) as pool:
        results = list(pool.map(worker, [300, 320, 340]))
    assert results == [True, True, True]
    root = _wrap_omath(_fraction_el(300))
    first = MT.omml_content(root)
    assert first == _fraction_text(300)
    # Editing the XML after a completed iterative read must be visible.
    numerator = root.find(".//" + MT.M_T)
    assert numerator is not None and numerator.text == "0"
    numerator.text = "Q"
    second = MT.omml_content(root)
    assert second != first
    assert second == first.replace("\\frac{0}{", "\\frac{Q}{", 1)
    assert MT._MATH_RENDER_CTX.get() is None
