# -*- coding: utf-8 -*-
"""P47 regression: the default marker channel must keep every fragment's rPr.

``docx_template._fix_formula_markers`` turns one rich run whose text is
``前 _sub_ 后 ^sup^ 尾`` into five runs.  The pre-fix code built each new run
with ``ET.Element(rpr.tag, dict(rpr.attrib))`` -- a ``w:rPr`` carries its
formatting in *child elements* (there is usually no attribute at all), so all
five fragments came out with an empty rPr or one holding only vertAlign, and
the CLI still exited 0 saying ``repaired 2 run(s)``.

What is pinned here, fragment by fragment:

* rFonts / b / i / color / sz (plus later-schema rtl / cs / lang) survive on
  every fragment; dropping vertAlign from a fragment's rPr yields exactly the
  original rPr tree;
* only marker fragments gain vertAlign, with the right ``w:val``;
* vertAlign is inserted at its CT_RPr schema slot (before rtl / cs / lang),
  and an existing vertAlign is replaced -- never duplicated;
* leading/trailing spaces keep ``xml:space="preserve"``; attributes already
  on the original ``w:t`` are carried to every fragment;
* ``--no-fix-formulas`` leaves the single rich run untouched, and the
  ``repaired N run(s)`` count still counts marker fragments;
* a run that carries other content (w:br / w:tab / w:drawing) is skipped
  untouched instead of having those children silently dropped.
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

from docx import Document                       # noqa: E402
from docx.oxml import OxmlElement               # noqa: E402
from docx.shared import Pt, RGBColor            # noqa: E402

from docx_crossref import RPR_ORDER             # noqa: E402
from docx_template import _fix_formula_markers, main as template_main  # noqa: E402
from docx_utils import XML_SPACE                # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def q(tag: str) -> str:
    return "{%s}%s" % (W, tag)


RICH_TEXT = "前 _sub_ 后 ^sup^ 尾"
EXPECT_TEXTS = ["前 ", "sub", " 后 ", "sup", " 尾"]
EXPECT_KINDS = [None, "subscript", None, "superscript", None]
SPACE_FRAGMENTS = {"前 ", " 后 ", " 尾"}


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------
def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _canon(el):
    return (el.tag, tuple(sorted(el.attrib.items())), el.text or "",
            tuple(_canon(c) for c in el))


def _rpr_fp(rpr, drop_vert: bool = False):
    """Structural fingerprint of a w:rPr (optionally ignoring vertAlign)."""
    if rpr is None:
        return None
    kids = [c for c in rpr if not (drop_vert and c.tag == q("vertAlign"))]
    return (tuple(sorted(rpr.attrib.items())), tuple(_canon(c) for c in kids))


def _read_document_xml(path: Path) -> ET.Element:
    with zipfile.ZipFile(path) as z:
        return ET.fromstring(z.read("word/document.xml"))


def _first_paragraph_runs(root: ET.Element):
    paras = list(root.iter(q("p")))
    assert paras, "output document has no paragraph"
    return paras[0].findall(q("r"))


def _run_cli(argv):
    """Call docx_template.main in-process; return its exit code."""
    saved = sys.argv
    try:
        sys.argv = ["docx_template.py", *argv]
        try:
            return template_main()
        except SystemExit as exc:
            return exc.code if isinstance(exc.code, int) else 1
    finally:
        sys.argv = saved


def _build_rich_target(path: Path) -> None:
    """One run: bold + italic + Cambria + 18pt + colour 123456 + rtl/cs/lang."""
    doc = Document()
    para = doc.add_paragraph()
    run = para.add_run(RICH_TEXT)
    run.bold = True
    run.italic = True
    run.font.name = "Cambria"
    run.font.size = Pt(18)              # w:sz is half-points -> 36
    run.font.color.rgb = RGBColor(0x12, 0x34, 0x56)
    rpr = run._r.find(q("rPr"))
    assert rpr is not None
    rpr.find(q("rFonts")).set(q("eastAsia"), "Cambria")
    # Valid CT_RPr children that sit *after* vertAlign in schema order:
    # these make "appended at the end" distinguishable from "schema slot".
    rpr.append(OxmlElement("w:rtl"))
    rpr.append(OxmlElement("w:cs"))
    lang = OxmlElement("w:lang")
    lang.set(q("val"), "en-US")
    rpr.append(lang)
    doc.save(str(path))


# ---------------------------------------------------------------------------
# end-to-end: default channel vs --no-fix-formulas
# ---------------------------------------------------------------------------
def test_default_channel_keeps_rich_rpr_on_every_fragment(tmp_path, capsys):
    target = tmp_path / "rich_in.docx"
    out = tmp_path / "rich_default.docx"
    tpl = tmp_path / "tpl.json"
    tpl.write_text("{}", encoding="utf-8")
    _build_rich_target(target)

    src_runs = _first_paragraph_runs(_read_document_xml(target))
    assert len(src_runs) == 1
    src_rpr = src_runs[0].find(q("rPr"))
    assert src_rpr is not None
    orig_fp = _rpr_fp(src_rpr)
    base_names = [_local(c.tag) for c in src_rpr]
    # The fixture itself must be in schema order and have no vertAlign yet.
    assert "vertAlign" not in base_names
    assert [RPR_ORDER.index(n) for n in base_names] == sorted(
        RPR_ORDER.index(n) for n in base_names)
    assert {"rFonts", "b", "i", "color", "sz", "rtl", "cs", "lang"} <= set(base_names)
    want = RPR_ORDER.index("vertAlign")
    insert_at = next((i for i, n in enumerate(base_names)
                      if RPR_ORDER.index(n) > want), len(base_names))
    assert insert_at < len(base_names), \
        "fixture needs a later-schema child so appending vertAlign is detectable"
    marker_names = base_names[:insert_at] + ["vertAlign"] + base_names[insert_at:]

    rc = _run_cli(["apply", str(tpl), "--to", str(target), "-o", str(out)])
    captured = capsys.readouterr()
    assert rc == 0
    assert "fix_formulas: repaired 2 run(s)" in captured.out

    runs = _first_paragraph_runs(_read_document_xml(out))
    assert [r.find(q("t")).text for r in runs] == EXPECT_TEXTS

    for run, text, kind in zip(runs, EXPECT_TEXTS, EXPECT_KINDS):
        rpr = run.find(q("rPr"))
        assert rpr is not None, "fragment %r lost its rPr entirely" % text
        names = [_local(c.tag) for c in rpr]
        # 1) vertAlign only where the marker was, at its schema position.
        verts = rpr.findall(q("vertAlign"))
        if kind is None:
            assert names == base_names, "plain fragment %r changed rPr shape: %r" % (text, names)
            assert verts == [], "plain fragment %r must not gain vertAlign" % text
        else:
            assert names == marker_names, \
                "marker fragment %r misplaced vertAlign: %r" % (text, names)
            assert len(verts) == 1 and verts[0].get(q("val")) == kind
        # 2) Explicit rich props on every fragment.
        rf = rpr.find(q("rFonts"))
        assert rf is not None
        assert rf.get(q("ascii")) == "Cambria"
        assert rf.get(q("hAnsi")) == "Cambria"
        assert rf.get(q("eastAsia")) == "Cambria"
        assert rpr.find(q("b")) is not None, "bold lost on %r" % text
        assert rpr.find(q("i")) is not None, "italic lost on %r" % text
        assert rpr.find(q("color")) is not None
        assert rpr.find(q("color")).get(q("val")) == "123456"
        assert rpr.find(q("sz")) is not None
        assert rpr.find(q("sz")).get(q("val")) == "36"
        for later in ("rtl", "cs", "lang"):
            assert rpr.find(q(later)) is not None, "%s lost on %r" % (later, text)
        assert rpr.find(q("lang")).get(q("val")) == "en-US"
        # 3) Whole tree identical to the source once vertAlign is ignored;
        #    i.e. the default channel differs from --no-fix only by vertAlign.
        assert _rpr_fp(rpr, drop_vert=True) == orig_fp
        # 4) Schema order holds across the entire rPr.
        idx = [RPR_ORDER.index(n) for n in names]
        assert idx == sorted(idx), "rPr children out of CT_RPr order: %r" % names
        # 5) Whitespace preservation.
        t = run.find(q("t"))
        assert t is not None and t.text == text
        if text in SPACE_FRAGMENTS:
            assert t.get(XML_SPACE) == "preserve", \
                "fragment %r with an edge space lost xml:space=preserve" % text
        else:
            assert t.get(XML_SPACE) is None


def test_no_fix_formulas_leaves_the_rich_run_byte_for_byte_in_shape(tmp_path, capsys):
    target = tmp_path / "rich_in.docx"
    out = tmp_path / "rich_nofix.docx"
    tpl = tmp_path / "tpl.json"
    tpl.write_text("{}", encoding="utf-8")
    _build_rich_target(target)
    src_runs = _first_paragraph_runs(_read_document_xml(target))
    orig_fp = _rpr_fp(src_runs[0].find(q("rPr")))
    assert orig_fp is not None

    rc = _run_cli(["apply", str(tpl), "--to", str(target), "-o", str(out),
                   "--no-fix-formulas"])
    captured = capsys.readouterr()
    assert rc == 0
    assert "repaired" not in captured.out

    runs = _first_paragraph_runs(_read_document_xml(out))
    assert len(runs) == 1
    assert runs[0].find(q("t")).text == RICH_TEXT
    rpr = runs[0].find(q("rPr"))
    assert rpr.find(q("vertAlign")) is None
    assert _rpr_fp(rpr) == orig_fp


# ---------------------------------------------------------------------------
# unit level: _fix_formula_markers on hand-built OOXML trees
# ---------------------------------------------------------------------------
def _e(name: str, **attrs):
    return ET.Element(q(name), {q(k): v for k, v in attrs.items()})


def _mk_run(text, rpr_children=None, t_attrib=None, before_t=(), after_t=()):
    r = ET.Element(q("r"))
    if rpr_children is not None:
        rpr = ET.SubElement(r, q("rPr"))
        for child in rpr_children:
            rpr.append(child)
    for name in before_t:
        ET.SubElement(r, q(name))
    t = ET.SubElement(r, q("t"), dict(t_attrib or {}))
    t.text = text
    for name in after_t:
        ET.SubElement(r, q(name))
    return r


def _mk_doc(*runs):
    root = ET.Element(q("document"))
    body = ET.SubElement(root, q("body"))
    p = ET.SubElement(body, q("p"))
    for r in runs:
        p.append(r)
    return root


def _base_rpr(with_vert=None):
    kids = [_e("rFonts", ascii="Cambria", hAnsi="Cambria"), _e("b"), _e("i"),
            _e("color", val="123456"), _e("sz", val="36")]
    if with_vert:
        kids.append(_e("vertAlign", val=with_vert))
    kids.append(_e("rtl"))
    return kids


def test_existing_vert_align_is_replaced_not_duplicated():
    text = "A _sub_ B ^sup^ C"
    root = _mk_doc(_mk_run(text, rpr_children=_base_rpr(with_vert="superscript")))
    orig_rpr = root.find(".//" + q("rPr"))
    orig_without_vert = _rpr_fp(orig_rpr, drop_vert=True)
    orig_fp = _rpr_fp(orig_rpr)

    assert _fix_formula_markers(root) == 2

    runs = list(root.iter(q("r")))
    assert [r.find(q("t")).text for r in runs] == ["A ", "sub", " B ", "sup", " C"]
    # Plain fragments keep the original superscript; the marker overrides it:
    # _sub_ becomes subscript, ^sup^ is (re)written as one superscript.
    want_kinds = ["superscript", "subscript", "superscript", "superscript", "superscript"]
    for run, kind in zip(runs, want_kinds):
        rpr = run.find(q("rPr"))
        assert rpr is not None
        verts = rpr.findall(q("vertAlign"))
        assert len(verts) == 1, "vertAlign duplicated or missing on %r" % run.find(q("t")).text
        assert verts[0].get(q("val")) == kind
        names = [_local(c.tag) for c in rpr]
        assert names == ["rFonts", "b", "i", "color", "sz", "vertAlign", "rtl"]
        idx = [RPR_ORDER.index(n) for n in names]
        assert idx == sorted(idx)
        assert _rpr_fp(rpr, drop_vert=True) == orig_without_vert
    # Plain fragments are exact deep copies of the original rPr.
    plain_idx = [0, 2, 4]
    for i in plain_idx:
        assert _rpr_fp(runs[i].find(q("rPr"))) == orig_fp
        assert runs[i].find(q("rPr")) is not orig_rpr


def test_count_still_counts_marker_fragments_and_rprless_runs_still_work():
    root = _mk_doc(
        _mk_run("H_2_O"),
        _mk_run(" ^a^_b_ ", rpr_children=[_e("b")]),
        _mk_run("plain ^broken", rpr_children=[_e("i")]),
    )
    fixed = _fix_formula_markers(root)
    assert fixed == 3            # 1 from H_2_O + 2 from ^a^ and _b_ + 0

    runs = list(root.iter(q("r")))
    assert [r.find(q("t")).text for r in runs] == [
        "H", "2", "O", " ", "a", "b", " ", "plain ^broken"]
    # Run with no rPr at all: plain fragments stay without rPr, marker gets
    # a fresh rPr holding only vertAlign.
    assert runs[0].find(q("rPr")) is None
    assert runs[2].find(q("rPr")) is None
    sub_rpr = runs[1].find(q("rPr"))
    assert [_local(c.tag) for c in sub_rpr] == ["vertAlign"]
    assert sub_rpr.find(q("vertAlign")).get(q("val")) == "subscript"
    # Rich rPr is copied onto every fragment; markers add vertAlign after b.
    for run, kind in zip(runs[3:7], [None, "superscript", "subscript", None]):
        rpr = run.find(q("rPr"))
        names = [_local(c.tag) for c in rpr]
        if kind is None:
            assert names == ["b"]
            assert rpr.findall(q("vertAlign")) == []
        else:
            assert names == ["b", "vertAlign"]
            assert len(rpr.findall(q("vertAlign"))) == 1
            assert rpr.find(q("vertAlign")).get(q("val")) == kind
    # The marker-free run is untouched (text stays, no vertAlign, i kept).
    last = runs[7]
    assert last.find(q("rPr")) is not None
    assert _rpr_fp(last.find(q("rPr"))) == _rpr_fp(_mk_run("x", rpr_children=[_e("i")]).find(q("rPr")))
    assert last.find(q("rPr")).findall(q("vertAlign")) == []
    # Leading / trailing whitespace-only fragments carry xml:space.
    for i in (3, 6):
        assert runs[i].find(q("t")).get(XML_SPACE) == "preserve"
    for i in (1, 4, 5):
        assert runs[i].find(q("t")).get(XML_SPACE) is None


def test_original_wt_attributes_are_carried_to_every_fragment():
    foreign = "{urn:p47:test}flag"
    t_attrib = {XML_SPACE: "preserve", foreign: "keep"}
    root = _mk_doc(_mk_run("_x_ y", rpr_children=_base_rpr(), t_attrib=t_attrib))
    assert _fix_formula_markers(root) == 1
    runs = list(root.iter(q("r")))
    assert [r.find(q("t")).text for r in runs] == ["x", " y"]
    # "x" has no edge space and would not get xml:space on its own; it is here
    # because the original w:t attributes were copied.
    for run in runs:
        t = run.find(q("t"))
        assert t.get(XML_SPACE) == "preserve"
        assert t.get(foreign) == "keep"
    assert runs[0].find(q("rPr")).find(q("vertAlign")).get(q("val")) == "subscript"
    assert runs[1].find(q("rPr")).findall(q("vertAlign")) == []
    names = [_local(c.tag) for c in runs[0].find(q("rPr"))]
    assert names == ["rFonts", "b", "i", "color", "sz", "vertAlign", "rtl"]


def test_edge_space_fragments_get_preserve_without_original_attribute():
    root = _mk_doc(_mk_run("  甲 _b_ 乙  ", rpr_children=[_e("b")]))
    assert _fix_formula_markers(root) == 1
    runs = list(root.iter(q("r")))
    assert [r.find(q("t")).text for r in runs] == ["  甲 ", "b", " 乙  "]
    for i in (0, 2):
        assert runs[i].find(q("t")).get(XML_SPACE) == "preserve"
    assert runs[1].find(q("t")).get(XML_SPACE) is None


@pytest.mark.parametrize("extra", ["br", "tab", "drawing"])
def test_runs_carrying_other_content_are_skipped_untouched(extra):
    run = _mk_run("H_2_O", rpr_children=_base_rpr(), after_t=(extra,))
    root = _mk_doc(run)
    before = ET.tostring(root)
    assert _fix_formula_markers(root) == 0
    assert ET.tostring(root) == before
    # And the rich rPr is still what it was (not rebuilt, vertAlign not added).
    rpr = run.find(q("rPr"))
    assert [_local(c.tag) for c in rpr] == ["rFonts", "b", "i", "color", "sz", "rtl"]
    assert rpr.findall(q("vertAlign")) == []
