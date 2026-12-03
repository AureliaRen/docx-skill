# -*- coding: utf-8 -*-
"""P33-4 Part B: docx_footer hmtx-based width estimation.

Tests:

* Real system font -> width_source is "file" (explicit --font-file) or
  "docx" (auto-extracted from rFonts);
* Nonexistent font -> falls back to model, width_source is "model";
* P35-C: ``_load_hmtx`` covers the font's **whole cmap** (not a fixed set of
  digits / ASCII letters / a few punctuation marks), a missing glyph skips one
  code point instead of voiding the table, and CJK / full-width characters get
  their real advance when the font has them.  Every case that needs a real font
  skips instead of failing, so CI without those fonts stays green.

Cross-platform: resolves the first available system font from a candidate
list instead of hard-coding C:\\Windows\\Fonts\\times.ttf.
"""
from __future__ import annotations

import json
import os
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("fontTools")

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
SCRIPT = SCRIPTS / "docx_footer.py"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_footer as F  # noqa: E402


def _resolve_real_font():
    """Return ``(font_name, font_path)`` for the first available system font.

    Tries a cross-platform candidate list; returns ``(None, None)`` when no
    candidate is installed.
    """
    candidates = ("Times New Roman", "Calibri", "DejaVu Sans",
                  "Liberation Serif")
    for name in candidates:
        p = F._find_system_font(name)
        if p is not None:
            return name, p
    return None, None


REAL_FONT_NAME, REAL_FONT = _resolve_real_font()


def run_cli(argv):
    return subprocess.run([sys.executable, str(SCRIPT), *argv],
                          capture_output=True, text=True,
                          encoding="utf-8", errors="replace")


def make_docx_with_footer(tmp_path, footer_xml):
    """Build a minimal .docx with a custom footer part."""
    from docx import Document
    doc = Document()
    doc.add_paragraph("body text")
    out = tmp_path / "test.docx"
    doc.save(str(out))
    # Re-open and inject footer
    import shutil
    work = tmp_path / "work.zip"
    shutil.copy(str(out), str(work))
    with zipfile.ZipFile(str(work), "a") as zf:
        zf.writestr("word/footer1.xml", footer_xml)
        # Update rels
        try:
            rels_data = zf.read("word/_rels/document.xml.rels").decode("utf-8")
        except KeyError:
            rels_data = None
        if rels_data and "footer1" not in rels_data:
            rels_data = rels_data.replace(
                "</Relationships>",
                '<Relationship Id="rId99" Type="http://schemas.'
                'openxmlformats.org/officeDocument/2006/'
                'relationships/footer" Target="footer1.xml"/>'
                "</Relationships>")
            zf.writestr("word/_rels/document.xml.rels", rels_data)
        # Add sectPr with footer reference to document.xml
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        if "footerReference" not in doc_xml:
            ns_w = ("http://schemas.openxmlformats.org/"
                    "wordprocessingml/2006/main")
            ns_r = ("http://schemas.openxmlformats.org/"
                    "officeDocument/2006/relationships")
            sectpr = (f'<w:sectPr xmlns:w="{ns_w}">'
                      f'<w:footerReference w:type="default" '
                      f'xmlns:r="{ns_r}" r:id="rId99"/>'
                      f'</w:sectPr>')
            doc_xml = doc_xml.replace("</w:body>", sectpr + "</w:body>")
            zf.writestr("word/document.xml", doc_xml)
    shutil.move(str(work), str(out))
    return out


FOOTER_WITH_PAGE = (
    '<w:ftr xmlns:w="http://schemas.openxmlformats.org/'
    'wordprocessingml/2006/main">'
    '<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    '<w:r><w:t>1</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    '</w:p></w:ftr>'
)


@pytest.mark.skipif(REAL_FONT is None,
                    reason="no system font resolvable")
def test_hmtx_width_source_with_real_font(tmp_path):
    """--font-file <real font> -> width_source is 'file' in output."""
    docx = make_docx_with_footer(tmp_path, FOOTER_WITH_PAGE)
    proc = run_cli(["check", str(docx), "--font-file", REAL_FONT])
    assert proc.returncode in (0, 1), proc.stderr
    report = json.loads(proc.stdout)
    # Collect width_source from all footers
    sources = []
    for sec in report.get("sections", []):
        for foot in sec.get("footers", []):
            ws = foot.get("width_source")
            if ws is not None:
                sources.append(ws)
    if sources:
        assert "file" in sources, f"Expected file in {sources}"


def test_nonexistent_font_falls_back_to_model(tmp_path):
    """--font-file /nonexistent/path.ttf -> width_source stays 'model'."""
    docx = make_docx_with_footer(tmp_path, FOOTER_WITH_PAGE)
    proc = run_cli(["check", str(docx),
                    "--font-file", "/nonexistent/font.ttf"])
    assert proc.returncode in (0, 1), proc.stderr
    report = json.loads(proc.stdout)
    sources = []
    for sec in report.get("sections", []):
        for foot in sec.get("footers", []):
            ws = foot.get("width_source")
            if ws is not None:
                sources.append(ws)
    if sources:
        assert all(s == "model" for s in sources), \
            f"Expected all model, got {sources}"


# ---- 3. rFonts auto-extraction -> "docx" ----------------------------------

def _make_docx_with_rfonts(tmp_path, ascii_font_name):
    """Create a .docx with w:rFonts/@w:ascii set in docDefaults."""
    from docx import Document
    from lxml import etree
    doc = Document()
    styles = doc.styles.element
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    dd = styles.find(f"{ns}docDefaults")
    if dd is None:
        dd = etree.SubElement(styles, f"{ns}docDefaults")
    rpr_def = dd.find(f"{ns}rPrDefault")
    if rpr_def is None:
        rpr_def = etree.SubElement(dd, f"{ns}rPrDefault")
    rpr = rpr_def.find(f"{ns}rPr")
    if rpr is None:
        rpr = etree.SubElement(rpr_def, f"{ns}rPr")
    rf = rpr.find(f"{ns}rFonts")
    if rf is None:
        rf = etree.SubElement(rpr, f"{ns}rFonts")
    rf.set(f"{ns}ascii", ascii_font_name)
    rf.set(f"{ns}hAnsi", ascii_font_name)
    doc.add_paragraph("test")
    out = tmp_path / "rfonts_test.docx"
    doc.save(str(out))
    return out


@pytest.mark.skipif(REAL_FONT is None,
                    reason="no system font resolvable")
def test_rfonts_auto_extraction_gives_docx(tmp_path):
    """rFonts/@w:ascii=<real font name> -> width_source='docx'."""
    docx = _make_docx_with_rfonts(tmp_path, REAL_FONT_NAME)
    proc = run_cli(["check", str(docx)])
    assert proc.returncode in (0, 1), proc.stderr
    report = json.loads(proc.stdout)
    assert report.get("width_source") == "docx", \
        f"Expected docx, got {report.get('width_source')}"


def test_rfonts_nonexistent_font_falls_back_to_model(tmp_path):
    """rFonts pointing to a font not on disk -> width_source='model'."""
    docx = _make_docx_with_rfonts(tmp_path, "NoSuchFont XYZ")
    proc = run_cli(["check", str(docx)])
    assert proc.returncode in (0, 1), proc.stderr
    report = json.loads(proc.stdout)
    assert report.get("width_source") == "model", \
        f"Expected model, got {report.get('width_source')}"


@pytest.mark.skipif(REAL_FONT is None,
                    reason="no system font resolvable")
def test_font_file_overrides_rfonts(tmp_path):
    """--font-file overrides rFonts in docx -> width_source='file'."""
    docx = _make_docx_with_rfonts(tmp_path, REAL_FONT_NAME)
    proc = run_cli(["check", str(docx), "--font-file", REAL_FONT])
    assert proc.returncode in (0, 1), proc.stderr
    report = json.loads(proc.stdout)
    assert report.get("width_source") == "file", \
        f"Expected file, got {report.get('width_source')}"


# ---- full-cmap coverage (P35-C) --------------------------------------------
#
# ``_load_hmtx`` used to measure a fixed 76-character set (ten digits, 52 ASCII
# letters, space + tab, nine punctuation marks, three full-width characters) and
# every other character fell back to the estimation model.  It now walks the
# whole ``cmap``, so the tests below pin breadth, CJK / full-width coverage, and
# the rule that one unmapped glyph name is not a font-wide failure.

def _resolve_cjk_font():
    """Return ``(name, path)`` for a CJK font whose cmap really covers 中.

    ``(None, None)`` when no candidate is installed *or* the candidate yields no
    metrics -- Windows ships SimSun / Microsoft YaHei as ``.ttc`` collections,
    which ``TTFont(path)`` without a ``fontNumber`` cannot open, so those simply
    do not qualify here.
    """
    candidates = ("SimHei", "Noto Sans CJK SC", "Source Han Sans SC",
                  "Noto Sans SC", "Microsoft YaHei", "Hiragino Sans", "SimSun")
    for name in candidates:
        p = F._find_system_font(name)
        if p is None:
            continue
        m = F._load_hmtx(p)
        if m and "中" in m:
            return name, p
    return None, None


CJK_FONT_NAME, CJK_FONT = _resolve_cjk_font()


@pytest.mark.skipif(REAL_FONT is None, reason="no system font resolvable")
def test_full_cmap_coverage_is_wide():
    """The table holds the font's whole cmap, not the old 76-character set."""
    metrics = F._load_hmtx(REAL_FONT)
    assert metrics, f"{REAL_FONT} produced no metrics"
    assert len(metrics) > 200, (
        f"{len(metrics)} characters from {REAL_FONT}; the old fixed set was 76")
    # Surrogates are not characters; chr() on them would not even encode.
    assert [c for c in metrics if 0xD800 <= ord(c) <= 0xDFFF] == []


@pytest.mark.skipif(CJK_FONT is None, reason="no CJK font with 中 on this box")
def test_cjk_character_uses_real_advance():
    """中 comes from the font, not from the 1.0 em full-width guess."""
    metrics = F._load_hmtx(CJK_FONT)
    assert "中" in metrics, f"中 missing from {CJK_FONT_NAME} ({CJK_FONT})"
    assert 0.9 <= metrics["中"] <= 1.1, metrics["中"]
    assert F.char_em("中", metrics) == metrics["中"]


@pytest.mark.skipif(CJK_FONT is None, reason="no CJK font with 中 on this box")
def test_fullwidth_punctuation_uses_real_advance():
    """Full-width comma and ideographic space are real entries, not guesses."""
    metrics = F._load_hmtx(CJK_FONT)
    for ch in ("，", "　"):
        assert ch in metrics, f"{ch!r} missing from {CJK_FONT_NAME}"
        assert 0.9 <= metrics[ch] <= 1.1, (ch, metrics[ch])
        assert F.char_em(ch, metrics) == metrics[ch]


def test_single_missing_glyph_does_not_discard_table(monkeypatch):
    """One hmtx KeyError skips that code point; everything else still loads.

    A format-14 variation sequence makes ``cmap`` report glyph names the
    ``hmtx`` table does not carry.  Before P35-C the ``KeyError`` escaped into
    the function-wide ``except`` and the whole font became ``None``.
    """
    import fontTools.ttLib as ttlib

    class _FakeHead:
        unitsPerEm = 1000

    class _FakeFont:
        def __init__(self, path, *args, **kwargs):
            pass

        def __getitem__(self, key):
            # A plain dict raises KeyError exactly like the real hmtx table.
            return {"hmtx": {"A": (500, 0)}, "head": _FakeHead()}[key]

        def getBestCmap(self):
            return {ord("A"): "A", ord("B"): "Ghost",
                    0xD800: "A", 0x110000: "A"}

        def close(self):
            pass

    monkeypatch.setattr(ttlib, "TTFont", _FakeFont)
    fake_path = "<p35c-fake-font>"
    F._HMTX_CACHE.pop(fake_path, None)
    try:
        metrics = F._load_hmtx(fake_path)
        # Only "A" survives: "B" names a glyph hmtx lacks, and the surrogate /
        # out-of-range code points are dropped before the lookup.
        assert metrics == {"A": 0.5}, metrics
    finally:
        F._HMTX_CACHE.pop(fake_path, None)


@pytest.mark.skipif(REAL_FONT is None, reason="no system font resolvable")
def test_text_width_pt_uses_real_metrics():
    """text_width_pt sums the font's advances, per segment size."""
    metrics = F._load_hmtx(REAL_FONT)
    assert F.text_width_pt("1111", 12, metrics) == round(
        sum(metrics["1"] for _ in range(4)) * 12.0, 2)
    # The model path is untouched: four digits at 0.5 em and 12 pt is 24 pt.
    assert F.text_width_pt("1111", 12, None) == 24.0


@pytest.mark.skipif(REAL_FONT is None, reason="no system font resolvable")
def test_variant_widths_use_real_metrics():
    """variant_widths keeps routing hmtx_data through every segment."""
    metrics = F._load_hmtx(REAL_FONT)
    segments = [("field", "PAGE", 12.0), ("text", "A", 12.0)]
    with_metrics = F.variant_widths(segments, metrics)
    with_model = F.variant_widths(segments, None)
    for digits in ("1", "12", "123"):
        expected = round(
            F.text_width_pt(digits, 12.0, metrics)
            + F.text_width_pt("A", 12.0, metrics), 2)
        assert with_metrics[digits] == expected
    # "A" is wider than the 0.5 em model in every candidate font, so the
    # hmtx-backed line has to come out strictly longer.
    assert with_metrics["123"] > with_model["123"]


@pytest.mark.skipif(REAL_FONT is None, reason="no system font resolvable")
def test_char_absent_from_font_falls_back_to_model():
    """A character the font does not map still gets the model estimate."""
    metrics = F._load_hmtx(REAL_FONT)
    missing = "\U0001F600"  # emoji: no candidate font ships this glyph
    assert missing not in metrics
    assert F.char_em(missing, metrics) == F.char_em(missing, None)


# ---- .ttc collections (P35-C follow-up) ------------------------------------
#
# ``TTFont(path)`` raises ``TTLibFileIsCollectionError`` on a .ttc and the old
# ``except Exception`` turned that into ``None`` - so SimSun / Microsoft YaHei,
# the fonts Chinese documents actually use, never produced metrics at all.
# Face selection matches the requested family against name IDs 1 / 4 / 16.

def _collection_font(family):
    """``(path, metrics)`` for an installed .ttc *family*, or ``(None, None)``."""
    path = F._find_system_font(family)
    if not path or not path.lower().endswith(".ttc"):
        return None, None
    metrics = F._load_hmtx(path, family)
    return (path, metrics) if metrics else (None, None)


SIMSUN = _collection_font("SimSun")
NSIMSUN = _collection_font("NSimSun")


@pytest.mark.parametrize("family", ["SimSun", "Microsoft YaHei"])
def test_ttc_collection_font_is_not_mistaken_for_a_failure(family):
    """A .ttc loads (non-None) and covers CJK and full-width punctuation."""
    path, metrics = _collection_font(family)
    if metrics is None:
        pytest.skip(f"{family} (.ttc) not loadable on this machine")
    assert path.lower().endswith(".ttc")
    assert len(metrics) > 1000, f"{len(metrics)} characters from {family}"
    assert "中" in metrics, f"中 missing from {family}"
    assert 0.9 <= metrics["中"] <= 1.1, metrics["中"]
    for ch in ("，", "　"):
        assert ch in metrics, f"{ch!r} missing from {family}"


@pytest.mark.skipif(SIMSUN[0] is None or NSIMSUN[0] is None,
                    reason="simsun.ttc with both faces not available")
def test_ttc_face_selected_by_family():
    """simsun.ttc holds SimSun + NSimSun; the requested family picks the face."""
    path, simsun = SIMSUN
    _ns_path, nsimsun = NSIMSUN
    info_simsun = F._HMTX_FACE_INFO[f"{path}|simsun"]
    info_nsimsun = F._HMTX_FACE_INFO[f"{path}|nsimsun"]
    assert (info_simsun["face_index"], info_simsun["chosen_by"]) == (0, "family")
    assert (info_nsimsun["face_index"], info_nsimsun["chosen_by"]) == (1, "family")
    assert info_simsun["faces"] == 2
    # Same Song family, so every advance matches (measured: 0 of 28849 differ).
    assert set(simsun) == set(nsimsun)
    assert all(simsun[ch] == nsimsun[ch] for ch in simsun)


@pytest.mark.skipif(SIMSUN[0] is None, reason="simsun.ttc not available")
def test_ttc_unknown_family_falls_back_to_first_face():
    """A collection with no matching face still loads, as face 0."""
    path = SIMSUN[0]
    metrics = F._load_hmtx(path, "NoSuchFamily P35C")
    assert metrics, f"{path} produced no metrics via the face-0 fallback"
    info = F._HMTX_FACE_INFO[f"{path}|nosuchfamily p35c"]
    assert (info["face_index"], info["chosen_by"]) == (0, "first")
    assert "中" in metrics
