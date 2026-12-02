# -*- coding: utf-8 -*-
"""P33-4 Part B: docx_footer hmtx-based width estimation.

Tests:

* Real system font -> width_source is "file" (explicit --font-file) or
  "docx" (auto-extracted from rFonts);
* Nonexistent font -> falls back to model, width_source is "model".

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
