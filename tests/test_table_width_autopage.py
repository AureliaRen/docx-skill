# -*- coding: utf-8 -*-
"""P33-4 Part A: ``table_width check`` auto-detects page width from sectPr.

When ``--page-width`` is omitted, the script now reads ``<w:sectPr>`` to
determine the text-block width (pgSz - left margin - right margin).  Three
fixtures cover the contract:

* normal sectPr → auto-detected value matches expected ±0.5 mm;
* no sectPr → overflow stays null, exit 0 (backward compatible);
* multi-section → first usable section wins;
* explicit ``--page-width`` overrides auto-detection.
"""
from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
SCRIPT = SCRIPTS / "table_width.py"

_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def run_cli(argv):
    return subprocess.run([sys.executable, str(SCRIPT), *argv],
                          capture_output=True, text=True,
                          encoding="utf-8", errors="replace")


def unpacked(tmp_path, xml, name="up"):
    d = tmp_path / name / "word"
    d.mkdir(parents=True)
    (d / "document.xml").write_text(xml, encoding="utf-8")
    return tmp_path / name


def cell(w):
    return ('<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="%d"/></w:tcPr>'
            '<w:p/></w:tc>' % w)


def table_xml(widths):
    grid = "".join('<w:gridCol w:w="%d"/>' % w for w in widths)
    cells = "".join(cell(w) for w in widths)
    return ('<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="0"/>'
            '<w:tblLayout w:type="fixed"/></w:tblPr>'
            '<w:tblGrid>%s</w:tblGrid>'
            '<w:tr>%s</w:tr></w:tbl>' % (grid, cells))


# A4: 11906 dxa wide, margins 1800+1800 → text = 8306 dxa = 14.65 cm
A4_SECTPR = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
             '<w:pgMar w:left="1800" w:right="1800"'
             ' w:top="1440" w:bottom="1440"/></w:sectPr>')

# Letter: 12240 dxa wide, margins 1440+1440 → text = 9360 dxa = 16.51 cm
LETTER_SECTPR = ('<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
                 '<w:pgMar w:left="1440" w:right="1440"'
                 ' w:top="1440" w:bottom="1440"/></w:sectPr>')

TABLE_3COL = table_xml([2835, 2835, 2835])  # 15.00 cm total


def doc_with_sectpr(table, sectpr):
    return ('<w:document %s><w:body>%s%s</w:body></w:document>'
            % (_NS, table, sectpr))


def doc_without_sectpr(table):
    return '<w:document %s><w:body>%s</w:body></w:document>' % (_NS, table)


# ---- 1. Normal sectPr auto-detection ------------------------------------

def test_auto_detect_a4_page_width(tmp_path):
    """A4 with 3.17cm margins → text block ≈ 14.65 cm.

    The 15.00 cm table overflows a 14.65 cm text block, so exit code is 1
    (the ``check`` convention: a finding is not a crash).
    """
    up = unpacked(tmp_path, doc_with_sectpr(TABLE_3COL, A4_SECTPR), "a4")
    proc = run_cli(["check", str(up), "--json"])
    assert proc.returncode == 1, proc.stderr
    report = json.loads(proc.stdout)
    assert report["page_width_source"] == "document"
    assert report["page_width_given"] is True
    assert report["page_width_cm"] == pytest.approx(14.65, abs=0.05)
    assert report["tables"][0]["overflow"] is True
    assert report["tables"][0]["overflow_by_cm"] == pytest.approx(0.35, abs=0.05)


def test_auto_detect_letter_page_width(tmp_path):
    """Letter with 1-inch margins → text block ≈ 16.51 cm."""
    up = unpacked(tmp_path, doc_with_sectpr(TABLE_3COL, LETTER_SECTPR), "ltr")
    proc = run_cli(["check", str(up), "--json"])
    assert proc.returncode == 0, proc.stderr
    report = json.loads(proc.stdout)
    assert report["page_width_source"] == "document"
    assert report["page_width_cm"] == pytest.approx(16.51, abs=0.05)
    # 15.00 cm table fits in 16.51 cm → no overflow
    assert report["tables"][0]["overflow"] is False


# ---- 2. No sectPr → backward compatible --------------------------------

def test_no_sectpr_keeps_null_overflow(tmp_path):
    """Without sectPr and without --page-width, overflow stays null + exit 0."""
    up = unpacked(tmp_path, doc_without_sectpr(TABLE_3COL), "nosect")
    proc = run_cli(["check", str(up), "--json"])
    assert proc.returncode == 0, proc.stderr
    report = json.loads(proc.stdout)
    assert report["page_width_source"] is None
    assert report["page_width_given"] is False
    assert report["page_width_cm"] is None
    assert report["tables"][0]["overflow"] is None


# ---- 3. Multi-section → first usable section wins ----------------------

def test_multi_section_uses_first(tmp_path):
    """Two sections: A4 first, letter second → auto uses A4 (14.65 cm)."""
    # Section break in pPr + body-level sectPr
    body = ('<w:p><w:pPr>%s</w:pPr></w:p>' % A4_SECTPR
            + TABLE_3COL
            + LETTER_SECTPR)
    xml = '<w:document %s><w:body>%s</w:body></w:document>' % (_NS, body)
    up = unpacked(tmp_path, xml, "multi")
    proc = run_cli(["check", str(up), "--json"])
    report = json.loads(proc.stdout)
    assert report["page_width_source"] == "document"
    assert report["page_width_cm"] == pytest.approx(14.65, abs=0.05)


# ---- 4. Explicit --page-width overrides auto-detection ------------------

def test_explicit_overrides_auto(tmp_path):
    """--page-width 16 must beat the auto-detected 14.65 cm."""
    up = unpacked(tmp_path, doc_with_sectpr(TABLE_3COL, A4_SECTPR), "ovr")
    proc = run_cli(["check", str(up), "--page-width", "16", "--json"])
    assert proc.returncode == 0, proc.stderr
    report = json.loads(proc.stdout)
    assert report["page_width_source"] == "explicit"
    assert report["page_width_cm"] == pytest.approx(16.0)
    # 15.00 cm fits in 16.00 cm
    assert report["tables"][0]["overflow"] is False
