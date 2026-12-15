# -*- coding: utf-8 -*-
"""P47 numbering-order: pin the documented ``--index`` order.

Audit defect: the docs promised XML document order, while
``iter_paragraphs`` yields every body paragraph before any table-cell
paragraph.  P47 keeps that existing order for compatibility and aligns the
wording instead.  Fixture XML order is A (body) -> T (table) -> B (body);
the index order is A, B, T.
"""
from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

SKILL = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL / "scripts"
SCRIPT = SCRIPTS / "docx_numbering.py"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx_numbering import iter_paragraphs  # noqa: E402


def run_numbering(*args) -> subprocess.CompletedProcess:
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
    return subprocess.run(
        [sys.executable, str(SCRIPT), *map(str, args)],
        capture_output=True, text=True, encoding="utf-8", env=env,
        check=False,
    )


def atb_document():
    """Body A, then a one-cell table T, then body B: XML order A, T, B."""
    doc = Document()
    doc.add_paragraph("A-before-table")
    table = doc.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "T-table-cell"
    doc.add_paragraph("B-after-table")
    return doc


def has_numpr(paragraph) -> bool:
    pPr = paragraph._p.pPr
    return pPr is not None and pPr.find(qn("w:numPr")) is not None


def test_iter_paragraphs_yields_body_then_table_cells_not_xml_order():
    doc = atb_document()
    body_tags = [child.tag.rsplit("}", 1)[-1] for child in doc.element.body]
    assert body_tags[:3] == ["p", "tbl", "p"]  # XML document order A, T, B

    assert [p.text for p in iter_paragraphs(doc)] == [
        "A-before-table", "B-after-table", "T-table-cell"]


def test_apply_index_1_hits_b_after_table_not_a_or_t(tmp_path):
    base = tmp_path / "atb.docx"
    atb_document().save(str(base))

    numbered = tmp_path / "numbered.docx"
    cp = run_numbering("define", base, "-o", numbered)
    assert cp.returncode == 0, cp.stderr
    assert cp.stderr == ""
    num_id = json.loads(cp.stdout)["numId"]

    out = tmp_path / "applied.docx"
    cp = run_numbering("apply", numbered, "--index", "1",
                       "--num-id", str(num_id), "-o", out)
    assert cp.returncode == 0, cp.stderr
    result = json.loads(cp.stdout)
    assert result["ok"] is True
    assert result["applied"] == 1
    assert result["first_text"] == "B-after-table"
    # P46 warning still reports the three counted paragraphs.
    assert "total 3 = body 2 + table 1" in cp.stderr

    reloaded = Document(str(out))
    assert [p.text for p in reloaded.paragraphs] == [
        "A-before-table", "B-after-table"]
    table = reloaded.tables[0]
    assert [p.text for p in table.cell(0, 0).paragraphs] == ["T-table-cell"]

    a_tagged = has_numpr(reloaded.paragraphs[0])
    b_tagged = has_numpr(reloaded.paragraphs[1])
    t_tagged = has_numpr(table.cell(0, 0).paragraphs[0])
    assert (a_tagged, b_tagged, t_tagged) == (False, True, False)


@pytest.mark.parametrize("sub", ["apply", "detach", "restart"])
def test_index_help_documents_body_then_table_order(sub):
    cp = run_numbering(sub, "--help")
    assert cp.returncode == 0, cp.stderr
    normalized = " ".join(cp.stdout.split())
    assert "--index" in normalized
    assert "all body paragraphs are counted first" in normalized
    assert "table-cell paragraphs in table traversal order" in normalized
    assert "not XML document order" in normalized
    assert "indices include both body and table paragraphs" in normalized
    lower = normalized.lower()
    assert "body paragraph index" not in lower
    assert "body paragraphs only" not in lower
