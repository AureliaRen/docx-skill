# -*- coding: utf-8 -*-
"""P46 numbering: define rPr fonts (#7) and --index table-basis warning (#1)."""
from __future__ import annotations

import argparse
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
from docx_numbering import LVL_CHILD_ORDER, cmd_define  # noqa: E402


def run_numbering(*args) -> subprocess.CompletedProcess:
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
    return subprocess.run(
        [sys.executable, str(SCRIPT), *map(str, args)],
        capture_output=True, text=True, encoding="utf-8", env=env,
        check=False,
    )


def local(tag: str) -> str:
    return tag.split("}")[-1]


def define_args(**overrides) -> argparse.Namespace:
    base = dict(text="%1.", fmt="decimal", start=1, jc="left",
                indent_left=0, hanging=0, font=None, east_asia_font=None)
    base.update(overrides)
    return argparse.Namespace(**base)


def lvl_for(doc, result):
    root = doc.part.numbering_part.element
    for abs_el in root.findall(qn("w:abstractNum")):
        if abs_el.get(qn("w:abstractNumId")) == str(result["abstractNumId"]):
            lvl = abs_el.find(qn("w:lvl"))
            assert lvl is not None
            return lvl
    raise AssertionError(f"abstractNum {result['abstractNumId']} not found")


def rfonts_attrs(lvl) -> dict[str, str]:
    rpr = lvl.find(qn("w:rPr"))
    assert rpr is not None
    assert [local(c.tag) for c in rpr] == ["rFonts"]
    rfonts = rpr.find(qn("w:rFonts"))
    assert rfonts is not None
    return {local(k): v for k, v in rfonts.attrib.items()}


def make_docx(path: Path, with_table: bool) -> tuple[int, int]:
    """Create a docx and return (body_count, table_paragraph_count)."""
    doc = Document()
    for i in range(3 if with_table else 4):
        doc.add_paragraph(f"body {i}")
    table_count = 0
    if with_table:
        table = doc.add_table(rows=2, cols=2)
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                cell.text = f"cell {ri},{ci}"
        table.cell(0, 0).add_paragraph("cell extra")
        table_count = 5  # 4 cells + 1 extra paragraph inside a cell
    doc.save(str(path))
    return len(doc.paragraphs), table_count


def define_numbering(src: Path, out: Path) -> tuple[dict, Path]:
    cp = run_numbering("define", src, "--text", "[%1]", "-o", out)
    assert cp.returncode == 0, cp.stderr
    assert cp.stderr == ""
    return json.loads(cp.stdout), out


# ---------------------------------------------------------------------------
# #7 define writes rPr/rFonts in CT_Lvl schema order
# ---------------------------------------------------------------------------
def test_define_default_writes_rpr_after_ppr_in_schema_order():
    doc = Document()
    doc.add_paragraph("hello")
    result = cmd_define(doc, define_args(indent_left=425, hanging=425))
    assert result["rPr"] is True
    assert result["font"] is None
    assert result["east_asia_font"] is None
    assert result["rFonts"] == {"hint": "default"}

    lvl = lvl_for(doc, result)
    tags = [local(c.tag) for c in lvl]
    assert tags == ["start", "numFmt", "lvlText", "lvlJc", "pPr", "rPr"]
    assert tags.index("rPr") > tags.index("pPr")
    ranks = [LVL_CHILD_ORDER.index(t) for t in tags]
    assert ranks == sorted(ranks)
    assert rfonts_attrs(lvl) == {"hint": "default"}


def test_define_without_indent_omits_ppr_and_keeps_rpr_last():
    doc = Document()
    doc.add_paragraph("hello")
    result = cmd_define(doc, define_args(indent_left=0, hanging=0))
    lvl = lvl_for(doc, result)
    tags = [local(c.tag) for c in lvl]
    assert tags == ["start", "numFmt", "lvlText", "lvlJc", "rPr"]
    assert lvl.find(qn("w:pPr")) is None
    ranks = [LVL_CHILD_ORDER.index(t) for t in tags]
    assert ranks == sorted(ranks)
    assert rfonts_attrs(lvl) == {"hint": "default"}


def test_define_font_sets_all_four_font_slots():
    doc = Document()
    doc.add_paragraph("hello")
    result = cmd_define(
        doc, define_args(indent_left=425, hanging=425,
                         font="Times New Roman"))
    assert result["rPr"] is True
    assert result["font"] == "Times New Roman"
    expected = {
        "hint": "default", "ascii": "Times New Roman",
        "hAnsi": "Times New Roman", "eastAsia": "Times New Roman",
        "cs": "Times New Roman",
    }
    assert result["rFonts"] == expected
    lvl = lvl_for(doc, result)
    assert rfonts_attrs(lvl) == expected
    tags = [local(c.tag) for c in lvl]
    assert tags[-2:] == ["pPr", "rPr"]


def test_define_east_asia_font_only_and_override():
    doc = Document()
    doc.add_paragraph("hello")
    only_ea = cmd_define(doc, define_args(east_asia_font="宋体"))
    assert only_ea["font"] is None
    assert only_ea["east_asia_font"] == "宋体"
    assert rfonts_attrs(lvl_for(doc, only_ea)) == {
        "hint": "default", "eastAsia": "宋体"}

    both = cmd_define(doc, define_args(font="Times New Roman",
                                       east_asia_font="宋体"))
    assert rfonts_attrs(lvl_for(doc, both)) == {
        "hint": "default", "ascii": "Times New Roman",
        "hAnsi": "Times New Roman", "eastAsia": "宋体",
        "cs": "Times New Roman",
    }


def test_define_help_documents_font_flags():
    cp = run_numbering("define", "--help")
    assert cp.returncode == 0, cp.stderr
    assert "--font" in cp.stdout
    assert "--east-asia-font" in cp.stdout
    assert "ascii" in cp.stdout and "eastAsia" in cp.stdout


# ---------------------------------------------------------------------------
# #1 --index table-basis warning on apply / detach / restart
# ---------------------------------------------------------------------------
@pytest.mark.parametrize("cmd", ["apply", "detach", "restart"])
def test_index_on_table_document_warns_with_exact_counts(tmp_path, cmd):
    src = tmp_path / "src.docx"
    body, table = make_docx(src, with_table=True)
    total = body + table
    payload, numbered = define_numbering(src, tmp_path / "numbered.docx")

    out = tmp_path / f"{cmd}.docx"
    argv = [cmd, numbered, "--index", "0:2", "-o", out]
    if cmd in ("apply", "restart"):
        argv += ["--num-id", str(payload["numId"])]
    cp = run_numbering(*argv)
    assert cp.returncode == 0, cp.stderr
    lines = [ln for ln in cp.stderr.splitlines() if ln.strip()]
    assert len(lines) == 1, cp.stderr
    warn = lines[0]
    assert "warning" in warn.lower()
    assert "iter_paragraphs" in warn
    assert "docx_crossref" in warn
    assert f"total {total} = body {body} + table {table}" in warn
    assert f"only body paragraphs ({body})" in warn
    assert "misaligned" in warn
    assert out.is_file()
    assert json.loads(cp.stdout)["ok"] is True


@pytest.mark.parametrize("cmd", ["apply", "detach", "restart"])
def test_index_without_tables_keeps_stderr_empty(tmp_path, cmd):
    src = tmp_path / "src.docx"
    body, table = make_docx(src, with_table=False)
    assert table == 0
    payload, numbered = define_numbering(src, tmp_path / "numbered.docx")

    out = tmp_path / f"{cmd}.docx"
    argv = [cmd, numbered, "--index", "0:2", "-o", out]
    if cmd in ("apply", "restart"):
        argv += ["--num-id", str(payload["numId"])]
    cp = run_numbering(*argv)
    assert cp.returncode == 0, cp.stderr
    assert cp.stderr == ""
    assert out.is_file()
    assert json.loads(cp.stdout)["ok"] is True


def test_non_index_selector_on_table_document_does_not_warn(tmp_path):
    src = tmp_path / "src.docx"
    make_docx(src, with_table=True)
    payload, numbered = define_numbering(src, tmp_path / "numbered.docx")
    out = tmp_path / "styled.docx"
    cp = run_numbering("apply", numbered, "--style", "Normal",
                       "--num-id", str(payload["numId"]), "-o", out)
    assert cp.returncode == 0, cp.stderr
    assert cp.stderr == ""
    assert json.loads(cp.stdout)["ok"] is True
    assert out.is_file()
