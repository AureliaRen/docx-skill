# -*- coding: utf-8 -*-
"""Runs enumerate every real table cell.

Fixtures are created with python-docx's public API, written to disk, and
reopened.  Stable per-cell expectations are checked against text/blocks and
the --runs CLI.  The pressure cases deliberately churn proxies and allocations
so an id-based dedupe key that forgets its temporary proxies is exposed."""
from __future__ import annotations

import gc
import json
import os
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.shared import Pt, RGBColor

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_read as R  # noqa: E402


def _table_records(doc):
    return [record for record in R.extract_runs(doc)["paragraphs"]
            if record["path"] != "body"]


def _one_table_rows(doc):
    tables = [block["rows"] for block in R.extract_blocks(doc)
              if block["type"] == "table"]
    assert len(tables) == 1
    return tables[0]


def _cli_runs(path):
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1",
               PYTHONDONTWRITEBYTECODE="1")
    proc = subprocess.run(
        [sys.executable, "-B", "-X", "utf8", str(SCRIPTS / "docx_read.py"),
         str(path), "--runs"],
        capture_output=True, text=True, encoding="utf-8", env=env, check=False)
    assert proc.returncode == 0, (proc.returncode, proc.stderr, proc.stdout)
    return json.loads(proc.stdout)


def test_plain_2x2_real_docx_matches_text_blocks_and_cli(tmp_path):
    path = tmp_path / "plain-2x2.docx"
    expected = [["A1", "B1"], ["A2", "B2"]]
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    for r in range(2):
        for c in range(2):
            table.cell(r, c).text = expected[r][c]
    doc.save(str(path))

    reopened = Document(str(path))
    text = R.extract_text(reopened)
    records = _table_records(reopened)
    assert text["tables"] == [expected]
    assert _one_table_rows(reopened) == expected
    assert [(rec["path"], rec["text"], rec["table_path"])
            for rec in records] == [
        ("table[0].r0.c0", "A1", [[0, 0, 0]]),
        ("table[0].r0.c1", "B1", [[0, 0, 1]]),
        ("table[0].r1.c0", "A2", [[0, 1, 0]]),
        ("table[0].r1.c1", "B2", [[0, 1, 1]]),
    ]
    assert [rec["runs"][0]["text"] for rec in records] == [
        "A1", "B1", "A2", "B2"]
    cli = _cli_runs(path)
    assert [(rec["path"], rec["text"]) for rec in cli["paragraphs"]
            if rec["path"] != "body"] == [
        ("table[0].r0.c0", "A1"), ("table[0].r0.c1", "B1"),
        ("table[0].r1.c0", "A2"), ("table[0].r1.c1", "B2"),
    ]


def test_larger_non_square_table_reconciles_every_cell(tmp_path):
    rows, cols = 5, 7
    expected = [[f"R{r + 1}C{c + 1}-CELL" for c in range(cols)]
                for r in range(rows)]
    path = tmp_path / "wide-table.docx"
    doc = Document()
    table = doc.add_table(rows=rows, cols=cols)
    for r in range(rows):
        for c in range(cols):
            table.cell(r, c).text = expected[r][c]
    doc.save(str(path))

    reopened = Document(str(path))
    assert R.extract_text(reopened)["tables"] == [expected]
    assert _one_table_rows(reopened) == expected
    flattened = [value for row in expected for value in row]
    for _ in range(3):
        records = _table_records(reopened)
        assert [rec["text"] for rec in records] == flattened
        assert len(records) == rows * cols
        grid = [[None] * cols for _ in range(rows)]
        for rec in records:
            [(t, r, c)] = rec["table_path"]
            assert t == 0 and grid[r][c] is None
            assert rec["path"] == f"table[{t}].r{r}.c{c}"
            assert rec["runs"][0]["text"] == rec["text"]
            grid[r][c] = rec["text"]
        assert grid == expected


def test_repeated_enumeration_survives_gc_and_allocation_pressure(tmp_path):
    rows, cols = 4, 5
    expected = [[f"P{r}{c}" for c in range(cols)] for r in range(rows)]
    flattened = [value for row in expected for value in row]
    path = tmp_path / "pressure.docx"
    doc = Document()
    table = doc.add_table(rows=rows, cols=cols)
    for r in range(rows):
        for c in range(cols):
            table.cell(r, c).text = expected[r][c]
    doc.save(str(path))

    was_enabled = gc.isenabled()
    gc.enable()
    try:
        doc = Document(str(path))
        for round_no in range(36):
            if round_no % 6 == 0:
                doc = Document(str(path))
            if round_no % 3 == 0:
                gc.collect()
            elif round_no % 3 == 1:
                transient = [{"round": round_no, "values": [j, j + 1, j + 2]}
                             for j in range(1500)]
                del transient
            got = [rec["text"] for rec in _table_records(doc)]
            assert got == flattened, f"GC-enabled round {round_no}"

        gc.disable()
        for round_no in range(36):
            if round_no % 7 == 0:
                doc = Document(str(path))
            if round_no % 2 == 0:
                transient = [{"round": round_no, "payload": "x" * 24}
                             for j in range(1200)]
                del transient
            got = [rec["text"] for rec in _table_records(doc)]
            assert got == flattened, f"GC-disabled round {round_no}"
    finally:
        if was_enabled:
            gc.enable()


def test_mixed_format_runs_and_multiple_paragraphs_are_preserved(tmp_path):
    path = tmp_path / "formatted-table.docx"
    doc = Document()
    table = doc.add_table(rows=3, cols=4)
    first = table.cell(0, 0).paragraphs[0]
    r1 = first.add_run("Ab")
    r1.bold = True
    r1.italic = True
    r1.font.size = Pt(14)
    r1.font.name = "Consolas"
    r1.font.color.rgb = RGBColor(0x12, 0x34, 0xAB)
    r1.font.highlight_color = WD_COLOR_INDEX.YELLOW
    r2 = first.add_run("C2")
    r2.font.subscript = True
    r3 = first.add_run("D3")
    r3.font.superscript = True
    second = table.cell(0, 0).add_paragraph()
    r4 = second.add_run("second")
    r4.font.size = Pt(9)

    others = {}
    for r in range(3):
        for c in range(4):
            if (r, c) == (0, 0):
                continue
            token = f"F{r}{c}"
            others[(r, c)] = token
            table.cell(r, c).text = token
    doc.save(str(path))

    reopened = Document(str(path))
    text_rows = R.extract_text(reopened)["tables"][0]
    assert text_rows[0][0] == "AbC2D3\nsecond"
    assert _one_table_rows(reopened) == text_rows
    for (r, c), token in others.items():
        assert text_rows[r][c] == token

    for _ in range(4):
        records = _table_records(reopened)
        pairs = [(rec["path"], rec["text"]) for rec in records]
        expected_pairs = [("table[0].r0.c0", "AbC2D3"),
                          ("table[0].r0.c0", "second")]
        for r in range(3):
            for c in range(4):
                if (r, c) != (0, 0):
                    expected_pairs.append(
                        (f"table[0].r{r}.c{c}", others[(r, c)]))
        assert pairs == expected_pairs
        rich, second_rec = records[0], records[1]
        assert rich["mixed_format"] is True
        assert rich["runs"] == [
            {"text": "Ab", "vert_align": None, "bold": True,
             "italic": True, "size_pt": 14.0, "font": "Consolas",
             "highlight": "yellow", "color": "1234AB",
             "is_field": False, "is_drawing": False},
            {"text": "C2", "vert_align": "subscript", "bold": None,
             "italic": None, "size_pt": None, "font": None,
             "highlight": None, "color": None,
             "is_field": False, "is_drawing": False},
            {"text": "D3", "vert_align": "superscript", "bold": None,
             "italic": None, "size_pt": None, "font": None,
             "highlight": None, "color": None,
             "is_field": False, "is_drawing": False},
        ]
        assert second_rec["mixed_format"] is False
        assert second_rec["runs"][0]["text"] == "second"
        assert second_rec["runs"][0]["size_pt"] == 9.0


def test_merged_cells_once_while_text_grid_repeats_spans(tmp_path):
    path = tmp_path / "merged.docx"
    doc = Document()
    table = doc.add_table(rows=3, cols=3)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "H"
    table.cell(0, 2).text = "C03"
    table.cell(1, 0).merge(table.cell(2, 0)).text = "V"
    for r, c, value in [(1, 1, "C11"), (1, 2, "C12"),
                        (2, 1, "C21"), (2, 2, "C22")]:
        table.cell(r, c).text = value
    doc.save(str(path))

    reopened = Document(str(path))
    expected_grid = [["H", "H", "C03"],
                     ["V", "C11", "C12"],
                     ["V", "C21", "C22"]]
    assert R.extract_text(reopened)["tables"] == [expected_grid]
    assert _one_table_rows(reopened) == expected_grid
    expected_records = [
        ("table[0].r0.c0", "H"),
        ("table[0].r0.c2", "C03"),
        ("table[0].r1.c0", "V"),
        ("table[0].r1.c1", "C11"),
        ("table[0].r1.c2", "C12"),
        ("table[0].r2.c1", "C21"),
        ("table[0].r2.c2", "C22"),
    ]
    for _ in range(12):
        records = _table_records(reopened)
        pairs = [(rec["path"], rec["text"]) for rec in records]
        assert pairs == expected_records
        assert [rec["text"] for rec in records].count("H") == 1
        assert [rec["text"] for rec in records].count("V") == 1
    canonical = {reopened.tables[0].cell(r, c)._tc.getroottree().getpath(
        reopened.tables[0].cell(r, c)._tc)
        for r in range(3) for c in range(3)}
    assert len(canonical) == len(expected_records)


def test_nested_table_outer_and_inner_cells_enumerated_once(tmp_path):
    path = tmp_path / "nested.docx"
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "OUT00"
    table.cell(0, 1).text = "OUT01"
    table.cell(1, 0).text = "OUT10"
    table.cell(1, 1).text = "OUT11"
    inner = table.cell(0, 0).add_table(rows=2, cols=2)
    inner.cell(0, 0).text = "N00"
    inner.cell(0, 1).text = "N01"
    inner.cell(1, 0).text = "N10"
    inner.cell(1, 1).text = "N11"
    doc.save(str(path))

    reopened = Document(str(path))
    expected_grid = [["OUT00\nN00\nN01\nN10\nN11", "OUT01"],
                     ["OUT10", "OUT11"]]
    assert R.extract_text(reopened)["tables"] == [expected_grid]
    assert _one_table_rows(reopened) == expected_grid
    expected_records = [
        ("table[0].r0.c0", "OUT00"),
        ("table[0].r0.c0", ""),
        ("table[0].r0.c0 > table[0].r0.c0", "N00"),
        ("table[0].r0.c0 > table[0].r0.c1", "N01"),
        ("table[0].r0.c0 > table[0].r1.c0", "N10"),
        ("table[0].r0.c0 > table[0].r1.c1", "N11"),
        ("table[0].r0.c1", "OUT01"),
        ("table[0].r1.c0", "OUT10"),
        ("table[0].r1.c1", "OUT11"),
    ]
    for _ in range(12):
        records = _table_records(reopened)
        pairs = [(rec["path"], rec["text"]) for rec in records]
        assert pairs == expected_records
        assert len({rec["path"] for rec in records if rec["text"]}) == 8


def test_nested_table_in_merged_cell_is_not_repeated(tmp_path):
    path = tmp_path / "merged-nested.docx"
    doc = Document()
    table = doc.add_table(rows=2, cols=3)
    merged = table.cell(0, 0).merge(table.cell(0, 1))
    merged.text = "MERGED"
    inner = merged.add_table(rows=1, cols=2)
    inner.cell(0, 0).text = "IN0"
    inner.cell(0, 1).text = "IN1"
    table.cell(0, 2).text = "TOP2"
    table.cell(1, 0).text = "B0"
    table.cell(1, 1).text = "B1"
    table.cell(1, 2).text = "B2"
    doc.save(str(path))

    reopened = Document(str(path))
    text_rows = R.extract_text(reopened)["tables"][0]
    assert text_rows[0][0] == text_rows[0][1] == "MERGED\nIN0\nIN1"
    assert text_rows[0][2] == "TOP2"
    assert text_rows[1] == ["B0", "B1", "B2"]
    assert _one_table_rows(reopened) == text_rows
    for _ in range(12):
        records = _table_records(reopened)
        values = [rec["text"] for rec in records if rec["text"]]
        assert values == ["MERGED", "IN0", "IN1", "TOP2", "B0", "B1", "B2"]
        nested_paths = [rec["path"] for rec in records
                        if " > " in rec["path"] and rec["text"]]
        assert nested_paths == [
            "table[0].r0.c0 > table[0].r0.c0",
            "table[0].r0.c0 > table[0].r0.c1",
        ]
