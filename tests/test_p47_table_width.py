# -*- coding: utf-8 -*-
"""P47 table-width regressions: merged-cell sync + finite-positive width args.

Defect A — ``table_width.py sync`` on a table whose first row has a
``gridSpan`` cell used to emit one ``v / span`` entry for the merged cell and
then pad the short list with its last value.  A 3-column table with widths
[3000, 3000, 1000] silently became [3000, 1000, 1000] / tblW 5000.

Defect B — ``--content-width`` and ``--widths`` accepted 0 / negatives and
crashed with a traceback on nan / inf.  Both now fail as one-line exit-2
usage errors before the document is read or written.
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

from docx_utils import ET, wtag, cm_to_dxa  # noqa: E402
import table_width as tw  # noqa: E402

SCRIPT = SCRIPTS / "table_width.py"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS


# --------------------------------------------------------------------- helpers
def cell_xml(w=None, span=1, typ="dxa"):
    """One ``w:tc``; ``w=None`` omits ``tcW`` entirely."""
    inner = ""
    if w is not None:
        inner += '<w:tcW w:type="%s" w:w="%s"/>' % (typ, w)
    if span > 1:
        inner += '<w:gridSpan w:val="%d"/>' % span
    return "<w:tc><w:tcPr>%s</w:tcPr><w:p/></w:tc>" % inner


def row_xml(*cells):
    return "<w:tr>%s</w:tr>" % "".join(cells)


def table_xml(rows, grid, tbl_w=None, layout="fixed"):
    pr = "<w:tblPr>"
    if tbl_w is not None:
        pr += '<w:tblW w:type="dxa" w:w="%d"/>' % tbl_w
    if layout:
        pr += '<w:tblLayout w:type="%s"/>' % layout
    pr += "</w:tblPr>"
    grid_xml = "<w:tblGrid>%s</w:tblGrid>" % "".join(
        '<w:gridCol w:w="%d"/>' % w for w in grid)
    return "<w:tbl>%s%s%s</w:tbl>" % (pr, grid_xml, "".join(rows))


def doc_xml(*tables):
    return '<w:document xmlns:w="%s"><w:body>%s</w:body></w:document>' % (
        W_NS, "".join(tables))


def unpacked(tmp_path, xml, name="up"):
    d = tmp_path / name / "word"
    d.mkdir(parents=True)
    doc = d / "document.xml"
    doc.write_text(xml, encoding="utf-8")
    return tmp_path / name


def run_cli(*argv):
    return subprocess.run(
        [sys.executable, "-X", "utf8", str(SCRIPT), *map(str, argv)],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        check=False)


def stderr_lines(proc):
    return [ln for ln in proc.stderr.replace("\r", "").split("\n") if ln]


def geometry(unpacked_dir):
    """Read grid / tblW / per-row tcW / layout back from the written XML."""
    root = ET.parse(str(Path(unpacked_dir) / "word" / "document.xml")).getroot()
    tables = []
    for tbl in root.iter(wtag("tbl")):
        grid = [int(gc.get(wtag("w")))
                for gc in tbl.find(wtag("tblGrid")).findall(wtag("gridCol"))]
        tblPr = tbl.find(wtag("tblPr"))
        tblW = tblPr.find(wtag("tblW"))
        layout = tblPr.find(wtag("tblLayout"))
        rows = []
        for tr in tbl.findall(wtag("tr")):
            vals = []
            for tc in tr.findall(wtag("tc")):
                tcW = tc.find(wtag("tcPr")).find(wtag("tcW"))
                vals.append(int(tcW.get(wtag("w"))))
            rows.append(vals)
        tables.append({
            "grid": grid,
            "tblW": int(tblW.get(wtag("w"))) if tblW is not None else None,
            "layout": layout.get(wtag("type")) if layout is not None else None,
            "rows": rows,
        })
    return tables


def tbl_element(*rows, grid=(3000, 3000, 1000), tbl_w=7000, layout="fixed"):
    xml = doc_xml(table_xml(list(rows), grid, tbl_w, layout))
    return ET.fromstring(xml.encode("utf-8")).find(wtag("body")).find(wtag("tbl"))


# =========================================================== Defect A: split
@pytest.mark.parametrize("value,span,expected", [
    (6001, 2, [3001, 3000]),
    (6000, 2, [3000, 3000]),
    (6001, 3, [2001, 2000, 2000]),
    (6002, 3, [2001, 2001, 2000]),
    (1000, 1, [1000]),
])
def test_split_width_exact_and_remainder_first(value, span, expected):
    got = tw._split_width(value, span)
    assert got == expected
    assert all(isinstance(x, int) for x in got)
    assert sum(got) == value


def test_split_width_sum_property_many_values():
    """No twip is lost for any value/span in a broad sweep."""
    for span in range(1, 9):
        for value in range(1, 200):
            parts = tw._split_width(value, span)
            assert len(parts) == span
            assert all(isinstance(x, int) for x in parts)
            assert sum(parts) == value
            if value >= span:
                # Enough twips for every column to get a positive integer.
                assert all(x > 0 for x in parts)
                assert max(parts) - min(parts) <= 1


# ---------------------------------------------- A1: the audit's exact scenario
def test_sync_keeps_gridspan_two_table_widths(tmp_path):
    """First row [span2 tcW=6000, tcW=1000]; grid [3000,3000,1000], tblW 7000."""
    xml = doc_xml(table_xml([
        row_xml(cell_xml(6000, span=2), cell_xml(1000)),
        row_xml(cell_xml(3000), cell_xml(3000), cell_xml(1000)),
    ], grid=[3000, 3000, 1000], tbl_w=7000))
    up = unpacked(tmp_path, xml)
    proc = run_cli("sync", up)
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    g = geometry(up)[0]
    assert g["grid"] == [3000, 3000, 1000]
    assert g["tblW"] == 7000
    assert g["rows"][0] == [6000, 1000]
    assert g["rows"][1] == [3000, 3000, 1000]
    assert g["layout"] == "fixed"


def test_read_tcw_expands_merged_cell_to_grid_columns():
    tbl = tbl_element(row_xml(cell_xml(6000, span=2), cell_xml(1000)))
    assert tw._read_tcw(tbl) == [3000, 3000, 1000]


# --------------------------------------------------------------- A2: span = 3
def test_sync_expands_gridspan_three(tmp_path):
    xml = doc_xml(table_xml([
        row_xml(cell_xml(6001, span=3), cell_xml(1000)),
    ], grid=[1500, 1500, 1500, 1500], tbl_w=6000))
    up = unpacked(tmp_path, xml)
    proc = run_cli("sync", up)
    assert proc.returncode == 0, proc.stderr
    g = geometry(up)[0]
    assert g["grid"] == [2001, 2000, 2000, 1000]
    assert sum(g["grid"]) == 7001
    assert g["tblW"] == 7001
    assert g["rows"][0] == [6001, 1000]


# ------------------------------------------------------- A3: odd widths 6001
def test_sync_odd_merged_width_6001_preserves_every_twip(tmp_path):
    """Only a merged row: the unpinned run 6001 over 2 columns must stay 6001."""
    xml = doc_xml(table_xml([
        row_xml(cell_xml(6001, span=2), cell_xml(1000)),
    ], grid=[3000, 3000, 1000], tbl_w=7000))
    up = unpacked(tmp_path, xml)
    proc = run_cli("sync", up)
    assert proc.returncode == 0, proc.stderr
    g = geometry(up)[0]
    assert g["grid"] == [3001, 3000, 1000]
    assert sum(g["grid"]) == 7001
    assert g["tblW"] == 7001
    assert g["rows"][0] == [6001, 1000]


def test_read_tcw_odd_span_two_returns_integer_parts():
    tbl = tbl_element(row_xml(cell_xml(6001, span=2), cell_xml(1000)))
    got = tw._read_tcw(tbl)
    assert got == [3001, 3000, 1000]
    assert all(isinstance(x, int) for x in got)
    assert sum(got) == 7001


# ---------------------------------------------- A4: multi-row merged columns
def test_sync_multi_row_staggered_merges(tmp_path):
    """Row 1 merges cols 1-2, row 2 merges cols 2-3; both agree on [3000,3000,1000]."""
    xml = doc_xml(table_xml([
        row_xml(cell_xml(6000, span=2), cell_xml(1000)),
        row_xml(cell_xml(3000), cell_xml(4000, span=2)),
        row_xml(cell_xml(3000), cell_xml(3000), cell_xml(1000)),
    ], grid=[2000, 2000, 2000], tbl_w=6000))
    up = unpacked(tmp_path, xml)
    proc = run_cli("sync", up)
    assert proc.returncode == 0, proc.stderr
    g = geometry(up)[0]
    assert g["grid"] == [3000, 3000, 1000]
    assert g["tblW"] == 7000
    assert g["rows"] == [[6000, 1000], [3000, 4000], [3000, 3000, 1000]]


def test_sync_multi_row_same_merged_columns_equal_split(tmp_path):
    """Same merges on every row: the unpinned run is split evenly, remainder first."""
    rows = [row_xml(cell_xml(6001, span=2), cell_xml(4000, span=2)) for _ in range(3)]
    xml = doc_xml(table_xml(rows, grid=[2500, 2500, 2500, 2500], tbl_w=10000))
    up = unpacked(tmp_path, xml)
    proc = run_cli("sync", up)
    assert proc.returncode == 0, proc.stderr
    g = geometry(up)[0]
    assert g["grid"] == [3001, 3000, 2000, 2000]
    assert g["tblW"] == 10001
    assert g["rows"] == [[6001, 4000]] * 3


# ------------------------------------- A5: insufficient / contradictory rows
def test_sync_skips_row_missing_tcw_and_leaves_file_bytes(tmp_path):
    xml = doc_xml(table_xml([
        row_xml(cell_xml(3000), cell_xml(3000), cell_xml(1000)),
        row_xml(cell_xml(3000), cell_xml(None), cell_xml(1000)),
    ], grid=[3000, 3000, 1000], tbl_w=7000))
    up = unpacked(tmp_path, xml)
    doc = up / "word" / "document.xml"
    before = doc.read_bytes()
    proc = run_cli("sync", up)
    assert proc.returncode == 1
    assert proc.stdout == ""
    lines = stderr_lines(proc)
    assert len(lines) == 1 and lines[0].startswith("skip table 1:")
    assert "insufficient" in lines[0]
    assert "Traceback" not in proc.stderr
    assert doc.read_bytes() == before


def test_sync_skips_short_row_instead_of_padding_last_value(tmp_path):
    """The old code padded a short list with its last value; now it skips."""
    xml = doc_xml(table_xml([
        row_xml(cell_xml(3000), cell_xml(3000), cell_xml(1000)),
        row_xml(cell_xml(1500), cell_xml(1500)),
    ], grid=[3000, 3000, 1000], tbl_w=7000))
    up = unpacked(tmp_path, xml)
    doc = up / "word" / "document.xml"
    before = doc.read_bytes()
    proc = run_cli("sync", up)
    assert proc.returncode == 1
    assert proc.stdout == ""
    lines = stderr_lines(proc)
    assert len(lines) == 1
    assert "skip table 1" in lines[0] and "covers 2 of 3" in lines[0]
    assert doc.read_bytes() == before


def test_sync_skips_contradictory_rows(tmp_path):
    xml = doc_xml(table_xml([
        row_xml(cell_xml(3000), cell_xml(3000), cell_xml(1000)),
        row_xml(cell_xml(2000), cell_xml(4000), cell_xml(1000)),
    ], grid=[3000, 3000, 1000], tbl_w=7000))
    up = unpacked(tmp_path, xml)
    doc = up / "word" / "document.xml"
    before = doc.read_bytes()
    proc = run_cli("sync", up)
    assert proc.returncode == 1
    assert proc.stdout == ""
    lines = stderr_lines(proc)
    assert len(lines) == 1
    assert "skip table 1" in lines[0] and "contradictory" in lines[0]
    assert doc.read_bytes() == before


def test_sync_skips_contradiction_caused_by_merged_cell(tmp_path):
    xml = doc_xml(table_xml([
        row_xml(cell_xml(3000), cell_xml(3000), cell_xml(1000)),
        row_xml(cell_xml(5000, span=2), cell_xml(1000)),
    ], grid=[3000, 3000, 1000], tbl_w=7000))
    up = unpacked(tmp_path, xml)
    before = (up / "word" / "document.xml").read_bytes()
    proc = run_cli("sync", up)
    assert proc.returncode == 1
    lines = stderr_lines(proc)
    assert len(lines) == 1 and "contradictory" in lines[0]
    assert (up / "word" / "document.xml").read_bytes() == before


def test_sync_skips_non_positive_tcw(tmp_path):
    xml = doc_xml(table_xml([
        row_xml(cell_xml(3000), cell_xml(0), cell_xml(1000)),
    ], grid=[3000, 3000, 1000], tbl_w=7000))
    up = unpacked(tmp_path, xml)
    before = (up / "word" / "document.xml").read_bytes()
    proc = run_cli("sync", up)
    assert proc.returncode == 1
    lines = stderr_lines(proc)
    assert len(lines) == 1 and "non-positive" in lines[0]
    assert (up / "word" / "document.xml").read_bytes() == before


# ----------------------------------------- A6: grid fallback only when tcW is absent
def test_sync_falls_back_to_grid_when_no_tcw_exists(tmp_path):
    xml = doc_xml(table_xml([
        row_xml(cell_xml(None), cell_xml(None), cell_xml(None)),
    ], grid=[3000, 3000, 1000], tbl_w=6000, layout=None))
    up = unpacked(tmp_path, xml)
    proc = run_cli("sync", up)
    assert proc.returncode == 0, proc.stderr
    g = geometry(up)[0]
    assert g["grid"] == [3000, 3000, 1000]
    assert g["tblW"] == 7000
    assert g["rows"] == [[3000, 3000, 1000]]
    assert g["layout"] == "fixed"


def test_sync_skips_short_grid_fallback_without_padding(tmp_path):
    xml = doc_xml(table_xml([
        row_xml(cell_xml(None), cell_xml(None), cell_xml(None)),
    ], grid=[3000, 3000], tbl_w=6000))
    up = unpacked(tmp_path, xml)
    before = (up / "word" / "document.xml").read_bytes()
    proc = run_cli("sync", up)
    assert proc.returncode == 1
    lines = stderr_lines(proc)
    assert len(lines) == 1 and "no usable widths to sync from" in lines[0]
    assert (up / "word" / "document.xml").read_bytes() == before


def test_sync_applies_good_table_and_skips_bad_one(tmp_path):
    good = table_xml([
        row_xml(cell_xml(6000, span=2), cell_xml(1000)),
    ], grid=[3000, 3000, 1000], tbl_w=7000)
    bad = table_xml([
        row_xml(cell_xml(3000), cell_xml(3000), cell_xml(1000)),
        row_xml(cell_xml(2500), cell_xml(3500), cell_xml(1000)),
    ], grid=[2000, 2000, 2000], tbl_w=6000)
    up = unpacked(tmp_path, doc_xml(good, bad))
    proc = run_cli("sync", up)
    assert proc.returncode == 0
    assert "written:" in proc.stdout
    lines = stderr_lines(proc)
    assert len(lines) == 1 and "skip table 2" in lines[0]
    tables = geometry(up)
    assert tables[0]["grid"] == [3000, 3000, 1000]
    assert tables[0]["tblW"] == 7000
    assert tables[0]["rows"] == [[6000, 1000]]
    # Table 2 was not written by sync: stale grid/tblW and the original tcW stay.
    assert tables[1]["grid"] == [2000, 2000, 2000]
    assert tables[1]["tblW"] == 6000
    assert tables[1]["rows"] == [[3000, 3000, 1000], [2500, 3500, 1000]]


# ============================================== Defect B: finite-positive args
LEGAL_TABLE = table_xml([
    row_xml(cell_xml(2000), cell_xml(2000)),
    row_xml(cell_xml(2000), cell_xml(2000)),
], grid=[2000, 2000], tbl_w=4000, layout=None)


def _bad_fixture(tmp_path, name):
    up = unpacked(tmp_path, doc_xml(LEGAL_TABLE), name)
    return up, up / "word" / "document.xml"


BAD_CONTENT_WIDTHS = [
    "0", "-0", "-2", "nan", "NaN", "inf", "+inf", "-inf",
    "Infinity", "abc", "", " ", "1e309", "0.0001",
]


@pytest.mark.parametrize("bad", BAD_CONTENT_WIDTHS)
def test_auto_bad_content_width_is_exit_2_one_line_and_writes_nothing(tmp_path, bad):
    up, doc = _bad_fixture(tmp_path, "cw_%d" % BAD_CONTENT_WIDTHS.index(bad))
    before = doc.read_bytes()
    proc = run_cli("auto", up, "--content-width=" + bad)
    assert proc.returncode == 2, (bad, proc.stdout, proc.stderr)
    assert proc.stdout == "", "stdout must stay empty on a usage error"
    assert "Traceback" not in proc.stderr
    lines = stderr_lines(proc)
    assert len(lines) == 1, lines
    assert lines[0].startswith("error: --content-width"), lines[0]
    assert doc.read_bytes() == before


def test_auto_negative_content_width_as_separate_argv_token(tmp_path):
    """The exact spelling from the audit: ``--content-width -2``."""
    up, doc = _bad_fixture(tmp_path, "cw_neg_sep")
    before = doc.read_bytes()
    proc = run_cli("auto", up, "--content-width", "-2")
    assert proc.returncode == 2
    assert proc.stdout == ""
    lines = stderr_lines(proc)
    assert len(lines) == 1 and lines[0].startswith("error: --content-width")
    assert "Traceback" not in proc.stderr
    assert doc.read_bytes() == before


def test_auto_content_width_rounding_to_zero_per_column_is_rejected(tmp_path):
    """0.001 cm is 1 dxa in total, but each of 2 columns rounds to 0 dxa."""
    up, doc = _bad_fixture(tmp_path, "cw_tiny")
    before = doc.read_bytes()
    proc = run_cli("auto", up, "--content-width", "0.001")
    assert proc.returncode == 2
    assert proc.stdout == ""
    lines = stderr_lines(proc)
    assert len(lines) == 1 and lines[0].startswith("error: --content-width")
    assert "too small" in lines[0]
    assert "Traceback" not in proc.stderr
    assert doc.read_bytes() == before


BAD_WIDTHS = [
    "0", "0,0", "-2", "-2,-2", "nan", "nan,nan", "inf", "inf,inf",
    "-inf,-inf", "abc", "2.4,abc", "2.4,,abc", "", ",", " , ",
    "0.0001", "2.4,0.0001", "1e309",
]


@pytest.mark.parametrize("bad", BAD_WIDTHS)
def test_set_bad_widths_is_exit_2_one_line_and_writes_nothing(tmp_path, bad):
    up, doc = _bad_fixture(tmp_path, "w_%d" % BAD_WIDTHS.index(bad))
    before = doc.read_bytes()
    proc = run_cli("set", up, "--widths=" + bad)
    assert proc.returncode == 2, (bad, proc.stdout, proc.stderr)
    assert proc.stdout == "", "stdout must stay empty on a usage error"
    assert "Traceback" not in proc.stderr
    lines = stderr_lines(proc)
    assert len(lines) == 1, lines
    assert lines[0].startswith("error: --widths"), lines[0]
    assert doc.read_bytes() == before


def test_set_negative_widths_as_separate_argv_token(tmp_path):
    up, doc = _bad_fixture(tmp_path, "w_neg_sep")
    before = doc.read_bytes()
    proc = run_cli("set", up, "--widths", "-2,-2")
    assert proc.returncode == 2
    assert proc.stdout == ""
    lines = stderr_lines(proc)
    assert len(lines) == 1 and lines[0].startswith("error:")
    assert "Traceback" not in proc.stderr
    assert doc.read_bytes() == before


@pytest.mark.parametrize("argv_tail", [
    ["--widths=nan"], ["--widths=inf"], ["--widths=0"], ["--widths=-2"],
    ["--widths=abc"], ["--widths="], ["--content-width=nan"],
])
def test_bad_widths_are_rejected_for_every_action(tmp_path, argv_tail):
    """Validation is a gate on the option itself, not on one action branch."""
    for i, action in enumerate(("report", "sync", "auto", "check")):
        up, doc = _bad_fixture(tmp_path, "any_%d" % i)
        before = doc.read_bytes()
        proc = run_cli(action, up, *argv_tail)
        assert proc.returncode == 2, (action, argv_tail, proc.stderr)
        assert proc.stdout == ""
        lines = stderr_lines(proc)
        assert len(lines) == 1 and lines[0].startswith("error: --")
        assert "Traceback" not in proc.stderr
        assert doc.read_bytes() == before


# ----------------------------------------------------- B: positive still works
def test_auto_positive_content_width_writes_original_geometry(tmp_path):
    up, _doc = _bad_fixture(tmp_path, "auto_ok")
    proc = run_cli("auto", up, "--content-width", "4.2")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    each = cm_to_dxa(4.2 / 2)
    g = geometry(up)[0]
    assert each == 1191
    assert g["grid"] == [each, each]
    assert g["tblW"] == each * 2
    assert g["rows"] == [[each, each], [each, each]]
    assert g["layout"] == "fixed"


def test_auto_default_content_width_is_still_14_6(tmp_path):
    up, _doc = _bad_fixture(tmp_path, "auto_default")
    proc = run_cli("auto", up)
    assert proc.returncode == 0, proc.stderr
    each = cm_to_dxa(14.6 / 2)
    g = geometry(up)[0]
    assert g["grid"] == [each, each]
    assert g["tblW"] == each * 2


@pytest.mark.parametrize("cm,expect", [("2.4", 1361), ("4.2", 2381), ("1", 567)])
def test_set_positive_width_writes_original_dxa(tmp_path, cm, expect):
    up, _doc = _bad_fixture(tmp_path, "set_ok_%s" % cm)
    proc = run_cli("set", up, "--widths=%s,%s" % (cm, cm))
    assert proc.returncode == 0, proc.stderr
    assert tw.cm_to_dxa(float(cm)) == expect
    g = geometry(up)[0]
    assert g["grid"] == [expect, expect]
    assert g["tblW"] == expect * 2
    assert g["rows"] == [[expect, expect], [expect, expect]]
    assert g["layout"] == "fixed"


def test_set_without_widths_still_exit_1_and_writes_nothing(tmp_path):
    up, doc = _bad_fixture(tmp_path, "set_missing")
    before = doc.read_bytes()
    proc = run_cli("set", up)
    assert proc.returncode == 1
    lines = stderr_lines(proc)
    assert len(lines) == 1 and "'set' requires --widths" in lines[0]
    assert doc.read_bytes() == before


def test_trailing_comma_in_positive_widths_still_accepted(tmp_path):
    up, _doc = _bad_fixture(tmp_path, "set_trailing")
    proc = run_cli("set", up, "--widths=2.4,")
    assert proc.returncode == 0, proc.stderr
    g = geometry(up)[0]
    assert g["grid"] == [1361, 1361]


# ---------------------------------------------------------- static guards
def test_table_width_parses_as_python_310_and_has_no_crlf():
    raw = SCRIPT.read_bytes()
    import ast
    ast.parse(raw.decode("utf-8"), feature_version=(3, 10))
    assert b"\r\n" not in raw
    assert not raw.startswith(b"\xef\xbb\xbf")


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))
