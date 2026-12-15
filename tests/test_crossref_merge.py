# -*- coding: utf-8 -*-
"""P46 #10: --merge-contiguous static cross-references (real CLI + XML)."""
from __future__ import annotations

import sys
from pathlib import Path
from types import SimpleNamespace

import pytest

from _helpers import read_json, run_cli

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

from docx_crossref import UsageError, cmd_bookmark, cmd_ref  # noqa: E402
from docx_numbering import cmd_define, set_numpr  # noqa: E402


@pytest.fixture()
def numbered_doc(tmp_path):
    """Empty target paragraph 0, then a real [%1] list with bookmarks ref_1..12."""
    path = tmp_path / "numbered.docx"
    d = Document()
    d.add_paragraph("")
    for i in range(1, 13):
        d.add_paragraph(f"文献条目 {i}")
    nid = cmd_define(d, SimpleNamespace(
        text="[%1]", fmt="decimal", start=1, jc="left",
        indent_left=425, hanging=425))["numId"]
    for i in range(1, 13):
        set_numpr(d.paragraphs[i], nid, 0)
        cmd_bookmark(d, SimpleNamespace(index=i, name=f"ref_{i}"))
    d.save(str(path))
    return path


def _custom_doc(tmp_path, values):
    """Target paragraph 0 plus plain bookmarks whose text is the cached value.

    Names deliberately do not end in _<digits>, so default REF derivation returns
    the bookmarked text verbatim instead of the number encoded in the name.
    """
    path = tmp_path / "custom.docx"
    d = Document()
    d.add_paragraph("")
    for name, text in values:
        d.add_paragraph(text)
        cmd_bookmark(d, SimpleNamespace(index=len(d.paragraphs) - 1, name=name))
    d.save(str(path))
    return path


def _ref(path, *args):
    return run_cli("docx_crossref.py", "ref", str(path), *args, text=True)


def _para(path, index=0):
    return Document(str(path)).paragraphs[index]


def _assert_usage_error(proc, path, before, needle):
    assert proc.returncode == 2, (proc.returncode, proc.stdout, proc.stderr)
    assert proc.stdout == ""
    err_lines = [ln for ln in proc.stderr.splitlines() if ln.strip()]
    assert len(err_lines) == 1, proc.stderr
    assert needle in err_lines[0], proc.stderr
    assert "Traceback" not in proc.stderr
    assert path.read_bytes() == before


def _assert_single_plain_run(path, expected_text):
    p = _para(path)
    assert p.text == expected_text
    runs = list(p._p.iter(qn("w:r")))
    assert len(runs) == 1
    assert [t.text for t in runs[0].findall(qn("w:t"))] == [expected_text]
    assert list(p._p.iter(qn("w:fldChar"))) == []
    assert list(p._p.iter(qn("w:instrText"))) == []
    assert list(p._p.iter(qn("w:hyperlink"))) == []


@pytest.mark.parametrize("targets, expected_text, expected_groups", [
    ("ref_8,ref_9,ref_10", "[8-10]", [
        {"text": "8-10", "targets": ["ref_8", "ref_9", "ref_10"],
         "numbers": [8, 9, 10], "cached": ["[8]", "[9]", "[10]"]},
    ]),
    ("ref_11,ref_12", "[11,12]", [
        {"text": "11,12", "targets": ["ref_11", "ref_12"],
         "numbers": [11, 12], "cached": ["[11]", "[12]"]},
    ]),
    ("ref_1,ref_2,ref_3,ref_5,ref_6,ref_7", "[1-3,5-7]", [
        {"text": "1-3", "targets": ["ref_1", "ref_2", "ref_3"],
         "numbers": [1, 2, 3], "cached": ["[1]", "[2]", "[3]"]},
        {"text": "5-7", "targets": ["ref_5", "ref_6", "ref_7"],
         "numbers": [5, 6, 7], "cached": ["[5]", "[6]", "[7]"]},
    ]),
    ("ref_10,ref_8,ref_9", "[8-10]", [
        {"text": "8-10", "targets": ["ref_8", "ref_9", "ref_10"],
         "numbers": [8, 9, 10], "cached": ["[8]", "[9]", "[10]"]},
    ]),
    ("ref_8,ref_9,ref_10,ref_12", "[8-10,12]", [
        {"text": "8-10", "targets": ["ref_8", "ref_9", "ref_10"],
         "numbers": [8, 9, 10], "cached": ["[8]", "[9]", "[10]"]},
        {"text": "12", "targets": ["ref_12"],
         "numbers": [12], "cached": ["[12]"]},
    ]),
])
def test_merge_contiguous_shapes(numbered_doc, targets, expected_text, expected_groups):
    proc = _ref(numbered_doc, "--index", "0", "--static",
                "--format", "paragraph-number", "--targets", targets,
                "--merge-contiguous")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert payload["ok"] is True and payload["index"] == 0
    assert payload["mode"] == "static" and payload["needs_field_update"] is False
    assert payload["merge_contiguous"] is True and payload["merged"] is True
    assert payload["text"] == expected_text
    assert payload["format"] == "paragraph-number"
    assert payload["vert_align"] == "normal"
    assert payload["hyperlink"] is False and payload["anchor"] is None
    assert "warning" not in payload
    input_targets = targets.split(",")
    # Legacy top-level target mirrors the first input target, not the smallest.
    assert payload["target"] == input_targets[0]
    assert payload["references"] == [
        {"target": t, "cached": f"[{t.split('_')[1]}]", "switch": None,
         "field": None, "anchor": None, "hyperlink": False}
        for t in input_targets
    ]
    assert payload["groups"] == expected_groups
    _assert_single_plain_run(numbered_doc, expected_text)


@pytest.mark.parametrize("values, expected", [
    (("8", "9", "10"), "8-10"),
    (("[ 8 ]", "[ 9 ]", "[ 10 ]"), "[ 8-10 ]"),
    (("（8）", "（9）", "（10）"), "（8-10）"),
])
def test_merge_accepts_numeric_and_punctuation_space_wrappers(tmp_path, values, expected):
    names = ["bm_a", "bm_b", "bm_c"]
    path = _custom_doc(tmp_path, list(zip(names, values)))
    proc = _ref(path, "--index", "0", "--static", "--format", "default",
                "--targets", ",".join(names), "--merge-contiguous")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert payload["text"] == expected
    assert payload["groups"] == [{
        "text": "8-10", "targets": names, "numbers": [8, 9, 10],
        "cached": list(values)}]
    assert payload["references"][0]["target"] == "bm_a"
    assert payload["references"][0]["cached"] == values[0]
    _assert_single_plain_run(path, expected)


def test_merge_prefix_suffix_once_and_single_superscript_run(numbered_doc):
    proc = _ref(numbered_doc, "--index", "0", "--static",
                "--format", "paragraph-number", "--targets", "ref_8,ref_9,ref_10",
                "--merge-contiguous", "--prefix", "见", "--suffix", "。",
                "--superscript")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert payload["text"] == "[8-10]"
    assert payload["vert_align"] == "superscript"
    p = _para(numbered_doc)
    assert p.text == "见[8-10]。"
    runs = list(p._p.iter(qn("w:r")))
    assert len(runs) == 3
    assert [[t.text for t in r.findall(qn("w:t"))] for r in runs] == [
        ["见"], ["[8-10]"], ["。"]]
    rpr = runs[1].find(qn("w:rPr"))
    va = rpr.find(qn("w:vertAlign")) if rpr is not None else None
    assert va is not None and va.get(qn("w:val")) == "superscript"
    assert list(p._p.iter(qn("w:fldChar"))) == []
    assert list(p._p.iter(qn("w:instrText"))) == []
    assert list(p._p.iter(qn("w:hyperlink"))) == []


def test_merge_accepts_no_hyperlink_compatibility_alias(numbered_doc):
    proc = _ref(numbered_doc, "--index", "0", "--static",
                "--format", "paragraph-number", "--targets", "ref_8,ref_9",
                "--merge-contiguous", "--no-hyperlink")
    assert proc.returncode == 0, proc.stderr
    payload = read_json(proc)
    assert payload["hyperlink"] is False and payload["anchor"] is None
    _assert_single_plain_run(numbered_doc, "[8,9]")


def test_merge_requires_static_with_exact_message(numbered_doc):
    before = numbered_doc.read_bytes()
    proc = _ref(numbered_doc, "--index", "0", "--targets", "ref_8,ref_9",
                "--merge-contiguous")
    assert proc.returncode == 2
    assert proc.stdout == ""
    err_lines = [ln for ln in proc.stderr.splitlines() if ln.strip()]
    assert len(err_lines) == 1, proc.stderr
    assert err_lines[0] == (
        "docx_crossref.py: error: --merge-contiguous requires --static: "
        "a Word REF field resolves to one bookmark's result and cannot "
        "display a merged range")
    assert numbered_doc.read_bytes() == before


@pytest.mark.parametrize("cached_value", ["1", ""])
def test_merge_rejects_cached_even_explicit_empty(numbered_doc, cached_value):
    before = numbered_doc.read_bytes()
    proc = _ref(numbered_doc, "--index", "0", "--static",
                "--format", "paragraph-number", "--targets", "ref_8,ref_9",
                "--merge-contiguous", "--cached", cached_value)
    _assert_usage_error(proc, numbered_doc, before, "--cached")


def test_merge_rejects_hyperlink(numbered_doc):
    before = numbered_doc.read_bytes()
    proc = _ref(numbered_doc, "--index", "0", "--static",
                "--format", "paragraph-number", "--targets", "ref_8,ref_9",
                "--merge-contiguous", "--hyperlink")
    _assert_usage_error(proc, numbered_doc, before, "--hyperlink")


@pytest.mark.parametrize("selector_args", [
    ("--target", "ref_8"),
    ("--targets", "ref_8"),
    ("--targets", "ref_8,ref_8"),
])
def test_merge_rejects_single_distinct_target(numbered_doc, selector_args):
    before = numbered_doc.read_bytes()
    proc = _ref(numbered_doc, "--index", "0", "--static",
                "--format", "paragraph-number", *selector_args,
                "--merge-contiguous")
    _assert_usage_error(proc, numbered_doc, before, "at least two distinct")


@pytest.mark.parametrize("bad_value, needle", [
    ("图A", "not numeric"),
    ("图 1", "unsupported prefix character"),
    ("Fig. 1", "unsupported prefix character"),
    ("#1", "unsupported prefix character"),
    ("§1", "unsupported prefix character"),
])
def test_merge_rejects_non_numeric_or_symbol_cjk_wrappers(tmp_path, bad_value, needle):
    path = _custom_doc(tmp_path, [("bm_a", bad_value), ("bm_b", "2")])
    before = path.read_bytes()
    proc = _ref(path, "--index", "0", "--static", "--format", "default",
                "--targets", "bm_a,bm_b", "--merge-contiguous")
    _assert_usage_error(proc, path, before, needle)
    line = proc.stderr.strip()
    assert "'bm_a'" in line and repr(bad_value) in line, line


def test_merge_rejects_empty_cached_without_warning(tmp_path):
    path = _custom_doc(tmp_path, [("bm_a", ""), ("bm_b", "2")])
    before = path.read_bytes()
    proc = _ref(path, "--index", "0", "--static", "--format", "default",
                "--targets", "bm_a,bm_b", "--merge-contiguous")
    _assert_usage_error(proc, path, before, "empty cached value")
    line = proc.stderr.strip()
    assert "'bm_a'" in line and "''" in line, line
    assert "warning:" not in proc.stderr


def test_merge_rejects_duplicate_numbers_naming_targets_and_values(tmp_path):
    path = _custom_doc(tmp_path, [("bm_a", "[1]"), ("bm_b", "[1]")])
    before = path.read_bytes()
    proc = _ref(path, "--index", "0", "--static", "--format", "default",
                "--targets", "bm_a,bm_b", "--merge-contiguous")
    _assert_usage_error(proc, path, before, "duplicate number 1")
    line = proc.stderr.strip()
    assert "'bm_a'" in line and "'bm_b'" in line and "'[1]'" in line, line


def test_merge_rejects_wrapper_mismatch_naming_targets_and_values(tmp_path):
    path = _custom_doc(tmp_path, [("bm_a", "[8]"), ("bm_b", "(9)")])
    before = path.read_bytes()
    proc = _ref(path, "--index", "0", "--static", "--format", "default",
                "--targets", "bm_a,bm_b", "--merge-contiguous")
    _assert_usage_error(proc, path, before, "wrappers must match")
    line = proc.stderr.strip()
    assert "'bm_b'" in line and "'(9)'" in line and "'[8]'" in line, line


def _api_args(**overrides):
    base = dict(index=0, target=None, targets=None, prefix="", suffix="",
                format="paragraph-number", cached=None, static=True,
                merge_contiguous=True, hyperlink=False, no_hyperlink=False,
                superscript=False, vert_align="normal", allow_missing=False,
                no_mergeformat=False)
    base.update(overrides)
    return SimpleNamespace(**base)


@pytest.mark.parametrize("overrides, needle", [
    ({"static": False, "targets": ["ref_8", "ref_9"]},
     "--merge-contiguous requires --static"),
    ({"targets": ["ref_8", "ref_9"], "cached": "1"}, "--cached"),
    ({"targets": ["ref_8", "ref_9"], "hyperlink": True}, "--hyperlink"),
    ({"targets": ["ref_8"]}, "at least two distinct"),
])
def test_api_raises_usage_error_for_merge_rejections(numbered_doc, overrides, needle):
    d = Document(str(numbered_doc))
    before = d.paragraphs[0]._p.xml
    with pytest.raises(UsageError, match=needle):
        cmd_ref(d, _api_args(**overrides))
    assert d.paragraphs[0]._p.xml == before
