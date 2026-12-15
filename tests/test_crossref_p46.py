# -*- coding: utf-8 -*-
"""P46 cross-reference fixes: #2 empty cache, #4 bare default, #9 batch, #1 help.

All command-line cases go through ``tests/_helpers.run_cli`` / ``read_json``:
they drive the real CLI in a subprocess and inspect both JSON and the saved
docx XML, so the contract is checked at the boundary callers actually use.
"""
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

from docx_crossref import (  # noqa: E402
    UsageError, cmd_bookmark, cmd_caption, cmd_ref,
)


@pytest.fixture()
def doc_path(tmp_path):
    """图_1/图_2 captions, an empty bookmark blank_bm, and target paragraph 3."""
    path = tmp_path / "doc.docx"
    d = Document()
    for text in ("", "", "", "引用："):
        d.add_paragraph(text)
    cmd_caption(d, SimpleNamespace(index=0, label="图", text="架构", bookmark=None))
    cmd_caption(d, SimpleNamespace(index=1, label="图", text="流程", bookmark=None))
    cmd_bookmark(d, SimpleNamespace(index=2, name="blank_bm"))
    d.save(str(path))
    return path


def _ref(path, *args):
    return run_cli("docx_crossref.py", "ref", str(path), *args, text=True)


def _saved_para(path, index=3):
    return Document(str(path)).paragraphs[index]


def _instr_texts(p):
    return [t.text.strip() for t in p._p.iter(qn("w:instrText"))]


def _fld_kinds(p):
    return [f.get(qn("w:fldCharType")) for f in p._p.iter(qn("w:fldChar"))]


def _stderr_lines(proc):
    return [ln for ln in proc.stderr.splitlines() if ln.strip()]


# ---- #4 default bare field; --hyperlink opts in; --no-hyperlink alias ------

def test_default_ref_is_bare_field_and_keeps_legacy_json(doc_path):
    proc = _ref(doc_path, "--index", "3", "--target", "图_1")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert payload["ok"] is True and payload["index"] == 3
    assert payload["target"] == "图_1" and payload["cached"] == "1"
    assert payload["format"] == "default" and payload["field"] == "REF"
    assert "MERGEFORMAT" in payload["switch"] and payload["merge_format"] is True
    assert payload["mode"] == "field" and payload["needs_field_update"] is True
    assert payload["vert_align"] == "normal"
    assert payload["hyperlink"] is False and payload["anchor"] is None
    assert "warning" not in payload
    assert payload["references"] == [{
        "target": "图_1", "cached": "1", "switch": payload["switch"],
        "field": "REF", "anchor": None, "hyperlink": False} ]
    p = _saved_para(doc_path)
    assert list(p._p.iter(qn("w:hyperlink"))) == []
    assert _fld_kinds(p) == ["begin", "separate", "end"]
    instrs = _instr_texts(p)
    assert len(instrs) == 1 and instrs[0].startswith("REF 图_1")
    assert p.text == "引用：1"


def test_hyperlink_flag_opts_into_real_wrapper(doc_path):
    proc = _ref(doc_path, "--index", "3", "--target", "图_1", "--hyperlink")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert payload["hyperlink"] is True and payload["anchor"] == "图_1"
    assert payload["references"][0]["anchor"] == "图_1"
    assert payload["references"][0]["hyperlink"] is True
    p = _saved_para(doc_path)
    hs = list(p._p.iter(qn("w:hyperlink")))
    assert len(hs) == 1
    assert hs[0].get(qn("w:anchor")) == "图_1"
    assert hs[0].get(qn("w:history")) == "1"
    assert _fld_kinds(p) == ["begin", "separate", "end"]


def test_no_hyperlink_flag_is_compatibility_alias_for_bare(doc_path):
    proc = _ref(doc_path, "--index", "3", "--target", "图_1", "--no-hyperlink")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert payload["hyperlink"] is False and payload["anchor"] is None
    p = _saved_para(doc_path)
    assert list(p._p.iter(qn("w:hyperlink"))) == []
    assert _fld_kinds(p) == ["begin", "separate", "end"]


def test_hyperlink_and_no_hyperlink_are_mutually_exclusive(doc_path):
    before = doc_path.read_bytes()
    proc = _ref(doc_path, "--index", "3", "--target", "图_1",
                "--hyperlink", "--no-hyperlink")
    assert proc.returncode == 2
    assert proc.stdout == ""
    assert "not allowed with argument" in proc.stderr
    assert "Traceback" not in proc.stderr
    assert doc_path.read_bytes() == before


def test_api_also_rejects_both_hyperlink_spellings(doc_path):
    d = Document(str(doc_path))
    before = d.paragraphs[3]._p.xml
    args = SimpleNamespace(index=3, target="图_1", prefix="", suffix="",
                           format="default", cached=None,
                           hyperlink=True, no_hyperlink=True)
    with pytest.raises(UsageError, match="mutually exclusive"):
        cmd_ref(d, args)
    assert d.paragraphs[3]._p.xml == before


# ---- --static follows the same default / opt-in ----------------------------

def test_static_default_is_a_bare_run(doc_path):
    proc = _ref(doc_path, "--index", "3", "--target", "图_1", "--static",
                "--prefix", "见", "--suffix", "。")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert payload["mode"] == "static" and payload["text"] == "1"
    assert payload["hyperlink"] is False and payload["anchor"] is None
    assert payload["references"] == [{
        "target": "图_1", "cached": "1", "switch": None, "field": None,
        "anchor": None, "hyperlink": False} ]
    p = _saved_para(doc_path)
    assert list(p._p.iter(qn("w:hyperlink"))) == []
    assert list(p._p.iter(qn("w:instrText"))) == []
    assert list(p._p.iter(qn("w:fldChar"))) == []
    assert p.text == "引用：见1。"


def test_static_hyperlink_flag_wraps_the_run(doc_path):
    proc = _ref(doc_path, "--index", "3", "--target", "图_1", "--static",
                "--hyperlink")
    assert proc.returncode == 0, proc.stderr
    payload = read_json(proc)
    assert payload["mode"] == "static" and payload["hyperlink"] is True
    assert payload["anchor"] == "图_1"
    p = _saved_para(doc_path)
    hs = list(p._p.iter(qn("w:hyperlink")))
    assert len(hs) == 1 and hs[0].get(qn("w:anchor")) == "图_1"
    assert list(p._p.iter(qn("w:fldChar"))) == []
    assert p.text == "引用：1"


# ---- #2 empty cached result warning ----------------------------------------

def test_empty_auto_cache_warns_on_stderr_and_in_json(doc_path):
    proc = _ref(doc_path, "--index", "3", "--target", "blank_bm")
    assert proc.returncode == 0, proc.stderr
    lines = _stderr_lines(proc)
    assert len(lines) == 1, proc.stderr
    assert "warning: empty cached result for blank_bm" in lines[0]
    assert "--format default" in lines[0]
    assert "the field will render blank until Word updates fields" in lines[0]
    payload = read_json(proc)
    assert payload["warning"] == "empty-cached"
    assert payload["cached"] == ""
    assert payload["references"][0]["warning"] == "empty-cached"
    assert any(t.startswith("REF blank_bm") for t in _instr_texts(_saved_para(doc_path)))


def test_nonempty_auto_cache_does_not_warn(doc_path):
    proc = _ref(doc_path, "--index", "3", "--target", "图_1")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert payload["cached"] == "1"
    assert "warning" not in payload
    assert "warning" not in payload["references"][0]


def test_explicit_empty_cached_value_is_silent(doc_path):
    proc = _ref(doc_path, "--index", "3", "--target", "blank_bm",
                "--cached", "")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert payload["cached"] == ""
    assert "warning" not in payload
    assert "warning" not in payload["references"][0]
    assert list(_saved_para(doc_path)._p.iter(qn("w:fldChar")))


@pytest.mark.parametrize("fmt, field", [("page", "PAGEREF"), ("above-below", "REF")])
def test_word_derived_formats_never_warn_for_empty_cache(doc_path, fmt, field):
    proc = _ref(doc_path, "--index", "3", "--target", "图_1", "--format", fmt)
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert payload["field"] == field
    assert payload["cached"] == ""
    assert "warning" not in payload
    assert "warning" not in payload["references"][0]


# ---- #9 --targets batch -----------------------------------------------------

def test_targets_batch_appends_fields_in_order_with_single_prefix_suffix(doc_path):
    proc = _ref(doc_path, "--index", "3", "--targets", "图_2,图_1",
                "--prefix", "见", "--suffix", "。")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    refs = payload["references"]
    assert [r["target"] for r in refs] == ["图_2", "图_1"]
    assert [r["cached"] for r in refs] == ["2", "1"]
    for entry in refs:
        assert entry["field"] == "REF"
        assert entry["switch"] == payload["switch"]
        assert entry["hyperlink"] is False and entry["anchor"] is None
        assert "warning" not in entry
    # Legacy single-target keys still exist and mirror the first reference.
    assert payload["target"] == "图_2" and payload["cached"] == "2"
    assert payload["field"] == "REF" and payload["hyperlink"] is False
    p = _saved_para(doc_path)
    assert p.text == "引用：见21。"
    instrs = _instr_texts(p)
    assert len(instrs) == 2
    assert instrs[0].startswith("REF 图_2")
    assert instrs[1].startswith("REF 图_1")
    kinds = _fld_kinds(p)
    assert kinds == ["begin", "separate", "end"] * 2
    texts = [t.text for t in p._p.iter(qn("w:t")) if t.text]
    assert texts.count("见") == 1 and texts.count("。") == 1


def test_targets_repeat_and_comma_mix_deduplicates_preserving_order(doc_path):
    proc = _ref(doc_path, "--index", "3",
                "--targets", "图_1, 图_2,图_1", "--targets", "图_2,图_1")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert [r["target"] for r in payload["references"]] == ["图_1", "图_2"]
    assert [r["cached"] for r in payload["references"]] == ["1", "2"]
    p = _saved_para(doc_path)
    assert _fld_kinds(p) == ["begin", "separate", "end"] * 2
    assert p.text == "引用：12"


def test_targets_missing_any_bookmark_rejects_whole_batch_without_writing(doc_path):
    before = doc_path.read_bytes()
    proc = _ref(doc_path, "--index", "3", "--targets", "图_1,ghost_9,图_2",
                "--prefix", "见", "--suffix", "。")
    assert proc.returncode == 1
    assert proc.stdout == ""
    assert "no such bookmark" in proc.stderr and "ghost_9" in proc.stderr
    assert "Traceback" not in proc.stderr
    # Nothing at all was written: not the prefix, not 图_1's field, not the file.
    assert doc_path.read_bytes() == before


def test_targets_with_allow_missing_writes_all_forward_references(doc_path):
    proc = _ref(doc_path, "--index", "3", "--targets", "图_1,future_9",
                "--allow-missing")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    refs = payload["references"]
    assert [r["target"] for r in refs] == ["图_1", "future_9"]
    assert [r["cached"] for r in refs] == ["1", "9"]
    p = _saved_para(doc_path)
    assert _fld_kinds(p) == ["begin", "separate", "end"] * 2
    assert p.text == "引用：19"


def test_targets_explicit_cached_applies_to_all_targets_without_warning(doc_path):
    proc = _ref(doc_path, "--index", "3", "--targets", "图_1,blank_bm",
                "--cached", "7")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert [r["cached"] for r in payload["references"]] == ["7", "7"]
    assert "warning" not in payload
    assert all("warning" not in r for r in payload["references"])
    assert _saved_para(doc_path).text == "引用：77"


def test_targets_explicit_empty_cached_applies_to_all_and_is_silent(doc_path):
    proc = _ref(doc_path, "--index", "3", "--targets", "blank_bm,图_1",
                "--cached", "")
    assert proc.returncode == 0, proc.stderr
    assert proc.stderr == ""
    payload = read_json(proc)
    assert [r["cached"] for r in payload["references"]] == ["", ""]
    assert "warning" not in payload
    assert all("warning" not in r for r in payload["references"])
    p = _saved_para(doc_path)
    assert _fld_kinds(p) == ["begin", "separate", "end"] * 2
    assert p.text == "引用："


def test_targets_batch_warns_only_for_the_empty_auto_cached_target(doc_path):
    proc = _ref(doc_path, "--index", "3", "--targets", "图_1,blank_bm,图_2",
                "--prefix", "见", "--suffix", "。")
    assert proc.returncode == 0, proc.stderr
    lines = _stderr_lines(proc)
    assert len(lines) == 1, proc.stderr
    assert "empty cached result for blank_bm" in lines[0]
    assert "图_1" not in lines[0] and "图_2" not in lines[0]
    payload = read_json(proc)
    assert payload["warning"] == "empty-cached"
    refs = payload["references"]
    assert [r["target"] for r in refs] == ["图_1", "blank_bm", "图_2"]
    assert [r["cached"] for r in refs] == ["1", "", "2"]
    assert "warning" not in refs[0]
    assert refs[1]["warning"] == "empty-cached"
    assert "warning" not in refs[2]
    p = _saved_para(doc_path)
    assert _instr_texts(p)[1].startswith("REF blank_bm")
    assert p.text == "引用：见12。"


def test_targets_batch_hyperlink_wraps_each_field_separately(doc_path):
    proc = _ref(doc_path, "--index", "3", "--targets", "图_1,图_2",
                "--hyperlink")
    assert proc.returncode == 0, proc.stderr
    payload = read_json(proc)
    assert [r["anchor"] for r in payload["references"]] == ["图_1", "图_2"]
    assert all(r["hyperlink"] is True for r in payload["references"])
    hs = list(_saved_para(doc_path)._p.iter(qn("w:hyperlink")))
    assert [h.get(qn("w:anchor")) for h in hs] == ["图_1", "图_2"]


# ---- --target / --targets validation ---------------------------------------

def test_neither_target_nor_targets_is_a_usage_error(doc_path):
    before = doc_path.read_bytes()
    proc = _ref(doc_path, "--index", "3")
    assert proc.returncode == 2
    assert proc.stdout == ""
    assert "--target" in proc.stderr and "--targets" in proc.stderr
    assert "Traceback" not in proc.stderr
    assert doc_path.read_bytes() == before


def test_target_and_targets_together_are_a_usage_error(doc_path):
    before = doc_path.read_bytes()
    proc = _ref(doc_path, "--index", "3", "--target", "图_1",
                "--targets", "图_2")
    assert proc.returncode == 2
    assert proc.stdout == ""
    assert "not allowed with argument" in proc.stderr
    assert "Traceback" not in proc.stderr
    assert doc_path.read_bytes() == before


@pytest.mark.parametrize("raw", ["", "图_1,,图_2", " , "])
def test_targets_empty_name_is_a_usage_error(doc_path, raw):
    before = doc_path.read_bytes()
    proc = _ref(doc_path, "--index", "3", "--targets", raw)
    assert proc.returncode == 2
    assert proc.stdout == ""
    assert "empty bookmark name" in proc.stderr
    assert "Traceback" not in proc.stderr
    assert doc_path.read_bytes() == before


# ---- #1 --index help text ---------------------------------------------------

INDEX_FACT = ("body paragraphs only — table paragraphs are not counted; "
              "docx_numbering counts body AND table paragraphs")


@pytest.mark.parametrize("sub", ["caption", "ref", "bookmark"])
def test_index_help_states_body_only_vs_numbering(sub):
    proc = run_cli("docx_crossref.py", sub, "--help", text=True)
    assert proc.returncode == 0, proc.stderr
    normalized = " ".join(proc.stdout.split())
    assert INDEX_FACT in normalized
