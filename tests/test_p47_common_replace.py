# -*- coding: utf-8 -*-
"""P47 regression tests for ``docx_common.replace_in_paragraph``.

The helper must locate every occurrence in the paragraph *as it was before the
first edit*. Replacements whose new value contains the old one must not
manufacture fresh matches that consume the original budget, and cross-run
edits must be applied from right to left using the original run offsets.
"""
from __future__ import annotations

import itertools
import sys
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

from docx_common import replace_in_paragraph  # noqa: E402


def _paragraph(runs):
    """Build a one-paragraph document from text or (text, properties) specs."""
    doc = Document()
    p = doc.add_paragraph()
    for spec in runs:
        if isinstance(spec, str):
            p.add_run(spec)
        else:
            text, props = spec
            run = p.add_run(text)
            for name, value in props.items():
                setattr(run, name, value)
    return doc, p


def _texts(p):
    return [r.text for r in p.runs]


def test_single_run_hit_does_not_hide_later_cross_run_hit():
    """Audit case: cat dog | c | at -> catcat dog catcat (2 hits, not 1)."""
    doc, p = _paragraph(["cat dog ", "c", "at"])
    assert p.text == "cat dog cat"
    assert replace_in_paragraph(p, "cat", "catcat") == 2
    assert p.text == "catcat dog catcat"
    assert _texts(p) == ["catcat dog ", "catcat", ""]


@pytest.mark.parametrize("parts", [
    ["ca", "t", "ca", "t"],
    ["c", "a", "t", "c", "a", "t"],
    ["ca", "tca", "t"],
    ["ca", "", "t", "", "ca", "t"],
])
def test_pure_cross_run_hits_each_original_occurrence(parts):
    """Every original ca|t hit is replaced even when the new value is catcat."""
    doc, p = _paragraph(parts)
    assert p.text == "catcat"
    assert replace_in_paragraph(p, "cat", "catcat") == 2
    assert p.text == "catcatcatcat"


@pytest.mark.parametrize("parts,expected,expected_runs,count", [
    (["cat cat cat"], "catcat catcat catcat",
     ["catcat catcat catcat"], 3),
    (["cat", " cat", " cat"], "catcat catcat catcat",
     ["catcat", " catcat", " catcat"], 3),
    (["catcat", " cat"], "catcatcatcat catcat",
     ["catcatcatcat", " catcat"], 3),
])
def test_new_containing_old_single_run_hits(parts, expected, expected_runs,
                                             count):
    """Multiple original hits wholly inside runs, including adjacent hits."""
    doc, p = _paragraph(parts)
    assert replace_in_paragraph(p, "cat", "catcat") == count
    assert p.text == expected
    assert _texts(p) == expected_runs


def test_new_containing_old_all_cross_run_hits_right_to_left():
    """One run can hold the tail of one hit and the head of the next."""
    doc, p = _paragraph(["c", "at c", "at c", "at"])
    assert p.text == "cat cat cat"
    assert replace_in_paragraph(p, "cat", "catcat") == 3
    assert p.text == "catcat catcat catcat"
    assert _texts(p) == ["catcat", " catcat", " catcat", ""]


def test_new_containing_old_mixed_single_and_cross_run_hits():
    """Single-run, cross-run and single-run hits in one paragraph."""
    doc, p = _paragraph(["cat dog ", "c", "at", " cat"])
    assert p.text == "cat dog cat cat"
    assert replace_in_paragraph(p, "cat", "catcat") == 3
    assert p.text == "catcat dog catcat catcat"
    assert _texts(p) == ["catcat dog ", "catcat", "", " catcat"]


def test_run_can_hold_a_whole_hit_and_the_tail_of_a_cross_run_hit():
    """Edits inside one run must not overwrite each other when offsets differ."""
    doc, p = _paragraph(["cat c", "atcat"])
    assert p.text == "cat catcat"
    assert replace_in_paragraph(p, "cat", "catcat") == 3
    assert p.text == "catcat catcatcatcat"
    assert _texts(p) == ["catcat catcat", "catcat"]


@pytest.mark.parametrize("parts,expected,count,expected_runs", [
    (["cat dog ", "c", "at"], " dog ", 2, [" dog ", "", ""]),
    (["xcatcaty"], "xy", 2, ["xy"]),
    (["ca", "t", "ca", "t"], "", 2, ["", "", "", ""]),
    (["ca", "", "t", "", "xcat"], "x", 2, ["", "", "", "", "x"]),
    (["cat c", "atcat"], " ", 3, [" ", ""]),
])
def test_deletion_replacement_empty(parts, expected, count, expected_runs):
    """Deleting hits works inside runs, across runs and in mixed layouts."""
    doc, p = _paragraph(parts)
    assert replace_in_paragraph(p, "cat", "") == count
    assert p.text == expected
    assert _texts(p) == expected_runs


@pytest.mark.parametrize("old,new", [
    ("zzz", "yyy"),
    ("", "X"),
    ("CAT", "dinosaur"),
])
def test_missing_or_empty_needle_is_a_noop(old, new):
    doc, p = _paragraph(["cat dog ", "c", "at"])
    before_texts = _texts(p)
    assert replace_in_paragraph(p, old, new) == 0
    assert p.text == "cat dog cat"
    assert _texts(p) == before_texts


@pytest.mark.parametrize("parts,count,expected_runs", [
    (["cat dog ", "c", "at"], 2, ["cat dog ", "cat", ""]),
    (["ca", "t", "ca", "t"], 2, ["cat", "", "cat", ""]),
    (["cat cat cat"], 3, ["cat cat cat"]),
    (["ca", "tca", "t"], 2, ["cat", "cat", ""]),
])
def test_identity_replacement_counts_every_original_occurrence(
        parts, count, expected_runs):
    """old == new leaves the paragraph text alone but still reports every hit."""
    doc, p = _paragraph(parts)
    before = p.text
    assert replace_in_paragraph(p, "cat", "cat") == count
    assert p.text == before
    assert _texts(p) == expected_runs


@pytest.mark.parametrize("parts,old,new,expected,count,expected_runs", [
    (["ababa"], "aba", "X", "Xba", 1, ["Xba"]),
    (["ab", "aba"], "aba", "X", "Xba", 1, ["X", "ba"]),
    (["a", "aaa"], "aa", "X", "XX", 2, ["X", "X"]),
    (["aaa", "aaa"], "aa", "X", "XXX", 3, ["XX", "X"]),
])
def test_matches_do_not_overlap_left_to_right(parts, old, new,
                                               expected, count, expected_runs):
    """Original hits follow str.count / str.replace non-overlapping order."""
    doc, p = _paragraph(parts)
    original = "".join(parts)
    assert original.count(old) == count
    assert original.replace(old, new) == expected
    assert replace_in_paragraph(p, old, new) == count
    assert p.text == expected
    assert _texts(p) == expected_runs


def test_growth_is_bounded_by_the_original_hit_count():
    """A long self-containing replacement runs once per original character."""
    doc, p = _paragraph(["aa", "aaa"])
    assert replace_in_paragraph(p, "a", "a" * 64) == 5
    assert p.text == "a" * 320
    assert _texts(p) == ["a" * 128, "a" * 192]


def test_single_run_replacements_keep_each_runs_formatting():
    doc, p = _paragraph([
        ("cat one cat", {"bold": True}),
        (" cat two", {"italic": True}),
    ])
    assert replace_in_paragraph(p, "cat", "catcat") == 3
    assert p.text == "catcat one catcat catcat two"
    assert [(r.text, r.bold, r.italic) for r in p.runs] == [
        ("catcat one catcat", True, None),
        (" catcat two", None, True),
    ]


def test_cross_run_replacements_inherit_the_starting_runs_formatting():
    doc, p = _paragraph([
        ("pre ca", {"bold": True}),
        ("t mid ", {"italic": True}),
        ("c", {"underline": True}),
        ("at post", {"bold": True, "italic": True}),
    ])
    assert p.text == "pre cat mid cat post"
    assert replace_in_paragraph(p, "cat", "catcat") == 2
    assert p.text == "pre catcat mid catcat post"
    assert [(r.text, r.bold, r.italic, r.underline) for r in p.runs] == [
        ("pre catcat", True, None, None),
        (" mid ", None, True, None),
        ("catcat", None, None, True),
        (" post", True, True, None),
    ]


def test_identity_replacement_on_cross_run_hit_keeps_start_run_formatting():
    doc, p = _paragraph([
        ("ca", {"bold": True}),
        ("t", {"italic": True}),
        (" tail", {}),
    ])
    assert replace_in_paragraph(p, "cat", "cat") == 1
    assert p.text == "cat tail"
    assert [(r.text, r.bold, r.italic) for r in p.runs] == [
        ("cat", True, None),
        ("", None, True),
        (" tail", None, None),
    ]


def test_line_breaks_and_tabs_survive_in_touched_runs():
    """Rewriting a touched run must keep its non-text run content intact."""
    doc = Document()
    p = doc.add_paragraph()
    p.add_run("line1\nca")
    p.add_run("t\ntail")
    p.add_run("\tcol2")
    assert p.text == "line1\ncat\ntail\tcol2"
    assert replace_in_paragraph(p, "cat", "catcat") == 1
    assert p.text == "line1\ncatcat\ntail\tcol2"
    assert [r.text for r in p.runs] == [
        "line1\ncatcat", "\ntail", "\tcol2"]
    assert len(list(p._p.iter(qn("w:br")))) == 2
    assert len(list(p._p.iter(qn("w:tab")))) == 1


def test_exhaustive_small_paragraphs_match_str_replace_as_oracle():
    """Every split of tiny binary strings matches the built-in semantics."""
    old_patterns = ("a", "b", "aa", "ab", "aba")
    new_values = ("", "X", "a", "ab", "aa", "aba")
    doc = Document()
    checked = 0
    for length in range(1, 5):
        for letters in itertools.product("ab", repeat=length):
            text = "".join(letters)
            for cuts in itertools.product((False, True), repeat=length - 1):
                parts = []
                start = 0
                for i, cut in enumerate(cuts, start=1):
                    if cut:
                        parts.append(text[start:i])
                        start = i
                parts.append(text[start:])
                for old in old_patterns:
                    for new in new_values:
                        p = doc.add_paragraph()
                        for part in parts:
                            p.add_run(part)
                        expected = text.replace(old, new)
                        expected_count = text.count(old)
                        got = replace_in_paragraph(p, old, new)
                        assert p.text == expected, (parts, old, new)
                        assert got == expected_count, (parts, old, new)
                        checked += 1
    assert checked == 5100
