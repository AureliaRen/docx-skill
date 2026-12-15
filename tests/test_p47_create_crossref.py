# -*- coding: utf-8 -*-
"""P47 create/crossref/validate regression tests.

Covers the create-crossref batch: A static forward references, B spec and API
enum/type guards, C unambiguous repeated --target, D ASCII-only merge lexing,
E shared complex-field scanning, F falsy header/footer values, G inherited
bottom-border suppression.
"""
from __future__ import annotations

import hashlib
import json
import subprocess
import sys
import zipfile
from argparse import Namespace
from pathlib import Path

import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
REPO = SCRIPTS.parent
sys.path.insert(0, str(SCRIPTS))

from docx import Document  # noqa: E402
from docx.enum.style import WD_STYLE_TYPE  # noqa: E402
from docx.oxml import OxmlElement, parse_xml  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

import docx_create as dc  # noqa: E402
import docx_crossref as dcx  # noqa: E402
import docx_validate as dv  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
def _run(script: str, *args: str) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, "-X", "utf8", str(SCRIPTS / script), *map(str, args)],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        cwd=str(REPO), timeout=60,
    )


def _create(tmp_path: Path, spec: dict, name: str = "out"):
    spec_path = tmp_path / (name + ".json")
    out = tmp_path / (name + ".docx")
    spec_path.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
    proc = _run("docx_create.py", str(spec_path), str(out))
    return proc, out


def _payload(proc: subprocess.CompletedProcess) -> dict:
    return json.loads(proc.stdout)


def _part(out: Path, name: str = "word/document.xml") -> str:
    with zipfile.ZipFile(out) as zf:
        return zf.read(name).decode("utf-8")


def _texts(out: Path) -> list[str]:
    return [p.text for p in Document(str(out)).paragraphs]


def _assert_no_field_promise(stderr: str) -> None:
    low = stderr.lower()
    assert "the field will render blank until word updates fields" not in low
    assert "word updates fields" not in low
    assert "update fields to" not in low
    assert "warning: empty cached result" not in low


# --------------------------------------------------------------------------
# A. forward static crossref is deferred until the final bookmark exists
# --------------------------------------------------------------------------
@pytest.mark.parametrize("own", [False, True])
@pytest.mark.parametrize("hyperlink", [False, True])
def test_p47_a_forward_static_all_variants(tmp_path, own, hyperlink):
    spec = {"blocks": [
        {"type": "paragraph", "text": "引用："},
        {"type": "crossref", "target": "future", "static": True,
         "own_paragraph": own, "hyperlink": hyperlink, "prefix": "见"},
        {"type": "paragraph", "text": "最终目标", "bookmark": "future"},
    ]}
    proc, out = _create(tmp_path, spec, name="fwd-%s-%s" % (own, hyperlink))
    assert proc.returncode == 0, proc.stderr
    payload = _payload(proc)
    assert payload["ok"] is True and payload["crossrefs"] == 1
    _assert_no_field_promise(proc.stderr)
    xml = _part(out)
    assert "<w:fldChar" not in xml and "<w:instrText" not in xml
    links = list(Document(str(out)).element.body.iter(qn("w:hyperlink")))
    if hyperlink:
        assert len(links) == 1 and links[0].get(qn("w:anchor")) == "future"
        assert len(links[0].findall(qn("w:r"))) >= 1
    else:
        assert links == []
    expected = ["引用：", "见最终目标", "最终目标"] if own else ["引用：见最终目标", "最终目标"]
    assert _texts(out) == expected


def test_p47_a_forward_static_caption_text_is_final(tmp_path):
    spec = {"blocks": [
        {"type": "paragraph", "text": "如图"},
        {"type": "crossref", "target": "fig_late", "static": True},
        {"type": "caption", "label": "图", "text": "后置图题",
         "bookmark": "fig_late"},
    ]}
    proc, out = _create(tmp_path, spec, name="caption-forward")
    assert proc.returncode == 0, proc.stderr
    assert _payload(proc)["crossrefs"] == 1
    paragraphs = _texts(out)
    assert paragraphs[0] == "如图1" and "后置图题" in paragraphs[1]
    _assert_no_field_promise(proc.stderr)


def test_p47_a_forward_static_missing_auto_fails_without_false_promise(tmp_path):
    spec = {"blocks": [
        {"type": "paragraph", "text": "正文"},
        {"type": "crossref", "target": "ghost", "static": True,
         "own_paragraph": True},
    ]}
    proc, out = _create(tmp_path, spec, name="missing-auto")
    assert proc.returncode != 0
    payload = _payload(proc)
    assert payload["ok"] is False and payload["output"] is None
    assert not out.exists()
    low = proc.stderr.lower()
    _assert_no_field_promise(proc.stderr)
    assert "permanently blank" in low and "--cached" in low
    assert "error:" in low


@pytest.mark.parametrize("target", ["ref_9", "eq_12"])
def test_p47_a_forward_static_missing_named_numeric_caught_by_final_check(tmp_path, target):
    spec = {"blocks": [
        {"type": "paragraph", "text": "正文"},
        {"type": "crossref", "target": target, "static": True},
    ]}
    proc, out = _create(tmp_path, spec, name="missing-" + target)
    assert proc.returncode == 1, proc.stderr
    payload = _payload(proc)
    assert payload["ok"] is False and payload["missing"] == [target]
    assert not out.exists()


@pytest.mark.parametrize("hyperlink", [False, True])
def test_p47_a_static_explicit_cached_missing_target_caught_by_final_check(tmp_path, hyperlink):
    spec = {"blocks": [
        {"type": "paragraph", "text": "正文"},
        {"type": "crossref", "target": "never_defined", "static": True,
         "cached": "99", "hyperlink": hyperlink, "own_paragraph": True},
    ]}
    proc, out = _create(tmp_path, spec, name="cached-missing-%s" % hyperlink)
    assert proc.returncode == 1, proc.stderr
    payload = _payload(proc)
    assert payload["ok"] is False and payload["missing"] == ["never_defined"]
    assert not out.exists()


def test_p47_a_backward_static_and_explicit_cached_preserved(tmp_path):
    spec = {"blocks": [
        {"type": "paragraph", "text": "目标文字", "bookmark": "g1"},
        {"type": "paragraph", "text": "引用："},
        {"type": "crossref", "target": "g1", "static": True},
        {"type": "crossref", "target": "g1", "static": True,
         "cached": "99", "own_paragraph": True},
    ]}
    proc, out = _create(tmp_path, spec, name="backward-static")
    assert proc.returncode == 0, proc.stderr
    _assert_no_field_promise(proc.stderr)
    assert _payload(proc)["crossrefs"] == 2
    assert _texts(out) == ["目标文字", "引用：目标文字", "99"]
    xml = _part(out)
    assert "<w:fldChar" not in xml and "<w:instrText" not in xml


def test_p47_a_forward_field_mode_still_a_field(tmp_path):
    spec = {"blocks": [
        {"type": "paragraph", "text": "引用："},
        {"type": "crossref", "target": "future", "format": "number"},
        {"type": "paragraph", "text": "目标文字", "bookmark": "future"},
    ]}
    proc, out = _create(tmp_path, spec, name="field-forward")
    assert proc.returncode == 0, proc.stderr
    xml = _part(out)
    assert "<w:fldChar" in xml and "<w:instrText" in xml
    assert "future" in xml
    assert _payload(proc)["crossrefs"] == 1


def test_p47_a_mixed_static_and_field_in_one_paragraph_keep_spec_order(tmp_path):
    spec = {"blocks": [
        {"type": "paragraph", "text": "引用："},
        {"type": "crossref", "target": "future", "static": True,
         "own_paragraph": False, "prefix": "见"},
        {"type": "crossref", "target": "future", "own_paragraph": False,
         "prefix": "及"},
        {"type": "crossref", "target": "future", "static": True,
         "own_paragraph": False, "prefix": "复"},
        {"type": "paragraph", "text": "最终目标", "bookmark": "future"},
    ]}
    proc, out = _create(tmp_path, spec, name="mixed-order")
    assert proc.returncode == 0, proc.stderr
    assert _payload(proc)["ok"] is True
    assert _texts(out) == ["引用：见最终目标及最终目标复最终目标", "最终目标"]
    xml = _part(out)
    # Only the middle reference is a field; both static runs stay literal.
    assert xml.count("<w:fldChar") == 3 and xml.count("<w:instrText") == 1
    _assert_no_field_promise(proc.stderr)


# --------------------------------------------------------------------------
# B. crossref spec types/enums and API unknown format
# --------------------------------------------------------------------------
BOOL_KEYS = ["hyperlink", "static", "no_mergeformat", "superscript", "own_paragraph"]


@pytest.mark.parametrize("key", BOOL_KEYS)
@pytest.mark.parametrize("bad", ["false", "true", 1, 0, None, [], {}])
def test_p47_b_crossref_boolean_must_be_real_bool(key, bad):
    spec = {"blocks": [{"type": "crossref", "target": "g1", key: bad}]}
    with pytest.raises(dc.SpecError) as exc:
        dc.validate_spec(spec)
    text = str(exc.value)
    assert key in text and "true or false" in text


def test_p47_b_all_real_bools_and_valid_enums_accepted():
    dc.validate_spec({"blocks": [{
        "type": "crossref", "target": "g1", "hyperlink": False,
        "static": False, "no_mergeformat": True, "superscript": True,
        "own_paragraph": True, "vert_align": "superscript",
        "format": "number",
    }]})


@pytest.mark.parametrize("fmt", sorted(dcx.REF_FORMATS))
def test_p47_b_every_known_format_accepted(fmt):
    dc.validate_spec({"blocks": [
        {"type": "crossref", "target": "g1", "format": fmt}]})


@pytest.mark.parametrize("bad", ["bogus", "", "NUMBER", None, 1, []])
def test_p47_b_unknown_format_rejected(bad):
    spec = {"blocks": [{"type": "crossref", "target": "g1", "format": bad}]}
    with pytest.raises(dc.SpecError) as exc:
        dc.validate_spec(spec)
    assert "format" in str(exc.value)


@pytest.mark.parametrize("vert", sorted(dcx.VERT_ALIGN))
def test_p47_b_every_known_vert_align_accepted(vert):
    dc.validate_spec({"blocks": [
        {"type": "crossref", "target": "g1", "vert_align": vert}]})


@pytest.mark.parametrize("bad", ["super", "", "NORMAL", None, 1, []])
def test_p47_b_unknown_vert_align_rejected(bad):
    spec = {"blocks": [{"type": "crossref", "target": "g1",
                        "vert_align": bad}]}
    with pytest.raises(dc.SpecError) as exc:
        dc.validate_spec(spec)
    assert "vert_align" in str(exc.value)


def test_p47_b_invalid_spec_cli_exit2_ok_false_no_file(tmp_path):
    spec = {"blocks": [{"type": "crossref", "target": "g1",
                        "hyperlink": "false", "static": "false",
                        "no_mergeformat": "false", "superscript": 1,
                        "own_paragraph": 0, "format": "bogus",
                        "vert_align": "bogus"}]}
    proc, out = _create(tmp_path, spec, name="bad-spec")
    assert proc.returncode == 2
    payload = _payload(proc)
    assert payload["ok"] is False and payload["output"] is None
    for key in BOOL_KEYS + ["format", "vert_align"]:
        assert key in payload["error"]
    assert proc.stderr.startswith("error: ")
    assert not out.exists()


@pytest.mark.parametrize("bad", ["bogus", "", "NUMBER"])
def test_p47_b_cmd_ref_unknown_format_raises_usage_error(bad):
    doc = Document()
    doc.add_paragraph("x")
    args = dc._crossref_field_args(
        {"target": "g1", "format": bad}, 0, "")
    with pytest.raises(dcx.UsageError) as exc:
        dcx.cmd_ref(doc, args)
    assert "unknown --format" in str(exc.value)
    assert doc.paragraphs[0].text == "x"
    assert not list(doc.element.body.iter(qn("w:fldChar")))


# --------------------------------------------------------------------------
# C. repeated --target is literal; legacy --targets keeps commas
# --------------------------------------------------------------------------
def test_p47_c_resolve_repeated_target_literal_commas_and_dedupe():
    args = Namespace(target=["a,b", "c", "a,b", "d,e"], targets=None)
    assert dcx._resolve_ref_targets(args) == ["a,b", "c", "d,e"]


def test_p47_c_resolve_single_target_string_is_literal():
    assert dcx._resolve_ref_targets(Namespace(target="a,b", targets=None)) == ["a,b"]


def test_p47_c_resolve_legacy_targets_still_splits_commas():
    args = Namespace(target=None, targets=[" a , b ", "b,c", "a"])
    assert dcx._resolve_ref_targets(args) == ["a", "b", "c"]


def test_p47_c_target_and_targets_stay_mutually_exclusive():
    with pytest.raises(dcx.UsageError):
        dcx._resolve_ref_targets(Namespace(target=["a"], targets=["b"]))


def test_p47_c_repeated_target_empty_list_rejected():
    with pytest.raises(dcx.UsageError):
        dcx._resolve_ref_targets(Namespace(target=[], targets=None))


def _bookmarked_doc(path: Path, pairs):
    doc = Document()
    for text, name in pairs:
        block = {"type": "paragraph", "text": text}
        if name:
            block["bookmark"] = name
        dc.add_block(doc, block)
    doc.save(str(path))
    return doc


def test_p47_c_cli_ref_repeated_target_with_comma_bookmark(tmp_path):
    source = tmp_path / "ref-targets.docx"
    _bookmarked_doc(source, [("甲", "a,b"), ("乙", "c"), ("丙", "d,e"),
                             ("引用：", None)])
    out = tmp_path / "ref-targets-out.docx"
    proc = _run("docx_crossref.py", "ref", str(source), "-o", str(out),
                "--index", "3", "--target", "a,b", "--target", "c",
                "--target", "a,b", "--suffix", "。")
    assert proc.returncode == 0, proc.stderr
    payload = _payload(proc)
    assert [r["target"] for r in payload["references"]] == ["a,b", "c"]
    assert [r["cached"] for r in payload["references"]] == ["甲", "乙"]
    doc = Document(str(out))
    assert doc.paragraphs[3].text == "引用：甲乙。"
    instr = [x.text for x in doc.element.body.iter(qn("w:instrText"))]
    assert any("REF a,b" in (x or "") for x in instr)
    assert any("REF c" in (x or "") for x in instr)


def test_p47_c_cli_merge_contiguous_repeated_target_with_comma_names(tmp_path):
    source = tmp_path / "merge-targets.docx"
    _bookmarked_doc(source, [("[8]", "sec,8"), ("[9]", "sec,9"),
                             ("[10]", "sec,10"), ("引用：", None)])
    out = tmp_path / "merge-targets-out.docx"
    proc = _run("docx_crossref.py", "ref", str(source), "-o", str(out),
                "--index", "3", "--static", "--merge-contiguous",
                "--target", "sec,10", "--target", "sec,8",
                "--target", "sec,9", "--target", "sec,8")
    assert proc.returncode == 0, proc.stderr
    payload = _payload(proc)
    assert payload["merged"] is True and payload["text"] == "[8-10]"
    assert len(payload["references"]) == 3
    doc = Document(str(out))
    assert doc.paragraphs[3].text == "引用：[8-10]"
    assert not list(doc.element.body.iter(qn("w:fldChar")))


def test_p47_c_merge_single_distinct_target_still_rejected():
    doc = Document()
    doc.add_paragraph("引用：")
    args = Namespace(index=0, target=["one", "one"], targets=None,
                     format="default", cached=None, static=True,
                     merge_contiguous=True, hyperlink=False,
                     no_hyperlink=False, allow_missing=False,
                     superscript=False, vert_align="normal",
                     no_mergeformat=False, prefix="", suffix="")
    with pytest.raises(dcx.UsageError) as exc:
        dcx.cmd_ref(doc, args)
    assert "at least two distinct" in str(exc.value)


# --------------------------------------------------------------------------
# D. merge-contiguous lexical contract: ASCII digits, no leading zeros,
#    no range/group separator in the wrapper
# --------------------------------------------------------------------------
@pytest.mark.parametrize("values, expected", [
    (["[8]", "[9]", "[10]"], "[8-10]"),
    (["[ 8 ]", "[ 9 ]", "[ 10 ]"], "[ 8-10 ]"),
    (["（8）", "（9）", "（10）"], "（8-10）"),
    (["[1]", "[2]"], "[1,2]"),
    (["（1）", "（2）", "（3）"], "（1-3）"),
])
def test_p47_d_merge_valid_wrappers_preserved(values, expected):
    planned = [("t%d" % i, value) for i, value in enumerate(values)]
    text, groups = dcx._merge_contiguous_cached(planned)
    assert text == expected
    assert sum(len(g["numbers"]) for g in groups) == len(values)


@pytest.mark.parametrize("values", [
    ["[01]", "[02]", "[03]"],
    ["[007]"],
    ["01", "02", "03"],
])
def test_p47_d_merge_rejects_leading_zero(values):
    planned = [("t%d" % i, value) for i, value in enumerate(values)]
    with pytest.raises(dcx.UsageError) as exc:
        dcx._merge_contiguous_cached(planned)
    assert "leading zero" in str(exc.value)


@pytest.mark.parametrize("digit", ["١", "１", "१", "一"])
def test_p47_d_merge_rejects_non_ascii_digits(digit):
    values = ["[%s]" % digit, "[%s%s]" % (digit, digit), "[%s%s%s]" % (digit, digit, digit)]
    planned = [("t%d" % i, value) for i, value in enumerate(values)]
    with pytest.raises(dcx.UsageError) as exc:
        dcx._merge_contiguous_cached(planned)
    assert "ASCII" in str(exc.value)


@pytest.mark.parametrize("values", [
    ["-1", "-2", "-3"],
    ["[1-]", "[2-]", "[3-]"],
    [",1", ",2", ",3"],
    ["[1,]", "[2,]", "[3,]"],
    ["，1", "，2", "，3"],
    ["[1，]", "[2，]", "[3，]"],
    ["–1", "–2", "–3"],
    ["—1", "—2", "—3"],
    ["#1", "#2", "#3"],
    ["§1", "§2", "§3"],
])
def test_p47_d_merge_rejects_ambiguous_wrappers(values):
    planned = [("t%d" % i, value) for i, value in enumerate(values)]
    with pytest.raises(dcx.UsageError) as exc:
        dcx._merge_contiguous_cached(planned)
    assert "unsupported" in str(exc.value)


@pytest.mark.parametrize("values", [
    ["[01]", "[02]", "[03]"],
    ["[１]", "[２]", "[３]"],
    ["-1", "-2", "-3"],
    ["[1-]", "[2-]", "[3-]"],
])
def test_p47_d_cli_bad_merge_exit2_file_bytes_unchanged(tmp_path, values):
    source = tmp_path / "bad-merge.docx"
    doc = Document()
    for i, value in enumerate(values):
        dc.add_block(doc, {"type": "paragraph", "text": value,
                           "bookmark": "m%d" % i})
    dc.add_block(doc, {"type": "paragraph", "text": "引用："})
    doc.save(str(source))
    before = source.read_bytes()
    digest = hashlib.sha256(before).hexdigest()
    proc = _run("docx_crossref.py", "ref", str(source), "--index", "3",
                "--static", "--merge-contiguous", "--target", "m0",
                "--target", "m1", "--target", "m2")
    assert proc.returncode == 2, (proc.stdout, proc.stderr)
    assert proc.stdout == ""
    assert proc.stderr.startswith("docx_crossref.py: error: ")
    assert "Traceback" not in proc.stderr
    assert source.read_bytes() == before
    assert hashlib.sha256(source.read_bytes()).hexdigest() == digest


# --------------------------------------------------------------------------
# E. shared complex-field scanner in both check_crossref_anchors and validate
# --------------------------------------------------------------------------
def _esc(text: str) -> str:
    return (text.replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def _p(*inner: str) -> str:
    return '<w:p xmlns:w="%s">%s</w:p>' % (W_NS, "".join(inner))


def _text_run(text: str) -> str:
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % _esc(text)


def _instr(text: str) -> str:
    return '<w:r><w:instrText xml:space="preserve">%s</w:instrText></w:r>' % _esc(text)


def _fld(kind: str) -> str:
    return '<w:r><w:fldChar w:fldCharType="%s"/></w:r>' % kind


def _bookmark_para(name: str, bid: int = 1, text: str = "anchor") -> str:
    return _p('<w:bookmarkStart w:id="%d" w:name="%s"/>%s<w:bookmarkEnd w:id="%d"/>'
              % (bid, _esc(name), _text_run(text), bid))


def _field(*instr_parts: str, cached: str = "cached") -> str:
    return _p(_fld("begin"), *[_instr(part) for part in instr_parts],
              _fld("separate"), _text_run(cached), _fld("end"))


def _simple(instr: str, cached: str = "cached") -> str:
    return _p('<w:fldSimple w:instr="%s">%s</w:fldSimple>'
              % (_esc(instr), _text_run(cached)))


def _scan(*pieces: str, wrap_hyperlink: str | None = None):
    doc = Document()
    doc.add_paragraph("正文 body")
    sect = doc.element.body.find(qn("w:sectPr"))
    for piece in pieces:
        el = parse_xml(piece)
        if sect is not None:
            sect.addprevious(el)
        else:
            doc.element.body.append(el)
    targets = dcx.collect_ref_field_targets(doc.element.body)
    report = dcx.check_crossref_anchors(doc)
    issues = dv._crossref_anchor_issues(doc.element)
    return targets, report, issues


def _issue(issues, code):
    hits = [i for i in issues if i.get("code") == code]
    assert len(hits) == 1, issues
    return hits[0]


def test_p47_e_split_keyword_and_target_complex_field_both_scanners():
    pieces = [
        _bookmark_para("_Ref1", 1, "Figure 1"),
        _field(" RE", "F _Ref", "1 \\h ", cached="Figure 1"),
    ]
    targets, report, issues = _scan(*pieces)
    assert targets == ["_Ref1"]
    assert report["targets"] == 1 and report["resolved"] == 1
    assert report["missing"] == []
    assert issues == []


@pytest.mark.parametrize("keyword_parts", [
    (" REF mis", "sing_tar", "get \\h "),
    (" PAGE", "REF miss", "ing_target \\h "),
])
def test_p47_e_split_keyword_or_target_dangling_both_scanners(keyword_parts):
    targets, report, issues = _scan(_field(*keyword_parts))
    assert targets == ["missing_target"]
    assert report["targets"] == 1 and report["missing"] == ["missing_target"]
    issue = _issue(issues, "dangling-ref")
    assert issue["targets"] == ["missing_target"] and issue["count"] == 1


def test_p47_e_fldsimple_missing_and_existing_both_scanners():
    targets, report, issues = _scan(_simple(" REF MissingSimple \\h "))
    assert targets == ["MissingSimple"]
    assert report["missing"] == ["MissingSimple"] and report["resolved"] == 0
    issue = _issue(issues, "dangling-ref")
    assert issue["targets"] == ["MissingSimple"]

    targets, report, issues = _scan(
        _bookmark_para("_Ref1", 1, "Figure 1"),
        _simple(" REF _Ref1 \\h "),
    )
    assert targets == ["_Ref1"]
    assert report["targets"] == 1 and report["resolved"] == 1
    assert report["missing"] == [] and issues == []


def test_p47_e_pageref_and_multiple_refs_aggregate_both_scanners():
    pieces = [
        _field(" REF missing_multi \\h "),
        _field(" PAGEREF missing_multi \\h "),
        _field(" PAGEREF miss", "ing_multi \\h "),
    ]
    targets, report, issues = _scan(*pieces)
    assert targets == ["missing_multi", "missing_multi", "missing_multi"]
    assert report["targets"] == 3 and report["missing"] == ["missing_multi"]
    issue = _issue(issues, "dangling-ref")
    assert issue["targets"] == ["missing_multi"] and issue["count"] == 3
    assert "3 REF/PAGEREF field(s)" in issue["detail"]


def test_p47_e_nested_ref_inside_outer_instruction_is_seen_once():
    inner = (_fld("begin") + _instr(" REF nested_missing \\h ") +
             _fld("separate") + _text_run("x") + _fld("end"))
    outer = _p(_fld("begin"), _instr(" IF "), inner,
               _instr(' = 1 "yes" "no" '), _fld("separate"),
               _text_run("yes"), _fld("end"))
    targets, report, issues = _scan(outer)
    assert targets == ["nested_missing"]
    assert report["missing"] == ["nested_missing"] and report["targets"] == 1
    issue = _issue(issues, "dangling-ref")
    assert issue["targets"] == ["nested_missing"] and issue["count"] == 1


def test_p47_e_outer_ref_and_nested_ref_in_result_both_counted():
    inner = (_fld("begin") + _instr(" REF inner_target \\h ") +
             _fld("separate") + _text_run("in") + _fld("end"))
    outer = _p(_fld("begin"), _instr(" REF outer_target \\h "),
               _fld("separate"), _text_run("out"), inner, _fld("end"))
    targets, report, issues = _scan(
        _bookmark_para("outer_target", 1, "Out"),
        outer,
    )
    assert targets == ["outer_target", "inner_target"]
    assert report["targets"] == 2 and report["resolved"] == 1
    assert report["missing"] == ["inner_target"]
    issue = _issue(issues, "dangling-ref")
    assert issue["targets"] == ["inner_target"] and issue["count"] == 1


def test_p47_e_split_field_inside_hyperlink_both_scanners():
    runs = (_fld("begin") + _instr(" REF miss") + _instr("ing_nested \\h ") +
            _fld("separate") + _text_run("x") + _fld("end"))
    link = '<w:p xmlns:w="%s"><w:hyperlink w:anchor="bm_ok">%s</w:hyperlink></w:p>' % (W_NS, runs)
    targets, report, issues = _scan(_bookmark_para("bm_ok", 1, "ok"), link)
    assert targets == ["missing_nested"]
    assert report["targets"] == 2 and report["missing"] == ["missing_nested"]
    issue = _issue(issues, "dangling-ref")
    assert issue["targets"] == ["missing_nested"] and issue["count"] == 1
    assert "1 REF/PAGEREF field(s), 0 hyperlink anchor(s)" in issue["detail"]


def test_p47_e_malformed_stray_unclosed_not_counted():
    pieces = [
        _p(_instr(" REF stray_missing \\h ")),
        _p(_fld("separate"), _text_run("x"), _fld("end")),
        _p(_fld("end"), _instr(" REF after_end_missing \\h ")),
        _p(_fld("begin"), _instr(" REF "), _fld("separate"),
           _text_run("x"), _fld("end")),
        _p(_fld("begin"), _instr(" REFX not_a_ref \\h "),
           _fld("separate"), _text_run("x"), _fld("end")),
        # Kept last: no following stray end may legitimately close it.
        _p(_fld("begin"), _instr(" REF unclosed_missing \\h "),
           _fld("separate"), _text_run("x")),
    ]
    targets, report, issues = _scan(*pieces)
    assert targets == []
    assert report["targets"] == 0 and report["missing"] == []
    assert issues == []


def test_p47_e_noise_family_rules_preserved():
    pieces = [
        _bookmark_para("_Ref7", 1),
        _bookmark_para("_Toc123456789", 2),
        _bookmark_para("_Reference1", 3),
        _bookmark_para("custom_bm", 4),
    ]
    targets, report, issues = _scan(*pieces)
    assert targets == []
    assert report["missing"] == []
    orphan = _issue(issues, "orphan-ref-bookmark")
    assert orphan["targets"] == ["_Ref7"] and orphan["count"] == 1


def test_p47_e_stray_end_does_not_close_an_unclosed_field():
    pieces = [_p(_fld("begin"), _instr(" IF "), _fld("end"),
                 _instr(" REF should_not_count \\h "))]
    targets, report, issues = _scan(*pieces)
    # The end closes the IF field (which is not REF); the trailing stray
    # instrText has no open field and is ignored.  Nothing is dangling.
    assert targets == []
    assert report["missing"] == [] and issues == []


# --------------------------------------------------------------------------
# F. header/footer numbers: 0, 0.0 and negatives are text; null/absent skip
# --------------------------------------------------------------------------
def _hf_texts(out: Path):
    doc = Document(str(out))
    sec = doc.sections[0]
    head = "\n".join(p.text for p in sec.header.paragraphs)
    foot = "\n".join(p.text for p in sec.footer.paragraphs)
    return head, foot


@pytest.mark.parametrize("header, footer, expected", [
    (0, 0, ("0", "0")),
    (0.0, -3, ("0.0", "-3")),
    (-2.5, 2026, ("-2.5", "2026")),
])
def test_p47_f_falsy_numeric_header_footer_written_as_text(tmp_path, header, footer, expected):
    proc, out = _create(tmp_path, {"header": header, "footer": footer,
                                   "blocks": []}, name="hf-numeric")
    assert proc.returncode == 0, proc.stderr
    assert _payload(proc)["ok"] is True
    assert _hf_texts(out) == expected


@pytest.mark.parametrize("spec_extra", [{}, {"header": None, "footer": None}])
def test_p47_f_absent_or_null_header_footer_skipped(tmp_path, spec_extra):
    spec = {"blocks": [], **spec_extra}
    proc, out = _create(tmp_path, spec, name="hf-absent")
    assert proc.returncode == 0, proc.stderr
    xml = _part(out)
    assert "w:headerReference" not in xml and "w:footerReference" not in xml
    with zipfile.ZipFile(out) as zf:
        assert not [n for n in zf.namelist()
                    if n.startswith("word/header") or n.startswith("word/footer")]


# --------------------------------------------------------------------------
# G. bottom_border false suppresses inherited style border with explicit nil
# --------------------------------------------------------------------------
def _pbdr(para):
    ppr = para._p.find(qn("w:pPr"))
    return None if ppr is None else ppr.find(qn("w:pBdr"))


def _effective_bottom_val(para):
    pbdr = _pbdr(para)
    if pbdr is not None:
        bottom = pbdr.find(qn("w:bottom"))
        if bottom is not None:
            return bottom.get(qn("w:val"))
    style = para.style
    seen = set()
    while style is not None:
        sid = style.style_id
        if sid in seen:
            break
        seen.add(sid)
        ppr = style.element.find(qn("w:pPr"))
        pbdr = ppr.find(qn("w:pBdr")) if ppr is not None else None
        bottom = pbdr.find(qn("w:bottom")) if pbdr is not None else None
        if bottom is not None:
            return bottom.get(qn("w:val"))
        style = style.base_style
    return None


def test_p47_g_title_style_bottom_border_false_writes_explicit_nil(tmp_path):
    spec = {"blocks": [{"type": "paragraph", "text": "Title text",
                        "style": "Title", "bottom_border": False,
                        "alignment": "center", "space_after_pt": 6}]}
    proc, out = _create(tmp_path, spec, name="title-border-false")
    assert proc.returncode == 0, proc.stderr
    para = Document(str(out)).paragraphs[0]
    pbdr = _pbdr(para)
    assert pbdr is not None and len(pbdr) == 1
    bottom = pbdr.find(qn("w:bottom"))
    assert bottom is not None and bottom.get(qn("w:val")) == "nil"
    assert bottom.attrib == {qn("w:val"): "nil"}
    tags = [child.tag.split("}")[-1] for child in para._p.find(qn("w:pPr"))]
    assert tags.index("pStyle") < tags.index("pBdr")
    for later in ("spacing", "ind", "jc"):
        if later in tags:
            assert tags.index("pBdr") < tags.index(later), tags
    assert _effective_bottom_val(para) == "nil"


def test_p47_g_custom_style_and_basedon_chain_false_suppressed():
    doc = Document()
    parent = doc.styles.add_style("P47BorderedParent", WD_STYLE_TYPE.PARAGRAPH)
    ppr = parent.element.get_or_add_pPr()
    pbdr_style = OxmlElement("w:pBdr")
    bottom_style = OxmlElement("w:bottom")
    bottom_style.set(qn("w:val"), "single")
    bottom_style.set(qn("w:sz"), "12")
    bottom_style.set(qn("w:space"), "1")
    bottom_style.set(qn("w:color"), "000000")
    pbdr_style.append(bottom_style)
    ppr.append(pbdr_style)
    child = doc.styles.add_style("P47BorderedChild", WD_STYLE_TYPE.PARAGRAPH)
    child.base_style = parent
    dc.add_block(doc, {"type": "paragraph", "text": "child",
                       "style": "P47BorderedChild", "bottom_border": False})
    para = doc.paragraphs[-1]
    pbdr = _pbdr(para)
    assert pbdr is not None
    bottom = pbdr.find(qn("w:bottom"))
    assert bottom is not None and bottom.get(qn("w:val")) == "nil"
    assert _effective_bottom_val(para) == "nil"


def test_p47_g_plain_paragraph_false_still_no_empty_pbdr():
    doc = Document()
    dc.add_block(doc, {"type": "paragraph", "text": "plain",
                       "bottom_border": False})
    assert _pbdr(doc.paragraphs[0]) is None


def test_p47_g_direct_true_and_other_styles_unchanged():
    doc = Document()
    dc.add_block(doc, {"type": "paragraph", "text": "true",
                       "bottom_border": True})
    dc.add_block(doc, {"type": "paragraph", "text": "dots",
                       "bottom_border": {"style": "dotted", "size": 6,
                                         "space": 2, "color": "FF0000"}})
    b1 = _pbdr(doc.paragraphs[0]).find(qn("w:bottom"))
    assert b1.get(qn("w:val")) == "single" and b1.get(qn("w:sz")) == "8"
    b2 = _pbdr(doc.paragraphs[1]).find(qn("w:bottom"))
    assert b2.get(qn("w:val")) == "dotted" and b2.get(qn("w:color")) == "FF0000"
