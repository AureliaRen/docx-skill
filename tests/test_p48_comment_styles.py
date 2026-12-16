# -*- coding: utf-8 -*-
"""P48 regression: native docx_comments.add must leave real style definitions."""
from __future__ import annotations

import shutil
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Pt, RGBColor

from _helpers import read_json, run_cli

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
# ``docx.Document`` is a factory function; inspect a real proxy instance.
_HAS_NATIVE = hasattr(Document(), "add_comment")
_needs_native = pytest.mark.skipif(
    not _HAS_NATIVE,
    reason="python-docx has no Document.add_comment; production uses XML fallback there",
)


def _must_json(proc, rc=0):
    assert proc.returncode == rc, (
        proc.returncode, proc.stdout.decode("utf-8", "replace"),
        proc.stderr.decode("utf-8", "replace"))
    return read_json(proc)


def _base_doc(path: Path, texts=("Alpha beta gamma.", "Second paragraph.")) -> Path:
    doc = Document()
    for text in texts:
        doc.add_paragraph(text)
    doc.save(str(path))
    return path


def _add(src: Path, dst: Path, target: str, text: str, *extra: str):
    return run_cli("docx_comments.py", "add", str(src), "--target", target,
                   "--text", text, "--author", "Reviewer", "--initials", "R",
                   "-o", str(dst), *extra)


def _parts(path: Path):
    with zipfile.ZipFile(str(path)) as zf:
        names = set(zf.namelist())
        document = ET.fromstring(zf.read("word/document.xml"))
        styles = ET.fromstring(zf.read("word/styles.xml"))
        comments = (ET.fromstring(zf.read("word/comments.xml"))
                    if "word/comments.xml" in names else None)
    return document, styles, comments


def _style_map(styles):
    return {s.get(W + "styleId"): s for s in styles.findall(W + "style")}


def _snapshot(el) -> str:
    return ET.tostring(el, encoding="unicode")


def _assert_all_refs_defined(document, comments, styles) -> None:
    defined = _style_map(styles)
    for label, root in (("document.xml", document), ("comments.xml", comments)):
        if root is None:
            continue
        for kind in ("pStyle", "rStyle", "tblStyle"):
            for ref in root.iter(W + kind):
                sid = ref.get(W + "val")
                assert sid in defined, f"{label}: {kind} references undefined {sid!r}"


def _assert_two_registered(styles) -> None:
    defs = _style_map(styles)
    expected = {"CommentReference": ("character", "rStyle"),
                "CommentText": ("paragraph", "pStyle")}
    for sid, (typ, _writer) in expected.items():
        assert sid in defs, f"missing real style definition for {sid}"
        el = defs[sid]
        assert el.get(W + "type") == typ
        name = el.find(W + "name")
        assert name is not None and name.get(W + "val") == sid
    # These are built-in comment styles, not user-defined styles.
    for sid in expected:
        assert defs[sid].get(W + "customStyle") in (None, "0", "false")


@_needs_native
def test_native_add_registers_real_styles_and_validates(tmp_path):
    base = _base_doc(tmp_path / "base.docx")
    before_doc, before_styles, _ = _parts(base)
    before_defs = _style_map(before_styles)
    assert "CommentReference" not in before_defs and "CommentText" not in before_defs
    out = tmp_path / "commented.docx"

    added = _must_json(_add(base, out, "beta gamma", "Check this"))
    assert added["ok"] is True and added["native_api"] is True
    assert added["comment_id"] == "0" and added["anchored_to"] == "beta gamma"

    report = _must_json(run_cli("docx_validate.py", str(out)))
    assert report["ok"] is True and report["issues"] == []
    listed = _must_json(run_cli("docx_comments.py", "list", str(out)))
    assert listed["ok"] is True and len(listed["comments"]) == 1
    c = listed["comments"][0]
    assert (c["id"], c["author"], c["initials"], c["text"], c["anchored_text"]) == (
        "0", "Reviewer", "R", "Check this", "beta gamma")
    assert c["date"]

    doc_root, styles_root, comments_root = _parts(out)
    _assert_two_registered(styles_root)
    _assert_all_refs_defined(doc_root, comments_root, styles_root)
    assert [x.get(W + "val") for x in doc_root.iter(W + "rStyle")] == ["CommentReference"]
    assert [x.get(W + "val") for x in comments_root.iter(W + "pStyle")] == ["CommentText"]
    assert sum(x.get(W + "val") == "CommentReference"
               for x in comments_root.iter(W + "rStyle")) == 1
    assert [p.text for p in Document(str(out)).paragraphs] == [
        "Alpha beta gamma.", "Second paragraph."]

    # Existing styles keep their document order and definition; only the two
    # missing definitions are appended.
    after_defs = _style_map(styles_root)
    assert list(after_defs)[:len(before_defs)] == list(before_defs)
    assert list(after_defs)[len(before_defs):] == ["CommentReference", "CommentText"]
    for sid, before_el in before_defs.items():
        assert _snapshot(after_defs[sid]) == _snapshot(before_el)
    assert [p.text for p in Document(str(base)).paragraphs] == [
        "Alpha beta gamma.", "Second paragraph."]


@_needs_native
def test_repeated_native_adds_do_not_duplicate_styles(tmp_path):
    base = _base_doc(tmp_path / "base3.docx", (
        "Alpha beta gamma.", "Second delta epsilon.", "Third zeta eta."))
    _, before_styles, _ = _parts(base)
    before_ids = list(_style_map(before_styles))
    targets = ["beta gamma", "delta epsilon", "zeta eta"]
    current = base
    for i, target in enumerate(targets):
        nxt = tmp_path / f"step-{i + 1}.docx"
        added = _must_json(_add(current, nxt, target, f"Note {i + 1}"))
        assert added["ok"] is True and added["native_api"] is True
        assert added["comment_id"] == str(i) and added["anchored_to"] == target
        current = nxt

    report = _must_json(run_cli("docx_validate.py", str(current)))
    assert report["ok"] is True and report["issues"] == []
    listed = _must_json(run_cli("docx_comments.py", "list", str(current)))
    assert [c["id"] for c in listed["comments"]] == ["0", "1", "2"]
    assert [c["anchored_text"] for c in listed["comments"]] == targets
    assert [c["text"] for c in listed["comments"]] == [f"Note {i}" for i in (1, 2, 3)]

    doc_root, styles_root, comments_root = _parts(current)
    _assert_two_registered(styles_root)
    _assert_all_refs_defined(doc_root, comments_root, styles_root)
    defs = _style_map(styles_root)
    assert len(styles_root.findall(W + "style")) == len(before_ids) + 2
    assert list(defs) == before_ids + ["CommentReference", "CommentText"]
    assert sum(s.get(W + "styleId") == "CommentReference"
               for s in styles_root.findall(W + "style")) == 1
    assert sum(s.get(W + "styleId") == "CommentText"
               for s in styles_root.findall(W + "style")) == 1
    assert len(list(doc_root.iter(W + "commentReference"))) == 3
    assert len(list(comments_root.iter(W + "comment"))) == 3


def _custom_style_pair(doc, *, only_reference: bool = False):
    ref = doc.styles.add_style("Legacy Review Ref", WD_STYLE_TYPE.CHARACTER,
                               builtin=False)
    ref.style_id = "CommentReference"  # deliberately custom name, fixed id
    ref.font.bold = True
    ref.font.italic = True
    ref.font.color.rgb = RGBColor(0x12, 0x34, 0x56)
    ref.hidden = True
    ref.priority = 17
    if only_reference:
        return
    body = doc.styles.add_style("Legacy Review Body", WD_STYLE_TYPE.PARAGRAPH,
                                 builtin=False)
    body.style_id = "CommentText"
    body.font.name = "Georgia"
    body.font.size = Pt(13)
    body.paragraph_format.left_indent = Pt(24)
    body.paragraph_format.space_before = Pt(4)
    body.hidden = True
    body.priority = 18


@_needs_native
def test_preexisting_same_id_custom_styles_are_not_overwritten(tmp_path):
    base = _base_doc(tmp_path / "custom-base.docx")
    doc = Document(str(base))
    _custom_style_pair(doc)
    doc.save(str(base))
    _, before_styles, _ = _parts(base)
    before_defs = _style_map(before_styles)
    assert before_defs["CommentReference"].get(W + "customStyle") in ("1", "true", "on")
    before_ref = _snapshot(before_defs["CommentReference"])
    before_body = _snapshot(before_defs["CommentText"])
    out = tmp_path / "custom-commented.docx"

    added = _must_json(_add(base, out, "beta gamma", "Keep my styles"))
    assert added["ok"] is True and added["native_api"] is True
    report = _must_json(run_cli("docx_validate.py", str(out)))
    assert report["ok"] is True and report["issues"] == []
    listed = _must_json(run_cli("docx_comments.py", "list", str(out)))
    assert listed["comments"][0]["text"] == "Keep my styles"
    doc_root, styles_root, comments_root = _parts(out)
    _assert_all_refs_defined(doc_root, comments_root, styles_root)
    after_defs = _style_map(styles_root)
    assert list(after_defs) == list(before_defs)
    assert len(styles_root.findall(W + "style")) == len(before_defs)
    assert _snapshot(after_defs["CommentReference"]) == before_ref
    assert _snapshot(after_defs["CommentText"]) == before_body
    assert after_defs["CommentReference"].find(W + "name").get(W + "val") == "Legacy Review Ref"
    assert after_defs["CommentText"].find(W + "name").get(W + "val") == "Legacy Review Body"


@_needs_native
def test_partial_existing_definition_adds_only_the_missing_one(tmp_path):
    base = _base_doc(tmp_path / "partial-base.docx")
    doc = Document(str(base))
    _custom_style_pair(doc, only_reference=True)
    doc.save(str(base))
    _, before_styles, _ = _parts(base)
    before_defs = _style_map(before_styles)
    assert "CommentReference" in before_defs and "CommentText" not in before_defs
    before_ref = _snapshot(before_defs["CommentReference"])
    out = tmp_path / "partial-commented.docx"

    added = _must_json(_add(base, out, "beta gamma", "Fill the other style"))
    assert added["native_api"] is True
    report = _must_json(run_cli("docx_validate.py", str(out)))
    assert report["ok"] is True and report["issues"] == []
    doc_root, styles_root, comments_root = _parts(out)
    _assert_all_refs_defined(doc_root, comments_root, styles_root)
    after_defs = _style_map(styles_root)
    assert list(after_defs) == list(before_defs) + ["CommentText"]
    assert _snapshot(after_defs["CommentReference"]) == before_ref
    assert after_defs["CommentText"].get(W + "type") == "paragraph"
    assert after_defs["CommentText"].find(W + "name").get(W + "val") == "CommentText"


def test_xml_fallback_is_unchanged_and_adds_no_styles(tmp_path):
    base = _base_doc(tmp_path / "base-xml.docx")
    _, before_styles, _ = _parts(base)
    before_ids = list(_style_map(before_styles))
    out = tmp_path / "xml-commented.docx"

    added = _must_json(_add(base, out, "beta gamma", "Fallback note", "--xml"))
    assert added["ok"] is True and added["native_api"] is False
    report = _must_json(run_cli("docx_validate.py", str(out)))
    assert report["ok"] is True and report["issues"] == []
    listed = _must_json(run_cli("docx_comments.py", "list", str(out)))
    c = listed["comments"][0]
    assert (c["id"], c["author"], c["initials"], c["text"], c["anchored_text"]) == (
        "0", "Reviewer", "R", "Fallback note", "beta gamma")
    doc_root, styles_root, comments_root = _parts(out)
    assert list(_style_map(styles_root)) == before_ids
    assert len(styles_root.findall(W + "style")) == len(before_ids)
    assert not list(doc_root.iter(W + "rStyle"))
    assert not list(comments_root.iter(W + "pStyle"))
    assert not list(comments_root.iter(W + "rStyle"))
    _assert_all_refs_defined(doc_root, comments_root, styles_root)


def _word_authored_control() -> Path | None:
    here = Path(__file__).resolve()
    candidates = [
        here.parents[2] / "work" / "p48" / "triage-comments" / "word-authored-comment.docx",
        here.parents[1] / "work" / "p48" / "triage-comments" / "word-authored-comment.docx",
    ]
    return next((p for p in candidates if p.is_file()), None)


@_needs_native
def test_word_authored_control_with_numeric_comment_styles_now_validates(tmp_path):
    control = _word_authored_control()
    if control is None:
        pytest.skip("local Word-authored control fixture not present")
    base = tmp_path / "word-control.docx"
    shutil.copy2(control, base)
    _, before_styles, _ = _parts(base)
    before_defs = _style_map(before_styles)
    assert "CommentReference" not in before_defs and "ae" in before_defs
    out = tmp_path / "word-control-plus-native.docx"

    added = _must_json(_add(base, out, "Alpha beta", "Second native comment"))
    assert added["ok"] is True and added["native_api"] is True
    assert added["comment_id"] == "1" and added["anchored_to"] == "Alpha beta"
    report = _must_json(run_cli("docx_validate.py", str(out)))
    assert report["ok"] is True
    assert not [i for i in report["issues"] if i.get("code") == "missing-style"]
    listed = _must_json(run_cli("docx_comments.py", "list", str(out)))
    assert len(listed["comments"]) == 2
    old, new = listed["comments"]
    assert (old["id"], old["author"], old["text"], old["anchored_text"]) == (
        "0", "Reviewer", "Check this", "beta gamma")
    assert (new["id"], new["author"], new["initials"], new["text"], new["anchored_text"]) == (
        "1", "Reviewer", "R", "Second native comment", "Alpha beta")
    doc_root, styles_root, comments_root = _parts(out)
    _assert_two_registered(styles_root)
    _assert_all_refs_defined(doc_root, comments_root, styles_root)
    after_defs = _style_map(styles_root)
    # Word's numeric definitions survive, with the missing literal IDs appended.
    for sid in ("ae", "af", "af1"):
        assert sid in after_defs
        assert _snapshot(after_defs[sid]) == _snapshot(before_defs[sid])
    assert list(after_defs)[:len(before_defs)] == list(before_defs)
    assert list(after_defs)[len(before_defs):] == ["CommentReference", "CommentText"]


@_needs_native
def test_display_name_collisions_get_literal_ids_with_unique_custom_names(tmp_path):
    base = _base_doc(tmp_path / "collision-base.docx",
                     ("Alpha beta gamma.", "Second delta epsilon."))
    doc = Document(str(base))
    # Valid styles whose display names happen to be the literal ids native
    # python-docx writes do not define those ids.
    ref = doc.styles.add_style("CommentReference", WD_STYLE_TYPE.CHARACTER,
                               builtin=False)
    ref.style_id = "CustomRefId"
    ref.font.italic = True
    ref.font.color.rgb = RGBColor(0xAA, 0x11, 0x22)
    body = doc.styles.add_style("CommentText", WD_STYLE_TYPE.PARAGRAPH,
                                builtin=False)
    body.style_id = "CustomTextId"
    body.font.name = "Georgia"
    body.font.size = Pt(11)
    body.paragraph_format.left_indent = Pt(18)
    # Occupy the first fallback name too; a numeric suffix must be chosen.
    reserved = doc.styles.add_style("CommentReference (docx-skill)",
                                    WD_STYLE_TYPE.CHARACTER, builtin=False)
    reserved.style_id = "ExistingFallbackName"
    reserved.font.subscript = True
    doc.save(str(base))

    _, before_styles, _ = _parts(base)
    before_defs = _style_map(before_styles)
    assert before_defs["CustomRefId"].find(W + "name").get(W + "val") == "CommentReference"
    assert before_defs["CustomTextId"].find(W + "name").get(W + "val") == "CommentText"
    before_snap = {sid: _snapshot(el) for sid, el in before_defs.items()}
    out1 = tmp_path / "collision-step1.docx"
    added1 = _must_json(_add(base, out1, "beta gamma", "Collision note one"))
    assert added1["ok"] is True and added1["native_api"] is True
    assert added1["comment_id"] == "0" and added1["anchored_to"] == "beta gamma"
    report1 = _must_json(run_cli("docx_validate.py", str(out1)))
    assert report1["ok"] is True and report1["issues"] == []
    listed1 = _must_json(run_cli("docx_comments.py", "list", str(out1)))
    c1 = listed1["comments"][0]
    assert (c1["id"], c1["author"], c1["initials"], c1["text"], c1["anchored_text"]) == (
        "0", "Reviewer", "R", "Collision note one", "beta gamma")
    doc_root, styles_root, comments_root = _parts(out1)
    _assert_all_refs_defined(doc_root, comments_root, styles_root)
    after_defs = _style_map(styles_root)
    assert len(after_defs) == len(styles_root.findall(W + "style"))
    assert list(after_defs) == list(before_defs) + ["CommentReference", "CommentText"]
    for sid, snap in before_snap.items():
        assert _snapshot(after_defs[sid]) == snap
    existing_names = [s.find(W + "name").get(W + "val")
                      for s in styles_root.findall(W + "style")]
    assert len(existing_names) == len(set(existing_names))
    assert [s.get(W + "styleId") for s in styles_root.findall(W + "style")] == list(after_defs)
    ref_new = after_defs["CommentReference"]
    assert ref_new.get(W + "type") == "character"
    assert ref_new.get(W + "customStyle") == "1"
    assert ref_new.find(W + "name").get(W + "val") == "CommentReference (docx-skill 2)"
    body_new = after_defs["CommentText"]
    assert body_new.get(W + "type") == "paragraph"
    assert body_new.get(W + "customStyle") == "1"
    assert body_new.find(W + "name").get(W + "val") == "CommentText (docx-skill)"
    # Old definitions still own the conventional names and all old formatting.
    assert after_defs["CustomRefId"].find(W + "name").get(W + "val") == "CommentReference"
    assert after_defs["CustomTextId"].find(W + "name").get(W + "val") == "CommentText"
    assert sum(x.get(W + "val") == "CommentReference"
               for x in doc_root.iter(W + "rStyle")) == 1
    assert [x.get(W + "val") for x in comments_root.iter(W + "pStyle")] == ["CommentText"]
    assert sum(x.get(W + "val") == "CommentReference"
               for x in comments_root.iter(W + "rStyle")) == 1

    # A second native add on the already-repaired package adds no definitions.
    out2 = tmp_path / "collision-step2.docx"
    added2 = _must_json(_add(out1, out2, "delta epsilon", "Collision note two"))
    assert added2["ok"] is True and added2["native_api"] is True
    assert added2["comment_id"] == "1" and added2["anchored_to"] == "delta epsilon"
    report2 = _must_json(run_cli("docx_validate.py", str(out2)))
    assert report2["ok"] is True and report2["issues"] == []
    listed2 = _must_json(run_cli("docx_comments.py", "list", str(out2)))
    assert [(c["id"], c["text"], c["anchored_text"]) for c in listed2["comments"]] == [
        ("0", "Collision note one", "beta gamma"),
        ("1", "Collision note two", "delta epsilon")]
    assert all(c["author"] == "Reviewer" and c["initials"] == "R"
               for c in listed2["comments"])
    doc2, styles2, comments2 = _parts(out2)
    _assert_all_refs_defined(doc2, comments2, styles2)
    defs2 = _style_map(styles2)
    assert list(defs2) == list(after_defs)
    assert len(styles2.findall(W + "style")) == len(before_defs) + 2
    for sid, snap in before_snap.items():
        assert _snapshot(defs2[sid]) == snap
    for sid in ("CommentReference", "CommentText"):
        assert _snapshot(defs2[sid]) == _snapshot(after_defs[sid])
    names2 = [s.find(W + "name").get(W + "val") for s in styles2.findall(W + "style")]
    assert len(names2) == len(set(names2))
    assert len(list(doc2.iter(W + "commentReference"))) == 2
    assert len(list(comments2.iter(W + "comment"))) == 2


@_needs_native
def test_name_collision_fallback_is_independent_per_comment_style(tmp_path):
    base = _base_doc(tmp_path / "mixed-collision-base.docx")
    doc = Document(str(base))
    ref = doc.styles.add_style("CommentReference", WD_STYLE_TYPE.CHARACTER,
                               builtin=False)
    ref.style_id = "CustomRefId"
    ref.font.bold = True
    doc.save(str(base))
    _, before_styles, _ = _parts(base)
    before_defs = _style_map(before_styles)
    assert "CommentReference" not in before_defs and "CommentText" not in before_defs
    before_ref = _snapshot(before_defs["CustomRefId"])
    out = tmp_path / "mixed-collision-out.docx"

    added = _must_json(_add(base, out, "beta gamma", "Mixed collision note"))
    assert added["ok"] is True and added["native_api"] is True
    report = _must_json(run_cli("docx_validate.py", str(out)))
    assert report["ok"] is True and report["issues"] == []
    listed = _must_json(run_cli("docx_comments.py", "list", str(out)))
    c = listed["comments"][0]
    assert (c["author"], c["initials"], c["text"], c["anchored_text"]) == (
        "Reviewer", "R", "Mixed collision note", "beta gamma")
    doc_root, styles_root, comments_root = _parts(out)
    _assert_all_refs_defined(doc_root, comments_root, styles_root)
    defs = _style_map(styles_root)
    assert list(defs) == list(before_defs) + ["CommentReference", "CommentText"]
    assert _snapshot(defs["CustomRefId"]) == before_ref
    # Only the colliding id needs the synthesized custom style.
    assert defs["CommentReference"].get(W + "type") == "character"
    assert defs["CommentReference"].get(W + "customStyle") == "1"
    ref_name = defs["CommentReference"].find(W + "name").get(W + "val")
    assert ref_name == "CommentReference (docx-skill)"
    # The other conventional name is free, so it keeps the normal built-in path.
    assert defs["CommentText"].get(W + "type") == "paragraph"
    assert defs["CommentText"].get(W + "customStyle") is None
    assert defs["CommentText"].find(W + "name").get(W + "val") == "CommentText"
    names = [s.find(W + "name").get(W + "val") for s in styles_root.findall(W + "style")]
    assert len(names) == len(set(names))
    assert len(defs) == len(styles_root.findall(W + "style"))