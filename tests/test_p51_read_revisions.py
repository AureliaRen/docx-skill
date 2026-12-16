# -*- coding: utf-8 -*-
"""P51: detect_revisions comment presence is element-based and entity-safe.

All fixtures are synthetic OOXML packages built from a fresh python-docx
document, never real personal documents.
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_read as R  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
XMLDECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

EMPTY_COMMENTS = (
    XMLDECL + '<w:comments xmlns:w="%s"/>' % W_NS).encode("utf-8")
REAL_COMMENTS = (
    XMLDECL
    + '<w:comments xmlns:w="%s"><w:comment w:id="0" w:author="Reviewer" '
      'w:date="2026-01-01T00:00:00Z" w:initials="R"><w:p><w:r>'
      '<w:t>Synthetic review note</w:t></w:r></w:p></w:comment></w:comments>'
    % W_NS).encode("utf-8")
# What Word can leave behind after the last comment was deleted: anchors and a
# reference remain, but there is no w:comment definition.
AFTER_DELETE_COMMENTS = (
    XMLDECL
    + '<w:comments xmlns:w="%s"><w:commentRangeStart w:id="0"/>'
      '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>'
      '</w:comments>' % W_NS).encode("utf-8")
EMPTY_EXTENDED = (
    XMLDECL + '<w15:commentsEx xmlns:w15="%s"/>' % W15_NS).encode("utf-8")
EMPTY_IDS = (
    XMLDECL + '<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/'
              'office/word/2016/wordml/cid"/>').encode("utf-8")

INS = ('<w:p><w:ins w:id="900" w:author="Reviewer">'
       '<w:r><w:t>Synthetic insertion</w:t></w:r></w:ins></w:p>').encode("utf-8")
DEL = ('<w:p><w:del w:id="901" w:author="Reviewer">'
       '<w:r><w:delText>Synthetic deletion</w:delText></w:r></w:del></w:p>'
       ).encode("utf-8")
RPRCHANGE = ('<w:p><w:r><w:rPr><w:rPrChange w:id="902" w:author="Reviewer">'
             '<w:rPr/></w:rPrChange></w:rPr><w:t>Synthetic format change</w:t>'
             '</w:r></w:p>').encode("utf-8")


def _base_doc(tmp_path):
    doc = Document()
    doc.add_paragraph("Synthetic revision fixture.")
    path = tmp_path / "base.docx"
    doc.save(str(path))
    return path


def _rewrite_zip(src: Path, dst: Path, updates: dict) -> Path:
    """Copy src to dst replacing/adding/deleting named parts (None deletes)."""
    with zipfile.ZipFile(src) as zin:
        existing = zin.namelist()
        contents = {name: zin.read(name) for name in existing}
    for name, data in updates.items():
        if data is None:
            contents.pop(name, None)
        else:
            contents[name] = data
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in contents.items():
            zout.writestr(name, data)
    return dst


def _with_comments(base: Path, dst: Path, comments=None, extra=None) -> Path:
    updates = {}
    if comments is not None:
        updates["word/comments.xml"] = comments
    if extra:
        updates.update(extra)
    return _rewrite_zip(base, dst, updates)


def _inject_body(base: Path, dst: Path, fragment: bytes, extra=None) -> Path:
    with zipfile.ZipFile(base) as zin:
        xml = zin.read("word/document.xml")
    assert xml.count(b"</w:body>") == 1
    xml = xml.replace(b"</w:body>", fragment + b"</w:body>", 1)
    updates = {"word/document.xml": xml}
    if extra:
        updates.update(extra)
    return _rewrite_zip(base, dst, updates)


def _expected(**true_flags):
    out = {"insertions": False, "deletions": False, "format_changes": False,
           "comments": False}
    out.update(true_flags)
    out["has_tracked_changes"] = any(
        out[k] for k in ("insertions", "deletions", "format_changes"))
    return out


def test_fresh_document_without_comments_part_is_false(tmp_path):
    base = _base_doc(tmp_path)
    with zipfile.ZipFile(base) as zf:
        assert "word/comments.xml" not in zf.namelist()
    assert R.detect_revisions(base) == _expected()


@pytest.mark.parametrize("comments", [
    EMPTY_COMMENTS,
    AFTER_DELETE_COMMENTS,
    EMPTY_EXTENDED,
    EMPTY_IDS,
    b"",
    b"   \n\t",
    b"<w:comments xmlns:w=\"" + W_NS.encode("ascii") + b"\">not xml",
    # A different vocabulary's comment-looking element is not a Word comment.
    (XMLDECL + '<x:comments xmlns:x="urn:synthetic:not-word">'
     '<x:comment x:id="0"/></x:comments>').encode("utf-8"),
])
def test_empty_anchor_only_missing_definition_or_metadata_is_not_a_comment(
        tmp_path, comments):
    base = _base_doc(tmp_path)
    # commentsIds is a metadata companion only; some variants below supply just
    # one extra part.  None of these packages has a real w:comment definition.
    dst = _with_comments(base, tmp_path / "case.docx", comments)
    assert R.detect_revisions(dst) == _expected()


def test_metadata_without_main_comments_story_is_false(tmp_path):
    base = _base_doc(tmp_path)
    dst = _rewrite_zip(base, tmp_path / "meta-only.docx", {
        "word/commentsExtended.xml": EMPTY_EXTENDED,
        "word/commentsIds.xml": EMPTY_IDS,
    })
    assert R.detect_revisions(dst) == _expected()


def test_real_comment_element_is_true_even_without_tracked_changes(tmp_path):
    base = _base_doc(tmp_path)
    dst = _with_comments(base, tmp_path / "real.docx", REAL_COMMENTS)
    result = R.detect_revisions(dst)
    assert result == _expected(comments=True)
    assert result["has_tracked_changes"] is False


def test_real_comment_survives_alongside_empty_or_deleted_anchors(tmp_path):
    base = _base_doc(tmp_path)
    mixed = REAL_COMMENTS.replace(
        b"</w:comments>",
        b'<w:commentRangeStart w:id="7"/><w:commentRangeEnd w:id="7"/></w:comments>')
    dst = _with_comments(base, tmp_path / "mixed.docx", mixed,
                         {"word/commentsExtended.xml": EMPTY_EXTENDED})
    assert R.detect_revisions(dst) == _expected(comments=True)


@pytest.mark.parametrize("fragment, flag", [
    (INS, "insertions"),
    (DEL, "deletions"),
    (RPRCHANGE, "format_changes"),
])
def test_tracked_flags_keep_their_markers_and_definition(tmp_path, fragment, flag):
    base = _base_doc(tmp_path)
    dst = _inject_body(base, tmp_path / ("only-%s.docx" % flag), fragment)
    result = R.detect_revisions(dst)
    assert result == _expected(**{flag: True})
    assert result["comments"] is False
    # has_tracked_changes is exactly the OR of the three tracked flags.
    assert result["has_tracked_changes"] is True


def test_tracked_changes_and_real_comment_are_independent_flags(tmp_path):
    base = _base_doc(tmp_path)
    dst = _inject_body(base, tmp_path / "both.docx", INS,
                       {"word/comments.xml": REAL_COMMENTS})
    assert R.detect_revisions(dst) == _expected(insertions=True, comments=True)


def test_tracked_changes_with_empty_comments_part_reports_false_comment(tmp_path):
    base = _base_doc(tmp_path)
    dst = _inject_body(base, tmp_path / "tracked-empty-comments.docx", DEL,
                       {"word/comments.xml": EMPTY_COMMENTS})
    assert R.detect_revisions(dst) == _expected(deletions=True)


def test_all_three_tracked_flags_and_real_comment(tmp_path):
    base = _base_doc(tmp_path)
    dst = _inject_body(base, tmp_path / "all.docx", INS + DEL + RPRCHANGE,
                       {"word/comments.xml": REAL_COMMENTS})
    assert R.detect_revisions(dst) == _expected(
        insertions=True, deletions=True, format_changes=True, comments=True)


def _entity_payload(encoding):
    text = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<!DOCTYPE comments [<!ENTITY xxe SYSTEM "file:///p51-sentinel-must-not-load">'
        '<!ENTITY a "ok"><!ENTITY b "&a;&a;&a;&a;">]>'
        '<w:comments xmlns:w="%s"><w:comment w:id="0"><w:p><w:r>'
        '<w:t>&xxe;&b;</w:t></w:r></w:p></w:comment></w:comments>' % W_NS)
    if encoding == "utf-16":
        return text.replace('encoding="UTF-8"', 'encoding="UTF-16"').encode("utf-16")
    return text.encode("utf-8")


@pytest.mark.parametrize("encoding", ["utf-8", "utf-16"])
def test_doctype_and_entity_declarations_are_rejected_without_expansion(
        tmp_path, encoding):
    base = _base_doc(tmp_path)
    dst = _with_comments(base, tmp_path / ("entity-%s.docx" % encoding),
                         _entity_payload(encoding))
    # Even though a w:comment element is present, a DTD-bearing part is refused.
    # The parser is non-resolving and the explicit declaration checks reject it.
    assert R.detect_revisions(dst) == _expected()


def test_path_string_and_pathlib_forms_agree(tmp_path):
    base = _base_doc(tmp_path)
    dst = _with_comments(base, tmp_path / "path.docx", REAL_COMMENTS)
    assert R.detect_revisions(str(dst)) == R.detect_revisions(dst)
