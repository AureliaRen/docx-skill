# -*- coding: utf-8 -*-
"""``docx_validate`` 的交叉引用锚点检查（``dangling-ref`` /
``orphan-ref-bookmark``）。

两类问题互为镜像：REF/PAGEREF 域或 hyperlink 的 ``w:anchor`` 指向不存在的
书签（dangling-ref）；Word 的 ``_Ref`` 隐藏书签没有任何域或链接指向它
（orphan-ref-bookmark）。两者都是 warning，``ok`` 与退出码不动。
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

TESTS = Path(__file__).resolve().parent
if str(TESTS) not in sys.path:
    sys.path.insert(0, str(TESTS))

from lxml import etree  # noqa: E402

from _helpers import read_json, rewrite_part, run_cli  # noqa: E402

docx = pytest.importorskip("docx", reason="需要 python-docx 造 fixture")

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
DANGLING = "dangling-ref"
ORPHAN = "orphan-ref-bookmark"
CODES = (DANGLING, ORPHAN)


def q(tag: str) -> str:
    return f"{{{W}}}{tag}"


def esc(text: str) -> str:
    return (text.replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def bookmark(name: str, bid: int = 1) -> str:
    return (f'<w:p><w:r><w:t>锚点 {esc(name)}</w:t></w:r>'
            f'<w:bookmarkStart w:id="{bid}" w:name="{esc(name)}"/>'
            f'<w:bookmarkEnd w:id="{bid}"/></w:p>')


def field_runs(instr: str) -> str:
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:instrText xml:space="preserve">{esc(instr)}</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            '<w:r><w:t>cached</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>')


def field(instr: str) -> str:
    return f"<w:p>{field_runs(instr)}</w:p>"


def hyperlink(anchor: str, inner: str = "") -> str:
    if not inner:
        inner = "<w:r><w:t>link</w:t></w:r>"
    return (f'<w:p><w:hyperlink w:anchor="{esc(anchor)}">{inner}'
            f"</w:hyperlink></w:p>")


def make_docx(path: Path, *body_xml: str) -> Path:
    """python-docx 最小文档 + 往 body 的 sectPr 前插入给定 XML 片段。"""
    d = docx.Document()
    d.add_paragraph("正文 body")
    d.save(str(path))

    def transform(blob: bytes) -> bytes:
        root = etree.fromstring(blob)
        body = root.find(q("body"))
        assert body is not None
        if body_xml:
            wrapper = etree.fromstring(
                f'<w:wrap xmlns:w="{W}">{"".join(body_xml)}</w:wrap>')
            sect = body.find(q("sectPr"))
            for child in list(wrapper):
                if sect is not None:
                    sect.addprevious(child)
                else:
                    body.append(child)
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                              standalone=True)

    tmp = path.with_suffix(".tmp.docx")
    rewrite_part(path, tmp, "word/document.xml", transform)
    tmp.replace(path)
    return path


def validate(path: Path) -> tuple[int, dict]:
    proc = run_cli("docx_validate.py", str(path))
    assert proc.stderr == b"", proc.stderr.decode("utf-8", "replace")
    return proc.returncode, read_json(proc)


def anchor_issues(rep: dict) -> list[dict]:
    return [i for i in rep["issues"] if i.get("code") in CODES]


def only(rep: dict, code: str) -> dict:
    hits = [i for i in rep["issues"] if i.get("code") == code]
    assert len(hits) == 1, f"expected exactly one {code}, got {hits!r}"
    return hits[0]


# ------------------------------------------------------------------ 干净文档
def test_clean_document_with_matching_ref_and_hyperlink(tmp_path: Path):
    f = make_docx(
        tmp_path / "clean.docx",
        bookmark("_Ref1", 1),
        field(" REF _Ref1 \\h "),
        bookmark("intro", 2),
        hyperlink("intro"),
    )
    rc, rep = validate(f)
    assert rc == 0
    assert rep["ok"] is True
    assert anchor_issues(rep) == []


def test_document_without_bookmarks_or_fields_is_clean(tmp_path: Path):
    f = make_docx(tmp_path / "plain.docx")
    rc, rep = validate(f)
    assert rc == 0
    assert rep["ok"] is True
    assert anchor_issues(rep) == []


# ------------------------------------------------------------------ dangling
def test_dangling_ref_is_warning_and_keeps_ok(tmp_path: Path):
    f = make_docx(tmp_path / "dangling-ref.docx",
                  field(" REF missing_ref \\h "))
    rc, rep = validate(f)
    assert rc == 0, "warning 不该改退出码"
    assert rep["ok"] is True, "warning 不该把 ok 翻成 False"
    issue = only(rep, DANGLING)
    assert issue["severity"] == "warning"
    assert "missing_ref" in issue["detail"]
    assert "1 occurrence(s)" in issue["detail"]
    assert issue["count"] == 1
    assert issue["targets"] == ["missing_ref"]
    assert "missing_ref" in json_dumps(rep)


def json_dumps(value) -> str:
    import json
    return json.dumps(value, ensure_ascii=False)


def test_dangling_pageref_is_reported(tmp_path: Path):
    f = make_docx(tmp_path / "dangling-pageref.docx",
                  field(" PAGEREF missing_page \\h "))
    rc, rep = validate(f)
    assert rc == 0 and rep["ok"] is True
    issue = only(rep, DANGLING)
    assert issue["severity"] == "warning"
    assert "missing_page" in issue["detail"]
    assert issue["targets"] == ["missing_page"]


def test_dangling_hyperlink_anchor_is_reported(tmp_path: Path):
    f = make_docx(tmp_path / "dangling-anchor.docx",
                  hyperlink("missing_anchor"))
    rc, rep = validate(f)
    assert rc == 0 and rep["ok"] is True
    issue = only(rep, DANGLING)
    assert issue["severity"] == "warning"
    assert "missing_anchor" in issue["detail"]
    assert "1 hyperlink anchor(s)" in issue["detail"]
    assert issue["count"] == 1
    assert issue["targets"] == ["missing_anchor"]


def test_ref_field_nested_inside_hyperlink_is_seen(tmp_path: Path):
    f = make_docx(
        tmp_path / "nested.docx",
        bookmark("bm_ok", 1),
        hyperlink("bm_ok", field_runs(" REF missing_nested \\h ")),
    )
    rc, rep = validate(f)
    assert rc == 0 and rep["ok"] is True
    issue = only(rep, DANGLING)
    assert issue["targets"] == ["missing_nested"]
    assert "missing_nested" in issue["detail"]
    assert "1 REF/PAGEREF field(s)" in issue["detail"]
    assert "bm_ok" not in issue["targets"], "hyperlink 自身指向的 bm_ok 是存在的"


def test_repeated_refs_to_same_missing_target_are_aggregated(tmp_path: Path):
    f = make_docx(
        tmp_path / "aggregate.docx",
        field(" REF missing_multi \\h "),
        field(" PAGEREF missing_multi \\h "),
        hyperlink("missing_multi"),
    )
    rc, rep = validate(f)
    assert rc == 0 and rep["ok"] is True
    assert len([i for i in rep["issues"] if i.get("code") == DANGLING]) == 1
    issue = only(rep, DANGLING)
    assert issue["count"] == 3
    assert issue["targets"] == ["missing_multi"]
    assert "missing_multi (3 occurrence(s): 2 REF/PAGEREF field(s), " \
           "1 hyperlink anchor(s))" in issue["detail"]


def test_distinct_missing_targets_are_listed_together(tmp_path: Path):
    f = make_docx(
        tmp_path / "distinct.docx",
        field(" REF ghost_a \\h "),
        hyperlink("ghost_b"),
    )
    rc, rep = validate(f)
    issue = only(rep, DANGLING)
    assert issue["count"] == 2
    assert issue["targets"] == ["ghost_a", "ghost_b"]
    assert "ghost_a" in issue["detail"] and "ghost_b" in issue["detail"]


def test_malformed_or_empty_instructions_do_not_raise(tmp_path: Path):
    f = make_docx(
        tmp_path / "bad-fields.docx",
        '<w:p><w:r><w:instrText/></w:r>'
        '<w:r><w:instrText> REF </w:instrText></w:r>'
        '<w:r><w:instrText xml:space="preserve"> PAGEREF   </w:instrText></w:r>'
        '<w:r><w:instrText> REFX not_a_ref </w:instrText></w:r>'
        '<w:hyperlink w:anchor=""><w:r><w:t>empty</w:t></w:r></w:hyperlink>'
        '<w:bookmarkStart w:id="9"/></w:p>',
    )
    rc, rep = validate(f)
    assert rc == 0 and rep["ok"] is True
    assert anchor_issues(rep) == []


# ------------------------------------------------------------------ orphan
def test_orphan_ref_bookmark_is_reported(tmp_path: Path):
    f = make_docx(tmp_path / "orphan.docx", bookmark("_Ref1", 1))
    rc, rep = validate(f)
    assert rc == 0, "warning 不该改退出码"
    assert rep["ok"] is True
    issue = only(rep, ORPHAN)
    assert issue["severity"] == "warning"
    assert "_Ref1" in issue["detail"]
    assert issue["count"] == 1
    assert issue["targets"] == ["_Ref1"]


def test_orphan_ref_numbers_and_counts_are_listed(tmp_path: Path):
    f = make_docx(tmp_path / "orphans.docx",
                  bookmark("_Ref123456", 1), bookmark("_Ref7", 2))
    rc, rep = validate(f)
    assert rc == 0 and rep["ok"] is True
    issue = only(rep, ORPHAN)
    assert issue["count"] == 2
    assert issue["targets"] == ["_Ref123456", "_Ref7"]
    assert "_Ref123456 (1 bookmark occurrence(s))" in issue["detail"]
    assert "_Ref7 (1 bookmark occurrence(s))" in issue["detail"]


def test_ref_field_match_suppresses_orphan(tmp_path: Path):
    f = make_docx(tmp_path / "matched.docx",
                  bookmark("_Ref1", 1), field(" REF _Ref1 \\h "))
    rc, rep = validate(f)
    assert rc == 0 and rep["ok"] is True
    assert anchor_issues(rep) == []


def test_hyperlink_anchor_to_ref_bookmark_suppresses_orphan(tmp_path: Path):
    f = make_docx(tmp_path / "linked.docx",
                  bookmark("_Ref7", 1), hyperlink("_Ref7"))
    rc, rep = validate(f)
    assert rc == 0 and rep["ok"] is True
    assert anchor_issues(rep) == []


def test_toc_and_custom_bookmarks_are_not_orphans(tmp_path: Path):
    f = make_docx(tmp_path / "other-bookmarks.docx",
                  bookmark("_Toc123456789", 1),
                  bookmark("my_custom_anchor", 2))
    rc, rep = validate(f)
    assert rc == 0 and rep["ok"] is True
    assert anchor_issues(rep) == []


def test_resolved_ref_plus_stale_ref_reports_only_the_stale_one(tmp_path: Path):
    f = make_docx(
        tmp_path / "mixed.docx",
        bookmark("_Ref1", 1),
        bookmark("_Ref2", 2),
        field(" REF _Ref1 \\h "),
    )
    rc, rep = validate(f)
    assert rc == 0 and rep["ok"] is True
    assert [i.get("code") for i in anchor_issues(rep)] == [ORPHAN]
    issue = only(rep, ORPHAN)
    assert issue["targets"] == ["_Ref2"]
    assert "_Ref1" not in issue["detail"]
