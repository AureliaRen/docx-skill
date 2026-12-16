# -*- coding: utf-8 -*-
"""docx_edit 段落样式解析回归。

全部 fixture 都在临时目录内用小型合成数据构造：
* 合成的 styles.xml：``w:name="Heading 1"`` / ``"Heading 2"`` /
  ``"Caption"`` 首字母大写（python-docx 的 BabelFish 会转成小写后严格匹配而
  抛 KeyError），``Strong`` 是 paragraph 类型，没有 ``Normal`` 定义，
  ``Heading1`` 重复出现两次（后一个定义带 sz=28 + outlineLvl，按后定义优先生效）。
* 标准 python-docx 模板文档（``w:name="heading 1"`` 小写内部名、Normal 默认段）。
* 边界：没有 Normal 定义且另有默认段样式（请求 Normal 必须明确失败），
  只有 docDefaults 而无显式默认段（清 pStyle 继承合成 Normal），以及空串请求。

Run: python -X utf8 -m pytest -p no:cacheprovider tests/test_p51_edit_style.py -q
"""
from __future__ import annotations

import hashlib
import json
import sys
import zipfile
from pathlib import Path
from types import SimpleNamespace

import pytest

from _helpers import rewrite_part, run_cli

SKILL = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL / "scripts"
sys.path.insert(0, str(SCRIPTS))

from docx import Document  # noqa: E402
from docx.enum.style import WD_STYLE_TYPE  # noqa: E402
import docx_edit as de  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def w(tag: str) -> str:
    return f"{{{W}}}{tag}"


def _style_xml(style_id: str, name: str, *, style_type: str = "paragraph",
               default: bool = False, based_on: str | None = None,
               ppr: str = "", rpr: str = "") -> str:
    attrs = f'w:type="{style_type}" w:styleId="{style_id}"'
    if default:
        attrs += ' w:default="1"'
    based = f'<w:basedOn w:val="{based_on}"/>' if based_on else ""
    return (f'<w:style {attrs}><w:name w:val="{name}"/>{based}'
            f'{ppr}{rpr}</w:style>')


_DOC_DEFAULTS = (
    "<w:docDefaults><w:rPrDefault><w:rPr>"
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
    'w:eastAsia="SimSun" w:cs="Times New Roman"/>'
    '<w:sz w:val="24"/><w:szCs w:val="24"/>'
    "</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>"
)


def _styles_xml(*defs: str) -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W}">{_DOC_DEFAULTS}{"".join(defs)}</w:styles>'
    ).encode("utf-8")


_SYNTHETIC_DEFS = (
    _style_xml("Title", "Title", rpr='<w:rPr><w:sz w:val="56"/></w:rPr>'),
    _style_xml("Heading1", "Heading 1",
               rpr='<w:rPr><w:color w:val="2E74B5"/><w:sz w:val="32"/></w:rPr>'),
    _style_xml("Heading2", "Heading 2",
               rpr='<w:rPr><w:color w:val="2E74B5"/><w:sz w:val="26"/></w:rPr>'),
    _style_xml("Strong", "Strong", rpr="<w:rPr><w:b/></w:rPr>"),
    _style_xml("ListParagraph", "List Paragraph"),
    _style_xml("CaptionCust", "Caption"),
    _style_xml("CustomId42", "My Custom Style"),
    # A repeated styleId uses the last definition in document order: this one
    # wins (black 14pt, outline level 0).
    _style_xml(
        "Heading1", "Heading 1",
        ppr='<w:pPr><w:spacing w:before="240" w:after="120"/>'
            '<w:outlineLvl w:val="0"/></w:pPr>',
        rpr='<w:rPr><w:b/><w:color w:val="000000"/><w:sz w:val="28"/></w:rPr>',
    ),
)
SYNTHETIC_STYLES = _styles_xml(*_SYNTHETIC_DEFS)


def _write_doc(tmp_path: Path, name: str = "synthetic.docx", *,
               styles: bytes = SYNTHETIC_STYLES,
               paragraphs=("p0", "p1", "p2"),
               initial_styles: dict[int, str] | None = None) -> Path:
    doc = Document()
    for i, text in enumerate(paragraphs):
        para = doc.add_paragraph(text)
        if initial_styles and i in initial_styles:
            para._p.style = initial_styles[i]
    base = tmp_path / (name + ".base.docx")
    doc.save(str(base))
    out = tmp_path / name
    rewrite_part(base, out, "word/styles.xml", lambda _old: styles)
    base.unlink()
    return out


def _write_standard(tmp_path: Path, name: str = "standard.docx",
                    paragraphs=("a", "b", "c")) -> Path:
    doc = Document()
    for text in paragraphs:
        doc.add_paragraph(text)
    out = tmp_path / name
    doc.save(str(out))
    return out


def _run(*args):
    return run_cli("docx_edit.py", *map(str, args), text=True,
                   extra_env={"PYTHONUTF8": "1"})


def _payload(cp) -> dict:
    assert cp.returncode == 0, (
        f"rc={cp.returncode}\nstdout={cp.stdout}\nstderr={cp.stderr}")
    assert cp.stderr == "", cp.stderr
    return json.loads(cp.stdout.strip())


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _pstyle_val(para) -> str | None:
    ppr = para._p.find(w("pPr"))
    if ppr is None:
        return None
    ps = ppr.find(w("pStyle"))
    return None if ps is None else ps.get(w("val"))


def _document_xml(path: Path) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read("word/document.xml").decode("utf-8")


# ===========================================================================
# fixture 自证：确实复现 python-docx 原查找失败，且重复 ID 末个定义生效
# ===========================================================================
def test_fixture_reproduces_python_docx_lookup_failure_and_last_duplicate(tmp_path):
    src = _write_doc(tmp_path)
    doc = Document(str(src))

    for name in ("Heading 1", "Heading 2", "Caption"):
        with pytest.raises(KeyError, match=f"no style with name '{name}'"):
            doc.styles[name]
    with pytest.raises(KeyError):
        doc.part.get_style_id("Heading 1", WD_STYLE_TYPE.PARAGRAPH)
    # 这份合成样式中 python-docx 原本就能查到的三个（Strong 是 paragraph 样式）
    assert doc.styles["Title"].style_id == "Title"
    assert doc.styles["Strong"].style_id == "Strong"
    assert doc.styles["List Paragraph"].style_id == "ListParagraph"

    effective = de._effective_style_elements(doc)
    h1 = [el for el in effective if el.get(w("styleId")) == "Heading1"]
    assert len(h1) == 1, "重复同 ID 必须折叠成单个有效定义"
    assert h1[0].find(w("rPr")).find(w("sz")).get(w("val")) == "28"
    assert h1[0].find(w("pPr")).find(w("outlineLvl")).get(w("val")) == "0"
    assert de._resolve_paragraph_style(doc, "Heading 1") == "Heading1"


# ===========================================================================
# style 子命令：首字母大写内置名、大小写别名、styleId、自定义实际 ID
# ===========================================================================
@pytest.mark.parametrize("requested,expected_id,expected_name", [
    ("Heading 1", "Heading1", "Heading 1"),
    ("Heading 2", "Heading2", "Heading 2"),
    ("Title", "Title", "Title"),
    ("Strong", "Strong", "Strong"),
    ("List Paragraph", "ListParagraph", "List Paragraph"),
    ("Caption", "CaptionCust", "Caption"),
])
def test_style_accepts_capitalized_builtin_names(tmp_path, requested,
                                                 expected_id, expected_name):
    src = _write_doc(tmp_path)
    before = _sha256(src)
    out = tmp_path / "out.docx"

    cp = _run("style", src, "--index", 1, "--style", requested, "-o", out)
    res = _payload(cp)
    assert res == {"index": 1, "style": requested, "ok": True,
                   "output": str(out)}
    assert "deprecated" not in cp.stderr
    assert _sha256(src) == before

    got = Document(str(out))
    target = got.paragraphs[1]
    assert _pstyle_val(target) == expected_id
    assert target.style.style_id == expected_id
    assert target.style.name == expected_name
    assert target.text == "p1"
    for para in (got.paragraphs[0], got.paragraphs[2]):
        assert _pstyle_val(para) is None
        assert para._p.find(w("pPr")) is None
        assert para.text in ("p0", "p2")


@pytest.mark.parametrize("requested,expected_id", [
    ("heading 1", "Heading1"),
    ("HEADING 2", "Heading2"),
    ("title", "Title"),
    ("strong", "Strong"),
    ("list paragraph", "ListParagraph"),
    ("caption", "CaptionCust"),
    ("CAPTION", "CaptionCust"),
    ("my custom style", "CustomId42"),
    ("Heading1", "Heading1"),
    ("heading1", "Heading1"),
    ("HEADING1", "Heading1"),
    ("ListParagraph", "ListParagraph"),
    ("listparagraph", "ListParagraph"),
    ("CustomId42", "CustomId42"),
    ("customid42", "CustomId42"),
])
def test_style_matches_case_aliases_and_style_ids(tmp_path, requested,
                                                  expected_id):
    src = _write_doc(tmp_path)
    out = tmp_path / "out.docx"
    cp = _run("style", src, "--index", 1, "--style", requested, "-o", out)
    res = _payload(cp)
    assert res["style"] == requested
    assert "deprecated" not in cp.stderr
    got = Document(str(out))
    assert _pstyle_val(got.paragraphs[1]) == expected_id
    assert got.paragraphs[1].style.style_id == expected_id


def test_style_writes_the_documents_actual_style_id_not_a_canonical_guess(tmp_path):
    styles = _styles_xml(
        _style_xml("ArbitraryId_9", "Heading 1",
                   rpr='<w:rPr><w:sz w:val="32"/></w:rPr>'),
        _style_xml("heading 2", "heading 2"),
    )
    src = _write_doc(tmp_path, styles=styles)
    for requested, expected in (("Heading 1", "ArbitraryId_9"),
                                ("arbitraryid_9", "ArbitraryId_9"),
                                ("Heading 2", "heading 2"),
                                ("HEADING 2", "heading 2")):
        out = tmp_path / f"out-{expected}-{requested.replace(' ', '_')}.docx"
        res = _payload(_run("style", src, "--index", 0,
                            "--style", requested, "-o", out))
        assert res["style"] == requested
        got = Document(str(out))
        assert _pstyle_val(got.paragraphs[0]) == expected
        assert got.paragraphs[0].style.style_id == expected


def test_duplicate_style_id_uses_last_definition_for_names(tmp_path):
    styles = _styles_xml(
        _style_xml("TieId", "Old Tie Name",
                   rpr='<w:rPr><w:sz w:val="30"/></w:rPr>'),
        _style_xml("TieId", "New Tie Name",
                   rpr='<w:rPr><w:sz w:val="22"/></w:rPr>'),
    )
    src = _write_doc(tmp_path, "tie.docx", styles=styles)
    doc = Document(str(src))
    effective = de._effective_style_elements(doc)
    assert len(effective) == 1
    assert effective[0].find(w("name")).get(w("val")) == "New Tie Name"
    assert effective[0].find(w("rPr")).find(w("sz")).get(w("val")) == "22"
    with pytest.raises(KeyError):
        de._resolve_paragraph_style(doc, "Old Tie Name")
    assert de._resolve_paragraph_style(doc, "New Tie Name") == "TieId"
    assert de._resolve_paragraph_style(doc, "new tie name") == "TieId"

    out = tmp_path / "tie-out.docx"
    res = _payload(_run("style", src, "--index", 1,
                        "--style", "New Tie Name", "-o", out))
    assert res["style"] == "New Tie Name"
    got = Document(str(out))
    assert _pstyle_val(got.paragraphs[1]) == "TieId"
    # python-docx 读回的是它按第一个原始定义得到的样式对象（同名冲突是
    # 库自身的 get_by_id 取首个）；pStyle 必须仍是文档实际的 styleId。
    assert got.paragraphs[1].style.style_id == "TieId"


# ===========================================================================
# Normal：显式默认段 / 缺失定义时按默认段（清 pStyle、不写悬空引用）
# ===========================================================================
def test_missing_normal_clears_pstyle_without_dangling_reference(tmp_path):
    src = _write_doc(tmp_path, paragraphs=("p0", "p1", "p2"),
                     initial_styles={0: "Heading1", 1: "Title"})
    before = _sha256(src)
    out = tmp_path / "normal-out.docx"

    cp = _run("style", src, "--index", 0, "--style", "Normal", "-o", out)
    res = _payload(cp)
    assert res == {"index": 0, "style": "Normal", "ok": True,
                   "output": str(out)}
    assert _sha256(src) == before

    got = Document(str(out))
    assert _pstyle_val(got.paragraphs[0]) is None
    assert got.paragraphs[0].style is None  # 无 Normal/默认样式定义时 python-docx 返回 None
    assert _pstyle_val(got.paragraphs[1]) == "Title"
    assert _pstyle_val(got.paragraphs[2]) is None
    xml = _document_xml(out)
    assert 'w:pStyle w:val="Normal"' not in xml
    # 小写也走同一 Normal 默认语义
    out2 = tmp_path / "normal2-out.docx"
    _payload(_run("style", src, "--index", 1, "--style", "normal",
                  "-o", out2))
    got2 = Document(str(out2))
    assert _pstyle_val(got2.paragraphs[1]) is None
    assert got2.paragraphs[1].style is None


def _other_default_styles() -> bytes:
    return _styles_xml(
        _style_xml("BodyDefault", "Body Default", default=True,
                   rpr='<w:rPr><w:sz w:val="30"/></w:rPr>'),
        _style_xml("Title", "Title"),
    )


def _styled_cli_args(cmd_name: str, requested: str, src: Path) -> tuple[str, ...]:
    if cmd_name == "style":
        return ("style", str(src), "--index", "1", "--style", requested)
    if cmd_name == "insert":
        return ("insert", str(src), "--index", "1", "--text", "INSERTED NORMAL",
                "--style", requested)
    assert cmd_name == "insert-many"
    return ("insert-many", str(src), "--index", "1", "--texts",
            json.dumps(["MANY NORMAL 1", "MANY NORMAL 2"]),
            "--style", requested)


def test_explicit_default_normal_on_standard_doc_still_clears_pstyle(tmp_path):
    src = _write_standard(tmp_path)
    out = tmp_path / "out.docx"
    res = _payload(_run("style", src, "--index", 0,
                        "--style", "Heading 1", "-o", out))
    assert res["style"] == "Heading 1"
    mid = tmp_path / "mid.docx"
    _payload(_run("style", out, "--index", 0,
                  "--style", "Normal", "-o", mid))
    got = Document(str(mid))
    assert _pstyle_val(got.paragraphs[0]) is None
    assert got.paragraphs[0].style.name == "Normal"


# ===========================================================================
# insert / insert-many：同一解析器生效，邻段与原文不变；未知样式失败无半成品
# ===========================================================================
@pytest.mark.parametrize("requested,expected_id,expected_name", [
    ("Heading 1", "Heading1", "Heading 1"),
    ("heading 2", "Heading2", "Heading 2"),
    ("Heading2", "Heading2", "Heading 2"),
    ("title", "Title", "Title"),
    ("Strong", "Strong", "Strong"),
    ("List Paragraph", "ListParagraph", "List Paragraph"),
])
def test_insert_with_style_preserves_neighbours(tmp_path, requested,
                                                expected_id, expected_name):
    src = _write_doc(tmp_path, paragraphs=("p0", "p1", "p2"),
                     initial_styles={1: "ListParagraph"})
    before = _sha256(src)
    before_pprs = [para._p.pPr.xml if para._p.pPr is not None else None
                   for para in Document(str(src)).paragraphs]
    out = tmp_path / "out.docx"
    cp = _run("insert", src, "--index", 1, "--text", "HEAD",
              "--style", requested, "-o", out)
    res = _payload(cp)
    assert res == {"inserted_at": 1, "text": "HEAD", "ok": True,
                   "output": str(out)}
    assert "deprecated" not in cp.stderr
    assert _sha256(src) == before
    got = Document(str(out))
    assert [para.text for para in got.paragraphs] == ["p0", "HEAD", "p1", "p2"]
    assert [ _pstyle_val(para) for para in got.paragraphs ] == [
        None, expected_id, "ListParagraph", None]
    new_para = got.paragraphs[1]
    assert new_para.style.style_id == expected_id
    assert new_para.style.name == expected_name
    # 邻段前后的 pPr XML 逐字不变（p0 前后无 pPr；p1 的 ListParagraph 原样）
    assert (got.paragraphs[0]._p.pPr is None
            and before_pprs[0] is None)
    assert got.paragraphs[2]._p.pPr.xml == before_pprs[1]
    assert got.paragraphs[3]._p.pPr is None and before_pprs[2] is None


def test_insert_many_with_capitalized_heading2_applies_to_all_inserted(tmp_path):
    src = _write_doc(tmp_path, paragraphs=("intro", "anchor", "tail"),
                     initial_styles={1: "ListParagraph"})
    before = _sha256(src)
    out = tmp_path / "out.docx"
    texts = json.dumps(["A", "B"], ensure_ascii=False)
    cp = _run("insert-many", src, "--index", 1, "--texts", texts,
              "--style", "Heading 2", "-o", out)
    res = _payload(cp)
    assert res == {"inserted": 2, "inserted_at": [1, 2],
                   "texts": ["A", "B"], "ok": True, "output": str(out)}
    assert _sha256(src) == before
    got = Document(str(out))
    assert [para.text for para in got.paragraphs] == [
        "intro", "A", "B", "anchor", "tail"]
    assert [_pstyle_val(para) for para in got.paragraphs] == [
        None, "Heading2", "Heading2", "ListParagraph", None]
    for para in got.paragraphs[1:3]:
        assert para.style.style_id == "Heading2"
        assert para.style.name == "Heading 2"
    assert got.paragraphs[3].style.name == "List Paragraph"


def test_insert_and_insert_many_normal_on_missing_definition_write_no_pstyle(tmp_path):
    src = _write_doc(tmp_path, paragraphs=("p0", "p1"))
    out1 = tmp_path / "insert-normal.docx"
    res1 = _payload(_run("insert", src, "--index", 1, "--text", "N",
                         "--style", "Normal", "-o", out1))
    assert res1["inserted_at"] == 1
    got1 = Document(str(out1))
    assert _pstyle_val(got1.paragraphs[1]) is None
    assert got1.paragraphs[1].style is None
    assert 'w:pStyle w:val="Normal"' not in _document_xml(out1)

    out2 = tmp_path / "insert-many-normal.docx"
    res2 = _payload(_run("insert-many", src, "--index", 1,
                         "--texts", json.dumps(["N1", "N2"]),
                         "--style", "normal", "-o", out2))
    assert res2["inserted_at"] == [1, 2]
    got2 = Document(str(out2))
    assert [_pstyle_val(p) for p in got2.paragraphs] == [None] * 4
    assert 'w:pStyle w:val="Normal"' not in _document_xml(out2)


@pytest.mark.parametrize("cmd_tail", [
    ("style", "--index", 0, "--style", "No Such Style"),
    ("insert", "--index", 1, "--text", "X", "--style", "No Such Style"),
    ("insert-many", "--index", 1, "--texts", '["X"]',
     "--style", "No Such Style"),
])
def test_unknown_style_still_fails_and_leaves_bytes_and_no_output(tmp_path, cmd_tail):
    src = _write_doc(tmp_path)
    before_bytes = src.read_bytes()
    before_mtime = src.stat().st_mtime_ns
    out = tmp_path / "out.docx"
    cp = _run(cmd_tail[0], src, *cmd_tail[1:], "-o", out)
    assert cp.returncode != 0
    assert cp.returncode == 1
    assert cp.stdout == ""
    assert "KeyError" in cp.stderr
    assert "no style with name 'No Such Style'" in cp.stderr
    assert src.read_bytes() == before_bytes
    assert src.stat().st_mtime_ns == before_mtime
    assert not out.exists()


@pytest.mark.parametrize("bad_name", [
    "Heading", "Heading  1", " Heading 1", "Heading 1 ",
    "List  Paragraph", "Normalize", "NoSuchHeading",
])
def test_resolver_is_not_fuzzy_and_does_not_swallow_unknown(tmp_path, bad_name):
    src = _write_doc(tmp_path)
    doc = Document(str(src))
    with pytest.raises(KeyError, match="no style with name"):
        de._resolve_paragraph_style(doc, bad_name)


def test_wrong_type_style_still_raises_valueerror_on_standard_doc(tmp_path):
    # 标准模板里 Strong 是 character 样式；不能当段样式写
    src = _write_standard(tmp_path)
    before = src.read_bytes()
    out = tmp_path / "out.docx"
    cp = _run("style", src, "--index", 0, "--style", "Strong", "-o", out)
    assert cp.returncode == 1
    assert cp.stdout == ""
    assert "ValueError" in cp.stderr
    assert "assigned style is type CHARACTER (2), need type PARAGRAPH (1)" in cp.stderr
    assert src.read_bytes() == before
    assert not out.exists()


@pytest.mark.parametrize("cmd", ["insert", "insert-many", "style"])
def test_unknown_style_does_not_mutate_in_memory_document(tmp_path, cmd):
    src = _write_doc(tmp_path, initial_styles={1: "Title"})
    doc = Document(str(src))
    before_body = doc.element.body.xml
    if cmd == "insert":
        args = SimpleNamespace(index=1, text="X", style="No Such Style")
        with pytest.raises(KeyError):
            de.cmd_insert(doc, args)
    elif cmd == "insert-many":
        args = SimpleNamespace(index=1, texts=json.dumps(["X", "Y"]),
                               texts_file=None, style="No Such Style")
        with pytest.raises(KeyError):
            de.cmd_insert_many(doc, args)
    else:
        args = SimpleNamespace(index=1, style="No Such Style")
        with pytest.raises(KeyError):
            de.cmd_style(doc, args)
    assert doc.element.body.xml == before_body


# ===========================================================================
# 标准 python-docx 文档回归：原有可用写法继续可用，结果一致
# ===========================================================================
@pytest.mark.parametrize("requested,expected_id,expected_name", [
    ("Heading 1", "Heading1", "Heading 1"),
    ("heading 2", "Heading2", "Heading 2"),
    ("Title", "Title", "Title"),
    ("List Paragraph", "ListParagraph", "List Paragraph"),
    ("Caption", "Caption", "Caption"),
    ("Heading3", "Heading3", "Heading 3"),
])
def test_standard_python_docx_document_behaviour_unchanged(tmp_path, requested,
                                                            expected_id, expected_name):
    src = _write_standard(tmp_path)
    out = tmp_path / "out.docx"
    cp = _run("style", src, "--index", 1, "--style", requested, "-o", out)
    res = _payload(cp)
    assert res == {"index": 1, "style": requested, "ok": True,
                   "output": str(out)}
    assert "deprecated" not in cp.stderr
    got = Document(str(out))
    assert _pstyle_val(got.paragraphs[1]) == expected_id
    assert got.paragraphs[1].style.name == expected_name
    assert _pstyle_val(got.paragraphs[0]) is None
    assert _pstyle_val(got.paragraphs[2]) is None


def test_standard_python_docx_insert_and_insert_many_unchanged(tmp_path):
    src = _write_standard(tmp_path, paragraphs=("a", "b"))
    out1 = tmp_path / "ins.docx"
    res1 = _payload(_run("insert", src, "--index", 1, "--text", "H",
                         "--style", "Heading 1", "-o", out1))
    assert res1["inserted_at"] == 1
    got1 = Document(str(out1))
    assert [(p.text, p.style.name) for p in got1.paragraphs] == [
        ("a", "Normal"), ("H", "Heading 1"), ("b", "Normal")]

    out2 = tmp_path / "insmany.docx"
    res2 = _payload(_run("insert-many", src, "--index", 1,
                         "--texts", json.dumps(["H1", "H2"]),
                         "--style", "Heading 2", "-o", out2))
    assert res2["inserted_at"] == [1, 2]
    got2 = Document(str(out2))
    assert [(p.text, p.style.name) for p in got2.paragraphs] == [
        ("a", "Normal"), ("H1", "Heading 2"), ("H2", "Heading 2"),
        ("b", "Normal")]
    assert [_pstyle_val(p) for p in got2.paragraphs] == [
        None, "Heading2", "Heading2", None]


# ===========================================================================
# 缺失 Normal + 另一个显式默认段落样式：不得静默落到别的样式
# ===========================================================================
@pytest.mark.parametrize("requested", ["Normal", "normal", "NORMAL", "nOrMaL"])
def test_missing_normal_with_another_default_is_unknown_in_resolver(tmp_path, requested):
    src = _write_doc(tmp_path, "other-default.docx", styles=_other_default_styles(),
                     initial_styles={0: "Title"})
    doc = Document(str(src))
    assert de._default_paragraph_style_id(de._effective_style_elements(doc)) == "BodyDefault"
    before_body = doc.element.body.xml
    with pytest.raises(KeyError) as excinfo:
        de._resolve_paragraph_style(doc, requested)
    msg = excinfo.value.args[0]
    assert ("no style with name '%s'" % requested) in msg
    assert "missing Normal paragraph style" in msg
    assert "another explicit default paragraph style exists (BodyDefault)" in msg
    assert doc.element.body.xml == before_body


@pytest.mark.parametrize("cmd_name,requested", [
    ("style", "Normal"), ("insert", "NORMAL"), ("insert-many", "nOrMaL"),
])
@pytest.mark.parametrize("out_mode", ["new", "existing", "in-place"])
def test_missing_normal_conflict_cli_rejects_without_output_or_input_change(
        tmp_path, cmd_name, requested, out_mode):
    src = _write_doc(tmp_path, "conflict.docx", styles=_other_default_styles(),
                     initial_styles={0: "Title", 1: "Title", 2: "Title"})
    before_bytes = src.read_bytes()
    before_mtime = src.stat().st_mtime_ns
    out = tmp_path / "result.docx"
    sentinel = b"existing output must survive a rejected command\n"
    output_args = []
    if out_mode == "existing":
        out.write_bytes(sentinel)
        sentinel_mtime = out.stat().st_mtime_ns
        output_args = ["-o", str(out)]
    elif out_mode == "new":
        output_args = ["-o", str(out)]

    cp = _run(*_styled_cli_args(cmd_name, requested, src), *output_args)
    assert cp.returncode == 1
    assert cp.stdout == ""
    assert "KeyError" in cp.stderr
    assert "missing Normal paragraph style" in cp.stderr
    assert "another explicit default paragraph style exists (BodyDefault)" in cp.stderr
    assert src.read_bytes() == before_bytes
    assert src.stat().st_mtime_ns == before_mtime
    if out_mode == "new":
        assert not out.exists(), "rejected command left a new output file"
    elif out_mode == "existing":
        assert out.read_bytes() == sentinel
        assert out.stat().st_mtime_ns == sentinel_mtime


@pytest.mark.parametrize("cmd_name", ["style", "insert", "insert-many"])
def test_missing_normal_conflict_does_not_mutate_in_memory_body(tmp_path, cmd_name):
    src = _write_doc(tmp_path, "conflict-memory.docx", styles=_other_default_styles(),
                     initial_styles={0: "Title", 1: "Title", 2: "Title"})
    doc = Document(str(src))
    before_body = doc.element.body.xml
    before_styles = doc.styles.element.xml
    if cmd_name == "insert":
        args = SimpleNamespace(index=1, text="INSERTED NORMAL", style="Normal")
        call = de.cmd_insert
    elif cmd_name == "insert-many":
        args = SimpleNamespace(index=1, texts=json.dumps(["MANY NORMAL 1", "MANY NORMAL 2"]),
                               texts_file=None, style="Normal")
        call = de.cmd_insert_many
    else:
        args = SimpleNamespace(index=1, style="Normal")
        call = de.cmd_style
    with pytest.raises(KeyError, match="missing Normal paragraph style"):
        call(doc, args)
    assert doc.element.body.xml == before_body
    assert doc.styles.element.xml == before_styles


@pytest.mark.parametrize("normal_id,normal_name", [
    ("Normal", "Normal"),
    ("NormCustom", "Normal"),
    ("NormalCustom", "normal"),
])
def test_defined_normal_with_another_default_writes_its_real_style_id(
        tmp_path, normal_id, normal_name):
    # 只有当 named Normal 段落样式确实缺失时才拒绝；同名定义存在就按实际
    # styleId 应用，即使文档的默认段是另一种样式。
    styles = _styles_xml(
        _style_xml("BodyDefault", "Body Default", default=True),
        _style_xml(normal_id, normal_name,
                   rpr='<w:rPr><w:sz w:val="22"/></w:rPr>'),
        _style_xml("Title", "Title"),
    )
    src = _write_doc(tmp_path, f"defined-{normal_id}.docx", styles=styles,
                     initial_styles={1: "Title"})
    doc = Document(str(src))
    assert de._resolve_paragraph_style(doc, "NORMAL") == normal_id
    out = tmp_path / f"out-{normal_id}.docx"
    res = _payload(_run("style", src, "--index", 1,
                        "--style", "NORMAL", "-o", out))
    assert res == {"index": 1, "style": "NORMAL", "ok": True,
                   "output": str(out)}
    got = Document(str(out))
    assert _pstyle_val(got.paragraphs[1]) == normal_id
    assert got.paragraphs[1].style.style_id == normal_id
    for i in (0, 2):
        assert _pstyle_val(got.paragraphs[i]) is None


@pytest.mark.parametrize("cmd_name", ["style", "insert", "insert-many"])
def test_defined_normal_applies_actual_id_consistently_in_all_commands(tmp_path, cmd_name):
    styles = _styles_xml(
        _style_xml("BodyDefault", "Body Default", default=True),
        _style_xml("NormArbitrary_7", "Normal"),
        _style_xml("Title", "Title"),
    )
    src = _write_doc(tmp_path, f"normal-all-{cmd_name}.docx", styles=styles,
                     initial_styles={1: "Title"})
    out = tmp_path / f"out-{cmd_name}.docx"
    cp = _run(*_styled_cli_args(cmd_name, "Normal", src), "-o", out)
    assert cp.returncode == 0, cp.stderr
    assert cp.stderr == ""
    got = Document(str(out))
    styles_out = [_pstyle_val(p) for p in got.paragraphs]
    if cmd_name == "style":
        assert styles_out == [None, "NormArbitrary_7", None]
        assert [p.text for p in got.paragraphs] == ["p0", "p1", "p2"]
    elif cmd_name == "insert":
        assert styles_out == [None, "NormArbitrary_7", "Title", None]
        assert [p.text for p in got.paragraphs] == [
            "p0", "INSERTED NORMAL", "p1", "p2"]
    else:
        assert styles_out == [None, "NormArbitrary_7", "NormArbitrary_7", "Title", None]
        assert [p.text for p in got.paragraphs] == [
            "p0", "MANY NORMAL 1", "MANY NORMAL 2", "p1", "p2"]
    for i, para in enumerate(got.paragraphs):
        if styles_out[i] == "NormArbitrary_7":
            assert para.style.style_id == "NormArbitrary_7"
        elif styles_out[i] == "Title":
            assert para.style.style_id == "Title"


# ===========================================================================
# 空串不是样式名，即使文档里存在 w:name="" 的样式
# ===========================================================================
_EMPTY_NAME_STYLES = _styles_xml(
    _style_xml("EmptyName", ""),
    _style_xml("Title", "Title"),
)


@pytest.mark.parametrize("has_empty_name", [False, True])
def test_empty_style_request_is_unknown_in_resolver(tmp_path, has_empty_name):
    styles = _EMPTY_NAME_STYLES if has_empty_name else SYNTHETIC_STYLES
    src = _write_doc(tmp_path, f"empty-{has_empty_name}.docx", styles=styles)
    doc = Document(str(src))
    effective = de._effective_style_elements(doc)
    assert de._best_style_match(effective, "") is None
    before_body = doc.element.body.xml
    with pytest.raises(KeyError) as excinfo:
        de._resolve_paragraph_style(doc, "")
    assert excinfo.value.args[0] == "no style with name ''"
    assert doc.element.body.xml == before_body


@pytest.mark.parametrize("cmd_name", ["style", "insert", "insert-many"])
@pytest.mark.parametrize("has_empty_name", [False, True])
def test_empty_style_cli_is_refused_for_every_command(tmp_path, cmd_name, has_empty_name):
    styles = _EMPTY_NAME_STYLES if has_empty_name else SYNTHETIC_STYLES
    src = _write_doc(tmp_path, "empty-cli.docx", styles=styles,
                     initial_styles={1: "Title"})
    before_bytes = src.read_bytes()
    before_mtime = src.stat().st_mtime_ns
    out = tmp_path / "empty-out.docx"
    cp = _run(*_styled_cli_args(cmd_name, "", src), "-o", out)
    assert cp.returncode == 1
    assert cp.stdout == ""
    assert "KeyError" in cp.stderr
    assert "no style with name" in cp.stderr
    assert src.read_bytes() == before_bytes
    assert src.stat().st_mtime_ns == before_mtime
    assert not out.exists()


@pytest.mark.parametrize("cmd_name", ["style", "insert", "insert-many"])
def test_empty_style_does_not_mutate_in_memory_body(tmp_path, cmd_name):
    src = _write_doc(tmp_path, "empty-memory.docx", styles=_EMPTY_NAME_STYLES,
                     initial_styles={1: "Title"})
    doc = Document(str(src))
    before_body = doc.element.body.xml
    if cmd_name == "insert":
        args = SimpleNamespace(index=1, text="X", style="")
        call = de.cmd_insert
    elif cmd_name == "insert-many":
        args = SimpleNamespace(index=1, texts=json.dumps(["X", "Y"]),
                               texts_file=None, style="")
        call = de.cmd_insert_many
    else:
        args = SimpleNamespace(index=1, style="")
        call = de.cmd_style
    with pytest.raises(KeyError) as excinfo:
        call(doc, args)
    assert excinfo.value.args[0] == "no style with name ''"
    assert doc.element.body.xml == before_body
