# -*- coding: utf-8 -*-
"""docx_edit.py insert-many 批量插入子命令。

覆盖口径：
* 基本批量插入：顺序正确、后续内容顺延、inserted_at 为实测连续下标；
* 与逐次 insert（index+i）等价；
* 空文档 index 0、末尾合法边界 index N-1、带 style、未知 style 与现有 insert 一致；
* --texts / --texts-file（UTF-8、BOM）与索引只数 body 段落；
* 非法 JSON、空数组、非字符串元素、越界 index：exit 2、stdout 空、
  stderr 单行且无 traceback、源文件字节与 mtime 不变、不产生输出文件；
* 现有单段 insert 回归不变。

Run:  python -X utf8 -m pytest tests/test_edit_insert_many.py -q
"""
from __future__ import annotations

import json
import sys
from pathlib import Path
from types import SimpleNamespace

import pytest

from _helpers import one_error_line, run_cli

SKILL = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL / "scripts"
sys.path.insert(0, str(SCRIPTS))

from docx import Document  # noqa: E402


def run_edit(*args):
    """以真实子进程跑 docx_edit.py：退出码、stdout、stderr 都是 CLI 契约。"""
    return run_cli("docx_edit.py", *map(str, args), text=True,
                   extra_env={"PYTHONUTF8": "1"})


def payload(cp) -> dict:
    assert cp.returncode == 0, (
        f"rc={cp.returncode}\nstdout={cp.stdout}\nstderr={cp.stderr}")
    return json.loads(cp.stdout)


def save(path: Path, paragraphs=()) -> Path:
    doc = Document()
    for text in paragraphs:
        doc.add_paragraph(text)
    doc.save(str(path))
    return path


def js(*items) -> str:
    return json.dumps(list(items), ensure_ascii=False)


def assert_usage_error(cp, src: Path, before: bytes, before_mtime: int,
                       out: Path | None = None) -> str:
    """exit 2 + stdout 空 + stderr 单行无 traceback + 源文件原样 + 无输出文件。"""
    assert cp.returncode == 2, (
        f"rc={cp.returncode}\nstdout={cp.stdout}\nstderr={cp.stderr}")
    assert cp.stdout == ""
    assert "Traceback" not in cp.stderr
    line = one_error_line(cp.stderr)
    assert line.startswith("error: "), line
    assert src.read_bytes() == before, "usage error must not rewrite the input"
    assert src.stat().st_mtime_ns == before_mtime, (
        "usage error must not touch the input file")
    if out is not None:
        assert not out.exists(), f"usage error must not create {out}"
    return line


# ===========================================================================
# 成功路径
# ===========================================================================
def test_basic_insert_many_three_paragraphs_keeps_order_and_shifts_tail(
        tmp_path: Path):
    """3 段按数组顺序插在 index 1 之前，原内容顺延，inserted_at=[1,2,3]。"""
    src = save(tmp_path / "in.docx", ["intro", "middle", "tail"])
    out = tmp_path / "out.docx"
    before = src.read_bytes()

    cp = run_edit("insert-many", src, "--index", 1,
                  "--texts", js("A", "B", "C"), "-o", out)
    res = payload(cp)

    assert res["ok"] is True
    assert res["inserted"] == 3
    assert res["inserted_at"] == [1, 2, 3]
    assert res["texts"] == ["A", "B", "C"]
    assert res["output"] == str(out)
    assert [p.text for p in Document(str(out)).paragraphs] == [
        "intro", "A", "B", "C", "middle", "tail"]
    assert src.read_bytes() == before, "-o 时源文件逐字节不变"


def test_insert_many_matches_repeated_single_inserts(tmp_path: Path):
    """批量结果（文本、样式、落点）与逐次 insert(index+i) 完全等价。"""
    texts = ["甲", "乙", "丙"]
    batch_src = save(tmp_path / "batch.docx", ["zero", "one", "two", "three"])
    single_src = save(tmp_path / "single.docx", ["zero", "one", "two", "three"])

    batch_out = tmp_path / "batch_out.docx"
    res = payload(run_edit("insert-many", batch_src, "--index", 1,
                           "--texts", js(*texts), "--style", "Heading 2",
                           "-o", batch_out))
    assert res["inserted_at"] == [1, 2, 3]

    current = single_src
    for i, text in enumerate(texts, start=1):
        nxt = tmp_path / f"single_step{i}.docx"
        one = payload(run_edit("insert", current, "--index", i,
                               "--text", text, "--style", "Heading 2",
                               "-o", nxt))
        assert one["inserted_at"] == i
        assert one["text"] == text
        current = nxt

    batch_doc = Document(str(batch_out))
    single_doc = Document(str(current))
    batch_shape = [(p.text, p.style.name) for p in batch_doc.paragraphs]
    single_shape = [(p.text, p.style.name) for p in single_doc.paragraphs]
    assert batch_shape == single_shape
    assert [text for text, _style in batch_shape] == [
        "zero", "甲", "乙", "丙", "one", "two", "three"]


def test_insert_many_applies_style_to_every_inserted_paragraph(tmp_path: Path):
    """--style 落到全部新段，邻段样式不变。"""
    src = save(tmp_path / "styled.docx", ["a", "b"])
    out = tmp_path / "styled_out.docx"

    payload(run_edit("insert-many", src, "--index", 1,
                     "--texts", js("H1", "H2", "H3"),
                     "--style", "Heading 1", "-o", out))

    got = Document(str(out))
    assert [(p.text, p.style.name) for p in got.paragraphs] == [
        ("a", "Normal"),
        ("H1", "Heading 1"),
        ("H2", "Heading 1"),
        ("H3", "Heading 1"),
        ("b", "Normal"),
    ]


def test_empty_document_accepts_index_zero_and_inserts_in_order(tmp_path: Path):
    """空 body（N=0）唯一合法点 index 0（即 index == len == 0），多段依次落下。"""
    src = save(tmp_path / "empty.docx")
    out = tmp_path / "empty_out.docx"
    before = src.read_bytes()

    res = payload(run_edit("insert-many", src, "--index", 0,
                           "--texts", js("first", "second", "third"),
                           "-o", out))
    assert res["inserted"] == 3
    assert res["inserted_at"] == [0, 1, 2]
    assert res["texts"] == ["first", "second", "third"]
    assert [p.text for p in Document(str(out)).paragraphs] == [
        "first", "second", "third"]
    assert src.read_bytes() == before


def test_tail_boundary_uses_last_legal_existing_index(tmp_path: Path):
    """非空文档尾部：沿用 _check_insert_index，合法上界是 N-1（最后一段之前）。"""
    src = save(tmp_path / "tail.docx", ["a", "b", "c"])
    out = tmp_path / "tail_out.docx"

    res = payload(run_edit("insert-many", src, "--index", 2,
                           "--texts", js("X", "Y"), "-o", out))
    assert res["inserted_at"] == [2, 3]
    assert [p.text for p in Document(str(out)).paragraphs] == [
        "a", "b", "X", "Y", "c"]


def test_insert_many_defaults_to_in_place(tmp_path: Path):
    """不给 -o 时按既有 CLI 口径原地覆写。"""
    src = save(tmp_path / "inplace.docx", ["zero", "one"])
    res = payload(run_edit("insert-many", src, "--index", 1,
                           "--texts", js("A", "B")))
    assert res["output"] == str(src)
    assert [p.text for p in Document(str(src)).paragraphs] == [
        "zero", "A", "B", "one"]


def test_texts_file_reads_utf8_without_bom(tmp_path: Path):
    """--texts-file 走 UTF-8 读入，中文/符号原样落段。"""
    src = save(tmp_path / "file_src.docx", ["head", "tail"])
    texts = ["第一段", "second line", "第三段 ✓"]
    payload_path = tmp_path / "texts.json"
    payload_path.write_text(json.dumps(texts, ensure_ascii=False),
                            encoding="utf-8")
    out = tmp_path / "file_out.docx"

    res = payload(run_edit("insert-many", src, "--index", 1,
                           "--texts-file", payload_path, "-o", out))
    assert res["inserted"] == 3
    assert res["inserted_at"] == [1, 2, 3]
    assert res["texts"] == texts
    assert [p.text for p in Document(str(out)).paragraphs] == [
        "head", *texts, "tail"]


def test_texts_file_tolerates_utf8_bom(tmp_path: Path):
    """带 UTF-8 BOM 的 JSON 文件也能读。"""
    src = save(tmp_path / "bom_src.docx", ["head", "tail"])
    payload_path = tmp_path / "bom.json"
    payload_path.write_bytes(
        b"\xef\xbb\xbf" + json.dumps(["甲", "乙"], ensure_ascii=False).encode("utf-8"))
    out = tmp_path / "bom_out.docx"

    res = payload(run_edit("insert-many", src, "--index", 1,
                           "--texts-file", payload_path, "-o", out))
    assert res["texts"] == ["甲", "乙"]
    assert res["inserted_at"] == [1, 2]


def test_index_counts_only_body_paragraphs_not_table_cells(tmp_path: Path):
    """index 基准是 doc.paragraphs：表格内段落不计，批量段插在表格之后。"""
    src = tmp_path / "table.docx"
    doc = Document()
    doc.add_paragraph("before")
    table = doc.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "c00"
    table.cell(0, 1).text = "c01"
    doc.add_paragraph("after")
    doc.save(str(src))
    out = tmp_path / "table_out.docx"

    res = payload(run_edit("insert-many", src, "--index", 1,
                           "--texts", js("T1", "T2"), "-o", out))
    assert res["inserted_at"] == [1, 2]

    got = Document(str(out))
    assert [p.text for p in got.paragraphs] == ["before", "T1", "T2", "after"]
    assert got.tables[0].cell(0, 0).text == "c00"
    assert got.tables[0].cell(0, 1).text == "c01"
    body_tags = [child.tag.rsplit("}", 1)[-1] for child in got.element.body]
    assert body_tags == ["p", "tbl", "p", "p", "p", "sectPr"]


def test_inserted_at_is_measured_with_body_index_of(tmp_path: Path, monkeypatch):
    """inserted_at 必须来自 _body_index_of 的逐段实测，不是 args.index + i。"""
    import docx_edit as de

    src = save(tmp_path / "measure.docx", ["a", "b", "c"])
    doc = Document(str(src))
    sentinels = iter([41, 42, 43])
    monkeypatch.setattr(de, "_body_index_of",
                        lambda _doc, _el: next(sentinels))

    res = de.cmd_insert_many(doc, SimpleNamespace(
        index=0, texts=js("X", "Y", "Z"), texts_file=None, style=None))
    assert res["inserted"] == 3
    assert res["inserted_at"] == [41, 42, 43]


def test_help_documents_body_paragraph_base_and_table_exclusion():
    cp = run_edit("insert-many", "--help")
    assert cp.returncode == 0, cp.stderr
    text = " ".join(cp.stdout.split())
    assert "doc.paragraphs" in text
    assert "table-cell paragraphs are not counted" in text
    assert "same _check_insert_index rule as insert" in text
    assert "index == N is out of range" in text
    assert "--texts-file" in text
    assert "--style" in text


# ===========================================================================
# 非法 payload：inline --texts
# ===========================================================================
@pytest.mark.parametrize("texts_arg,needle", [
    pytest.param("not json", "invalid JSON", id="invalid-json"),
    pytest.param('["a",', "invalid JSON", id="truncated-json"),
    pytest.param("[]", "must not be empty", id="empty-array"),
    pytest.param('["ok", 2]', "element 1 must be a string", id="number-element"),
    pytest.param('["ok", false]', "element 1 must be a string", id="bool-element"),
    pytest.param('["ok", null]', "element 1 must be a string", id="null-element"),
    pytest.param('[["nested"]]', "element 0 must be a string", id="nested-array"),
    pytest.param('[{"text": "x"}]', "element 0 must be a string", id="object-element"),
    pytest.param('{"a": "b"}', "expected a JSON array", id="object-not-array"),
    pytest.param('"just a string"', "expected a JSON array", id="string-not-array"),
    pytest.param("123", "expected a JSON array", id="number-not-array"),
    pytest.param("null", "expected a JSON array", id="null-not-array"),
])
def test_invalid_inline_texts_is_a_usage_error_and_writes_nothing(
        tmp_path: Path, texts_arg: str, needle: str):
    src = save(tmp_path / "bad_src.docx", ["a", "b", "c"])
    out = tmp_path / "bad_out.docx"
    before = src.read_bytes()
    before_mtime = src.stat().st_mtime_ns

    cp = run_edit("insert-many", src, "--index", 1,
                  "--texts", texts_arg, "-o", out)
    line = assert_usage_error(cp, src, before, before_mtime, out)
    assert needle in line, line


# ===========================================================================
# 非法 payload：--texts-file
# ===========================================================================
@pytest.mark.parametrize("raw,needle", [
    pytest.param(b'["a",', "invalid JSON", id="invalid-json"),
    pytest.param(b"", "invalid JSON", id="empty-file"),
    pytest.param(b"[]", "must not be empty", id="empty-array"),
    pytest.param(b'["ok", 3.14]', "element 1 must be a string", id="number-element"),
    pytest.param(b'{"a": 1}', "expected a JSON array", id="object-not-array"),
    pytest.param(b'["\xff"]', "cannot read --texts-file", id="invalid-utf8"),
])
def test_invalid_texts_file_is_a_usage_error_and_writes_nothing(
        tmp_path: Path, raw: bytes, needle: str):
    src = save(tmp_path / "badfile_src.docx", ["a", "b", "c"])
    out = tmp_path / "badfile_out.docx"
    bad_payload = tmp_path / "bad.json"
    bad_payload.write_bytes(raw)
    before = src.read_bytes()
    before_mtime = src.stat().st_mtime_ns

    cp = run_edit("insert-many", src, "--index", 1,
                  "--texts-file", bad_payload, "-o", out)
    line = assert_usage_error(cp, src, before, before_mtime, out)
    assert needle in line, line


def test_missing_texts_file_is_a_usage_error_and_writes_nothing(tmp_path: Path):
    src = save(tmp_path / "missingfile_src.docx", ["a", "b"])
    out = tmp_path / "missingfile_out.docx"
    before = src.read_bytes()
    before_mtime = src.stat().st_mtime_ns

    cp = run_edit("insert-many", src, "--index", 1,
                  "--texts-file", tmp_path / "does-not-exist.json", "-o", out)
    line = assert_usage_error(cp, src, before, before_mtime, out)
    assert "cannot read --texts-file" in line


# ===========================================================================
# 非法 index
# ===========================================================================
@pytest.mark.parametrize("bad", [-1, -2, 3, 99])
def test_out_of_range_index_on_nonempty_body_is_a_usage_error(
        tmp_path: Path, bad: int):
    """非空 body：合法范围 [0, N-1]；index == N（差一位）也按现有规则拒绝。"""
    src = save(tmp_path / f"oob_{bad}.docx", ["a", "b", "c"])
    out = tmp_path / f"oob_{bad}_out.docx"
    before = src.read_bytes()
    before_mtime = src.stat().st_mtime_ns

    cp = run_edit("insert-many", src, f"--index={bad}",
                  "--texts", js("X", "Y"), "-o", out)
    line = assert_usage_error(cp, src, before, before_mtime, out)
    assert "out of range" in line
    assert "[0, 2]" in line and "current N=3" in line


def test_out_of_range_index_in_place_does_not_touch_input(tmp_path: Path):
    """不带 -o 的越界调用也必须在 doc.save 之前返回：字节与 mtime 都不变。"""
    src = save(tmp_path / "oob_inplace.docx", ["a", "b", "c"])
    before = src.read_bytes()
    before_mtime = src.stat().st_mtime_ns

    cp = run_edit("insert-many", src, "--index=3", "--texts", js("X"))
    line = assert_usage_error(cp, src, before, before_mtime)
    assert "out of range" in line


@pytest.mark.parametrize("bad", [1, -1, 9])
def test_out_of_range_index_on_empty_body_is_a_usage_error(
        tmp_path: Path, bad: int):
    src = save(tmp_path / f"empty_oob_{bad}.docx")
    out = tmp_path / f"empty_oob_{bad}_out.docx"
    before = src.read_bytes()
    before_mtime = src.stat().st_mtime_ns

    cp = run_edit("insert-many", src, f"--index={bad}",
                  "--texts", js("X"), "-o", out)
    line = assert_usage_error(cp, src, before, before_mtime, out)
    assert "out of range" in line
    assert "current N=0" in line


# ===========================================================================
# 样式错误与现有 insert 一致
# ===========================================================================
def test_unknown_style_matches_existing_insert_failure_and_keeps_bytes(
        tmp_path: Path):
    """未知样式：与单段 insert 同为 KeyError 非零退出，源文件不动、不产生输出。"""
    src = save(tmp_path / "badstyle.docx", ["a", "b"])
    before = src.read_bytes()
    before_mtime = src.stat().st_mtime_ns
    single_out = tmp_path / "single_badstyle_out.docx"
    many_out = tmp_path / "many_badstyle_out.docx"

    cp_single = run_edit("insert", src, "--index", 1, "--text", "X",
                         "--style", "Nope", "-o", single_out)
    cp_many = run_edit("insert-many", src, "--index", 1,
                       "--texts", js("X", "Y"), "--style", "Nope",
                       "-o", many_out)

    assert cp_single.returncode != 0
    assert cp_many.returncode == cp_single.returncode
    assert cp_many.stdout == ""
    assert "KeyError" in cp_many.stderr
    assert "no style with name 'Nope'" in cp_many.stderr
    assert src.read_bytes() == before
    assert src.stat().st_mtime_ns == before_mtime
    assert not single_out.exists()
    assert not many_out.exists()


def test_unknown_style_is_rejected_before_touching_document_in_memory():
    """进程内调用：未知样式在创建任何段落之前就抛出，文档对象零改动。"""
    import docx_edit as de

    doc = Document()
    doc.add_paragraph("a")
    doc.add_paragraph("b")
    with pytest.raises(KeyError):
        de.cmd_insert_many(doc, SimpleNamespace(
            index=1, texts=js("X", "Y"), texts_file=None, style="Nope"))
    assert [p.text for p in doc.paragraphs] == ["a", "b"]


# ===========================================================================
# 现有单段 insert 回归
# ===========================================================================
def test_existing_single_insert_contract_is_unchanged(tmp_path: Path):
    """单段 insert 仍返回 inserted_at/text/ok/output，落点与顺序不变。"""
    src = save(tmp_path / "single_reg.docx", ["a", "b", "c"])
    out = tmp_path / "single_reg_out.docx"

    res = payload(run_edit("insert", src, "--index", 1,
                           "--text", "SOLO", "-o", out))
    assert res == {
        "inserted_at": 1,
        "text": "SOLO",
        "ok": True,
        "output": str(out),
    }
    assert [p.text for p in Document(str(out)).paragraphs] == [
        "a", "SOLO", "b", "c"]


def test_existing_single_insert_still_rejects_index_equal_to_len(tmp_path: Path):
    """单段 insert 的 index == N 行为不变：exit 2、不写盘。"""
    src = save(tmp_path / "single_n.docx", ["a", "b", "c"])
    out = tmp_path / "single_n_out.docx"
    before = src.read_bytes()
    before_mtime = src.stat().st_mtime_ns

    cp = run_edit("insert", src, "--index", 3, "--text", "X", "-o", out)
    line = assert_usage_error(cp, src, before, before_mtime, out)
    assert "out of range" in line
