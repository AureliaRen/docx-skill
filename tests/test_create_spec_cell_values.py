# -*- coding: utf-8 -*-
"""``docx_create`` refuses a non-scalar table cell / header / footer value.

缺陷（P41-A，已实测复现）：``{"rows": [[{"text": "粗", "bold": true}]]}``
**exit 0**，单元格内容变成 ``{'text': '粗', 'bold': True}`` —— dict 的 repr 被印进
文档。页眉同理：``{"header": {"image": "x.png"}}`` 把 ``{'image': 'x.png'}``
写进每一页的页眉行。

根因与 RT-001 / ``{"hyperlink": false}`` 同一类：**spec 校验只查 key 名、不查
value 形态**，于是错的东西变成静默的字符串。运行期 ``str(text)`` 是公共库
``docx_section.set_hdrftr_text`` 的既有行为（别处可以合法传数字），所以修复
放在 **spec 校验层**：报一行 ``error:``、exit 2、**零写盘**。

「零写盘」是本文件的核心断言，不只看退出码：exit 2 的承诺就是「什么都没写」，
调用方据此可以直接改 spec 重跑，不必担心半个文档躺在那儿。
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from _helpers import one_error_line, run_cli


# ---- helpers ---------------------------------------------------------------

def _create(tmp_path: Path, spec: dict, name: str = "spec"):
    """跑一次真 CLI，返回 ``(proc, out_path)``。"""
    spec_path = tmp_path / (name + ".json")
    spec_path.write_text(json.dumps(spec, ensure_ascii=False),
                         encoding="utf-8")
    out = tmp_path / (name + ".docx")
    proc = run_cli("docx_create.py", str(spec_path), str(out), text=True)
    return proc, out


def _assert_refused(proc, out: Path, must_mention: str) -> str:
    """exit 2 + 恰好一行 ``error:`` + **没有输出文件**。"""
    assert proc.returncode == 2, proc.stderr
    line = one_error_line(proc.stderr)
    assert line.startswith("error: "), line
    assert must_mention in line, line
    assert not out.exists(), (
        "exit 2 promises nothing was written, but %s exists" % out)
    return line


def _read_text(doc: Path) -> dict:
    proc = run_cli("docx_read.py", "--text", str(doc), text=True)
    assert proc.returncode == 0, proc.stderr
    return json.loads(proc.stdout)


# ---- 1. table cells --------------------------------------------------------

def test_a_run_object_in_a_cell_is_refused(tmp_path):
    """The reported defect: a run object pasted into ``rows``."""
    proc, out = _create(tmp_path, {"blocks": [
        {"type": "table", "header": ["a"],
         "rows": [[{"text": "粗", "bold": True}]]}]})
    line = _assert_refused(proc, out, "blocks[0].rows[0][0]")
    assert "plain text" in line
    assert "dict" in line, "the message must name the actual type"
    assert "runs" in line, "and the construct that does support rich text"


def test_a_nested_list_in_a_cell_is_refused(tmp_path):
    proc, out = _create(tmp_path, {"blocks": [
        {"type": "table", "header": ["a"], "rows": [[["x"]]]}]})
    _assert_refused(proc, out, "blocks[0].rows[0][0]")


def test_none_in_a_cell_is_refused(tmp_path):
    """``null`` used to become the four characters ``None``."""
    proc, out = _create(tmp_path, {"blocks": [
        {"type": "table", "header": ["a"], "rows": [[None]]}]})
    _assert_refused(proc, out, "blocks[0].rows[0][0]")


def test_a_non_scalar_header_cell_is_refused(tmp_path):
    proc, out = _create(tmp_path, {"blocks": [
        {"type": "table", "header": [{"text": "h"}], "rows": [["1"]]}]})
    _assert_refused(proc, out, "blocks[0].header[0]")


def test_bool_is_not_a_plain_text_cell(tmp_path):
    """``str(True)`` puts ``True`` in the cell — same rule as ``_check_level``."""
    proc, out = _create(tmp_path, {"blocks": [
        {"type": "table", "header": ["a"], "rows": [[True]]}]})
    _assert_refused(proc, out, "blocks[0].rows[0][0]")


# ---- 2. top-level header / footer ------------------------------------------

def test_a_dict_header_is_refused(tmp_path):
    proc, out = _create(tmp_path, {"header": {"image": "x.png"},
                                   "blocks": []})
    line = _assert_refused(proc, out, "spec.header")
    assert "plain text" in line


def test_a_list_footer_is_refused(tmp_path):
    proc, out = _create(tmp_path, {"footer": ["a", "b"], "blocks": []})
    _assert_refused(proc, out, "spec.footer")


def test_a_string_header_still_builds(tmp_path):
    """The counter-proof: the fix must not reject the documented spelling."""
    proc, out = _create(tmp_path, {"header": "第一章　绪论",
                                   "footer": "内部资料",
                                   "blocks": [{"type": "paragraph",
                                               "text": "正文"}]})
    assert proc.returncode == 0, proc.stderr
    assert out.exists()
    got = _read_text(out)
    assert "第一章　绪论" in got["headers"]
    assert "内部资料" in got["footers"]


def test_an_int_header_is_accepted_and_written_as_text(tmp_path):
    proc, out = _create(tmp_path, {"header": 2026, "blocks": []})
    assert proc.returncode == 0, proc.stderr
    assert "2026" in _read_text(out)["headers"]


# ---- 3. section_break's own header / footer --------------------------------

def test_a_dict_header_inside_a_section_break_is_refused(tmp_path):
    """Same ``set_hdrftr_text`` entry point, so the same refusal."""
    proc, out = _create(tmp_path, {"blocks": [
        {"type": "paragraph", "text": "第一节"},
        {"type": "section_break", "header": {"image": "x.png"}}]})
    _assert_refused(proc, out, "blocks[1].header")


def test_a_dict_footer_inside_a_section_break_is_refused(tmp_path):
    proc, out = _create(tmp_path, {"blocks": [
        {"type": "section_break", "footer": ["a"]}]})
    _assert_refused(proc, out, "blocks[0].footer")


def test_a_string_header_inside_a_section_break_still_builds(tmp_path):
    proc, out = _create(tmp_path, {"blocks": [
        {"type": "paragraph", "text": "第一节"},
        {"type": "section_break", "header": "第一章"}]})
    assert proc.returncode == 0, proc.stderr
    assert out.exists()


# ---- 4. the scalars that must keep working --------------------------------

def test_string_int_and_float_cells_still_build_and_read_back(tmp_path):
    """``int`` must read back as ``3``, not ``3.0``: ``str(3)``, not ``repr``."""
    proc, out = _create(tmp_path, {"blocks": [
        {"type": "table", "header": ["h"],
         "rows": [["s"], [3], [3.5], [0]]}]})
    assert proc.returncode == 0, proc.stderr
    rows = _read_text(out)["tables"][0]
    assert [r[0] for r in rows] == ["h", "s", "3", "3.5", "0"]


def test_a_plain_text_cell_table_is_not_collateral_damage(tmp_path):
    """反例守卫：普通文本表格仍然 exit 0 且内容逐字一致。"""
    proc, out = _create(tmp_path, {"blocks": [
        {"type": "table", "header": ["名称", "数值"],
         "rows": [["甲", "1"], ["乙", "2"]]}]})
    assert proc.returncode == 0, proc.stderr
    assert _read_text(out)["tables"][0] == [["名称", "数值"],
                                            ["甲", "1"],
                                            ["乙", "2"]]


def test_the_row_wider_than_the_table_check_still_fires(tmp_path):
    """The pre-existing width check is untouched and still one line."""
    proc, out = _create(tmp_path, {"blocks": [
        {"type": "table", "header": ["a", "b"],
         "rows": [["1", "2", "3"]]}]})
    line = _assert_refused(proc, out, "rows[0]")
    assert "extra cells would be dropped" in line, line


def test_every_problem_is_reported_in_one_run(tmp_path):
    """Two mistakes, one edit-and-rerun cycle — the existing contract."""
    proc, out = _create(tmp_path, {"header": {"a": 1}, "blocks": [
        {"type": "table", "header": ["a"], "rows": [[None]]}]})
    assert proc.returncode == 2
    line = one_error_line(proc.stderr)
    assert line.count("plain text") == 2, line
    assert "spec.header" in line and "blocks[0].rows[0][0]" in line, line


if __name__ == "__main__":          # pragma: no cover
    raise SystemExit(pytest.main([__file__, "-q"]))
