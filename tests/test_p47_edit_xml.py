# -*- coding: utf-8 -*-
"""P47 edit-xml: insert-many must validate XML 1.0 writable characters.

契约：
* 每个字符串逐码点校验 XML 1.0 Char（第五版）；NUL、C0 非法控制符、
  D800-DFFF 代理、U+FFFE/U+FFFF 在解析期就抛 InsertTextsError，
  消息含元素下标、码点与偏移；
* CLI exit 2、stderr 单行 error:、stdout 空、无 Traceback，输入文件与
  已存在的输出文件逐字节、mtime 都不变，不存在的输出文件不创建；
* 直接 API 调用在改文档前失败，document XML 完全不变；
* TAB / LF / CR（CR 由 python-docx 写成换行，读回为 LF）、emoji 与
  多段顺序保持正常；JSON 代理对解码出的标量码点不被误杀；
* 校验通过后若依赖仍在批次中途失败，回滚净空到调用前快照。

Run:  python -X utf8 -m pytest tests/test_p47_edit_xml.py -q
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
from docx.text.paragraph import Paragraph  # noqa: E402

import docx_edit as de  # noqa: E402


def run_edit(*args):
    """Real subprocess: exit code, stdout, stderr are the CLI contract."""
    return run_cli("docx_edit.py", *map(str, args), text=True,
                   extra_env={"PYTHONUTF8": "1"})


def save(path: Path, paragraphs=("anchor", "tail")) -> Path:
    doc = Document()
    for text in paragraphs:
        doc.add_paragraph(text)
    doc.save(str(path))
    return path


def assert_usage_error(cp, src: Path, src_before: bytes, src_mtime: int,
                       out: Path | None = None,
                       out_before: bytes | None = None,
                       out_mtime: int | None = None) -> str:
    """exit 2 + empty stdout + one-line stderr + no bytes/mtime touched."""
    assert cp.returncode == 2, (
        "expected usage exit 2, got rc={}\nstdout={!r}\nstderr={!r}".format(
            cp.returncode, cp.stdout, cp.stderr))
    assert cp.stdout == ""
    assert "Traceback" not in cp.stderr
    assert len(cp.stderr.splitlines()) == 1, cp.stderr
    line = one_error_line(cp.stderr)
    assert line.startswith("error: "), line
    assert line.isascii(), line
    assert src.read_bytes() == src_before, "input bytes changed on a usage error"
    assert src.stat().st_mtime_ns == src_mtime, "input mtime changed"
    if out is not None:
        if out_before is None:
            assert not out.exists(), "usage error created the output file"
        else:
            assert out.read_bytes() == out_before, "existing output bytes changed"
            assert out.stat().st_mtime_ns == out_mtime, "existing output mtime changed"
    return line


# ===========================================================================
# CLI: inline --texts, forbidden code points
# ===========================================================================
@pytest.mark.parametrize("payload,cp_token,index,offset", [
    pytest.param(r'["ok","bad\u0000x"]', "U+0000", 1, 3, id="nul"),
    pytest.param(r'["ok","bad\u0008x"]', "U+0008", 1, 3, id="backspace"),
    pytest.param(r'["ok","bad\u000bx"]', "U+000B", 1, 3, id="vertical-tab"),
    pytest.param(r'["ok","bad\u000cx"]', "U+000C", 1, 3, id="form-feed"),
    pytest.param(r'["ok","bad\u000ex"]', "U+000E", 1, 3, id="shift-out"),
    pytest.param(r'["ok","bad\u001fx"]', "U+001F", 1, 3, id="unit-separator"),
    pytest.param(r'["ok","bad\ud800x"]', "U+D800", 1, 3, id="high-surrogate"),
    pytest.param(r'["ok","bad\udfffx"]', "U+DFFF", 1, 3, id="low-surrogate"),
    pytest.param(r'["ok","bad\ufffex"]', "U+FFFE", 1, 3, id="noncharacter-fffe"),
    pytest.param(r'["ok","bad\uffffx"]', "U+FFFF", 1, 3, id="noncharacter-ffff"),
])
def test_cli_inline_forbidden_code_point_is_usage_error_and_touches_nothing(
        tmp_path: Path, payload: str, cp_token: str, index: int, offset: int):
    """每个非法码点：exit 2 单行 error:、stdout 空、输入与已有输出字节不变。"""
    src = save(tmp_path / "src.docx")
    out = tmp_path / "existing_out.docx"
    sentinel = b"preexisting-output-sentinel\x00\xff"
    out.write_bytes(sentinel)
    src_before = src.read_bytes()
    src_mtime = src.stat().st_mtime_ns
    out_before = out.read_bytes()
    out_mtime = out.stat().st_mtime_ns

    cp = run_edit("insert-many", src, "--index", "1",
                  "--texts", payload, "-o", out)
    line = assert_usage_error(cp, src, src_before, src_mtime,
                              out, out_before, out_mtime)
    assert line.startswith("error: --texts: "), line
    assert "element {} contains".format(index) in line, line
    assert cp_token in line, line
    assert "at offset {}".format(offset) in line, line
    assert "XML 1.0" in line, line
    assert [p.text for p in Document(str(src)).paragraphs] == ["anchor", "tail"]


@pytest.mark.parametrize("payload", [
    r'["ok","bad\u0000x"]',
    r'["ok","bad\ud800x"]',
])
def test_cli_in_place_and_fresh_output_paths_are_untouched(
        tmp_path: Path, payload: str):
    """不带 -o 的原地路径与尚不存在的 -o 路径都零写入。"""
    src = save(tmp_path / "src.docx")
    src_before = src.read_bytes()
    src_mtime = src.stat().st_mtime_ns

    cp_inplace = run_edit("insert-many", src, "--index", "1",
                          "--texts", payload)
    assert_usage_error(cp_inplace, src, src_before, src_mtime)
    assert src.read_bytes() == src_before
    assert [p.text for p in Document(str(src)).paragraphs] == ["anchor", "tail"]

    out = tmp_path / "never_created.docx"
    cp_out = run_edit("insert-many", src, "--index", "1",
                      "--texts", payload, "-o", out)
    assert_usage_error(cp_out, src, src_before, src_mtime, out)
    assert not out.exists()


# ===========================================================================
# CLI: --texts-file goes through the same validation
# ===========================================================================
@pytest.mark.parametrize("raw,cp_token,offset", [
    pytest.param(rb'["ok","bad\u0000x"]', "U+0000", 3, id="nul"),
    pytest.param(rb'["ok","bad\ud800x"]', "U+D800", 3, id="surrogate"),
    pytest.param(rb'["ok","bad\uffffx"]', "U+FFFF", 3, id="noncharacter"),
])
def test_cli_texts_file_forbidden_code_point_is_usage_error(
        tmp_path: Path, raw: bytes, cp_token: str, offset: int):
    src = save(tmp_path / "file_src.docx")
    payload_file = tmp_path / "payload.json"
    payload_file.write_bytes(raw)
    out = tmp_path / "out.docx"
    sentinel = b"do-not-overwrite-me"
    out.write_bytes(sentinel)
    src_before = src.read_bytes()
    src_mtime = src.stat().st_mtime_ns
    out_before = out.read_bytes()
    out_mtime = out.stat().st_mtime_ns

    cp = run_edit("insert-many", src, "--index", "1",
                  "--texts-file", payload_file, "-o", out)
    line = assert_usage_error(cp, src, src_before, src_mtime,
                              out, out_before, out_mtime)
    assert line.startswith("error: --texts-file: "), line
    assert "element 1 contains" in line, line
    assert cp_token in line, line
    assert "at offset {}".format(offset) in line, line
    assert "XML 1.0" in line, line
    assert payload_file.read_bytes() == raw


# ===========================================================================
# Direct API: InsertTextsError before any in-memory document change
# ===========================================================================
@pytest.mark.parametrize("texts,index,cp_token,offset", [
    pytest.param(["ok", "bad" + chr(0x00) + "x"], 1, "U+0000", 3, id="nul-second"),
    pytest.param(["a" + chr(0x0B) + "b"], 0, "U+000B", 1, id="vt-only"),
    pytest.param(["ok", "bad" + chr(0x1F) + "x"], 1, "U+001F", 3, id="us-second"),
    pytest.param(["ok", "bad" + chr(0xFFFE) + "x"], 1, "U+FFFE", 3, id="fffe"),
    pytest.param(["ok", "bad" + chr(0xFFFF) + "x"], 1, "U+FFFF", 3, id="ffff"),
    pytest.param(["ok", "bad" + chr(0xD800) + "x"], 1, "U+D800", 3, id="high-surrogate"),
    pytest.param(["ok", "bad" + chr(0xDC00) + "x"], 1, "U+DC00", 3, id="low-surrogate"),
])
def test_api_rejects_invalid_payload_before_touching_document(
        index: int, cp_token: str, offset: int, texts: list):
    """直接进程内调用：抛 InsertTextsError，document XML 完全不变。"""
    doc = Document()
    doc.add_paragraph("anchor")
    doc.add_paragraph("tail")
    before_xml = doc.element.xml
    before_body_xml = doc.element.body.xml
    before_texts = [p.text for p in doc.paragraphs]
    before_children = len(doc.element.body)

    # ensure_ascii=True 把控制符/孤立代理写成 JSON 转义，payload 本身是 ASCII。
    payload = json.dumps(texts)
    with pytest.raises(de.InsertTextsError) as ei:
        de.cmd_insert_many(doc, SimpleNamespace(
            index=0, texts=payload, texts_file=None, style=None))

    assert type(ei.value) is de.InsertTextsError
    message = str(ei.value)
    assert message.isascii(), message
    assert "element {} contains".format(index) in message, message
    assert cp_token in message, message
    assert "at offset {}".format(offset) in message, message
    assert "XML 1.0" in message, message
    assert "\n" not in message and "\r" not in message
    assert doc.element.xml == before_xml
    assert doc.element.body.xml == before_body_xml
    assert [p.text for p in doc.paragraphs] == before_texts
    assert len(doc.element.body) == before_children


# ===========================================================================
# Code-point coverage (in-process; fast)
# ===========================================================================
def _xml10_forbidden_codepoints() -> list:
    """Every code point a Python str can hold that XML 1.0 Char excludes."""
    return (list(range(0x00, 0x09))          # NUL, SOH..BS
            + [0x0B, 0x0C]                   # VT, FF
            + list(range(0x0E, 0x20))        # SO..US (0x0D CR is legal)
            + list(range(0xD800, 0xE000))    # surrogate block
            + [0xFFFE, 0xFFFF])              # excluded BMP noncharacters


def test_every_xml10_forbidden_code_point_is_rejected_with_index_and_offset():
    bad_cps = _xml10_forbidden_codepoints()
    assert len(bad_cps) == 2079
    for cp in bad_cps:
        ch = chr(cp)
        token = "U+{:04X}".format(cp)
        finding = de._first_xml10_forbidden("A" + ch + "B")
        assert finding is not None, token
        offset, description = finding
        assert offset == 1, token
        assert token in description, (token, description)

        payload = json.dumps(["ok", "A" + ch + "B"])
        with pytest.raises(de.InsertTextsError) as ei:
            de._parse_insert_texts(payload, "--texts")
        message = str(ei.value)
        assert message.startswith("--texts: element 1 contains "), message
        assert token in message, (token, message)
        assert "at offset 1" in message, (token, message)
        assert "XML 1.0" in message, (token, message)
        assert message.isascii(), (token, message)


def test_first_forbidden_code_point_is_the_one_reported():
    payload = json.dumps(["ok" + chr(0x0B) + chr(0xFFFF) + chr(0xD800)])
    with pytest.raises(de.InsertTextsError) as ei:
        de._parse_insert_texts(payload, "--texts")
    message = str(ei.value)
    assert "element 0 contains control character U+000B at offset 2" in message, message
    assert "U+FFFF" not in message and "U+D800" not in message


def test_xml10_valid_boundary_code_points_are_accepted():
    """Legal boundaries (TAB/LF/CR, 0x20/0x7F/0x80, D7FF/E000, FDD0/FFFD,
    supplementary planes incl. surrogate-pair JSON escapes) stay accepted."""
    valid_cps = [
        0x09, 0x0A, 0x0D, 0x20, 0x7E, 0x7F, 0x80, 0x85, 0x9F, 0xA0,
        0xD7FF, 0xE000, 0xFDD0, 0xFFFD, 0x10000, 0x1F600, 0x10FFFF,
    ]
    chars = [chr(cp) for cp in valid_cps]
    for cp, ch in zip(valid_cps, chars):
        assert de._first_xml10_forbidden(ch) is None, "U+{:04X}".format(cp)
    payload = json.dumps(chars)  # ensure_ascii=True -> surrogate pairs in JSON
    assert "\\ud83d\\ude00" in payload
    assert de._parse_insert_texts(payload, "--texts") == chars


# ===========================================================================
# Valid payloads keep working: TAB/LF/CR, supplementary chars, order
# ===========================================================================
def test_cli_accepts_tab_lf_cr_and_emoji_and_keeps_order(tmp_path: Path):
    src = save(tmp_path / "valid_src.docx")
    out = tmp_path / "valid_out.docx"
    src_before = src.read_bytes()
    texts = [
        "alpha\tbeta",
        "gamma\ndelta",
        "epsilon\rreturn",
        "表情😀",
        "omega",
    ]
    payload = json.dumps(texts, ensure_ascii=True)
    cp = run_edit("insert-many", src, "--index", "1",
                  "--texts", payload, "-o", out)
    assert cp.returncode == 0, (
        "rc={}\nstdout={}\nstderr={}".format(cp.returncode, cp.stdout, cp.stderr))
    assert cp.stderr == ""
    res = json.loads(cp.stdout)
    # python-docx writes CR as a line break too; reading it back yields LF.
    expected = ["alpha\tbeta", "gamma\ndelta", "epsilon\nreturn", "表情😀", "omega"]
    assert res["ok"] is True
    assert res["inserted"] == 5
    assert res["inserted_at"] == [1, 2, 3, 4, 5]
    assert res["texts"] == expected
    assert [p.text for p in Document(str(out)).paragraphs] == ["anchor", *expected, "tail"]
    assert src.read_bytes() == src_before


def test_cli_json_surrogate_pair_decodes_to_scalar_and_is_written(tmp_path: Path):
    """JSON 里的合法高低代理对解码为一个标量码点，不应被当作孤立代理拒绝。"""
    src = save(tmp_path / "pair_src.docx")
    out = tmp_path / "pair_out.docx"
    payload = r'["\ud83d\ude00"]'
    cp = run_edit("insert-many", src, "--index", "1",
                  "--texts", payload, "-o", out)
    assert cp.returncode == 0, cp.stderr
    res = json.loads(cp.stdout)
    assert res["texts"] == ["😀"]
    assert [p.text for p in Document(str(out)).paragraphs] == ["anchor", "😀", "tail"]


# ===========================================================================
# Safety net: an unexpected failure mid-batch rolls the document back
# ===========================================================================
def test_unexpected_midbatch_write_failure_rolls_back_document(monkeypatch):
    """校验通过后依赖仍在插入第二段时创建了空段再抛错：两段改动都回滚。"""
    doc = Document()
    doc.add_paragraph("anchor")
    doc.add_paragraph("tail")
    before_xml = doc.element.xml
    before_texts = [p.text for p in doc.paragraphs]
    original = Paragraph.insert_paragraph_before
    calls = {"n": 0}

    def flaky(self, text=None, style=None):
        calls["n"] += 1
        if calls["n"] == 2:
            # Mimic python-docx creating the paragraph before writing fails.
            self._insert_paragraph_before()
            raise RuntimeError("simulated mid-batch write failure")
        return original(self, text=text, style=style)

    monkeypatch.setattr(Paragraph, "insert_paragraph_before", flaky)
    with pytest.raises(RuntimeError, match="simulated mid-batch write failure"):
        de.cmd_insert_many(doc, SimpleNamespace(
            index=0, texts=json.dumps(["first", "second", "third"]),
            texts_file=None, style=None))

    assert calls["n"] == 2
    assert doc.element.xml == before_xml
    assert [p.text for p in doc.paragraphs] == before_texts
    assert len(doc.paragraphs) == 2


def test_index_reporting_failure_after_insert_also_rolls_back(monkeypatch):
    """事后测量落点失败（InsertIndexError）同样不留下已插入的段。"""
    doc = Document()
    doc.add_paragraph("anchor")
    before_xml = doc.element.xml
    monkeypatch.setattr(de, "_body_index_of", lambda _doc, _el: None)

    with pytest.raises(de.InsertIndexError):
        de.cmd_insert_many(doc, SimpleNamespace(
            index=0, texts=json.dumps(["X", "Y"]),
            texts_file=None, style=None))

    assert doc.element.xml == before_xml
    assert [p.text for p in doc.paragraphs] == ["anchor"]
