# -*- coding: utf-8 -*-
"""``runs[]`` 的 ``color`` / ``highlight``：字色与荧光笔底色。

缺陷（P41-A，已实测复现）：``{"runs": [{"text": "红字", "color": "FF0000"}]}``
**exit 2** —— ``blocks[0].runs[0]: unknown key "color"``。``RUN_KEYS`` 里只有
``bold italic subscript superscript text underline vert_align``，于是 spec 面上
根本没有「给几个字上色」这条路。

本文件的断言分三层，缺一层就是假绿：

1. **值归一**：``FF0000`` / ``#00a0ff`` → ``w:val``；``auto`` 原样；
   ``F00`` / ``red`` 是 exit 2 一行 error 且零写盘。
2. **元素位置**：``CT_RPr`` 是 ``xsd:sequence``，``w:color`` 必须在 ``w:sz`` 之后、
   ``w:highlight``/``w:u`` 之前。位置错了 Word **静默丢弃**，``docx_validate`` 也看不
   出来，所以这里读子元素 tag 列表逐位断言，不用字符串 find。
3. **颜色与高亮是两件事**：同时给时两个元素都在，不会互相覆盖。

规则来源是 ``docx_edit.normalize_color`` / ``HIGHLIGHT_VALUES``（单一来源，
``docx_create`` 以延迟 import 复用，未复制实现），所以这里额外钉一条：spec 与
``docx_edit char-format`` 接受同一套拼写。
"""
from __future__ import annotations

import json
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from _helpers import one_error_line, run_cli

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


# ---- helpers ---------------------------------------------------------------

def _create(tmp_path: Path, runs: list, name: str = "spec"):
    spec = {"blocks": [{"type": "paragraph", "runs": runs}]}
    spec_path = tmp_path / (name + ".json")
    spec_path.write_text(json.dumps(spec, ensure_ascii=False),
                         encoding="utf-8")
    out = tmp_path / (name + ".docx")
    proc = run_cli("docx_create.py", str(spec_path), str(out), text=True)
    return proc, out


def _build(tmp_path: Path, runs: list, name: str = "spec") -> Path:
    proc, out = _create(tmp_path, runs, name)
    assert proc.returncode == 0, proc.stderr
    assert out.exists()
    return out


def _rprs(out: Path) -> list:
    """Every non-empty ``w:rPr`` in the body, in document order."""
    with zipfile.ZipFile(out) as z:
        tree = etree.fromstring(z.read("word/document.xml"))
    return [r for r in tree.iter(W + "rPr") if len(r)]


def _tags(rpr) -> list:
    return [child.tag.split("}")[-1] for child in rpr]


def _attr(tag_name: str, attr: str, out: Path):
    """``w:val`` of the first ``w:<tag_name>`` under a run, or ``None``."""
    for rpr in _rprs(out):
        for child in rpr:
            if child.tag == W + tag_name:
                return child.get(W + attr)
    return None


def _assert_refused(proc, out: Path, must_mention: str) -> str:
    assert proc.returncode == 2, proc.stderr
    line = one_error_line(proc.stderr)
    assert line.startswith("error: "), line
    assert must_mention in line, line
    assert not out.exists(), "exit 2 promises nothing was written"
    return line


# ---- 1. colour, spelled the three legal ways -------------------------------

def test_plain_hex_writes_w_color(tmp_path):
    out = _build(tmp_path, [{"text": "红字", "color": "FF0000"}])
    assert _attr("color", "val", out) == "FF0000"


def test_a_leading_hash_is_stripped_and_the_hex_upper_cased(tmp_path):
    """``#00a0ff`` → ``00A0FF``: what ``normalize_color`` does, no more."""
    out = _build(tmp_path, [{"text": "蓝字", "color": "#00a0ff"}])
    assert _attr("color", "val", out) == "00A0FF"


def test_auto_is_written_verbatim(tmp_path):
    """``auto`` is a legal ``ST_HexColorAuto``: "let the style decide"."""
    out = _build(tmp_path, [{"text": "自动", "color": "auto"}])
    assert _attr("color", "val", out) == "auto"


# ---- 2. colour, refused ----------------------------------------------------

@pytest.mark.parametrize("value", ["F00", "red", "", "FF00000"])
def test_an_illegal_colour_is_exit_2_and_one_line(tmp_path, value):
    proc, out = _create(tmp_path, [{"text": "x", "color": value}])
    line = _assert_refused(proc, out, '"color"')
    assert "6 hex digits" in line, line


def test_a_non_string_colour_is_refused(tmp_path):
    """``true`` is not a colour, and must not reach ``w:val`` as ``True``."""
    proc, out = _create(tmp_path, [{"text": "x", "color": True}])
    _assert_refused(proc, out, '"color"')


# ---- 3. highlight ----------------------------------------------------------

def test_highlight_writes_w_highlight(tmp_path):
    out = _build(tmp_path, [{"text": "标记", "highlight": "yellow"}])
    assert _attr("highlight", "val", out) == "yellow"


def test_highlight_accepts_the_alias_spellings(tmp_path):
    """``DARK_MAGENTA`` → ``darkMagenta``, the value ``ST_HighlightColor`` stores."""
    out = _build(tmp_path, [{"text": "标记", "highlight": "DARK_MAGENTA"}])
    assert _attr("highlight", "val", out) == "darkMagenta"


def test_an_illegal_highlight_is_exit_2(tmp_path):
    proc, out = _create(tmp_path, [{"text": "x", "highlight": "nope"}])
    line = _assert_refused(proc, out, '"highlight"')
    assert "darkMagenta" in line, "the legal set must be listed"


def test_highlight_none_is_a_legal_value_not_inherit(tmp_path):
    """``none`` is an explicit "no marker", which is different from inheriting."""
    assert _attr("highlight", "val",
                 _build(tmp_path, [{"text": "x", "highlight": "none"}])) == "none"


# ---- 4. schema position: the part a string check cannot see ----------------

def test_colour_sits_after_bold_and_before_vert_align(tmp_path):
    """``bold → color → vertAlign`: ``RPR_ORDER``'s real order for these three."""
    out = _build(tmp_path, [{"text": "x", "bold": True, "color": "FF0000",
                             "vert_align": "superscript"}])
    rprs = _rprs(out)
    assert len(rprs) == 1, "one run, one rPr"
    assert _tags(rprs[0]) == ["b", "color", "vertAlign"], _tags(rprs[0])


def test_highlight_sits_before_underline(tmp_path):
    """``CT_RPr``: ``... sz, highlight, u ...`` — reversed, Word drops the marker."""
    out = _build(tmp_path, [{"text": "x", "underline": True,
                             "highlight": "yellow"}])
    tags = _tags(_rprs(out)[0])
    assert tags.index("highlight") < tags.index("u"), tags


def test_colour_and_highlight_together_both_survive(tmp_path):
    out = _build(tmp_path, [{"text": "x", "color": "FF0000",
                             "highlight": "yellow"}])
    tags = _tags(_rprs(out)[0])
    assert "color" in tags and "highlight" in tags, tags
    assert tags.index("color") < tags.index("highlight"), tags


def test_the_run_text_is_untouched(tmp_path):
    """Colour must not cost the text: read it back through the real reader."""
    out = _build(tmp_path, [{"text": "红字", "color": "FF0000"},
                            {"text": "普通"}])
    proc = run_cli("docx_read.py", "--text", str(out), text=True)
    assert proc.returncode == 0, proc.stderr
    body = json.loads(proc.stdout)["body"]
    assert body == ["红字普通"], body


# ---- 5. the rules are docx_edit's, not a second copy ------------------------

def test_the_spec_and_the_char_format_command_agree(tmp_path):
    """Same accepted spellings on both sides — the point of reusing the rule."""
    import sys
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
    from docx_edit import HIGHLIGHT_VALUES, normalize_color

    assert normalize_color("#00a0ff") == "00A0FF"
    assert normalize_color("auto") == "auto"
    for value in ("F00", "red", ""):
        proc, out = _create(tmp_path, [{"text": "x", "color": value}],
                            name="cmp_" + (value or "empty"))
        assert proc.returncode == 2, value
    for value in HIGHLIGHT_VALUES:
        out = _build(tmp_path, [{"text": "x", "highlight": value}],
                     name="hl_" + value)
        assert _attr("highlight", "val", out) == value, value
