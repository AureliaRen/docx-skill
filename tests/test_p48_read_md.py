# -*- coding: utf-8 -*-
"""P48 OPT-READ: docx_read --md extracts the block list exactly once (regression pins).

Two contracts are pinned here:

1. --md calls extract_blocks once. Old behaviour called it twice: once inside
   to_markdown and once in _run for the stdout JSON statistics.
2. The Markdown bytes and every stdout JSON field stay identical to the old
   behaviour for paragraphs, headings, lists, tables (escaping + nested table),
   images (raw name / --image-dir relative link) and multi-paragraph, nested,
   AlternateContent textboxes.
3. to_markdown keeps its public signature and still reads the document fresh on
   every call.

Run:  python -X utf8 -B -m pytest -p no:cacheprovider tests/test_p48_read_md.py -q
"""
from __future__ import annotations

import inspect
import json
import os
import struct
import subprocess
import sys
import zipfile
import zlib
from pathlib import Path

import pytest

SKILL = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL / "scripts"
SCRIPT = SCRIPTS / "docx_read.py"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

from docx import Document  # noqa: E402
import docx_read  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
V = "urn:schemas-microsoft-com:vml"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def box_para(text):
    """One paragraph inside a textbox."""
    if text is None:
        return "<w:p/>"
    return ('<w:p><w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>' % text)


def drawing_box(content, wrap="anchor"):
    """A DrawingML textbox (floating anchor or inline) holding *content*."""
    host_open = ('<wp:anchor distT="0" distB="0" distL="0" distR="0" '
                 'simplePos="0" relativeHeight="251659264" behindDoc="0" '
                 'locked="0" layoutInCell="1" allowOverlap="1">'
                 '<wp:simplePos x="0" y="0"/>'
                 '<wp:positionH relativeFrom="page"><wp:posOffset>35560</wp:posOffset></wp:positionH>'
                 '<wp:positionV relativeFrom="line"><wp:posOffset>0</wp:posOffset></wp:positionV>')
    host_close = "</wp:anchor>"
    if wrap == "inline":
        host_open = '<wp:inline distT="0" distB="0" distL="0" distR="0">'
        host_close = "</wp:inline>"
    return ('<w:p><w:r><w:drawing>%s'
            '<wp:extent cx="1151890" cy="720090"/>'
            '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
            '<wp:wrapNone/><wp:docPr id="5001" name="Note5001"/>'
            '<a:graphic><a:graphicData uri="%s"><wps:wsp>'
            '<wps:cNvSpPr txBox="1"/>'
            '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1152000" cy="720000"/></a:xfrm></wps:spPr>'
            '<wps:txbx><w:txbxContent>%s</w:txbxContent></wps:txbx>'
            '<wps:bodyPr rot="0" vert="horz" wrap="none"/>'
            '</wps:wsp></a:graphicData></a:graphic>%s'
            '</w:drawing></w:r></w:p>'
            % (host_open, WPS, content, host_close))


def vml_box(content):
    """A VML textbox (WPS style) holding *content*."""
    return ('<w:p><w:r><w:pict>'
            '<v:shape id="Note5001" type="#_x0000_t202" '
            'style="position:absolute;left:0pt;height:56.7pt;width:90.7pt" '
            'filled="f" stroked="f">'
            '<v:textbox inset="0mm,0mm,0mm,0mm">'
            '<w:txbxContent>%s</w:txbxContent>'
            '</v:textbox></v:shape></w:pict></w:r></w:p>'
            % content)


def alternate(choice_inner, fallback_inner):
    """One Word/WPS AlternateContent pair carrying both branches."""
    return ('<w:p><w:r><mc:AlternateContent>'
            '<mc:Choice Requires="wps">%s</mc:Choice>'
            '<mc:Fallback>%s</mc:Fallback>'
            '</mc:AlternateContent></w:r></w:p>'
            % (choice_inner, fallback_inner))


def _splice_body(path: Path, fragment: str) -> Path:
    """Insert whole w:p elements before the final sectPr of word/document.xml."""
    tmp = path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w",
                                                       zipfile.ZIP_DEFLATED) as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "word/document.xml":
                text = data.decode("utf-8")
                marker = "<w:document "
                at = text.find(marker)
                assert at >= 0, "not a w:document part"
                tag_end = text.find(">", at)
                root_start_tag = text[at:tag_end + 1]
                if "xmlns:a=" not in root_start_tag:
                    end = at + len(marker)
                    text = text[:end] + 'xmlns:a="%s" ' % A + text[end:]
                idx = text.rfind("<w:sectPr")
                if idx < 0:
                    idx = text.rfind("</w:body>")
                text = text[:idx] + fragment + text[idx:]
                data = text.encode("utf-8")
            dst.writestr(name, data)
    tmp.replace(path)
    return path


def _tiny_png_bytes() -> bytes:
    """A valid deterministic 1x1 RGB PNG without needing Pillow."""
    def chunk(tag: bytes, data: bytes) -> bytes:
        return (struct.pack(">I", len(data)) + tag + data
                + struct.pack(">I", zlib.crc32(tag + data) & 0xffffffff))
    ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    raw = b"\x00\xff\x00\x00"
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr)
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def build_rich_doc(tmp_path: Path, name: str = "rich.docx") -> Path:
    """Paragraphs + headings + lists + table (escaping, nested) + image + textboxes."""
    doc = Document()
    doc.add_heading("第一章 引言", level=1)
    p = doc.add_paragraph()
    r = p.add_run("正文第一段")
    r.bold = True
    p.add_run("，含粗体与普通。")
    doc.add_heading("1.1 清单与图表", level=2)
    doc.add_paragraph("列表条目甲", style="List Bullet")
    doc.add_paragraph("列表条目乙", style="List Number")
    doc.add_paragraph("子条目丙", style="List Bullet 2")
    png = tmp_path / "pixel.png"
    png.write_bytes(_tiny_png_bytes())
    pic = doc.add_paragraph("图前说明 ")
    pic.add_run().add_picture(str(png))
    doc.add_paragraph("表前说明")
    table = doc.add_table(rows=3, cols=3)
    values = [
        ["列一", "列二", "列三"],
        ["甲|乙", "反斜杠\\路径", "第一行\n第二行"],
        ["", "尾行", ""],
    ]
    for r_i, row in enumerate(values):
        for c_i, val in enumerate(row):
            table.cell(r_i, c_i).text = val
    nested = table.cell(2, 2).add_table(rows=2, cols=2)
    for r_i, row in enumerate([["内层A1", "内层A2"], ["内层B1", "内层B2"]]):
        for c_i, val in enumerate(row):
            nested.cell(r_i, c_i).text = val
    doc.add_paragraph("结尾段落。")
    path = tmp_path / name
    doc.save(str(path))
    inner = drawing_box(box_para("内层"))
    outer = drawing_box(box_para("外层") + inner)
    fragment = (
        drawing_box(box_para("批注第一行") + box_para("批注第二行"))
        + vml_box(box_para("WPS 框内文字"))
        + alternate(drawing_box(box_para("交替内容")), vml_box(box_para("交替内容")))
        + outer
    )
    _splice_body(path, fragment)
    return path


def build_simple_doc(tmp_path: Path, paragraphs=("正文第一段。",), name="simple.docx") -> Path:
    doc = Document()
    for line in paragraphs:
        doc.add_paragraph(line)
    path = tmp_path / name
    doc.save(str(path))
    return path


def run_read(*args):
    """Real subprocess: exit code, stdout and stderr are part of the CLI contract."""
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1",
               PYTHONDONTWRITEBYTECODE="1")
    return subprocess.run(
        [sys.executable, "-X", "utf8", "-B", str(SCRIPT), *[str(a) for a in args]],
        capture_output=True, text=True, encoding="utf-8", env=env, check=False,
    )


# ---------------------------------------------------------------- golden (old behaviour)
GOLDEN_MD = r"""# 第一章 引言

正文第一段，含粗体与普通。

## 1.1 清单与图表

列表条目甲

列表条目乙

子条目丙

![image1](image1.png)
图前说明

表前说明

| 列一 | 列二 | 列三 |
|---|---|---|
| 甲\|乙 | 反斜杠\\路径 | 第一行<br>第二行 |
|  | 尾行 | 内层A1<br>内层A2<br>内层B1<br>内层B2 |

结尾段落。

> 批注第一行
> 批注第二行

> WPS 框内文字

> 交替内容

> 外层

> 内层
"""
EXPECTED_RICH_STATS = {"ok": True, "chars": 253, "blocks": 19,
                       "tables": 1, "headings": 2, "textboxes": 5, "images": 1}


# =============================================================================
# 1. Single extraction
# =============================================================================
@pytest.mark.parametrize("with_image_dir", [False, True])
def test_md_extracts_blocks_exactly_once(tmp_path, monkeypatch, capsys, with_image_dir):
    """--md must call extract_blocks once; old behaviour counted 2."""
    src = build_rich_doc(tmp_path)
    outdir = tmp_path / "render"
    outdir.mkdir()
    md = outdir / "rich.md"
    argv = ["docx_read.py", str(src), "--md", str(md)]
    if with_image_dir:
        argv += ["--image-dir", str(tmp_path / "media")]
    calls = []
    original = docx_read.extract_blocks

    def counting_spy(doc):
        calls.append(doc)
        return original(doc)

    monkeypatch.setattr(docx_read, "extract_blocks", counting_spy)
    monkeypatch.setattr(sys, "argv", argv)
    rc = docx_read.main()
    captured = capsys.readouterr()
    assert rc == 0, captured.err
    assert len(calls) == 1
    summary = json.loads(captured.out)
    assert summary["ok"] is True
    stats = {k: v for k, v in summary.items() if k != "markdown"}
    expected = {k: v for k, v in EXPECTED_RICH_STATS.items() if k != "markdown"}
    if with_image_dir:
        expected["chars"] = 262  # relative link ../media/image1.png is 9 chars longer
    assert stats == expected
    assert md.is_file()


def test_to_markdown_extracts_once_per_call(tmp_path, monkeypatch):
    """The public helper still extracts; one direct call is one extraction."""
    src = build_simple_doc(tmp_path, paragraphs=("一段", "两段"))
    calls = []
    original = docx_read.extract_blocks

    def counting_spy(doc):
        calls.append(doc)
        return original(doc)

    monkeypatch.setattr(docx_read, "extract_blocks", counting_spy)
    doc = Document(str(src))
    assert docx_read.to_markdown(doc) == "一段\n\n两段\n"
    assert len(calls) == 1


# =============================================================================
# 2. Byte-identical Markdown and identical stdout JSON (all fields)
# =============================================================================
def test_cli_md_matches_old_golden_bytes_and_stats(tmp_path):
    src = build_rich_doc(tmp_path)
    md = tmp_path / "rich.md"
    cp = run_read(src, "--md", md)
    assert cp.returncode == 0, cp.stderr
    assert cp.stderr == ""
    text = md.read_text(encoding="utf-8")
    assert text == GOLDEN_MD
    # The CLI writes text mode (os.linesep); to_markdown itself always returns \n.
    assert md.read_bytes() == GOLDEN_MD.replace("\n", os.linesep).encode("utf-8")
    summary = json.loads(cp.stdout)
    assert summary == dict(EXPECTED_RICH_STATS, markdown=str(md))
    assert summary["chars"] == len(GOLDEN_MD)
    # Non-zero guards: every statistic the old summary exposed is exercised.
    assert summary["tables"] == 1
    assert summary["headings"] == 2
    assert summary["textboxes"] == 5
    assert summary["images"] == 1
    assert summary["blocks"] == 19


def test_lists_are_plain_paragraph_lines(tmp_path):
    """List styles keep old Markdown: plain paragraph lines, blank-line separated."""
    doc = Document()
    doc.add_paragraph("列表条目甲", style="List Bullet")
    doc.add_paragraph("列表条目乙", style="List Number")
    doc.add_paragraph("子条目丙", style="List Bullet 2")
    src = tmp_path / "lists.docx"
    doc.save(str(src))
    md = tmp_path / "lists.md"
    cp = run_read(src, "--md", md)
    assert cp.returncode == 0, cp.stderr
    assert md.read_text(encoding="utf-8") == "列表条目甲\n\n列表条目乙\n\n子条目丙\n"
    summary = json.loads(cp.stdout)
    assert summary == {"ok": True, "markdown": str(md), "chars": 19,
                       "blocks": 3, "tables": 0, "headings": 0,
                       "textboxes": 0, "images": 0}


def test_textbox_blocks_markdown_golden(tmp_path):
    """Multi-paragraph, nested and AlternateContent boxes: quoted text, old order."""
    src = tmp_path / "boxes.docx"
    Document().save(str(src))
    inner = drawing_box(box_para("内层"))
    outer = drawing_box(box_para("外层") + inner)
    fragment = (
        drawing_box(box_para("批注第一行") + box_para("批注第二行"))
        + alternate(drawing_box(box_para("交替内容")), vml_box(box_para("交替内容")))
        + outer
    )
    _splice_body(src, fragment)
    md = tmp_path / "boxes.md"
    cp = run_read(src, "--md", md)
    assert cp.returncode == 0, cp.stderr
    expected = ("> 批注第一行\n> 批注第二行\n\n"
                "> 交替内容\n\n"
                "> 外层\n\n"
                "> 内层\n")
    assert md.read_text(encoding="utf-8") == expected
    summary = json.loads(cp.stdout)
    assert summary == {"ok": True, "markdown": str(md), "chars": len(expected),
                       "blocks": 7, "tables": 0, "headings": 0,
                       "textboxes": 4, "images": 0}


def test_image_links_with_image_dir_and_relative_base(tmp_path):
    """--image-dir extracts bytes and links relative to the md file's directory."""
    src = build_rich_doc(tmp_path)
    render = tmp_path / "a" / "b"
    render.mkdir(parents=True)
    media = tmp_path / "media"
    md = render / "rich.md"
    cp = run_read(src, "--md", md, "--image-dir", media)
    assert cp.returncode == 0, cp.stderr
    assert sorted(p.name for p in media.iterdir()) == ["image1.png"]
    assert (media / "image1.png").read_bytes() == _tiny_png_bytes()
    text = md.read_text(encoding="utf-8")
    assert "![image1](../../media/image1.png)" in text
    assert text == GOLDEN_MD.replace("![image1](image1.png)",
                                     "![image1](../../media/image1.png)")
    summary = json.loads(cp.stdout)
    assert summary["images"] == 1
    assert summary["chars"] == len(text)
    assert summary == dict(EXPECTED_RICH_STATS, markdown=str(md), chars=len(text))


def test_md_without_image_dir_links_raw_media_name(tmp_path):
    src = build_rich_doc(tmp_path)
    md = tmp_path / "noimg.md"
    cp = run_read(src, "--md", md)
    assert cp.returncode == 0, cp.stderr
    text = md.read_text(encoding="utf-8")
    assert "![image1](image1.png)" in text
    assert list(tmp_path.glob("image*.png")) == []
    assert (tmp_path / "pixel.png").read_bytes() == _tiny_png_bytes()
    assert json.loads(cp.stdout)["images"] == 1


# =============================================================================
# 3. Public API: same signature, same behaviour, fresh extraction each call
# =============================================================================
def test_to_markdown_public_signature_unchanged():
    sig = inspect.signature(docx_read.to_markdown)
    params = list(sig.parameters.values())
    assert [p.name for p in params] == ["doc", "image_dir", "base_dir"]
    assert all(p.kind is inspect.Parameter.POSITIONAL_OR_KEYWORD for p in params)
    assert params[1].default is None and params[2].default is None
    assert sig.return_annotation in ("str", str)


def test_to_markdown_direct_calls_still_work_and_stay_fresh(tmp_path):
    src = build_rich_doc(tmp_path)
    doc = Document(str(src))
    assert docx_read.to_markdown(doc) == GOLDEN_MD

    render = tmp_path / "render"
    render.mkdir()
    media = tmp_path / "media"
    linked = docx_read.to_markdown(doc, image_dir=str(media), base_dir=str(render))
    assert "![image1](../media/image1.png)" in linked
    # image_dir only takes effect together with base_dir (old behaviour).
    assert "![image1](image1.png)" in docx_read.to_markdown(doc, image_dir=str(media))
    assert "![image1](image1.png)" in docx_read.to_markdown(doc, base_dir=str(render))

    # No caching across calls: a later edit is visible on the next invocation.
    doc.add_paragraph("运行时新增段落。")
    again = docx_read.to_markdown(doc)
    assert again == GOLDEN_MD + "\n运行时新增段落。\n"
    assert docx_read.to_markdown(doc) == again
