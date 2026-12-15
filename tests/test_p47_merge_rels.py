# -*- coding: utf-8 -*-
"""P47 merge_docs 关系重映射回归：外部超链接同号/独占 rId、图片、不支持关系拒绝。

审计缺陷：源文档外部超链接关系既不复制也不重分配，搬入正文后旧 ``r:id`` 若与基底
同号就静默指向基底的 URL，若基底无同号则悬空。这里逐条解析输出正文引用与
``word/_rels/document.xml.rels``，并在每个成功产物上断言所有 ``r:*`` 引用可解析。
"""
from __future__ import annotations

import hashlib
import sys
import zipfile
from pathlib import Path

import pytest

SKILL = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL / "scripts"
sys.path.insert(0, str(SCRIPTS))

from lxml import etree  # noqa: E402

from _helpers import make_png, one_error_line, run_cli  # noqa: E402

docx = pytest.importorskip("docx", reason="需要 python-docx 造 fixture")
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.opc.constants import RELATIONSHIP_TYPE as RT  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
AF_CHUNK = ("http://schemas.openxmlformats.org/officeDocument/2006/"
            "relationships/aFChunk")


def q(tag: str) -> str:
    return f"{{{W}}}{tag}"


# ---------------------------------------------------------------- fixtures
def _append_hyperlink(paragraph, text: str, url: str, doc) -> str:
    rid = doc.part.relate_to(url, RT.HYPERLINK, is_external=True)
    h = OxmlElement("w:hyperlink")
    h.set(qn("r:id"), rid)
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = text
    r.append(t)
    h.append(r)
    paragraph._p.append(h)
    return rid


def _make_doc(path: Path, label: str, links=(), image: Path | None = None) -> dict:
    """造一份带外部超链接和（可选）内嵌图片的文档，返回 {显示文字: 源 rId}。"""
    doc = docx.Document()
    p = doc.add_paragraph(f"{label} own content: ")
    rids = {}
    for text, url in links:
        rids[text] = _append_hyperlink(p, text, url, doc)
    if image is not None:
        doc.add_picture(str(image), width=docx.shared.Mm(10))
    doc.save(str(path))
    return rids


# ---------------------------------------------------------------- package readers
def _document_root(path: Path):
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read("word/document.xml"))


def _rel_entries(path: Path) -> list[dict]:
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/_rels/document.xml.rels"))
    return [dict(rel.attrib) for rel in root.iter(f"{{{PR}}}Relationship")]


def _rels_by_id(path: Path) -> dict:
    entries = _rel_entries(path)
    ids = [rel.get("Id") for rel in entries]
    assert len(ids) == len(set(ids)), f"关系 Id 重复：{ids}"
    return {rel["Id"]: rel for rel in entries}


def _links(path: Path) -> list[tuple[str, str]]:
    return [("".join(h.itertext()), h.get(f"{{{R}}}id"))
            for h in _document_root(path).iter(q("hyperlink"))]


def _blip_rids(path: Path) -> list[str]:
    return [b.get(f"{{{R}}}embed")
            for b in _document_root(path).iter(f"{{{A}}}blip")]


def _assert_all_r_refs_resolve(out: Path) -> None:
    """输出正文每个 r:* 属性都必须指向输出 document.xml.rels 的真实条目。"""
    rels = _rels_by_id(out)
    dangling = []
    for el in _document_root(out).iter():
        for attr, value in el.attrib.items():
            if attr.startswith(f"{{{R}}}") and value not in rels:
                dangling.append((etree.QName(el).localname,
                                 attr.rsplit("}", 1)[-1], value))
    assert not dangling, f"输出正文有悬空关系引用：{dangling}"


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _repack(src: Path, dst: Path, mutate) -> None:
    with zipfile.ZipFile(src) as z:
        names = z.namelist()
        blobs = {n: z.read(n) for n in names}
    mutate(names, blobs)
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, blobs[n])


def _inject_alt_chunk(names: list[str], blobs: dict) -> None:
    """合法包内加一个真实 html 部件 + aFChunk 关系 + body 里的 w:altChunk。"""
    part = "word/afchunk1.html"
    names.append(part)
    blobs[part] = b"<!doctype html><html><body>P47 altChunk</body></html>"
    ct = etree.fromstring(blobs["[Content_Types].xml"])
    if not any(d.get("Extension") == "html"
               for d in ct.iter(f"{{{CT}}}Default")):
        d = etree.SubElement(ct, f"{{{CT}}}Default")
        d.set("Extension", "html")
        d.set("ContentType", "text/html")
    blobs["[Content_Types].xml"] = etree.tostring(
        ct, xml_declaration=True, encoding="UTF-8", standalone=True)
    rels = etree.fromstring(blobs["word/_rels/document.xml.rels"])
    rel = etree.SubElement(rels, f"{{{PR}}}Relationship")
    rel.set("Id", "rIdAltChunk1")
    rel.set("Type", AF_CHUNK)
    rel.set("Target", "afchunk1.html")
    blobs["word/_rels/document.xml.rels"] = etree.tostring(
        rels, xml_declaration=True, encoding="UTF-8", standalone=True)
    root = etree.fromstring(blobs["word/document.xml"])
    body = root.find(q("body"))
    alt = etree.Element(q("altChunk"))
    alt.set(f"{{{R}}}id", "rIdAltChunk1")
    body.find(q("sectPr")).addprevious(alt)
    blobs["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _inject_dangling_hyperlink(names: list[str], blobs: dict) -> None:
    root = etree.fromstring(blobs["word/document.xml"])
    body = root.find(q("body"))
    p = etree.Element(q("p"))
    h = etree.SubElement(p, q("hyperlink"))
    h.set(f"{{{R}}}id", "rIdMissingP47")
    r = etree.SubElement(h, q("r"))
    t = etree.SubElement(r, q("t"))
    t.text = "DANGLING"
    body.find(q("sectPr")).addprevious(p)
    blobs["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ---------------------------------------------------------------- 1. 同号碰撞
def test_same_rid_external_hyperlinks_resolve_independently(tmp_path: Path):
    base, src, out = tmp_path / "base.docx", tmp_path / "src.docx", tmp_path / "out.docx"
    base_ids = _make_doc(base, "BASE", [("BASE LINK", "https://base.example/rel")])
    src_ids = _make_doc(src, "SRC", [("SOURCE LINK", "https://src.example/doc")])
    assert base_ids["BASE LINK"] == src_ids["SOURCE LINK"] == "rId9", (
        "fixture 前置假设失效：两边首个超链接应同号", base_ids, src_ids)

    proc = run_cli("merge_docs.py", str(base), str(src), str(out))
    assert proc.returncode == 0, proc.stderr.decode("utf-8", "replace")
    assert proc.stderr == b""

    out_rels = _rels_by_id(out)
    links = _links(out)
    assert [text for text, _ in links] == ["BASE LINK", "SOURCE LINK"]
    by_text = {text: rid for text, rid in links}
    base_rid = by_text["BASE LINK"]
    src_rid = by_text["SOURCE LINK"]
    assert base_rid == base_ids["BASE LINK"]
    assert src_rid != src_ids["SOURCE LINK"], "源超链接仍沿用会撞号的旧 rId"
    assert src_rid != base_rid
    assert out_rels[base_rid]["Target"] == "https://base.example/rel"
    assert out_rels[base_rid]["TargetMode"] == "External"
    assert out_rels[base_rid]["Type"] == RT.HYPERLINK
    assert out_rels[src_rid]["Target"] == "https://src.example/doc"
    assert out_rels[src_rid]["TargetMode"] == "External"
    assert out_rels[src_rid]["Type"] == RT.HYPERLINK
    _assert_all_r_refs_resolve(out)
    docx.Document(str(out))


# ---------------------------------------------------------------- 2. 源独占 rId
def test_source_only_hyperlink_rid_is_remapped_not_dangling(tmp_path: Path):
    base, src, out = tmp_path / "base.docx", tmp_path / "src.docx", tmp_path / "out.docx"
    _make_doc(base, "BASE")
    src_ids = _make_doc(src, "SRC", [("SOURCE ONLY", "https://src.example/only")])
    old_rid = src_ids["SOURCE ONLY"]
    assert old_rid not in _rels_by_id(base), "fixture 前提：基底不应有同号关系"
    assert old_rid in _rels_by_id(src)

    proc = run_cli("merge_docs.py", str(base), str(src), str(out))
    assert proc.returncode == 0, proc.stderr.decode("utf-8", "replace")

    out_rels = _rels_by_id(out)
    links = _links(out)
    assert len(links) == 1 and links[0][0] == "SOURCE ONLY"
    new_rid = links[0][1]
    assert new_rid != old_rid, "非碰撞场景也必须建立新关系映射"
    assert new_rid in out_rels, "源独占 rId 合并后成了悬空引用"
    assert out_rels[new_rid]["Target"] == "https://src.example/only"
    assert out_rels[new_rid]["TargetMode"] == "External"
    assert out_rels[new_rid]["Type"] == RT.HYPERLINK
    _assert_all_r_refs_resolve(out)


# ---------------------------------------------------------------- 3. 图片 + 超链接同号
def test_image_and_hyperlink_relationships_both_remapped(tmp_path: Path):
    base_png, src_png = tmp_path / "base.png", tmp_path / "src.png"
    make_png(base_png, w=2, h=2)
    make_png(src_png, w=3, h=3)
    base, src, out = tmp_path / "base.docx", tmp_path / "src.docx", tmp_path / "out.docx"
    base_ids = _make_doc(base, "BASE", [("BASE LINK", "https://base.example/a")],
                         image=base_png)
    src_ids = _make_doc(src, "SRC", [("SOURCE LINK", "https://src.example/b")],
                        image=src_png)
    assert base_ids["BASE LINK"] == src_ids["SOURCE LINK"]

    in_base_rels = _rels_by_id(base)
    in_src_rels = _rels_by_id(src)
    base_old_ids = set(in_base_rels)
    src_old_ids = set(in_src_rels)
    in_base_imgs = [rid for rid, rel in in_base_rels.items() if rel["Type"] == RT.IMAGE]
    in_src_imgs = [rid for rid, rel in in_src_rels.items() if rel["Type"] == RT.IMAGE]
    assert len(in_base_imgs) == len(in_src_imgs) == 1
    assert in_base_imgs[0] == in_src_imgs[0], "fixture 前提：两边图片关系也应同号"
    assert in_base_imgs[0] != base_ids["BASE LINK"]

    proc = run_cli("merge_docs.py", str(base), str(src), str(out))
    assert proc.returncode == 0, proc.stderr.decode("utf-8", "replace")

    out_rels = _rels_by_id(out)
    links = dict(_links(out))
    blips = _blip_rids(out)
    assert len(blips) == 2, f"图片引用数量异常：{blips}"
    base_blip, src_blip = blips
    assert base_blip == in_base_imgs[0]
    assert links["BASE LINK"] == base_ids["BASE LINK"]
    assert links["BASE LINK"] in out_rels
    assert links["BASE LINK"] != links["SOURCE LINK"]
    # 源侧搬入的两条关系都用新 Id：避开基底旧 Id、源旧 Id 与彼此。
    new_ids = [src_blip, links["SOURCE LINK"]]
    assert len(set(new_ids)) == 2
    for rid in new_ids:
        assert rid not in base_old_ids, f"新 rId {rid} 撞基底既有 Id"
        assert rid not in src_old_ids, f"新 rId {rid} 未与源旧 Id 分离"
    assert src_blip != in_src_imgs[0]
    assert out_rels[base_blip]["Target"] == "media/image1.png"
    assert out_rels[src_blip]["Target"] == "media/image1_1.png"
    assert out_rels[base_blip]["Type"] == RT.IMAGE
    assert out_rels[src_blip]["Type"] == RT.IMAGE
    assert out_rels[links["BASE LINK"]]["Target"] == "https://base.example/a"
    assert out_rels[links["SOURCE LINK"]]["Target"] == "https://src.example/b"
    assert out_rels[links["SOURCE LINK"]]["TargetMode"] == "External"
    with zipfile.ZipFile(out) as z:
        assert z.read("word/" + out_rels[base_blip]["Target"]) == base_png.read_bytes()
        assert z.read("word/" + out_rels[src_blip]["Target"]) == src_png.read_bytes()
    _assert_all_r_refs_resolve(out)
    docx.Document(str(out))


# ---------------------------------------------------------------- 4. 多关系多分配
def test_multiple_new_ids_avoid_base_existing_and_each_other(tmp_path: Path):
    base, src, out = tmp_path / "base.docx", tmp_path / "src.docx", tmp_path / "out.docx"
    base_links = [("BASE ONE", "https://base.example/1"),
                  ("BASE TWO", "https://base.example/2"),
                  ("BASE THREE", "https://base.example/3")]
    src_links = [("SOURCE ONE", "https://src.example/1"),
                 ("SOURCE TWO", "https://src.example/2")]
    base_ids = _make_doc(base, "BASE", base_links)
    src_ids = _make_doc(src, "SRC", src_links)
    base_old_ids = set(_rels_by_id(base))
    src_old_ids = set(_rels_by_id(src))
    assert len(base_old_ids & src_old_ids) >= 2, "fixture 前提：应有多组旧 rId 撞号"

    proc = run_cli("merge_docs.py", str(base), str(src), str(out))
    assert proc.returncode == 0, proc.stderr.decode("utf-8", "replace")

    out_rels = _rels_by_id(out)
    links = dict(_links(out))
    assert len(links) == 5
    for text, _url in base_links:
        assert links[text] == base_ids[text], f"基底关系 {text} 的 Id 被改动"
    new_ids = [links[text] for text, _url in src_links]
    assert len(set(new_ids)) == 2, f"两条新超链接关系共用了 rId：{new_ids}"
    for text, url in src_links:
        rid = links[text]
        assert rid not in base_old_ids, f"{text} 的新 rId {rid} 撞基底既有 Id"
        assert rid not in src_old_ids, f"{text} 未分配脱离源旧 Id 的新 rId"
        assert out_rels[rid]["Target"] == url
        assert out_rels[rid]["TargetMode"] == "External"
        assert out_rels[rid]["Type"] == RT.HYPERLINK
    _assert_all_r_refs_resolve(out)


# ---------------------------------------------------------------- 5. 暂不支持关系
def test_unsupported_altchunk_is_rejected_without_artifact(tmp_path: Path):
    base = tmp_path / "base.docx"
    _make_doc(base, "BASE")
    plain = tmp_path / "src_plain.docx"
    _make_doc(plain, "SRC")
    src = tmp_path / "src.docx"
    _repack(plain, src, _inject_alt_chunk)
    # 输入本身是 python-docx 能打开的合法 Word 包，才会走到合并层的明确拒绝。
    docx.Document(str(src))

    out = tmp_path / "out.docx"
    sentinel = b"P47 existing output sentinel: must stay untouched"
    out.write_bytes(sentinel)
    base_sha, src_sha = _sha(base), _sha(src)

    proc = run_cli("merge_docs.py", str(base), str(src), str(out))
    assert proc.returncode == 1, (
        proc.returncode, proc.stdout, proc.stderr.decode("utf-8", "replace"))
    assert proc.stdout == b"", "明确拒绝前不该打印进度或半成品信息"
    line = one_error_line(proc.stderr)
    assert line.startswith("error: "), line
    assert "暂不支持" in line and "altChunk/@r:id" in line, line
    assert "rIdAltChunk1" in line and "aFChunk" in line, line
    assert "Traceback" not in proc.stderr.decode("utf-8", "replace")
    assert out.read_bytes() == sentinel, "拒绝路径覆盖了已有输出文件"
    assert _sha(base) == base_sha and _sha(src) == src_sha


# ---------------------------------------------------------------- 6. 源内悬空引用
def test_dangling_source_relationship_is_rejected_cleanly(tmp_path: Path):
    base = tmp_path / "base.docx"
    _make_doc(base, "BASE")
    plain = tmp_path / "src_plain.docx"
    _make_doc(plain, "SRC")
    src = tmp_path / "src.docx"
    _repack(plain, src, _inject_dangling_hyperlink)
    out = tmp_path / "out.docx"

    proc = run_cli("merge_docs.py", str(base), str(src), str(out))
    assert proc.returncode == 1, (
        proc.returncode, proc.stdout, proc.stderr.decode("utf-8", "replace"))
    assert proc.stdout == b""
    line = one_error_line(proc.stderr)
    assert line.startswith("error: "), line
    assert "hyperlink/@r:id" in line and "rIdMissingP47" in line, line
    assert "不存在的关系" in line and "悬空" in line, line
    assert "Traceback" not in proc.stderr.decode("utf-8", "replace")
    assert not out.exists(), "源引用悬空时仍写出了产物"


# ---------------------------------------------------------------- 7. 丢弃的 sectPr 不误拒
def test_discarded_source_sectpr_header_reference_is_not_required(tmp_path: Path):
    base, out = tmp_path / "base.docx", tmp_path / "out.docx"
    _make_doc(base, "BASE")
    src = tmp_path / "src_header.docx"
    doc = docx.Document()
    doc.add_paragraph("SRC WITH HEADER")
    doc.sections[0].header.paragraphs[0].text = "SOURCE HEADER TEXT"
    doc.save(str(src))
    # 前置假设：src 的 direct-child sectPr 里确实有 headerReference/@r:id。
    src_body = _document_root(src).find(q("body"))
    assert any(ref.get(f"{{{R}}}id") for ref in src_body.find(q("sectPr")).iter(q("headerReference")))

    proc = run_cli("merge_docs.py", str(base), str(src), str(out))
    assert proc.returncode == 0, proc.stderr.decode("utf-8", "replace")
    _assert_all_r_refs_resolve(out)
    text = "".join(_document_root(out).itertext())
    assert "SRC WITH HEADER" in text
    docx.Document(str(out))
