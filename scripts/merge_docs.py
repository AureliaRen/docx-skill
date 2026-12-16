# -*- coding: utf-8 -*-
r"""merge_docs.py —— 合并两份 docx 为一份（保留 OMML 公式、样式、编号、图片与超链接关系）

解决什么问题
------------
把 A 文档当基底、把 B 文档整段搬进来（典型：速查手册 + 例题专册 → 考场总资料），
python-docx 做不了跨包合并（styles/numbering/media 关系各自独立），手工搬必踩
关系 id 撞号与样式同 id 冲突。本工具在 zip/XML 层完成七步：

七步
----
1. **样式合并**：``word/styles.xml`` 按 ``w:styleId`` 并集去重——base 已有的不覆盖，
   src 独有的整段补进来。
2. **编号合并**：``word/numbering.xml`` 按 ``w:numId`` 并集去重（与 styles 同做法）。
   src 独有的 ``w:num`` 补进 base，其引用的 ``w:abstractNum`` 一并补（按
   ``w:abstractNumId`` 找齐，连带递归依赖）。**base 没有 numbering.xml 而 src 有
   → 整个文件直接搬**，同时补 [Content_Types] 的 Override 与 document.xml.rels
   的关系条目。src 有而 base 无的 ``w:numPr`` 引用因此不再错乱/静默丢失。
3. **关系重映射**：src 的图片复制进 base（文件名撞了就 ``_1`` 后缀去重）；
   搬入正文实际引用的外部超链接关系也复制，并分配不冲突的新 rId。
   ``r:embed`` / ``r:id`` 等 r: 属性搬 body 时按映射改写。其他暂不支持的
   正文关系（oleObject / altChunk / headerReference 等）明确拒绝合并，
   不留下指向 base 错误目标或悬空的旧 rId。
4. **搬 body**：src 的块级元素（w:p/w:tbl…）逐个 deepcopy 进 base body，
   途中完成 rId 重映射。
5. **分页符**：在 src 内容前插一个带 ``<w:br w:type="page"/>`` 的段落，让并入的
   部分从新页开始。
6. **sectPr 统一用 base 的**（裁定 2）：src body 末尾自带的 sectPr **丢弃**，
   只保留 base 的页面设置（版心/页边距不因合并被换掉，且不报错——原实现
   是"删 base 用 src"，与任务书相反，已修正）。
7. **Content_Types + zip 重写**：新 media 的扩展名补 Default 声明；
   zip 重写按 base 原条目顺序、新条目追加在尾。

接口
----
::

    python merge_docs.py <base.docx> <src.docx> <out.docx>

踩过的坑
--------
- **sectPr 反向**：原实现注释写"页边距统一"、行为却是采用 src 的页面设置——
  实现与 docstring 不一致时以"跑一遍"为准（硬约束 #41），本轮按裁定改回 base。
- **docstring 承诺了 numbering 却零实现**（硬约束 #41 同款）：编号定义缺失时
  src 的 ``w:numPr`` 引用会指向不存在的 numId，Word 打开要么编号错乱要么静默
  丢编号。现在真做了，styles 与 numbering 的并集去重逻辑一致。
- **rId 撞号**：两份文档的 ``rId1`` 各自指向不同图，直接搬 body 会让 src 的图
  指到 base 的图。所有 r: 属性（不只 r:embed）都要过映射表。
- **abstractNum 要跟着 num 走**：只搬 ``w:num`` 不搬它引用的 ``w:abstractNum``，
  编号定义照样是断的。一个 num 引用链只有一层（num → abstractNum），一层补齐即可。
- media 文件名去重必须查 base 全量（含 base 自己的 media），否则覆盖同名图。
"""
from __future__ import annotations

import argparse
import copy
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import _bootstrap  # noqa: F401 - flat-layout bootstrap + minidom / UTF-8 fallbacks

from lxml import etree  # noqa: E402

# `InputError` / `_check_input` 定义在仅 stdlib 的 `docx_input`，`docx_read` 重导出同一对象。
# `_open_document` 真正打开 python-docx，仍在 `docx_read` 单一拥有；只在 CLI 校验时局部加载，
# 让模块 import / --help 不必先拉起 python-docx。
from docx_input import InputError, _check_input  # noqa: E402
from docx_utils import W, finalize_output, wtag as q  # noqa: E402

R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NUMBERING_CT = ("application/vnd.openxmlformats-officedocument."
                "wordprocessingml.numbering+xml")
NUMBERING_RELTYPE = ("http://schemas.openxmlformats.org/officeDocument/2006/"
                     "relationships/numbering")


def load(path: str):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        blobs = {n: z.read(n) for n in names}
    return names, blobs


class MergeError(Exception):
    """源文档正文关系不受支持或已损坏；拒绝合并，不落半成品。"""


def _attr_local(attr: str) -> str:
    return attr.rsplit("}", 1)[-1]


def _ref_label(el, attr: str) -> str:
    return f"{etree.QName(el).localname}/@r:{_attr_local(attr)}"


def _body_rel_refs(body):
    """按文档序产出搬入正文里每个 r:* 属性引用：(元素, 属性名, rId)。

    源 body 末尾的 sectPr 会被丢弃，不算搬入内容；段落级 sectPr 仍算。
    """
    for child in body:
        if etree.QName(child).localname == "sectPr":
            continue
        for el in child.iter():
            for attr, value in el.attrib.items():
                if attr.startswith(f"{{{R}}}"):
                    yield el, attr, value


def _src_media_part(target: str) -> str:
    """图片关系的 Target 相对 word/document.xml 解析成包内部件名。"""
    return "word/" + target.lstrip("./")


def _validate_source_relationships(src_body, src_rels, sb):
    """先只读校验搬入正文实际引用的源关系，返回 Id -> Relationship 映射。

    只支持能完整搬运的两类正文引用：内部图片、外部超链接（TargetMode=External）。
    其余关系（oleObject / altChunk / header / footer / chart 等）或源内悬空引用
    在动 base、打印进度、写输出之前一律抛 MergeError，绝不原样保留旧 rId。
    """
    src_by_id = {}
    for rel in src_rels:
        rid = rel.get("Id")
        if not rid:
            raise MergeError("源文档 word/_rels/document.xml.rels 存在缺少 Id 的关系；拒绝合并")
        if rid in src_by_id:
            raise MergeError(f"源文档 document.xml.rels 中关系 Id {rid!r} 重复；拒绝合并")
        src_by_id[rid] = rel

    for el, attr, rid in _body_rel_refs(src_body):
        where = _ref_label(el, attr)
        rel = src_by_id.get(rid)
        if rel is None:
            raise MergeError(
                f"源文档正文 {where} 引用了不存在的关系 {rid!r}；拒绝合并，避免输出悬空引用")
        rtype = rel.get("Type") or ""
        mode = rel.get("TargetMode") or ""
        target = rel.get("Target") or ""
        if rtype.endswith("/hyperlink"):
            if mode != "External":
                raise MergeError(
                    f"源文档正文 {where} 的超链接关系 {rid!r} 不是 TargetMode=\"External\"；"
                    "暂不支持该关系，拒绝合并")
            if not target:
                raise MergeError(f"源文档外部超链接关系 {rid!r} 缺少 Target；拒绝合并")
        elif rtype.endswith("/image"):
            if mode == "External":
                raise MergeError(
                    f"源文档正文 {where} 引用了外部图片关系 {rid!r}；暂不支持该关系，拒绝合并")
            if mode not in ("", "Internal"):
                raise MergeError(
                    f"源文档正文 {where} 的图片关系 {rid!r} TargetMode={mode!r} 无法识别；"
                    "暂不支持该关系，拒绝合并")
            if not target or _src_media_part(target) not in sb:
                raise MergeError(
                    f"源文档正文 {where} 引用的图片关系 {rid!r} 找不到部件 {target!r}；"
                    "拒绝合并，避免输出悬空引用")
        else:
            raise MergeError(
                f"源文档正文 {where} 引用了暂不支持合并的关系 {rid!r}"
                f"（Type={rtype or '缺失'}）；拒绝合并，避免 r:id 碰撞或悬空")
    return src_by_id


def _allocate_rel_id(used: set[str]) -> str:
    """分配 package 内未占用的关系 Id；used 含 base 旧 Id、src 旧 Id 与新分配。"""
    n = 1
    while f"rId{n}" in used:
        n += 1
    new_rid = f"rId{n}"
    used.add(new_rid)
    return new_rid


def merge_styles(base: bytes, add: bytes) -> bytes:
    b = etree.fromstring(base)
    a = etree.fromstring(add)
    have = {s.get(q("styleId")) for s in b.iter(q("style"))}
    added = 0
    for st in list(a.iter(q("style"))):
        sid = st.get(q("styleId"))
        if sid in have:
            continue
        b.append(copy.deepcopy(st))
        have.add(sid)
        added += 1
    print(f"  styles: 新增 {added} 个")
    return etree.tostring(b, xml_declaration=True, encoding="UTF-8", standalone=True)


def merge_numbering(bn: list[str], bb: dict, sn: list[str], sb: dict) -> None:
    """按 w:numId 并集把 src 的编号定义补进 base（裁定 3）。

    base 无 numbering.xml 且 src 有 → 整文件搬运 + 补 Content_Types Override
    与 document.xml.rels 关系条目。
    """
    if "word/numbering.xml" not in sb:
        return

    if "word/numbering.xml" not in bb:
        # base 根本没有：整文件直接搬，并补元数据
        bb["word/numbering.xml"] = sb["word/numbering.xml"]
        # Content_Types Override（没有就补 Default 化的 Override 条目）
        ct = etree.fromstring(bb["[Content_Types].xml"])
        part = "/word/numbering.xml"
        if not any(d.get("PartName") == part
                   for d in ct.iter(f"{{{CT}}}Override")):
            o = etree.SubElement(ct, f"{{{CT}}}Override")
            o.set("PartName", part)
            o.set("ContentType", NUMBERING_CT)
        bb["[Content_Types].xml"] = etree.tostring(
            ct, xml_declaration=True, encoding="UTF-8", standalone=True)
        # 关系条目
        rels_name = "word/_rels/document.xml.rels"
        rels = etree.fromstring(bb[rels_name])
        if not any(rel.get("Type") == NUMBERING_RELTYPE for rel in rels):
            rel = etree.SubElement(rels, f"{{{PR}}}Relationship")
            rel.set("Id", "rIdNumImport")
            rel.set("Type", NUMBERING_RELTYPE)
            rel.set("Target", "numbering.xml")
        bb[rels_name] = etree.tostring(
            rels, xml_declaration=True, encoding="UTF-8", standalone=True)
        print("  numbering: base 无 numbering.xml → 整文件搬运 + 补元数据")
        return

    # 双方都有：按 numId 并集补 src 独有的 num + 其 abstractNum
    b = etree.fromstring(bb["word/numbering.xml"])
    a = etree.fromstring(sb["word/numbering.xml"])

    have_num = {n.get(q("numId")) for n in b.iter(q("num"))}
    # base 现有 abstractNumId
    have_abs = {x.get(q("abstractNumId")) for x in b.iter(q("abstractNum"))}
    # src 里 num → abstractNumId 的映射（用于补依赖）
    src_num_abs = {n.get(q("numId")): n.find(q("abstractNumId")).get(q("val"))
                   for n in a.iter(q("num"))
                   if n.find(q("abstractNumId")) is not None}

    added_num = added_abs = 0
    for num in list(a.iter(q("num"))):
        nid = num.get(q("numId"))
        if nid in have_num:
            continue
        b.append(copy.deepcopy(num))
        have_num.add(nid)
        added_num += 1
        # 补这个 num 引用的 abstractNum（连带递归一层）
        abs_id = src_num_abs.get(nid)
        if abs_id is not None and abs_id not in have_abs:
            for an in a.iter(q("abstractNum")):
                if an.get(q("abstractNumId")) == abs_id:
                    b.append(copy.deepcopy(an))
                    have_abs.add(abs_id)
                    added_abs += 1
                    # abstractNum 的 w:multLvlType 等无再深依赖，一层补齐
                    break

    print(f"  numbering: 新增 num {added_num} 个 / abstractNum {added_abs} 个")
    bb["word/numbering.xml"] = etree.tostring(
        b, xml_declaration=True, encoding="UTF-8", standalone=True)


def main(base_path: str, src_path: str, out_path: str) -> None:
    bn, bb = load(base_path)
    sn, sb = load(src_path)

    base_doc = etree.fromstring(bb["word/document.xml"])
    src_doc = etree.fromstring(sb["word/document.xml"])

    base_body = base_doc.find(q("body"))
    src_body = src_doc.find(q("body"))

    rels_name = "word/_rels/document.xml.rels"
    src_rels = etree.fromstring(sb[rels_name])
    # 先只读校验源正文实际引用的关系；不支持/悬空时在打印进度前明确拒绝。
    src_by_id = _validate_source_relationships(src_body, src_rels, sb)

    print(f"基底: {Path(base_path).name}")
    print(f"并入: {Path(src_path).name}")

    # 1. 样式合并
    if "word/styles.xml" in bb and "word/styles.xml" in sb:
        bb["word/styles.xml"] = merge_styles(bb["word/styles.xml"], sb["word/styles.xml"])

    # 2. 编号合并（裁定 3：补实现）
    merge_numbering(bn, bb, sn, sb)

    # 3. 关系重映射：图片复制部件；正文实际引用的外部超链接复制关系属性。
    #    两份包的旧 Id 都先占位，新 Id 不与任何旧 Id 或彼此碰撞。
    base_rels = etree.fromstring(bb[rels_name])

    base_rid = {rel.get("Id") for rel in base_rels}
    used_rids = set(base_rid) | set(src_by_id)
    rid_map: dict[str, str] = {}
    media_added = 0

    # 收集 base 已有的 media 文件名，避免覆盖
    base_media = {n for n in bb if n.startswith("word/media/")}

    for rel in list(src_rels):
        tgt = rel.get("Target") or ""
        rtype = rel.get("Type") or ""
        if not rtype.endswith("/image"):
            continue
        if (rel.get("TargetMode") or "") == "External":
            # 被搬入正文引用的外部图片关系已在上面明确拒绝；未引用的不用复制。
            continue
        src_media = _src_media_part(tgt)
        if src_media not in sb:
            continue
        # 目标文件名去重
        name = Path(tgt).name
        newname = name
        k = 1
        while f"word/media/{newname}" in bb:
            newname = f"{Path(name).stem}_{k}{Path(name).suffix}"
            k += 1
        bb[f"word/media/{newname}"] = sb[src_media]
        base_media.add(f"word/media/{newname}")
        media_added += 1
        new_rid = _allocate_rel_id(used_rids)
        rid_map[rel.get("Id")] = new_rid
        nrel = etree.SubElement(base_rels, f"{{{PR}}}Relationship")
        nrel.set("Id", new_rid)
        nrel.set("Type", rtype)
        nrel.set("Target", f"media/{newname}")

    print(f"  media: 新增 {media_added} 个")

    # 为搬入正文实际引用的外部超链接复制关系（同号不同目标时各得新 Id）。
    hyperlinks_added = 0
    for el, attr, old in _body_rel_refs(src_body):
        if old in rid_map:
            continue
        rel = src_by_id[old]  # 上方已逐条校验存在且受支持
        rtype = rel.get("Type") or ""
        if not rtype.endswith("/hyperlink"):
            # 引用图片却不在 rid_map 只可能是校验后又被改动；同样明确拒绝。
            raise MergeError(
                f"源文档正文 {_ref_label(el, attr)} 的关系 {old!r} 无法重映射；拒绝合并")
        new_rid = _allocate_rel_id(used_rids)
        nrel = etree.SubElement(base_rels, f"{{{PR}}}Relationship")
        nrel.set("Id", new_rid)
        nrel.set("Type", rtype)
        nrel.set("Target", rel.get("Target") or "")
        nrel.set("TargetMode", "External")
        rid_map[old] = new_rid
        hyperlinks_added += 1
    print(f"  hyperlinks: 新增 {hyperlinks_added} 个")

    # 4. 搬 body 元素（重映射全部 r:* 属性，不只 r:embed / r:id）
    moved = 0
    for child in list(src_body):
        tag = etree.QName(child).localname
        if tag == "sectPr":
            # 裁定 2：src 的 sectPr 丢弃，输出统一用 base 的页面设置
            continue
        new_el = copy.deepcopy(child)
        # 重映射关系 id
        for el in new_el.iter():
            for attr in list(el.attrib):
                if attr.startswith(f"{{{R}}}"):
                    old = el.attrib[attr]
                    if old not in rid_map:
                        raise MergeError(
                            f"源文档正文 {_ref_label(el, attr)} 的关系 {old!r} 未能重映射；拒绝合并")
                    el.attrib[attr] = rid_map[old]
        base_body.append(new_el)
        moved += 1
    print(f"  body: 搬入 {moved} 个块级元素")

    # 5. 分页：在源内容前插一个分页符段落（让并入内容从新页开始）
    brk = etree.Element(q("p"))
    r = etree.SubElement(brk, q("r"))
    br = etree.SubElement(r, q("br"))
    br.set(q("type"), "page")
    # 插到最后一个搬入元素之前
    idx = len(base_body) - moved
    base_body.insert(idx, brk)
    print("  已插入分页符")

    # 6. sectPr 统一用 base 的（裁定 2）：src 的已在步骤 4 丢弃，
    #    base 的 sectPr 仍留在 body 末尾，无需任何改动。

    bb["word/document.xml"] = etree.tostring(
        base_doc, xml_declaration=True, encoding="UTF-8", standalone=True)
    bb[rels_name] = etree.tostring(
        base_rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    # 7. content-types：补 media 扩展名
    ct = etree.fromstring(bb["[Content_Types].xml"])
    exts = {d.get("Extension") for d in ct.iter(f"{{{CT}}}Default")}
    for n in bb:
        if n.startswith("word/media/"):
            e = Path(n).suffix.lstrip(".").lower()
            if e and e not in exts:
                d = etree.SubElement(ct, f"{{{CT}}}Default")
                d.set("Extension", e)
                d.set("ContentType", {
                    "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
                    "gif": "image/gif", "emf": "image/x-emf", "wmf": "image/x-wmf",
                }.get(e, "application/octet-stream"))
                exts.add(e)
    bb["[Content_Types].xml"] = etree.tostring(
        ct, xml_declaration=True, encoding="UTF-8", standalone=True)

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in bn:
            if n in bb:
                zout.writestr(n, bb[n])
        for n in bb:
            if n not in bn:
                zout.writestr(n, bb[n])

    # The merged package keeps the *base* document's core.xml / app.xml, so
    # python-docx fingerprints survive the merge unless they are scrubbed here.
    finalize_output(out_path)

    print(f"输出: {out_path}")


def main_cli() -> int:
    ap = argparse.ArgumentParser(
        description="Merge src.docx into base.docx (styles/numbering/media kept)")
    ap.add_argument("base", help="base .docx (page setup/styles win)")
    ap.add_argument("src", help="source .docx to append")
    ap.add_argument("out", help="output .docx path")
    args = ap.parse_args()
    # ---- 输入校验（P9-D）：base 与 src **每个**都过四档判定，先于 `main()` ----
    # 旧版只查 `Path(p).exists()`：缺文件退 1（语义错——输入不对不等于合并失败），
    # 其余三档（是目录 / 非 zip / zip 但非 Word 包）在 `main()` 里崩成裸 traceback
    # + exit 1（实测 2026-11-11：23 / 17 / 10 行），且崩之前 `main()` 已经往
    # **stdout** 打了「基底: …」「并入: …」几十字节——失败路径不能有 stdout。
    #
    # `_open_document` 也跑一遍（不做 `_check_input` 单点）：本脚本不用 python-docx
    # 解析文档，`is_zipfile` 只读文件尾，一个 zip 壳子（有 foo.txt、无
    # `word/document.xml`）能过检却在 `bb["word/document.xml"]` 上抛 KeyError。
    # 它归 `docx_read` 单一拥有；这里局部 import，保留原语义但避免顶层加载 python-docx。
    try:
        from docx_read import _open_document
        for p in (args.base, args.src):
            _check_input(p)
            _open_document(p)
    except InputError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2
    try:
        main(args.base, args.src, args.out)
    except MergeError as exc:
        # 输入是合法 Word 包但内容关系处理不了：退 1、单行 error、无产物。
        print(f"error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main_cli())
