#!/usr/bin/env python3
# MIT License. Part of the docx skill.
r"""Add the schema-required w:percent to <w:zoom> in a packed .docx.

python-docx writes ``<w:zoom w:val="bestFit"/>`` when it creates settings.xml.
The schema (CT_Zoom) declares ``w:percent`` as ``use="required"`` and ``w:val``
as optional, so strict validation rejects the file with:

    Element '{...}zoom': The attribute '{...}percent' is required but missing.

This script adds ``w:percent="100"`` in place, keeping any existing w:val.

Usage:
    python fix_zoom.py file.docx                 # repair in place
    python fix_zoom.py file.docx -o out.docx     # write elsewhere
    python fix_zoom.py file.docx --percent 120   # non-default zoom

解决什么问题
-----------
`docx_create.py` / `docx_template.py` 生成的文档里，settings.xml 的 `<w:zoom>`
只有 `w:val="bestFit"`。CT_Zoom 把 `w:percent` 声明成 `use="required"`，所以
严格 XSD 校验器（以及 Word 在部分修复路径下）会直接判文档损坏。本脚本补上这个
必需属性，已有 `w:val` 原样保留。

接口
----
``fix_settings_xml(xml: str, percent: int) -> tuple[str, int]``
    纯函数：拿 settings.xml 的文本，返回 (补好的文本, 改了几处)。`tests/`
    直接 import 它做断言，所以名字与签名不许改。

踩过的坑
--------
- **不要用字符串正则找标签或属性。** 旧实现用 ``<w:zoom\b...>`` 加
   ``w:percent\s*=\s*"..."``：合法单引号 ``w:percent='120'`` 或等号旁带空白
   的写法识别不到，于是又追加一个 ``w:percent``（重复属性 = 语法非法，Word
   再打开直接报错）；反过来等价前缀 ``<x:zoom xmlns:x="...main"/>`` 不是
   字面 ``w:zoom``，必需属性根本没补却报 "already valid"。
- 现在用 lxml 做**命名空间感知**的解析：按展开后的 ``{W}zoom`` 找元素，按
   ``{W}percent`` 判断是否已有属性，缺了就 ``set()`` 后重新序列化。前缀、单双
   引号、属性间空白、自闭合与成对写法都由解析器归一；计数 = 缺少属性的 zoom 元素个数。
- 已经有 ``{W}percent`` 的不能再加（重复属性会让 XML 不合法），整棵树原样返回；
   带 percent 的 bestFit 混合态是 Word 亲笔写法（P40），不归一、不改值。
- ``fix_settings_xml`` 的旧调用方/测试会喂 ``<w:zoom/>`` 这类**未声明 w: 前缀的
   片段**（不是完整 XML 文档）。仅当解析报 "Namespace prefix w ... is not defined"
   时，把 w: 绑定到 WordprocessingML URI 再解析一次；其它畸形 XML 报 ValueError，
   CLI 以 ``1`` 退出且不写产物，不再把解析不了的 settings.xml 报成成功。
- zip 重写必须复用原 ``ZipInfo``（``zout.writestr(info, blob)``），条目顺序与
  压缩方式才和原包一致；按字典随手写会把 `[Content_Types].xml` 挪位。
- 没有 ``word/settings.xml`` 的包是合法的（settings 是可选部件），报
  "nothing to do" 并以 0 退出，不是错误。
"""
from __future__ import annotations

import argparse
import re
import shutil
import sys
import zipfile
from contextlib import contextmanager
from contextvars import ContextVar
from pathlib import Path

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parent))

import _bootstrap  # noqa: F401 - flat-layout bootstrap + minidom / UTF-8 fallbacks

from docx_utils import W_BRACED as W, finalize_output  # noqa: E402 - after the bootstrap block

# Expanded QNames: W is the braced WordprocessingML URI (docx_utils.W_BRACED).
ZOOM_TAG = W + "zoom"
PERCENT_ATTR = W + "percent"
_W_URI = W[1:-1]

    # Internal cleanup switch.  True is the historical behaviour: fix_docx
# runs finalize_output itself after rewriting.  docx_create owns the final
# finalize_output(detemplate=True) call, so it wraps its fix_docx call in
# defer_finalize() and lets that one closing pass clean the package instead of
# paying for an intermediate whole-package scrub.  A ContextVar keeps the
# switch scoped to that call; standalone callers and other threads are not
# affected.
_AUTO_FINALIZE: ContextVar[bool] = ContextVar("fix_zoom_auto_finalize", default=True)


@contextmanager
def defer_finalize():
    """Let the caller run finalize_output after fix_docx (internal switch).

    Only a scoped switch: the standalone CLI and a plain fix_docx() call still
    auto-finalize.  Entering this block says the caller takes over cleanup.
    """
    token = _AUTO_FINALIZE.set(False)
    try:
        yield
    finally:
        _AUTO_FINALIZE.reset(token)


# Tokens skipped while looking for the root start tag: comments, processing
# instructions and declarations; the first real start tag is captured in group 1.
_PROLOG_OR_START_RE = re.compile(
    r"<!--.*?-->|<\?.*?\?>|<![^>]*>|<([A-Za-z_][\w.\-]*(?::[\w.\-]+)?)", re.S)
_UNBOUND_W_PREFIX_RE = re.compile(r"^Namespace prefix w (?:on|for) ")


def _new_parser() -> etree.XMLParser:
    return etree.XMLParser(
        resolve_entities=False,
        no_network=True,
        remove_blank_text=False,
        strip_cdata=False,
    )


def _parse_settings_tree(xml: str) -> etree._ElementTree:
    """Parse *xml* namespace-aware; return the lxml tree.

    A snippet whose only problem is an undeclared conventional ``w:`` prefix
    (bare ``<w:zoom/>`` fragments from older callers) gets that prefix bound
    to the real WordprocessingML namespace and is parsed again. Anything else
    that is not well-formed raises ValueError - never guessed at.
    """
    try:
        return etree.fromstring(xml.encode("utf-8"), _new_parser()).getroottree()
    except etree.XMLSyntaxError as exc:
        msg = str(exc)
        root_start = None
        for tok in _PROLOG_OR_START_RE.finditer(xml):
            if tok.group(1) is not None:
                root_start = tok
                break
        if root_start is None or not _UNBOUND_W_PREFIX_RE.match(msg):
            raise ValueError("settings.xml is not well-formed XML: " + msg) from None
        bound = xml[:root_start.end(1)] + f' xmlns:w="{_W_URI}"' + xml[root_start.end(1):]
        try:
            return etree.fromstring(bound.encode("utf-8"), _new_parser()).getroottree()
        except etree.XMLSyntaxError as exc2:
            raise ValueError("settings.xml is not well-formed XML: " + str(exc2)) from None


def fix_settings_xml(xml: str, percent: int) -> tuple[str, int]:
    """Return (patched_xml, number_of_zoom_elements_touched).

    Namespace-aware: targets are elements with expanded name ``{W}zoom`` that
    carry no ``{W}percent`` attribute. Prefix spelling, quote style, whitespace
    around ``=`` and self-closing vs paired form are all decided by the XML
    parser. Elements that already carry ``{W}percent`` (including Word's
    bestFit+percent mix) are untouched; when nothing is missing the input
    string is returned as-is. Raises ValueError for malformed settings XML.
    """
    tree = _parse_settings_tree(xml)
    root = tree.getroot()
    touched = 0
    for zoom in root.iter(ZOOM_TAG):
        if PERCENT_ATTR in zoom.attrib:
            continue                             # already valid, leave as written
        zoom.set(PERCENT_ATTR, str(percent))
        touched += 1
    if touched == 0:
        return xml, 0
    has_decl = xml.lstrip("\ufeff \t\r\n").startswith("<?xml")
    out = etree.tostring(
        tree,
        encoding="UTF-8",
        xml_declaration=has_decl,
        standalone=tree.docinfo.standalone,
    )
    return out.decode("utf-8"), touched


def fix_docx(src: Path, dst: Path | None = None, percent: int = 100, *,
             auto_finalize: bool | None = None) -> int:
    """Programmatic entry (R-11): patch <w:zoom> in *src* (default: in place).

    Same behaviour and exit codes as the CLI; extracted so docx_create can
    call it right after ``doc.save()`` without going through argv. The pure
    ``fix_settings_xml`` is untouched (tests import it by name).

    auto_finalize: None (the default) follows the current scope - True for a
    plain call, False inside ``defer_finalize()``.  True/False override it.
    When it resolves to True the rewritten package is still auto-finalized
    exactly as before; docx_create turns it off only because its own
    finalize_output(..., detemplate=True) cleans the package once at the end.
    Return codes and diagnostics do not depend on this switch.
    """
    cleanup = _AUTO_FINALIZE.get() if auto_finalize is None else bool(auto_finalize)
    if dst is None:
        dst = src
    try:
        zin = zipfile.ZipFile(src)
    except (OSError, zipfile.BadZipFile) as exc:
        # An unreadable input path is a usage error (`2`), not "the document
        # says something I cannot act on" (`1`): the caller named a file that
        # is not there, or not a package.  Nothing has been written at this
        # point, so the refusal is total.
        print(f"error: {src} is not a readable zip: {exc}", file=sys.stderr)
        return 2
    with zin:
        names = zin.namelist()
        if "word/settings.xml" not in names:
            print("no word/settings.xml — nothing to do")
            return 0
        blobs = {n: zin.read(n) for n in names}
        infos = {i.filename: i for i in zin.infolist()}
    xml = blobs["word/settings.xml"].decode("utf-8")
    try:
        patched, touched = fix_settings_xml(xml, percent)
    except ValueError as exc:
        # A readable zip whose settings part is not well-formed XML: nothing
        # was written, the input stays untouched, and the caller is told so.
        print(f"error: {src}: {exc}", file=sys.stderr)
        return 1
    if touched == 0:
        print("zoom element already valid — nothing to do")
        if dst != src:
            shutil.copyfile(src, dst)
            if cleanup:
                finalize_output(dst)
        return 0

    blobs["word/settings.xml"] = patched.encode("utf-8")

    tmp = dst.with_suffix(dst.suffix + ".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for name in blobs:
            info = infos[name]
            zout.writestr(info, blobs[name])
    tmp.replace(dst)
    if cleanup:
        finalize_output(dst)
    print(f'patched {touched} <w:zoom> element(s) with w:percent="{percent}" -> {dst}')
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description="Add required w:percent to <w:zoom>")
    ap.add_argument("docx")
    ap.add_argument("-o", "--output", default=None,
                    help="output path (default: patch in place)")
    ap.add_argument("--percent", type=int, default=100,
                    help="zoom percentage to write (default 100)")
    args = ap.parse_args()

    src = Path(args.docx)
    if not src.is_file():
        # Usage error, not "the document says something I cannot act on": the
        # caller named a path that is not a file, and nothing has been opened.
        why = "is a directory, not a file" if src.is_dir() else "not found"
        print(f"error: {src} {why}", file=sys.stderr)
        return 2
    dst = Path(args.output) if args.output else src
    return fix_docx(src, dst, args.percent)


if __name__ == "__main__":
    sys.exit(main())
