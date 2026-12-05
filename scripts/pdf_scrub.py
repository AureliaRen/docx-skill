#!/usr/bin/env python3
# MIT License. Part of the docx skill.
"""Strip author / producer fingerprints out of a PDF exported from Word.

``pdf_export.ps1`` writes the PDF through Word COM ``ExportAsFixedFormat($pdf, 17)``.
That is the two-argument form and therefore behaves as ``IncludeDocProps=false``:
/Author /Title /Subject /Keywords are not written, but /Creator and /Producer are —
both set to "Microsoft® Word 适用于 Microsoft 365".  The same strings reappear in the
XMP packet (``pdf:Producer``, ``xmp:CreatorTool``), together with /CreationDate and
/ModDate in local time and a random /ID plus ``xmpMM:DocumentID`` uuid.

None of that is a bug in the export; it is provenance the delivered document does
not need.  This script removes it — and only this script does.

Usage:
    python scripts/pdf_scrub.py report.pdf                  # scrub in place
    python scripts/pdf_scrub.py report.pdf -o clean.pdf     # write elsewhere
    python scripts/pdf_scrub.py report.pdf --check          # report only
    python scripts/pdf_scrub.py report.pdf --check --json   # report as JSON

Exit codes (the skill's four-bucket scheme):
    0  scrubbed, or ``--check`` found nothing
    1  a real PDF that cannot be processed here (no PyMuPDF, corrupt)
    2  usage error (bad flag combination, path missing, ``--json`` without ``--check``)
    3  ``--check`` ran and the file still carries fingerprints

解决什么问题
-----------
Word 导出的 PDF 把出处写死在三个地方：

1. **Info 字典**。`ExportAsFixedFormat($pdf, 17)` 是两参形式，等价于
   `IncludeDocProps=false`：/Author /Title /Subject /Keywords 不写，但
   **/Creator 和 /Producer 照写**，值是 "Microsoft® Word 适用于 Microsoft 365"。
   而不幸偶然存在的 /Author 会把 python-docx 写进 docx core.xml 的 creator
   原样搬过来 —— 也就是说一个模板的抬头有可能跟到成品里。
2. **XMP 包**。`<x:xmpmeta>` 里有 `pdf:Producer`、`xmp:CreatorTool`，以及
   `xmpMM:DocumentID` / `xmpMM:InstanceID` 两个 `uuid:…`。后两者每次导出都是
   新的，不能用来认人，但会把"这两份文件是同一次导出的"告诉别人。
3. **时间戳**。/CreationDate /ModDate 带 `+08'00'`，能反推到生成它的那台机器的时区。

这三类东西都不影响正文，但发给外部时就是多余的信息泄露。清洗只做两件事：
`set_metadata({})` + `del_xml_metadata()`，然后 `save(garbage=3, deflate=True)`。

为什么**默认不清洗**
--------------------
这是主人明确要求：

- 清洗会重写整个文件（MuPDF 重建交叉引用表、重新压缩流），不是可逆的。把它挂到
  `finalize_output` / `pdf_export.ps1` 这种默认路径上，就等于让每一份交付都冒
  清洗失败的风险，而且失败很难察觉（文件还在、能打开、字还能选中）。
- 清洗需要 PyMuPDF，而 requirements.txt 里只有 pypdfium2。接进默认流程会把 CI 上
  的每一次导出都变成"缺依赖"，而这个工具本来只是一个可选的后处理步骤。
- 有些场景反而需要出处信息（审计、法务留证）。默认破坏它不对，只能由人显式要求。

所以本脚本**不被任何其他文件 import、不挂环境变量开关、不在 docx_preview 或
pdf_export 里被提到**。它只能被人从命令行点名调用。

接口
----
``pdf_fingerprints(path) -> dict``
    ``{"info_keys": [...], "xmp": bool, "markers": [...]}``。只读。有 PyMuPDF 时
    用它读真实元数据（它能看见压在对象流里的值），没有时纯字节扫描，不报错。
``scan_pdf_bytes(blob) -> dict``
    同样三个键，但**不打开 PDF**：在原始字节上搜，所以无需 PyMuPDF，也能跑在
    一个压根不是 PDF 的字节串上。
``scrub_pdf(path, out=None) -> dict``
    ``{"path": str, "removed": [...]}``。``out=None`` 表示原地清洗。

踩过的坑
--------
- **只搜 UTF-8 会漏得干干净净**。PDF 字符串有两种写法：`(字面)` 和
  `<FEFF...>`（带 BOM 的 UTF-16BE 十六进制串）。Word 写 /Creator /Producer 用的
  是后者，所以 `b"Microsoft"` 在原始字节里一次都不会命中，必须同时搜
  `text.encode("utf-16-be")`。两种编码都搜才叫全。
- **MuPDF 会往 catalog 里塞 /Info**。`stream()` / `tobytes()` / `save()` 时它在 catalog 写
  `/Info<</Producer(MuPDF x.y.z)>>`，而 `set_metadata({})` **不动这个键**（它清的是 trailer
  指向的那个 Info 字典）。save 之前必须 `xref_set_key(catalog, "Info", "null")`，否则清完
  Word 的出处只剩 MuPDF 的出处 —— 换了个签名而已。
- **别把 /Info 的字典内容抹成空格**。`/Producer(    )` 里的空格是值的一部分，MuPDF 解出来
  是非空字符串；而把 `<<...>>` 抹成 `<<    >>` 会变成 `invalid key in dict`，页数直接归 0。
  值是字符串就用 `()`，是十六进制串就用 `<>`，长度靠前面的空格补齐。
- **MuPDF 自己会重新写一条 /Producer**。`set_metadata({})` 之后 `save()`，MuPDF 在
  catalog 里注入 `/Info<</Producer(MuPDF 1.27.2)>>`，还在头部写一行
  `% Written by MuPDF 1.27.2`。不处理就等于把 Word 的出处换成 MuPDF 的出处。
  做法：字节级**等长填空**（用空格盖掉）。等长是底线 —— 交叉引用表里的字节偏移
  全部写死了，长度一变文件就打不开。空的 `<<>>` 是合法 PDF，一个字节不动地成了空字典。
- **`-o` 时源文件必须一个字节不动**：`save()` 永远先写临时文件，原地清洗也是先写
  临时文件再 `os.replace`（不能让 MuPDF 直接覆盖正在读的文件）。
- **`import fitz` 不能在模块顶层**：runner 上没装 PyMuPDF 时，模块级 import 会让
  测试模块在收集期就崩，`skipif` 根本没机会生效。必须写在函数里。
- **`--check` 不能依赖 PyMuPDF**。它只读字节，所以没安装也能上报；否则 CI 上连
  "有没有痕迹"都问不了。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import _bootstrap  # noqa: F401 - flat-layout bootstrap + minidom / UTF-8 fallbacks

#: 真 PDF 的头 5 字节。用来区分"用户拿错了文件"（1）与"路径不对"（2）。
PDF_MAGIC = b"%PDF-"

#: Info 字典里我们关心的键。前六个是人/程序身份，后两个是时间戳。
INFO_KEYS = (
    "Title", "Author", "Subject", "Keywords",
    "Creator", "Producer", "CreationDate", "ModDate",
)

#: 这三个键**出现就是痕迹**，不管值是不是空 —— 它们本身就是"这份 PDF 是谁写的"。
#: Title/Subject/Keywords 只有**有内容**时才算痕迹，否则一个空 /Title 也要报警，
#: `--check` 就没法当门禁用了。
STRUCT_KEYS = ("Author", "Creator", "Producer")

#: 内容级指纹。每一条都要按 UTF-8 与 UTF-16BE 两种编码各搜一遍。
#: 顺序从"具体"到"宽泛"：命中了前面的就不再报后面那个宽泛标签，
#: 否则 "Microsoft® Word" 会同时报两条，读起来像两个问题。
CONTENT_FINGERPRINTS = (
    "python-docx",
    "Microsoft Macintosh",
    "Microsoft® Word",
    "Microsoft Word",
    "Microsoft",
    "uuid:",
)

#: ``/Title(PROBE-TITLE)`` 或 ``/Title<FEFF0041>``。字面串里的转义（``\(`` / ``\)`` /
#: ``\\``）要先脱掉再读，否则一个带括号的作者名会让匹配提前截断。
_INFO_ENTRY_RE = re.compile(
    rb"/(Title|Author|Subject|Keywords|Creator|Producer|CreationDate|ModDate)"
    rb"\s*(\((?:\\.|[^\\()])*\)|<[0-9A-Fa-f\s]*>)"
)


def _one_line(exc: object) -> str:
    """异常变单行：stderr 只能抛一行，多行堆栈会把"缺依赖"淹没在 traceback 里。"""
    text = str(exc).strip().splitlines()
    return text[0] if text else exc.__class__.__name__


def _fitz():
    """Import PyMuPDF lazily and return the module.

    **Never** at module scope: on a runner without PyMuPDF a module-level import
    fails while pytest is *collecting* the test module, so every test in it
    errors out instead of skipping.  A local import keeps that path a clean
    ``exit 1`` with one line on stderr.
    """
    import fitz

    return fitz


def py_mupdf_reason() -> str | None:
    """``None`` when PyMuPDF is importable, else the one-line reason.

    Deliberately mirrors ``docx_preview.py``'s helper but does not import it:
    the two scripts must stay independently runnable, and a broken PyMuPDF
    install must not turn into an ImportError inside another script.
    """
    try:
        _fitz()
    except Exception as exc:  # ImportError, or a broken shared library
        return "PyMuPDF (fitz) is not importable: %s" % _one_line(exc)
    return None


def _utf16(text: str) -> bytes:
    return text.encode("utf-16-be")


_HEX_STRING_RE = re.compile(rb"<([0-9A-Fa-f\s]+)>")


def _hex_utf16_texts(blob: bytes) -> list[str]:
    """把 PDF 里 ``<FEFF...>`` 十六进制串解回文字。

    Word 写 /Creator /Producer 用的就是这种形式：字面内容在文件里是**十六进制 ASCII
    数字**，不是 UTF-16 字节。所以光在原始字节上搜 ``text.encode("utf-16-be")``
    是搜不到的 —— 必须先解码再搜。
    """
    texts: list[str] = []
    for match in _HEX_STRING_RE.finditer(blob):
        digits = re.sub(rb"\s+", b"", match.group(1))
        if len(digits) < 8 or len(digits) % 2:
            continue
        try:
            data = bytes.fromhex(digits.decode("ascii"))
        except ValueError:
            continue
        if data.startswith(b"\xfe\xff"):
            texts.append(data[2:].decode("utf-16-be", "replace"))
    return texts


def _count_both(blob: bytes, text: str) -> int:
    """同一个字面串的三条路：UTF-8 字节、UTF-16BE 字节、以及解码后的十六进制串。

    少任何一条都会漏：Word 的 /Creator 走的是第三条。
    """
    total = blob.count(text.encode("utf-8")) + blob.count(_utf16(text))
    if total:
        return total
    return sum(1 for decoded in _hex_utf16_texts(blob) if text in decoded)


_ESCAPES = {
    b"n": b"\n", b"r": b"\r", b"t": b"\t", b"b": b"\b", b"f": b"\f",
    b"(": b"(", b")": b")", b"\\": b"\\",
}


def _unescape_literal(data: bytes) -> bytes:
    """处理 PDF 字面串里的 \\n \\r \\t \\( \\) \\\\ \\ooo 与行末续行。"""
    out = bytearray()
    i = 0
    while i < len(data):
        ch = data[i:i + 1]
        if ch != b"\\":
            out += ch
            i += 1
            continue
        i += 1
        if i >= len(data):
            break
        nxt = data[i:i + 1]
        if nxt in _ESCAPES:
            out += _ESCAPES[nxt]
            i += 1
        elif nxt in b"01234567":
            octal = data[i:i + 3]
            keep = 0
            while keep < len(octal) and octal[keep:keep + 1] in b"01234567":
                keep += 1
            out.append(int(octal[:keep], 8) & 0xFF)
            i += keep
        elif nxt in b"\r\n":                    # line continuation
            i += 2 if data[i:i + 2] == b"\r\n" else 1
        else:
            out += nxt
            i += 1
    return bytes(out)


def _pdf_string(raw: bytes) -> str:
    """解一个 PDF 字符串实例（含括号或十六进制）。

    三种编码都要认：UTF-16BE（``<FEFF...>``，Word 写 /Creator /Producer 用它）、
    UTF-16LE（``<FFFE...>``，少见但合法）、以及普通字面串。
    """
    if raw.startswith(b"<"):
        hexdigits = re.sub(rb"\s+", b"", raw[1:-1])
        if len(hexdigits) % 2:
            hexdigits += b"0"
        try:
            data = bytes.fromhex(hexdigits.decode("ascii"))
        except ValueError:
            return ""
    else:
        data = _unescape_literal(raw[1:-1])
    if data.startswith(b"\xfe\xff"):
        return data[2:].decode("utf-16-be", "replace")
    if data.startswith(b"\xff\xfe"):
        return data[2:].decode("utf-16-le", "replace")
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        return data.decode("latin-1", "replace")


def _info_entries(blob: bytes) -> list[tuple[str, str]]:
    """字节里能看到的 Info 键值对（只在明文上找得到的那些）。"""
    entries: list[tuple[str, str]] = []
    for match in _INFO_ENTRY_RE.finditer(blob):
        key = match.group(1).decode("ascii")
        entries.append((key, _pdf_string(match.group(2))))
    return entries


def scan_pdf_bytes(blob: bytes) -> dict:
    """纯字节扫描：不打开 PDF，也不需要 PyMuPDF。

    返回与 :func:`pdf_fingerprints` 相同的三个键。信号源两个：

    * 结构键：``/Author`` ``/Creator`` ``/Producer`` ``<x:xmpmeta``，以及非空的
      Title/Author/Subject/Keywords 值（报告里带上值本身，方便知道漏了什么）；
    * 内容类痕迹：``python-docx``、Microsoft 程序名族、``uuid:``。

    每一个内容类痕迹都按 **UTF-8 与 UTF-16BE 两种编码**各搜一遍 —— 只搜 UTF-8 会把
    Word 写的 ``<FEFF...>`` 串全部漏掉。
    """
    if not isinstance(blob, (bytes, bytearray)):
        raise TypeError("scan_pdf_bytes() takes bytes, not %s" % type(blob).__name__)
    blob = bytes(blob)

    markers: list[str] = []

    # 1. 内容类：从具体到宽泛，命中具体标签后不再报 "Microsoft"。
    hit_specific = False
    for text in CONTENT_FINGERPRINTS:
        if not _count_both(blob, text):
            continue
        if text == "Microsoft" and hit_specific:
            continue
        markers.append(text)
        if text != "Microsoft":
            hit_specific = True

    # 2. 结构键：名字对象是 ASCII，不存在 UTF-16 写法。
    for key in STRUCT_KEYS:
        if blob.count(b"/" + key.encode("ascii")):
            markers.append("/" + key)

    if _count_both(blob, "<x:xmpmeta"):
        markers.append("<x:xmpmeta")

    # 3. Info 里的实际内容。顺带把 info_keys 算出来。
    info_keys: list[str] = []
    for key, value in _info_entries(blob):
        value = value.strip()
        if not value:
            continue
        if key not in info_keys:
            info_keys.append(key)
        if key in ("Title", "Author", "Subject", "Keywords"):
            label = "/%s=%s" % (key, value)
            if label not in markers:
                markers.append(label)

    return {
        "info_keys": sorted(info_keys),
        "xmp": bool(_count_both(blob, "<x:xmpmeta") or blob.count(b"<?xpacket")),
        "markers": markers,
    }


def _fit_metadata(path: Path) -> dict | None:
    """PyMuPDF 看到的 metadata；它不在或这份 PDF 打不开就返回 ``None``。

    为什么要靠它：``garbage=3`` 会把部分字典压进对象流，纯字节扫描看不见里面的
    /Author。两条路都走，才能保证"清完了是真的清干净"。
    """
    try:
        fitz = _fitz()
    except Exception:
        return None
    try:
        doc = fitz.open(str(path))
    except Exception:
        return None
    try:
        meta = dict(doc.metadata or {})
        try:
            meta["_xmp"] = doc.get_xml_metadata() or ""
        except Exception:
            meta["_xmp"] = ""
        return meta
    finally:
        try:
            doc.close()
        except Exception:
            pass


#: PyMuPDF 的 metadata 键 -> PDF Info 键。
_META_TO_INFO = (
    ("title", "Title"),
    ("author", "Author"),
    ("subject", "Subject"),
    ("keywords", "Keywords"),
    ("creator", "Creator"),
    ("producer", "Producer"),
    ("creationDate", "CreationDate"),
    ("modDate", "ModDate"),
)


def pdf_fingerprints(path) -> dict:
    """只读体检：``{"info_keys": [...], "xmp": bool, "markers": [...]}``。

    字节扫描打底，PyMuPDF 可用时再补一层（它能看见对象流里的值）。两边都没命中就是
    干净 —— 正是 ``--check`` 的判据。
    """
    src = Path(path)
    report = scan_pdf_bytes(src.read_bytes())

    meta = _fit_metadata(src)
    if meta is None:
        return report

    keys = list(report["info_keys"])
    for meta_key, info_key in _META_TO_INFO:
        value = (meta.get(meta_key) or "").strip()
        if not value:
            continue
        if info_key not in keys:
            keys.append(info_key)
        # 字节扫描已经把 <Key>=value 报过的就不重复报，只补它看不见的。
        if not any(m.startswith("/%s=" % info_key) for m in report["markers"]):
            label = "meta:%s=%s" % (meta_key, value)
            if label not in report["markers"]:
                report["markers"].append(label)

    report["info_keys"] = sorted(keys)
    if meta.get("_xmp"):
        report["xmp"] = True
        if "<x:xmpmeta" not in report["markers"]:
            report["markers"].append("<x:xmpmeta")
    return report


# ------------------------------------------------------------------ scrubbing
#: MuPDF 在 ``save()`` 时自己写进去的出处：头部注释 + catalog 里的 Info。
_MUPDF_BYLINE_RE = re.compile(rb"%[ \t]*Written by MuPDF[^\r\n]*")
_PRODUCER_VALUE_RE = re.compile(rb"(/Producer)\s*(\((?:[^()\\]|\\.)*\)|<[0-9A-Fa-f\s]*>)")


def strip_mupdf_traces(blob: bytes) -> bytes:
    """把 MuPDF 自己写的出处用等长空白盖掉，返回新字节串。

    只动两个地方：``% Written by MuPDF x.y.z`` 注释行（保留行首 ``%``，它仍然是
    注释）和 catalog 里 ``/Producer(MuPDF x.y.z)`` 那一段的值。键 ``/Info`` 本身
    不动：空字典是合法 PDF，而且丢掉键会改变字节长度。

    只盖**值里含 MuPDF** 的 /Producer —— 万一原文还有别的 producer，不能顺手毁掉。

    **值必须整个盖成空串**，不能在括号里留空格。``/Producer(         )`` 里的空格
    是值的一部分，MuPDF 解出来就是一个非空字符串；而 ``/Info`` 引用的是一个字典，
    把它的内容抹成空白会变成 ``invalid key in dict``，整份文件打不开。
    """
    def blank_byline(match: re.Match) -> bytes:
        return b"%" + b" " * (len(match.group(0)) - 1)

    def blank_producer(match: re.Match) -> bytes:
        head = match.group(1)                    # b"/Producer"
        value = match.group(2)
        empty = b"()" if value.startswith(b"(") else b"<>"
        return head + b" " * (len(value) - len(empty)) + empty

    blob = _MUPDF_BYLINE_RE.sub(blank_byline, blob)
    return _PRODUCER_VALUE_RE.sub(
        lambda m: blank_producer(m) if b"MuPDF" in m.group(0) else m.group(0),
        blob,
    )


def scrub_pdf(path, out=None) -> dict:
    """清洗 *path*：``out=None`` 补写回原文件，否则写到 *out*（源文件一字节不动）。

    返回 ``{"path": str, "removed": [...]}``：``removed`` 是清洗前有、清洗后没了的
    痕迹。它不是"我打算清什么"，而是"实测清掉了什么" —— 清完还剩下的东西不会被算进去。
    """
    src = Path(path)
    dst = Path(out) if out is not None else src
    reason = py_mupdf_reason()
    if reason is not None:
        raise RuntimeError(reason)

    before = pdf_fingerprints(src)

    fitz = _fitz()
    try:
        doc = fitz.open(str(src))
    except Exception as exc:
        raise RuntimeError("cannot open %s: %s" % (src, _one_line(exc))) from exc

    dst.parent.mkdir(parents=True, exist_ok=True)
    handle, tmp_name = tempfile.mkstemp(prefix=dst.stem + ".", suffix=".pdf.tmp",
                                        dir=str(dst.parent))
    os.close(handle)
    tmp = Path(tmp_name)
    try:
        try:
            doc.set_metadata({})
            try:
                doc.del_xml_metadata()
            except Exception:
                pass
            # MuPDF 0.x 起会在 catalog 里塞一个 /Info<</Producer(MuPDF x.y.z)>>，
            # 而 set_metadata({}) 不动它（它清的是 trailer 指向的那个 Info 字典）。
            # 必须在 save 之前把这个键摘掉，否则清完 Word 的出处只剩 MuPDF 的。
            try:
                doc.xref_set_key(doc.pdf_catalog(), "Info", "null")
            except Exception:
                pass
            doc.save(str(tmp), garbage=3, deflate=True)
        finally:
            doc.close()

        # MuPDF 自己的出处是 save 之后才写进去的，只能在字节上补一刀。
        tmp.write_bytes(strip_mupdf_traces(tmp.read_bytes()))
        os.replace(str(tmp), str(dst))
    except Exception:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise

    after = pdf_fingerprints(dst)
    removed = [m for m in before["markers"] if m not in after["markers"]]
    return {"path": str(dst), "removed": removed}


# ----------------------------------------------------------------- CLI surface
def _emit(report: dict, as_json: bool, path: Path) -> None:
    if as_json:
        print(json.dumps({
            "path": str(path),
            "clean": not report["markers"],
            "info_keys": report["info_keys"],
            "xmp": report["xmp"],
            "markers": report["markers"],
        }, ensure_ascii=False, indent=2))
        return
    if not report["markers"] and not report["info_keys"] and not report["xmp"]:
        print("clean: no metadata fingerprints in %s" % path)
        return
    print("fingerprints in %s:" % path)
    if report["info_keys"]:
        print("  info keys: %s" % ", ".join(report["info_keys"]))
    print("  xmp: %s" % ("present" if report["xmp"] else "absent"))
    for marker in report["markers"]:
        print("  - %s" % marker)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="pdf_scrub.py",
        description="Strip author/producer fingerprints from an exported PDF",
    )
    parser.add_argument("pdf", help="input PDF")
    parser.add_argument("-o", "--output", default=None,
                        help="write the scrubbed PDF here (default: in place)")
    parser.add_argument("--check", action="store_true",
                        help="report fingerprints only; never write")
    parser.add_argument("--json", action="store_true",
                        help="machine-readable output (requires --check)")
    args = parser.parse_args(argv)

    if args.json and not args.check:
        print("error: --json only makes sense with --check", file=sys.stderr)
        return 2
    if args.check and args.output:
        print("error: --check never writes; drop -o", file=sys.stderr)
        return 2

    src = Path(args.pdf)
    if not src.is_file():
        why = "is a directory, not a file" if src.is_dir() else "not found"
        print("error: %s %s" % (src, why), file=sys.stderr)
        return 2

    try:
        head = src.open("rb").read(len(PDF_MAGIC))
    except OSError as exc:
        print("error: cannot read %s: %s" % (src, _one_line(exc)), file=sys.stderr)
        return 1
    if head != PDF_MAGIC:
        print("error: %s is not a PDF (missing %s header)"
              % (src, PDF_MAGIC.decode("ascii")), file=sys.stderr)
        return 1

    if args.check:
        try:
            report = pdf_fingerprints(src)
        except OSError as exc:
            print("error: cannot read %s: %s" % (src, _one_line(exc)), file=sys.stderr)
            return 1
        _emit(report, args.json, src)
        return 3 if report["markers"] else 0

    reason = py_mupdf_reason()
    if reason is not None:
        print("error: %s" % reason, file=sys.stderr)
        return 1
    try:
        result = scrub_pdf(src, args.output)
    except RuntimeError as exc:
        print("error: %s" % _one_line(exc), file=sys.stderr)
        return 1

    leftover = pdf_fingerprints(Path(result["path"]))
    print("scrubbed %s -> removed %d fingerprint(s)"
          % (result["path"], len(result["removed"])))
    for marker in result["removed"]:
        print("  - %s" % marker)
    if leftover["markers"]:
        for marker in leftover["markers"]:
            print("  ! still present: %s" % marker, file=sys.stderr)
    return 0


if __name__ == "__main__":
    sys.exit(main())