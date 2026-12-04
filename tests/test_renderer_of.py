# -*- coding: utf-8 -*-
"""``renderer_of`` 判定表 + ``docx_validate`` 的 ``renderer-not-word`` 警告。

## 本文件钉什么

``docProps/app.xml`` 的 ``<Application>`` 是「**最后一个保存它的写入者**」的签名
（P36-B 实测：Word 写 ``Microsoft Office Word``、WPS 写
``WPS Office_<ver>_<GUID>``、LibreOffice 写 ``LibreOffice/<ver>$...``、
python-docx 把模板自带的 ``Microsoft Macintosh Word`` 原样带下去）。P36-C 用它
做两件事：``docx_utils.renderer_of`` 出判定，``docx_validate`` 出
``renderer-not-word`` 警告。这里钉三组性质：

1. **八种输入的判定表**（含 unknown 各情形）—— 尤其 ``Microsoft Macintosh Word``
   必须归进 Word 家族：那是**本链自己的产物**，判错就是自己误杀自己；
2. **不抛异常**：不是 zip / ``app.xml`` 不是良构 / ``<Application>`` 是空串 ——
   全部 ``unknown``。``renderer_of`` 在 ``validate()`` 体内跑，抛一次就把整份
   JSON 报告换成栈帧，等于把体检报告换成崩溃；
3. **warning 不动 ``ok`` 也不动退出码**：LO 文件仍 ``ok:true`` + exit 0；Word
   文件不响；缺 ``app.xml`` 的也不响（unknown 不是发现，是「不知道」）。

## 为什么**不**挂 ``@needs_omml`` / ``needs_word``

只用 ``zipfile``（stdin 造包）+ ``python-docx``（造一份真包再换 app.xml）读写字
节，不碰 Office COM / LibreOffice / ``MML2OMML.XSL``。无 Office 的 runner 必须
照常 pass。

Run:  python -m pytest tests/test_renderer_of.py -q
"""
from __future__ import annotations

import hashlib
import re
import sys
import zipfile
from datetime import datetime, timezone
from pathlib import Path

import pytest
from lxml import etree

from _helpers import read_json, rewrite_part, run_cli

SKILL = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import docx_utils  # noqa: E402
from docx_utils import (  # noqa: E402
    metadata_fingerprints,
    renderer_of,
    scrub_metadata,
)


# ---- fixtures ----------------------------------------------------------------

# 实测原文（P36-B §1.1），逐字复制：WPS 的三段式带 GUID，LO 的 `$` 后面是平台与
# buildid，Word 的 AppVersion 是 16.0000、LO 是 15.0000、WPS 根本不写这个元素。
WPS_APP = "WPS Office_12.1.0.29690_F1E327BC-269C-435d-A152-05C5408002CA"
LO_APP = ("LibreOffice/26.8.2.2$Windows_X86_64 "
          "LibreOffice_project/9dea406ab7695df6325b11b0e19fdca8db4b7276")

APP_NS = ("http://schemas.openxmlformats.org/officeDocument/2006/"
          "extended-properties")

CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/'
    'vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '</Types>'
)

DOCUMENT = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/'
    'wordprocessingml/2006/main"><w:body/></w:document>'
)


def app_xml(inner: str) -> bytes:
    """``docProps/app.xml`` with *inner* as its content (no namespace prefix)."""
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="%s">%s</Properties>' % (APP_NS, inner)
            ).encode("utf-8")


def make_package(tmp_path: Path, name: str, app_bytes: bytes | None) -> Path:
    """A zip holding ``docProps/app.xml`` (or not) - enough for ``renderer_of``.

    ``renderer_of`` reads exactly one member, so the rest of the package only has
    to exist for the file to be a real archive; ``app_bytes=None`` is the
    "part absent" case the caller asks for explicitly.
    """
    path = tmp_path / name
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES)
        zf.writestr("word/document.xml", DOCUMENT)
        if app_bytes is not None:
            zf.writestr("docProps/app.xml", app_bytes)
    return path


# =============================================================================
# 1. renderer_of 判定表
# =============================================================================
# (id, <Application> 内部 XML 或 None=整段缺失, 期望 kind, 期望 application,
#  期望 app_version)
CASES = [
    ("word",
     "<Application>Microsoft Office Word</Application>"
     "<AppVersion>16.0000</AppVersion>",
     "word", "Microsoft Office Word", "16.0000"),
    ("mac-word-python-docx",
     "<Application>Microsoft Macintosh Word</Application>"
     "<AppVersion>14.0000</AppVersion>",
     "word", "Microsoft Macintosh Word", "14.0000"),
    ("wps",
     "<Application>%s</Application>" % WPS_APP,
     "wps", WPS_APP, None),
    ("libreoffice",
     "<Application>%s</Application><AppVersion>15.0000</AppVersion>" % LO_APP,
     "libreoffice", LO_APP, "15.0000"),
    ("no-app-part", None,
     "unknown", "", None),
    ("empty-application",
     "<Application></Application>",
     "unknown", "", None),
    ("case-variant",
     "<Application>microsoft office word</Application>",
     "word", "microsoft office word", None),
    ("unrelated-string",
     "<Application>Aspose.Words for .NET 24.1</Application>",
     "unknown", "Aspose.Words for .NET 24.1", None),
]


@pytest.mark.parametrize("label,inner,kind,application,version", CASES,
                         ids=[case[0] for case in CASES])
def test_renderer_of_table(tmp_path: Path, label, inner, kind, application,
                           version):
    """★ 八种输入的完整判定：整个 dict 相等，连字段集合一起钉住。

    断言整只 dict 而不只是 ``kind``，是因为返回值是 ``validate()`` 直接消费的
    契约（``kind`` / ``application`` / ``app_version`` 三个键）。少一个键或多
    一个键在调用侧都是 ``KeyError``，而只比 ``kind`` 看不见这种事。

    ``mac-word-python-docx`` 那一行是本文件的核心：``Microsoft Macintosh Word``
    是 python-docx 的模板值，也就是**本链自己写出来的文件长什么样**。它若被判
    成 unknown，``docx_validate`` 就会对本链刚生成的文档沉默 —— 而那正是最该
    被看见的一类。
    """
    app_bytes = None if inner is None else app_xml(inner)
    path = make_package(tmp_path, "%s.docx" % label, app_bytes)
    assert renderer_of(path) == {"kind": kind, "application": application,
                                 "app_version": version}


@pytest.mark.parametrize("label,inner,kind", [
    ("word-upper", "<Application>MICROSOFT OFFICE WORD</Application>", "word"),
    ("mac-word-lower",
     "<Application>microsoft macintosh word</Application>", "word"),
    ("wps-upper", "<Application>WPS OFFICE_12.1.0.29690</Application>", "wps"),
    ("lo-lower", "<Application>libreoffice/7.6.4.1$Linux_X86_64</Application>",
     "libreoffice"),
    ("wps-lower", "<Application>wps office_12</Application>", "wps"),
])
def test_prefix_match_ignores_case(tmp_path: Path, label, inner, kind):
    """前缀匹配大小写不敏感 —— 三家的真实取值都不稳定。

    WPS 装在不同版本上会写 ``WPS Office_12.1...`` 也可能全大写；LO 在 Linux
    版上写 ``libreoffice/...``。判定按 ``lower().startswith()``，所以这里把三家
    各翻一次大小写，钉住「翻过来还认得」。
    """
    path = make_package(tmp_path, "%s.docx" % label, app_xml(inner))
    assert renderer_of(path)["kind"] == kind


def test_surrounding_whitespace_is_stripped(tmp_path: Path):
    """``<Application>`` 两侧的换行/空格不进返回值。

    XML 里元素文本常被排版成多行，``"  Microsoft Office Word\n"`` 若原样返回，
    下游的 ``==`` 比较与报告里的引号内容都会带上看不见的空白。
    """
    path = make_package(
        tmp_path, "padded.docx",
        app_xml("<Application>\n  Microsoft Office Word  \n</Application>"))
    assert renderer_of(path)["application"] == "Microsoft Office Word"


def test_non_zip_answers_unknown(tmp_path: Path):
    """不是 zip → ``unknown``，**不抛** ``BadZipFile``。

    ``validate()`` 在打开包之后才调这个函数，但路径也可能在两次打开之间被换
    掉；一条 ``BadZipFile`` 会把整份 JSON 报告换成栈帧。
    """
    path = tmp_path / "not-a-zip.docx"
    path.write_bytes(b"this is not a zip archive")
    assert renderer_of(path) == {"kind": "unknown", "application": "",
                                 "app_version": None}


def test_missing_file_answers_unknown(tmp_path: Path):
    """路径不存在 → ``unknown``，不抛 ``FileNotFoundError``。"""
    assert renderer_of(tmp_path / "nope.docx")["kind"] == "unknown"


def test_broken_app_xml_answers_unknown(tmp_path: Path):
    """``app.xml`` 不是良构 XML → ``unknown``，不抛 ``ParseError``。"""
    path = make_package(tmp_path, "broken.docx",
                        b"<Properties><Application>Microsoft Office Word")
    assert renderer_of(path)["kind"] == "unknown"


# =============================================================================
# 2. docx_validate 的 renderer-not-word 警告
# =============================================================================
def build_docx(tmp_path: Path, name: str = "base.docx") -> Path:
    """一份 python-docx 写出的真包（= 本链产物，``Microsoft Macintosh Word``）。"""
    from docx import Document

    path = tmp_path / name
    doc = Document()
    doc.add_paragraph("renderer probe")
    doc.save(str(path))
    return path


def drop_part(src: Path, dst: Path, part: str) -> None:
    """Copy *src* to *dst* without *part* — the "part absent" fixture.

    ``_helpers.rewrite_part`` can only replace a member; this document needs the
    member gone, because a present-but-empty ``app.xml`` would take a different
    branch (it parses, and ``<Application>`` is then empty).
    """
    with zipfile.ZipFile(src) as zin, \
            zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == part:
                continue
            zout.writestr(item, zin.read(item.filename))


def run_validate(path: Path):
    return run_cli("docx_validate.py", str(path), text=True,
                   extra_env={"PYTHONUTF8": "1"})


def codes(report: dict) -> list:
    return [issue["code"] for issue in report["issues"]]


def test_lo_saved_file_warns_without_touching_ok(tmp_path: Path):
    """★ LO 存过的文件 → 一条 warning，``ok`` 与退出码原样。

    这是整条警告的存在理由：LO 26.8 把 OMML 公式里的 ``w:spacing`` 整段丢掉
    （P36-B：五个不同目标值的公式回来都是 1.600 pt），而在本仓的检查里这份文件
    一切正常。所以报告要**说**出来，但**不能**判它坏 —— 它确实能打开、能交付，
    只是间距不对。
    """
    lo = tmp_path / "lo.docx"
    rewrite_part(build_docx(tmp_path), lo, "docProps/app.xml",
                 lambda _: app_xml("<Application>%s</Application>"
                                   "<AppVersion>15.0000</AppVersion>" % LO_APP))
    proc = run_validate(lo)
    assert proc.stderr == ""
    report = read_json(proc)
    assert report["ok"] is True
    assert proc.returncode == 0
    hits = [i for i in report["issues"] if i["code"] == "renderer-not-word"]
    assert len(hits) == 1
    assert hits[0]["severity"] == "warning"
    # 原文逐字入报告：读者要能自己复核判定依据，而不是只看一句「不是 Word」。
    assert LO_APP in hits[0]["detail"]
    # 后果要说准：只有 LO 被实测丢 spacing，别把 WPS 一起写进去。
    assert "w:spacing" in hits[0]["detail"]
    assert "WPS" in hits[0]["detail"]   # 只出现在 Fix 的建议里


def test_word_saved_file_is_quiet(tmp_path: Path):
    """反向对照：Word 存的文件一条都不响 —— 警告不能变成背景噪声。"""
    word = tmp_path / "word.docx"
    rewrite_part(build_docx(tmp_path), word, "docProps/app.xml",
                 lambda _: app_xml("<Application>Microsoft Office Word"
                                   "</Application><AppVersion>16.0000"
                                   "</AppVersion>"))
    proc = run_validate(word)
    assert proc.stderr == ""
    report = read_json(proc)
    assert report["ok"] is True
    assert proc.returncode == 0
    assert "renderer-not-word" not in codes(report)


def test_python_docx_output_is_quiet(tmp_path: Path):
    """本链自产（``Microsoft Macintosh Word``）也不响 —— 否则每次交付都挨一句。

    这一条是「不误杀自家产物」的直接证据：它不换 app.xml，就是 python-docx 原
    样写出来的包。
    """
    proc = run_validate(build_docx(tmp_path, "own.docx"))
    report = read_json(proc)
    assert report["ok"] is True
    assert proc.returncode == 0
    assert "renderer-not-word" not in codes(report)


def test_missing_app_part_is_not_a_renderer_finding(tmp_path: Path):
    """缺 ``app.xml`` → ``unknown`` → **不发**这条警告。

    「读不出」不是「不是 Word」。对每一个手工拼的、被精简过的包都报一句，警告
    就会退化成噪声，真正该看的那条被埋掉。缺这个 part 的包另有一条既有报错
    （python-docx 打不开），那条与本轮改动无关，这里只钉「本警告不出现」。
    """
    gone = tmp_path / "no-app.docx"
    drop_part(build_docx(tmp_path), gone, "docProps/app.xml")
    proc = run_validate(gone)
    assert proc.stderr == ""
    report = read_json(proc)
    assert "renderer-not-word" not in codes(report)
    # 这两条 error 是**既有**行为，不是本轮引入的：删掉这个 part 让
    # ``_rels/.rels`` 的 rId4 悬空，python-docx 也打不开它。HEAD 版脚本对同一
    # 份文件给出逐字相同的 JSON（报告 §3 有对照组），所以 ``ok:false`` + exit 1
    # 与本轮无关 —— 这里钉住它，正是为了证明「缺 app.xml 没有额外长出一条
    # renderer-not-word」，而不是靠一句「应该没影响」。
    assert report["ok"] is False
    assert proc.returncode == 1
    # P37-D 之后多了一条 ``metadata-fingerprint``：这份 fixture 是 python-docx
    # 写出来的，删掉 app.xml 只让 renderer 变 unknown，core.xml 里的
    # creator / description / 缩略图 / 空 title 全都还在，所以指纹警告照报 ——
    # 那是本文件 §4 的既有契约（markers 非空就报），不是 renderer 判错。
    assert set(codes(report)) == {"dangling-rel", "python-docx-open-failed",
                                   "metadata-fingerprint"}


def test_empty_application_is_not_a_renderer_finding(tmp_path: Path):
    """``<Application></Application>`` → 同样静默（空串不是「不是 Word」）。"""
    blank = tmp_path / "blank-app.docx"
    rewrite_part(build_docx(tmp_path), blank, "docProps/app.xml",
                 lambda _: app_xml("<Application></Application>"))
    proc = run_validate(blank)
    assert proc.stderr == ""
    report = read_json(proc)
    assert "renderer-not-word" not in codes(report)
    assert report["ok"] is True
    assert proc.returncode == 0

# =============================================================================
# 3. metadata fingerprints / scrub_metadata (P37-A)
# =============================================================================
# Same four fingerprint families the renderer checks above live next to:
# core.xml identity, app.xml identity, the template thumbnail and its rel, and
# the [Content_Types].xml jpeg Default.  These tests pin that scrub_metadata
# clears all of them while copying every other part byte for byte, keeping the
# zip entry order and compression method, and staying idempotent with fixed
# timestamps.
CORE_NS = docx_utils.CORE_NS
DC_NS = docx_utils.DC_NS
DCTERMS_NS = docx_utils.DCTERMS_NS
XSI_NS = docx_utils.XSI_NS

ALL_MARKERS = [
    "creator-python-docx",
    "description-python-docx",
    "app-mac-word",
    "appversion-14",
    "timestamp-2013",
    "thumbnail",
    "title-empty",
    "appcounts-zero",
]

META_FIXED = {"created": "2024-01-02T03:04:05Z",
              "modified": "2024-01-02T03:04:05Z"}


def build_meta_docx(tmp_path: Path, name: str = "meta-base.docx") -> Path:
    """A python-docx package with paragraphs and a table (body text to compare)."""
    from docx import Document

    path = tmp_path / name
    doc = Document()
    doc.add_heading("Meta scrub probe", level=0)
    doc.add_paragraph("第一段：正文文本必须原样保住。")
    doc.add_paragraph("Second paragraph stays byte-identical.")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "k"
    table.cell(0, 1).text = "v"
    table.cell(1, 0).text = "a"
    table.cell(1, 1).text = "b"
    doc.save(str(path))
    return path


def meta_read(path: Path, name: str) -> bytes:
    with zipfile.ZipFile(str(path)) as zf:
        return zf.read(name)


def meta_names(path: Path) -> list:
    with zipfile.ZipFile(str(path)) as zf:
        return zf.namelist()


def meta_parse(path: Path, name: str):
    return etree.fromstring(meta_read(path, name))


def meta_pick(root, ns: str, local: str):
    tag = "{" + ns + "}" + local
    for el in root:
        if isinstance(el.tag, str) and el.tag == tag:
            return el
    return None


def meta_app_text(path: Path, local: str):
    el = meta_pick(meta_parse(path, docx_utils.APP_PART), APP_NS, local)
    return None if el is None else (el.text or "")


def meta_core_text(path: Path, ns: str, local: str):
    el = meta_pick(meta_parse(path, docx_utils.CORE_PART), ns, local)
    return None if el is None else (el.text or "")


def meta_sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def scrub_meta_copy(fresh: Path, tmp_path: Path, name: str = "meta-clean.docx",
                    **kw) -> Path:
    out = tmp_path / name
    kw.setdefault("created", META_FIXED["created"])
    kw.setdefault("modified", META_FIXED["modified"])
    scrub_metadata(fresh, out, **kw)
    return out


# ---- fingerprints ----------------------------------------------------------

def test_metadata_fingerprints_lists_all_eight_markers_in_fixed_order(tmp_path):
    fresh = build_meta_docx(tmp_path)
    assert metadata_fingerprints(fresh)["markers"] == ALL_MARKERS


def test_metadata_fingerprints_reads_the_measured_core_and_app_fields(tmp_path):
    fresh = build_meta_docx(tmp_path)
    rep = metadata_fingerprints(fresh)
    assert rep["creator"] == "python-docx"
    assert rep["last_modified_by"] == ""
    assert rep["description"] == "generated by python-docx"
    assert rep["title"] == ""
    assert rep["application"] == "Microsoft Macintosh Word"
    assert rep["app_version"] == "14.0000"
    assert rep["created"] == "2013-12-23T23:15:00Z"
    assert rep["modified"] == "2013-12-23T23:15:00Z"
    assert rep["revision"] == "1"
    assert rep["thumbnail"] is True


def test_metadata_fingerprints_does_not_modify_the_file(tmp_path):
    fresh = build_meta_docx(tmp_path)
    before = meta_sha256(fresh)
    metadata_fingerprints(fresh)
    assert meta_sha256(fresh) == before


# ---- scrub: the four fingerprint families ---------------------------------

def test_scrub_metadata_clears_every_marker(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = tmp_path / "meta-clean.docx"
    res = scrub_metadata(fresh, out, **META_FIXED)
    assert res["removed"] == ALL_MARKERS
    assert metadata_fingerprints(out)["markers"] == []


def test_scrub_metadata_empties_creator_and_last_modified_by_without_author(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    root = meta_parse(out, docx_utils.CORE_PART)
    creator = meta_pick(root, DC_NS, "creator")
    last = meta_pick(root, CORE_NS, "lastModifiedBy")
    assert creator is not None and (creator.text or "") == ""
    assert last is not None and (last.text or "") == ""


def test_scrub_metadata_empties_description_but_keeps_the_element(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    el = meta_pick(meta_parse(out, docx_utils.CORE_PART), DC_NS, "description")
    assert el is not None
    assert (el.text or "") == ""


def test_scrub_metadata_drops_the_empty_title_element(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    assert meta_pick(meta_parse(out, docx_utils.CORE_PART), DC_NS, "title") is None
    assert metadata_fingerprints(out)["title"] is None


def test_scrub_metadata_writes_title_when_given(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path, title="Quarterly report")
    assert meta_core_text(out, DC_NS, "title") == "Quarterly report"
    assert "title-empty" not in metadata_fingerprints(out)["markers"]


def test_scrub_metadata_default_timestamps_are_current_utc(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = tmp_path / "meta-clean.docx"
    scrub_metadata(fresh, out)
    rep = metadata_fingerprints(out)
    for key in ("created", "modified"):
        value = rep[key]
        assert re.fullmatch(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z", value)
        stamp = datetime.strptime(value, "%Y-%m-%dT%H:%M:%SZ").replace(
            tzinfo=timezone.utc)
        delta = abs((datetime.now(timezone.utc) - stamp).total_seconds())
        assert delta < 180


def test_scrub_metadata_keeps_the_w3cdtf_xsi_type_attribute(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    root = meta_parse(out, docx_utils.CORE_PART)
    for local in ("created", "modified"):
        el = meta_pick(root, DCTERMS_NS, local)
        assert el is not None
        assert el.get("{" + XSI_NS + "}type") == "dcterms:W3CDTF"


def test_scrub_metadata_accepts_explicit_timestamps(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path, created="2020-11-12T13:14:15Z",
                          modified="2021-01-02T03:04:05Z")
    rep = metadata_fingerprints(out)
    assert rep["created"] == "2020-11-12T13:14:15Z"
    assert rep["modified"] == "2021-01-02T03:04:05Z"


def test_scrub_metadata_sets_the_application_defaults(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    assert meta_app_text(out, "Application") == "Microsoft Office Word"
    assert meta_app_text(out, "AppVersion") == "16.0000"


def test_scrub_metadata_author_sets_creator_and_last_modified_by(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path, author="Alice")
    rep = metadata_fingerprints(out)
    assert rep["creator"] == "Alice"
    assert rep["last_modified_by"] == "Alice"


def test_scrub_metadata_revision_is_kept_by_default_and_written_when_given(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    assert metadata_fingerprints(out)["revision"] == "1"
    scrub_metadata(out, revision=12, **META_FIXED)
    assert metadata_fingerprints(out)["revision"] == "12"


def test_scrub_metadata_writes_company_only_when_given(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    assert meta_app_text(out, "Company") in (None, "")
    scrub_metadata(out, company="ACME Ltd", **META_FIXED)
    assert meta_app_text(out, "Company") == "ACME Ltd"
    scrub_metadata(out, **META_FIXED)
    assert meta_app_text(out, "Company") == "ACME Ltd"


# ---- scrub: package integrity ---------------------------------------------

def test_python_docx_reopens_and_paragraph_text_is_unchanged(tmp_path):
    from docx import Document

    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    before = [p.text for p in Document(str(fresh)).paragraphs]
    after = [p.text for p in Document(str(out)).paragraphs]
    assert after == before
    assert after[1] == "第一段：正文文本必须原样保住。"


def test_docx_validate_reports_ok_with_no_new_errors(tmp_path):
    from docx_validate import validate as validate_docx

    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    report = validate_docx(str(out))
    assert report["ok"] is True
    assert [i["code"] for i in report["issues"]
            if i["severity"] == "error"] == []


def test_thumbnail_part_and_relationship_both_disappear(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    assert docx_utils.THUMB_PART not in meta_names(out)
    rels = meta_parse(out, docx_utils.RELS_PART)
    types = [rel.get("Type", "") for rel in rels if isinstance(rel.tag, str)]
    assert not any(t.rstrip("/").endswith("/metadata/thumbnail") for t in types)


def test_other_relationships_keep_their_ids(tmp_path):
    fresh = build_meta_docx(tmp_path)
    before = {rel.get("Id") for rel in meta_parse(fresh, docx_utils.RELS_PART)
              if isinstance(rel.tag, str)}
    out = scrub_meta_copy(fresh, tmp_path)
    after = {rel.get("Id") for rel in meta_parse(out, docx_utils.RELS_PART)
             if isinstance(rel.tag, str)}
    assert after == before - {"rId2"}
    assert {"rId1", "rId3", "rId4"} <= after


def test_content_types_stays_well_formed_after_thumbnail_drop(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    root = meta_parse(out, "[Content_Types].xml")
    overrides = {el.get("PartName") for el in root
                 if isinstance(el.tag, str) and el.tag.endswith("Override")}
    assert "/docProps/core.xml" in overrides
    assert "/docProps/app.xml" in overrides


def test_keep_thumbnail_preserves_part_and_relationship(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path, drop_thumbnail=False)
    assert docx_utils.THUMB_PART in meta_names(out)
    rels = meta_parse(out, docx_utils.RELS_PART)
    assert any((rel.get("Type") or "").rstrip("/").endswith("/metadata/thumbnail")
               for rel in rels if isinstance(rel.tag, str))
    assert "thumbnail" in metadata_fingerprints(out)["markers"]


def test_untouched_parts_are_byte_identical(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    for name in ("word/document.xml", "word/styles.xml", "word/numbering.xml",
                 "word/settings.xml", "word/theme/theme1.xml",
                 "word/fontTable.xml", "customXml/item1.xml"):
        assert meta_read(out, name) == meta_read(fresh, name), name


def test_zip_entry_order_is_preserved(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)
    expected = [n for n in meta_names(fresh) if n != docx_utils.THUMB_PART]
    assert meta_names(out) == expected


def test_compression_method_is_preserved(tmp_path):
    fresh = build_meta_docx(tmp_path)
    mixed = tmp_path / "meta-mixed.docx"
    with zipfile.ZipFile(str(fresh)) as zin, \
            zipfile.ZipFile(str(mixed), "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "word/settings.xml":
                stored = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                stored.compress_type = zipfile.ZIP_STORED
                stored.external_attr = info.external_attr
                zout.writestr(stored, data)
            else:
                zout.writestr(info, data)
    out = tmp_path / "meta-clean.docx"
    scrub_metadata(mixed, out, **META_FIXED)
    with zipfile.ZipFile(str(out)) as zf:
        assert zf.getinfo("word/settings.xml").compress_type == zipfile.ZIP_STORED
        assert zf.getinfo("word/document.xml").compress_type == zipfile.ZIP_DEFLATED


# ---- scrub: output contract ------------------------------------------------

def test_scrub_metadata_is_idempotent_with_fixed_timestamps(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = tmp_path / "meta-clean.docx"
    first = scrub_metadata(fresh, out, **META_FIXED)
    digest = meta_sha256(out)
    second = scrub_metadata(out, **META_FIXED)
    assert first["removed"] == ALL_MARKERS
    assert second["removed"] == []
    assert meta_sha256(out) == digest


def test_out_path_leaves_the_input_unchanged(tmp_path):
    fresh = build_meta_docx(tmp_path)
    before = meta_sha256(fresh)
    scrub_meta_copy(fresh, tmp_path)
    assert meta_sha256(fresh) == before


def test_in_place_scrub_rewrites_the_file(tmp_path):
    fresh = build_meta_docx(tmp_path)
    before = meta_sha256(fresh)
    res = scrub_metadata(fresh, **META_FIXED)
    assert res["path"] == str(fresh)
    assert meta_sha256(fresh) != before
    assert metadata_fingerprints(fresh)["markers"] == []


def test_non_zip_input_raises_value_error(tmp_path):
    bogus = tmp_path / "notes.docx"
    bogus.write_text("this is not a zip", encoding="utf-8")
    with pytest.raises(ValueError, match="not a readable"):
        scrub_metadata(bogus)


def test_failed_scrub_leaves_no_partial_output(tmp_path):
    bogus = tmp_path / "notes.docx"
    bogus.write_text("still not a zip", encoding="utf-8")
    out = tmp_path / "meta-clean.docx"
    with pytest.raises(ValueError):
        scrub_metadata(bogus, out)
    assert not out.exists()
    assert not list(tmp_path.glob("*.tmp"))


def test_metadata_fingerprints_never_raises(tmp_path):
    missing = tmp_path / "nope.docx"
    text = tmp_path / "plain.docx"
    text.write_text("not a package", encoding="utf-8")
    for target in (missing, text):
        rep = metadata_fingerprints(target)
        assert rep["creator"] is None
        assert rep["thumbnail"] is False
        assert rep["markers"] == []


def test_markers_are_absent_when_the_metadata_parts_are_missing(tmp_path):
    bare = tmp_path / "meta-bare.docx"
    with zipfile.ZipFile(str(bare), "w") as zf:
        zf.writestr("[Content_Types].xml",
                    '<Types xmlns="http://schemas.openxmlformats.org/'
                    'package/2006/content-types"/>')
        zf.writestr("word/document.xml",
                    '<w:document xmlns:w="http://schemas.openxmlformats.org/'
                    'wordprocessingml/2006/main"/>')
    rep = metadata_fingerprints(bare)
    assert rep["creator"] is None
    assert rep["application"] is None
    assert rep["markers"] == []


# =============================================================================
# 4. finalize_output (P37-D)
# =============================================================================
# 每个落盘脚本在 doc.save()（或自己重打 zip）之后调用同一个收尾入口。这里钉的是
# 这个入口本身的契约：正常擦干净、DOCX_META_SCRUB=off 一个字节都不动、
# DOCX_META_NOW 能把时间戳钉住（产物可复现）、以及 scrub 抛错时被吞掉而不是把一次
# 成功的写作变成失败。接线由各 CLI 的端到端用例钉（test_fix_zoom /
# test_docx_edit_subcommands / test_formula）。


def test_finalize_output_scrubs_a_fresh_python_docx_package(tmp_path):
    fresh = build_meta_docx(tmp_path)
    assert metadata_fingerprints(fresh)["markers"] == ALL_MARKERS

    res = docx_utils.finalize_output(fresh)

    assert res["scrubbed"] is True
    assert res["path"] == str(fresh)
    assert res["removed"] == ALL_MARKERS
    assert metadata_fingerprints(fresh)["markers"] == []


@pytest.mark.parametrize("value", ["off", "OFF", "0", "no", "false",
                                   " False "])
def test_finalize_output_env_off_writes_nothing(tmp_path, monkeypatch, value):
    """开关关掉 = **一个字节都不写**，返回里明确说是因为 env 跳过。

    大小写与两侧空白都算：环境变量是人在 shell 里敲的，`OFF` / ` false ` 与
    `off` 是同一个意思，认不出就等于开关失灵。
    """
    fresh = build_meta_docx(tmp_path)
    before = meta_sha256(fresh)
    monkeypatch.setenv("DOCX_META_SCRUB", value)

    assert docx_utils.finalize_output(fresh) == {"scrubbed": False,
                                                 "skipped": "env"}
    assert meta_sha256(fresh) == before
    assert metadata_fingerprints(fresh)["markers"] == ALL_MARKERS


def test_finalize_output_pins_the_timestamp_from_the_environment(tmp_path,
                                                                 monkeypatch):
    """DOCX_META_NOW 给了就用它当 created / modified —— 两次跑同样输入同字节。"""
    fresh = build_meta_docx(tmp_path)
    monkeypatch.setenv("DOCX_META_NOW", "2020-05-06T07:08:09Z")

    assert docx_utils.finalize_output(fresh)["scrubbed"] is True

    rep = metadata_fingerprints(fresh)
    assert rep["created"] == "2020-05-06T07:08:09Z"
    assert rep["modified"] == "2020-05-06T07:08:09Z"
    assert rep["markers"] == []


def test_finalize_output_explicit_argument_beats_the_environment(tmp_path,
                                                                 monkeypatch):
    """显式 kwarg 优先于环境变量：调用点知道得比环境更具体。"""
    fresh = build_meta_docx(tmp_path)
    monkeypatch.setenv("DOCX_META_NOW", "2020-05-06T07:08:09Z")

    docx_utils.finalize_output(fresh, created="2019-01-02T03:04:05Z")

    rep = metadata_fingerprints(fresh)
    assert rep["created"] == "2019-01-02T03:04:05Z"
    assert rep["modified"] == "2020-05-06T07:08:09Z"


def test_finalize_output_ignores_a_malformed_now(tmp_path, monkeypatch):
    """格式不对的 DOCX_META_NOW 被忽略，退回当前 UTC —— 拼错不许弄坏产物。"""
    fresh = build_meta_docx(tmp_path)
    monkeypatch.setenv("DOCX_META_NOW", "2020-05-06 07:08")

    docx_utils.finalize_output(fresh)

    rep = metadata_fingerprints(fresh)
    assert rep["markers"] == []
    assert rep["created"] != "2020-05-06 07:08"
    assert docx_utils.ISO_SECONDS.match(rep["created"])


def test_finalize_output_swallows_a_scrub_failure(tmp_path, monkeypatch):
    """★ scrub 抛错不许翻转结果：返回 scrubbed False + error，文件仍在且未损。

    写盘已经成功，收尾是锦上添花。这条断言的是「失败可见但不致命」——若把异常
    放出去，每个 CLI 的 `finalize_output(...)` 都会把一次成功的写作变成 traceback。
    """
    fresh = build_meta_docx(tmp_path)
    before = meta_sha256(fresh)

    def boom(*args, **kwargs):
        raise ValueError("disk on fire")

    monkeypatch.setattr(docx_utils, "scrub_metadata", boom)

    assert docx_utils.finalize_output(fresh) == {"scrubbed": False,
                                                 "error": "disk on fire"}
    assert fresh.is_file()
    assert meta_sha256(fresh) == before


def test_finalize_output_reports_a_bad_package_instead_of_raising(tmp_path):
    """不是包 → 一句 error，文件原样留着（与 scrub_metadata 的 ValueError 同源）。"""
    bogus = tmp_path / "notes.docx"
    bogus.write_text("not a zip", encoding="utf-8")

    res = docx_utils.finalize_output(bogus)

    assert res["scrubbed"] is False
    assert "not a readable" in res["error"]
    assert bogus.read_text(encoding="utf-8") == "not a zip"


# =============================================================================
# 5. app.xml zero counts (P37-E)
# =============================================================================
# python-docx's template app.xml writes Words / Characters / Lines /
# Paragraphs / CharactersWithSpaces = 0 for every document it saves, including
# one full of text.  Absent means "not known"; 0 means "measured, and this
# document is empty" - a claim that is false the moment there is body text.
# The fix is to delete the elements, never to invent numbers: CJK word counting
# is not verified here, and an invented count is a worse lie than no count.

def test_zero_app_counts_are_a_fingerprint_when_the_body_has_text(tmp_path):
    fresh = build_meta_docx(tmp_path)
    assert "appcounts-zero" in metadata_fingerprints(fresh)["markers"]
    for local in docx_utils.APP_COUNT_FIELDS:
        assert meta_app_text(fresh, local) == "0"


def test_scrub_deletes_the_zero_counts_and_keeps_app_xml(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = scrub_meta_copy(fresh, tmp_path)

    for local in docx_utils.APP_COUNT_FIELDS:
        assert meta_app_text(out, local) is None, local
    assert "appcounts-zero" not in metadata_fingerprints(out)["markers"]
    # app.xml itself must stay: python-docx opens a document through it.
    assert docx_utils.APP_PART in meta_names(out)


def test_an_empty_document_keeps_its_zero_counts(tmp_path):
    """No body text → the zeros are true, so neither the marker nor the drop."""
    from docx import Document

    empty = tmp_path / "empty.docx"
    Document().save(str(empty))
    assert "appcounts-zero" not in metadata_fingerprints(empty)["markers"]

    out = tmp_path / "empty-scrubbed.docx"
    scrub_metadata(empty, out, **META_FIXED)

    assert meta_app_text(out, "Words") == "0"


def test_a_real_count_is_never_rewritten(tmp_path):
    """One non-zero value means a writer measured it: leave the whole set alone."""
    fresh = build_meta_docx(tmp_path)
    real = tmp_path / "real.docx"
    rewrite_part(fresh, real, docx_utils.APP_PART,
                 lambda data: data.replace(b"<Words>0</Words>",
                                           b"<Words>16</Words>"))

    assert "appcounts-zero" not in metadata_fingerprints(real)["markers"]

    out = tmp_path / "real-scrubbed.docx"
    scrub_metadata(real, out, **META_FIXED)

    assert meta_app_text(out, "Words") == "16"
    assert meta_app_text(out, "Characters") == "0"


# =============================================================================
# 6. structure fingerprints / detemplate_structure (P37-E, was P37-C's draft)
# =============================================================================
# The other half of the birth certificate: word/stylesWithEffects.xml (438 KB),
# the customXml trio, the template rsid constants and <w:zoom w:val="bestFit"/>.
# The two properties worth pinning are "every part I did not touch is
# byte-identical" and "a guard that fires is reported instead of silently
# doing nothing".

STRUCTURE_ALL = list(docx_utils.STRUCTURE_MARKERS)

_STYLES_REL = (
    '<Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2007/'
    'relationships/stylesWithEffects" Target="stylesWithEffects.xml"/>'
)
_CUSTOM_XML_REL = (
    '<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/'
    'officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>'
)


def _doc_body(inner: str) -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/'
        'wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships"><w:body>%s</w:body></w:document>'
        % inner
    ).encode("utf-8")


def _rels(*entries: str) -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
        'relationships">%s</Relationships>' % "".join(entries)
    ).encode("utf-8")


def _ct_override(part: str) -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/'
        'content-types"><Default Extension="rels" ContentType="application/'
        'vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" '
        'ContentType="application/xml"/><Override PartName="%s" ContentType='
        '"application/vnd.ms-office.unknown+xml"/></Types>' % part
    ).encode("utf-8")


def _crafted_package(tmp_path: Path, parts: dict) -> Path:
    """A hand-built package: only the parts a guard test needs, nothing else."""
    path = tmp_path / "crafted.docx"
    with zipfile.ZipFile(str(path), "w") as zf:
        for name, payload in parts.items():
            zf.writestr(name, payload)
    return path


def test_structure_fingerprints_reports_all_four(tmp_path):
    fresh = build_meta_docx(tmp_path)
    rep = docx_utils.structure_fingerprints(fresh)

    assert rep["markers"] == STRUCTURE_ALL
    assert rep["styles_with_effects"] is True
    assert rep["styles_with_effects_bytes"] > 400_000
    assert len(rep["custom_xml_parts"]) == 3
    assert rep["rsid_root"] == "00B47730"
    assert rep["template_rsids"] == list(docx_utils.TEMPLATE_RSIDS)


def test_structure_fingerprints_never_raises(tmp_path):
    bogus = tmp_path / "plain.docx"
    bogus.write_text("not a package", encoding="utf-8")

    for target in (bogus, tmp_path / "missing.docx"):
        rep = docx_utils.structure_fingerprints(target)
        assert rep["markers"] == []
        assert rep["styles_with_effects"] is False
        assert rep["rsid_root"] is None


def test_detemplate_removes_the_parts_and_their_references(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = tmp_path / "clean.docx"

    res = docx_utils.detemplate_structure(fresh, out, seed=20261205)

    assert docx_utils.STYLES_WITH_EFFECTS in res["removed"]
    names = meta_names(out)
    assert not [n for n in names if n.startswith("customXml/")]
    rels = meta_read(out, docx_utils.DOC_RELS).decode("utf-8")
    types = meta_read(out, docx_utils.CONTENT_TYPES).decode("utf-8")
    assert "stylesWithEffects" not in rels and "customXml" not in rels
    assert "stylesWithEffects" not in types and "customXml" not in types
    assert docx_utils.structure_fingerprints(out)["markers"] == []


def test_detemplate_leaves_every_other_part_byte_identical(tmp_path):
    fresh = build_meta_docx(tmp_path)
    out = tmp_path / "clean.docx"
    docx_utils.detemplate_structure(fresh, out, seed=1)

    keep = ["word/styles.xml", "word/numbering.xml", "word/theme/theme1.xml",
            "word/fontTable.xml", "word/webSettings.xml",
            docx_utils.CORE_PART, docx_utils.APP_PART]
    with zipfile.ZipFile(str(fresh)) as a, zipfile.ZipFile(str(out)) as b:
        for name in keep:
            assert a.read(name) == b.read(name), name
        # entry order of the survivors is unchanged too
        survivors = [n for n in a.namelist() if n in set(b.namelist())]
        assert b.namelist() == survivors


def test_detemplate_keeps_the_text_and_the_tables(tmp_path):
    from docx import Document

    fresh = build_meta_docx(tmp_path)
    out = tmp_path / "clean.docx"
    docx_utils.detemplate_structure(fresh, out, seed=1)

    before, after = Document(str(fresh)), Document(str(out))
    assert [p.text for p in after.paragraphs] == [p.text for p in before.paragraphs]
    assert len(after.tables) == len(before.tables) == 1
    assert after.tables[0].cell(1, 1).text == "b"


def test_a_seeded_second_pass_is_a_byte_identical_no_op(tmp_path):
    fresh = build_meta_docx(tmp_path)
    first, second = tmp_path / "first.docx", tmp_path / "second.docx"

    docx_utils.detemplate_structure(fresh, first, seed=1234)
    res = docx_utils.detemplate_structure(first, second, seed=1234)

    assert res["removed"] == [] and res["changed"] == []
    assert meta_sha256(first) == meta_sha256(second)


def test_detemplate_keeps_a_bibliography_store(tmp_path):
    """A customXml store holding <b:Source> entries is data, not a leftover."""
    crafted = _crafted_package(tmp_path, {
        "[Content_Types].xml": _ct_override("/customXml/itemProps1.xml"),
        "word/document.xml": _doc_body("<w:p/>"),
        "word/_rels/document.xml.rels": _rels(_CUSTOM_XML_REL),
        "customXml/item1.xml": (
            b'<b:Sources xmlns:b="http://schemas.openxmlformats.org/'
            b'officeDocument/2006/bibliography"><b:Source/></b:Sources>'),
        "customXml/itemProps1.xml": b"<x/>",
    })
    out = tmp_path / "out.docx"

    res = docx_utils.detemplate_structure(crafted, out, seed=1)

    assert "custom-xml-kept:data" in res["changed"]
    assert "customXml/item1.xml" in meta_names(out)


def test_detemplate_refuses_to_orphan_a_referenced_part(tmp_path):
    crafted = _crafted_package(tmp_path, {
        "[Content_Types].xml": _ct_override("/word/stylesWithEffects.xml"),
        "word/document.xml": _doc_body('<w:p r:id="rId4"/>'),
        "word/_rels/document.xml.rels": _rels(_STYLES_REL),
        "word/stylesWithEffects.xml": b"<x/>",
    })
    out = tmp_path / "out.docx"

    with pytest.raises(ValueError) as exc:
        docx_utils.detemplate_structure(crafted, out)

    assert "rId4" in str(exc.value)
    assert not out.exists()


def test_detemplate_reports_a_non_package_instead_of_a_traceback(tmp_path):
    bogus = tmp_path / "notes.docx"
    bogus.write_text("not a zip", encoding="utf-8")

    with pytest.raises(ValueError, match="not a readable"):
        docx_utils.detemplate_structure(bogus)


# =============================================================================
# 7. finalize_output(detemplate=True) - only docx_create asks for it
# =============================================================================

def test_finalize_output_detemplates_when_asked(tmp_path):
    fresh = build_meta_docx(tmp_path)
    assert docx_utils.structure_fingerprints(fresh)["markers"] == STRUCTURE_ALL

    res = docx_utils.finalize_output(fresh, detemplate=True)

    assert res["scrubbed"] is True
    assert res["detemplate"]["removed"]
    assert "rsids_mapped" in res["detemplate"]
    assert metadata_fingerprints(fresh)["markers"] == []
    assert docx_utils.structure_fingerprints(fresh)["markers"] == []


def test_finalize_output_does_not_detemplate_by_default(tmp_path):
    """The editing CLIs must not restructure a file their user is editing."""
    fresh = build_meta_docx(tmp_path)

    res = docx_utils.finalize_output(fresh)

    assert "detemplate" not in res
    assert metadata_fingerprints(fresh)["markers"] == []
    assert docx_utils.structure_fingerprints(fresh)["markers"] == STRUCTURE_ALL


@pytest.mark.parametrize("value", ["off", "OFF", "0", "no", "false"])
def test_docx_detemplate_off_downgrades_the_request(tmp_path, monkeypatch, value):
    """DOCX_DETEMPLATE=off 关掉的只是结构清洗；元数据照擦。"""
    fresh = build_meta_docx(tmp_path)
    monkeypatch.setenv("DOCX_DETEMPLATE", value)

    res = docx_utils.finalize_output(fresh, detemplate=True)

    assert "detemplate" not in res
    assert res["scrubbed"] is True
    assert metadata_fingerprints(fresh)["markers"] == []
    assert docx_utils.structure_fingerprints(fresh)["markers"] == STRUCTURE_ALL


def test_docx_detemplate_never_turns_it_on_by_itself(tmp_path, monkeypatch):
    fresh = build_meta_docx(tmp_path)
    monkeypatch.setenv("DOCX_DETEMPLATE", "on")

    assert "detemplate" not in docx_utils.finalize_output(fresh)
    assert docx_utils.structure_fingerprints(fresh)["markers"] == STRUCTURE_ALL


def test_a_refused_detemplate_does_not_block_the_metadata_scrub(tmp_path,
                                                                monkeypatch):
    """两个清洗各自失败：结构拒收时元数据仍然擦干净，且返回值都看得见。"""
    fresh = build_meta_docx(tmp_path)

    def boom(*args, **kwargs):
        raise ValueError("structure on fire")

    monkeypatch.setattr(docx_utils, "detemplate_structure", boom)

    res = docx_utils.finalize_output(fresh, detemplate=True)

    assert res["scrubbed"] is True
    assert res["detemplate"] == {"error": "structure on fire"}
    assert metadata_fingerprints(fresh)["markers"] == []
    assert fresh.is_file()


def test_scrub_off_still_detemplates_when_asked(tmp_path, monkeypatch):
    fresh = build_meta_docx(tmp_path)
    before = meta_sha256(fresh)
    monkeypatch.setenv("DOCX_META_SCRUB", "off")

    res = docx_utils.finalize_output(fresh, detemplate=True)

    assert res["scrubbed"] is False and res["skipped"] == "env"
    assert res["detemplate"]["removed"]
    assert meta_sha256(fresh) != before          # the structural pass wrote
    assert docx_utils.structure_fingerprints(fresh)["markers"] == []
    assert metadata_fingerprints(fresh)["markers"] == ALL_MARKERS
