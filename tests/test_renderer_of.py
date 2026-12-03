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

import sys
import zipfile
from pathlib import Path

import pytest

from _helpers import read_json, rewrite_part, run_cli

SKILL = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))
sys.path.insert(0, str(Path(__file__).resolve().parent))

from docx_utils import renderer_of  # noqa: E402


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
    assert set(codes(report)) == {"dangling-rel", "python-docx-open-failed"}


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

