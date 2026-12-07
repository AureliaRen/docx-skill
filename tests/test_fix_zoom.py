# -*- coding: utf-8 -*-
"""``fix_zoom.fix_docx`` 的返回码，以及 ``docx_create`` 是否把它透传出去。

背景（2026-11-11 实测）：``docx_create`` 在 ``doc.save()`` 之后调 ``fix_docx()``
补 schema 强制的 ``w:percent``，但**丢弃返回值**。``fix_docx`` 对「不是可读 zip」
返回 ``2``，于是那条失败路径会以 ``{"ok": true}`` + exit 0 收场 —— 与「回显一个
从未生效的 ``--index``」属同一类缺陷：告诉调用方成功，而它要的东西没落地。

两条断言方向，缺一不可：

* **负向**：``fix_docx`` 对坏包必须返 ``2`` 且不写盘（不然透传的是 0）；
* **正向**：``docx_create`` 正常出包仍然是 ``0``（透传不能把成功也变成失败）。

这些用例**不碰** ``latex2mathml`` / ``MML2OMML.XSL`` / Office，所以没有
``needs_omml`` 标记 —— 在无 Office 的 CI runner 上是 pass，不是 skip。
"""
from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path

import pytest

from _helpers import read_json, run_cli

SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
sys.path.insert(0, str(SCRIPTS))
from docx_utils import metadata_fingerprints, structure_fingerprints  # noqa: E402

from fix_zoom import fix_docx, fix_settings_xml  # noqa: E402


# --------------------------------------------------------------------------
# fix_docx —— 它自己能报的唯一失败：输入不是可读的 zip
# --------------------------------------------------------------------------
def test_fix_docx_returns_2_for_a_non_zip(tmp_path):
    target = tmp_path / "not-a-package.docx"
    target.write_bytes(b"this is not a zip at all")
    assert fix_docx(target) == 2


def test_fix_docx_returns_2_and_leaves_the_file_untouched(tmp_path):
    """拒绝必须是完整的：坏包原样留着，不能被截断成半成品。"""
    target = tmp_path / "broken.docx"
    payload = b"\x00\x01definitely not a zip"
    target.write_bytes(payload)
    before = target.read_bytes()

    assert fix_docx(target) == 2
    assert target.read_bytes() == before, "refused input must not be rewritten"


def test_fix_docx_returns_2_for_a_missing_path(tmp_path):
    assert fix_docx(tmp_path / "nope.docx") == 2


def test_fix_docx_returns_0_when_settings_has_no_zoom(tmp_path):
    """没有 ``word/settings.xml`` 时无事可做，仍是成功 —— 透传不能把它当失败。"""
    pkg = tmp_path / "no-settings.docx"
    with zipfile.ZipFile(pkg, "w") as z:
        z.writestr("word/document.xml", "<w:document/>")

    assert fix_docx(pkg) == 0


def test_fix_docx_patches_zoom_and_returns_0(tmp_path):
    pkg = tmp_path / "needs-percent.docx"
    settings = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:zoom w:val="bestFit"/>'
        "</w:settings>"
    )
    with zipfile.ZipFile(pkg, "w") as z:
        z.writestr("word/settings.xml", settings)

    assert fix_docx(pkg) == 0
    with zipfile.ZipFile(pkg) as z:
        patched = z.read("word/settings.xml").decode("utf-8")
    assert 'w:percent="100"' in patched


# --------------------------------------------------------------------------
# 纯函数层：已经合法的 zoom 不被二次改写（幂等）
# --------------------------------------------------------------------------
def test_fix_settings_xml_is_idempotent_on_a_valid_zoom():
    xml = '<w:settings><w:zoom w:val="bestFit" w:percent="100"/></w:settings>'
    assert fix_settings_xml(xml, 100)[1] == 0


def test_fix_settings_xml_repairs_a_bare_self_closing_zoom():
    """裸 ``<w:zoom/>`` 同样违反 schema（缺 ``w:percent``），必须被补上。"""
    xml = "<w:settings><w:zoom/></w:settings>"
    patched, touched = fix_settings_xml(xml, 100)
    assert touched == 1
    assert 'w:percent="100"' in patched


# --------------------------------------------------------------------------
# docx_create 端到端：成功路径必须仍是 0 + ok:true（透传不退化成误报）
# --------------------------------------------------------------------------
SPEC = {
    "blocks": [{"type": "paragraph", "runs": [{"text": "hello"}]}],
}


def _run_create(tmp_path, spec_path, out_path):
    return run_cli("docx_create.py", str(spec_path), str(out_path), text=True)


def test_docx_create_still_exits_0_and_reports_ok(tmp_path):
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps(SPEC), encoding="utf-8")
    out = tmp_path / "out.docx"

    proc = _run_create(tmp_path, spec, out)

    assert proc.returncode == 0, proc.stderr
    payload = read_json(proc)
    assert payload["ok"] is True
    assert out.is_file()


def test_docx_create_output_carries_a_valid_zoom(tmp_path):
    """fix_docx 的成果必须真的落在产物里，而不只是 rc=0。"""
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps(SPEC), encoding="utf-8")
    out = tmp_path / "out.docx"

    assert _run_create(tmp_path, spec, out).returncode == 0

    with zipfile.ZipFile(out) as z:
        settings = z.read("word/settings.xml").decode("utf-8")
    assert "w:percent" in settings


# --------------------------------------------------------------------------
# 透传本身：fix_docx 报非零时 docx_create 必须一起报
#
# 这一条是变异测试逼出来的。端到端只能覆盖「出包成功」那条路（rc 必然 0），
# 而 fix_docx 的失败分支在真实出包里几乎不可达 —— 于是「把守卫删掉」这种
# 回归，在没有本条时**测试全绿**（实测 M1：9 passed）。所以失败路径必须靠
# monkeypatch 造，否则这条修复等于没被任何用例锁住。
# --------------------------------------------------------------------------
def test_docx_create_propagates_a_nonzero_fix_zoom_result(tmp_path, monkeypatch):
    import docx_create

    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps(SPEC), encoding="utf-8")
    out = tmp_path / "out.docx"

    def fake_fix_docx(path, dst=None, percent=100):
        return 2

    monkeypatch.setattr(docx_create, "fix_docx", fake_fix_docx)
    monkeypatch.setattr(sys, "argv",
                        ["docx_create.py", str(spec), str(out)])

    assert docx_create.main() == 2


def test_docx_create_keeps_exit_0_when_fix_zoom_succeeds(tmp_path, monkeypatch):
    """反向：fix_docx 返 0 时不能被这条守卫误伤。"""
    import docx_create

    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps(SPEC), encoding="utf-8")
    out = tmp_path / "out.docx"

    monkeypatch.setattr(docx_create, "fix_docx",
                        lambda path, dst=None, percent=100: 0)
    monkeypatch.setattr(sys, "argv",
                        ["docx_create.py", str(spec), str(out)])

    assert docx_create.main() == 0


# --------------------------------------------------------------------------
# P37-D：docx_create 的产物自带干净元数据（不靠调用方补一步）
# --------------------------------------------------------------------------
def test_docx_create_output_carries_no_metadata_fingerprints(tmp_path):
    """真 CLI 端到端：doc.save → fix_zoom → finalize，跑完 markers 必须为空。

    `fix_zoom` 重打 zip 会保留 part 字节，所以顺序写反（先 finalize 后 fix_zoom）
    也不会立刻红 —— 它只是白洗一次。这里钉的是**结果**，顺序由代码位置保证。
    """
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps(SPEC), encoding="utf-8")
    out = tmp_path / "out.docx"

    assert _run_create(tmp_path, spec, out).returncode == 0

    assert metadata_fingerprints(out)["markers"] == []


def test_docx_create_keeps_the_fingerprints_when_the_scrub_is_off(tmp_path):
    """DOCX_META_SCRUB=off 走一遍，指纹应当原样留着 —— 开关真的有效。

    这条是正向用例的对照组：只断言「擦了之后为空」时，一个永远什么都不做的
    finalize 也能通过。
    """
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps(SPEC), encoding="utf-8")
    out = tmp_path / "out_off.docx"

    proc = run_cli("docx_create.py", str(spec), str(out), text=True,
                   extra_env={"DOCX_META_SCRUB": "off"})
    assert proc.returncode == 0, proc.stderr

    markers = metadata_fingerprints(out)["markers"]
    assert "creator-python-docx" in markers
    assert "app-mac-word" in markers


# --------------------------------------------------------------------------
# P37-E：docx_create 是唯一做结构去模板化的写入者
# --------------------------------------------------------------------------
# 结构指纹（stylesWithEffects / customXml / 模板 rsid / <w:zoom w:val="bestFit"/>）
# 只有「这份文档是我刚造出来的」才敢删：编辑类 CLI 动的是别人正在用的文件，删 part
# 是另一个量级的决定。所以 detemplate 只挂在 docx_create 上，这里钉两个方向。
def test_docx_create_output_carries_no_structure_fingerprints(tmp_path):
    """真 CLI 端到端：save → fix_zoom → finalize(detemplate=True)。"""
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps(SPEC), encoding="utf-8")
    out = tmp_path / "out.docx"

    assert _run_create(tmp_path, spec, out).returncode == 0

    rep = structure_fingerprints(out)
    assert rep["markers"] == []
    assert rep["styles_with_effects"] is False
    assert rep["custom_xml_parts"] == []
    # fix_zoom 只补 w:percent、保留 w:val；detemplate 不再归一混合态，因为那是
    # Word 在「按页最佳」视图下亲笔写的写法（docs/reports/P40-A-ZOOM-PROBE.md）。
    # 所以这里要断的是「混合态原样留下」，不是「只剩 percent」。
    with zipfile.ZipFile(str(out)) as zf:
        settings = zf.read("word/settings.xml").decode("utf-8")
    assert '<w:zoom w:val="bestFit" w:percent="100"/>' in settings


def test_docx_create_keeps_the_structure_when_detemplate_is_off(tmp_path):
    """DOCX_DETEMPLATE=off 的对照组：指纹原样留着，而元数据仍然擦干净。"""
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps(SPEC), encoding="utf-8")
    out = tmp_path / "out_keep.docx"

    proc = run_cli("docx_create.py", str(spec), str(out), text=True,
                   extra_env={"DOCX_DETEMPLATE": "off"})
    assert proc.returncode == 0, proc.stderr

    # 只剩 3 个，不是漏测：docx_create 链路跑过 fix_docx，settings.xml 里是
    # `<w:zoom w:val="bestFit" w:percent="100"/>`。新口径下「缺 w:percent」才算
    # zoom 指纹，而这个混合态是 Word 在「按页最佳」视图下亲笔写的合法形式
    # （docs/reports/P40-A-ZOOM-PROBE.md），所以 zoom-bestfit 这一项不该再报。
    assert structure_fingerprints(out)["markers"] == [
        "styles-with-effects", "custom-xml", "template-rsid"]
    assert metadata_fingerprints(out)["markers"] == []
