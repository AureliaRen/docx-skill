# -*- coding: utf-8 -*-
"""Regressions for docx_create's deferred intermediate cleanup.

After doc.save(), docx_create used to rewrite the whole package four more
times.  fix_docx patched word/settings.xml (write 1) and then ran its own finalize_output
scrub (write 2); docx_create's closing finalize_output(detemplate=True) then
ran detemplate (write 3) and its metadata scrub (write 4).

fix_docx now has an internal, scoped cleanup switch (defer_finalize() and the
keyword-only auto_finalize argument).  The standalone CLI and a plain
fix_docx() call keep the historical automatic finalize_output(); docx_create
wraps only its own call in defer_finalize() and lets the one closing
finalize_output(..., detemplate=True) clean the package.  These tests pin:

* the deterministic write count: save + 3 post-save ZIP writes, not 4;
* the final output's metadata / structural cleanup and ZIP invariants;
* zoom repair, existing-percent preservation and malformed-settings exit 1;
* DOCX_META_SCRUB / DOCX_DETEMPLATE / DOCX_META_NOW through docx_create;
* legacy equivalence: the new output matches the old scrub-then-detemplate
  chain started from the very same doc.save() package (part names, order,
  ZipInfo date/compression, XML with rsid values canonicalised).
"""
from __future__ import annotations

import contextlib
import io
import json
import re
import shutil
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree

import docx
import docx.opc.phys_pkg as phys_pkg
from docx import Document

from _helpers import rewrite_part, run_cli

SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_create  # noqa: E402
import docx_utils  # noqa: E402
import fix_zoom  # noqa: E402
from fix_zoom import defer_finalize, fix_docx  # noqa: E402

W_URI = docx_utils.W
W = docx_utils.W_BRACED
ZOOM_TAG = W + "zoom"
PERCENT_ATTR = W + "percent"
VAL_ATTR = W + "val"
PINNED_NOW = "2020-05-06T07:08:09Z"

RICH_SPEC = {
    "header": "Cleanup header",
    "footer": "Cleanup footer",
    "styles": [{"name": "CleanupBody", "base": "Normal", "font": "Arial",
                "size_pt": 12}],
    "blocks": [
        {"type": "heading", "text": "Cleanup heading", "level": 1},
        {"type": "paragraph", "text": "Cleanup body paragraph", "style": "CleanupBody"},
        {"type": "table", "header": ["A", "B"], "rows": [["1", "2"]]},
    ],
}


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
def _write_spec(tmp_path: Path, rich: bool = False) -> Path:
    spec = RICH_SPEC if rich else {
        "blocks": [{"type": "paragraph",
                    "runs": [{"text": "synthetic cleanup fixture"}]}],
    }
    path = tmp_path / "spec.json"
    path.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
    return path


def _parse_xml(text: str):
    return etree.fromstring(
        text.encode("utf-8"),
        etree.XMLParser(resolve_entities=False, no_network=True),
    )


def _zip_text(path: Path, name: str) -> str:
    with zipfile.ZipFile(str(path)) as zf:
        return zf.read(name).decode("utf-8")


def _only_zoom(path: Path):
    zooms = list(_parse_xml(_zip_text(path, "word/settings.xml")).iter(ZOOM_TAG))
    assert len(zooms) == 1
    return zooms[0]


def _make_base(tmp_path: Path, name: str = "base.docx") -> Path:
    """A plain python-docx save: carries the template fingerprints."""
    base = tmp_path / name
    doc = Document()
    doc.add_paragraph("synthetic fix_zoom fixture")
    doc.save(str(base))
    return base


def _with_settings_xml(base: Path, dst: Path, settings_xml: str) -> Path:
    rewrite_part(base, dst, "word/settings.xml",
                 lambda _old: settings_xml.encode("utf-8"))
    return dst


def _with_body(base: Path, dst: Path, body: str) -> Path:
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           f'<w:settings xmlns:w="{W_URI}">{body}</w:settings>')
    return _with_settings_xml(base, dst, xml)


def _spy_class(base_cls, events):
    """Subclass ZipFile and record every write-mode open."""

    class ZipSpy(base_cls):
        def __init__(self, file, *a, **kw):
            self._ev = None
            super().__init__(file, *a, **kw)
            mode = kw.get("mode", a[0] if a else "r")
            if any(ch in mode for ch in "wax"):
                self._ev = {"path": Path(str(file)), "mode": mode,
                            "entries": 0, "raw_bytes": 0}
                events.append(self._ev)

        def writestr(self, zi, data, *a, **kw):
            if self._ev is not None:
                self._ev["entries"] += 1
                if isinstance(data, (bytes, bytearray)):
                    self._ev["raw_bytes"] += len(data)
                else:
                    self._ev["raw_bytes"] += len(str(data).encode("utf-8"))
            return super().writestr(zi, data, *a, **kw)

        def write(self, filename, arcname=None, *a, **kw):
            if self._ev is not None:
                self._ev["entries"] += 1
                self._ev["raw_bytes"] += Path(filename).stat().st_size
            return super().write(filename, arcname, *a, **kw)

    return ZipSpy


@contextlib.contextmanager
def _zip_write_spy():
    """Record package writes reaching zipfile.ZipFile and python-docx's save.

    python-docx did `from zipfile import ZipFile` in docx.opc.phys_pkg, so
    its save never sees a patch of zipfile.ZipFile; patching
    phys_pkg.ZipFile separately is what lets us tell doc.save() (one write)
    apart from the post-save rewrites (the number under test).
    """
    real = zipfile.ZipFile
    extra, saves = [], []
    old_save = phys_pkg.ZipFile
    zipfile.ZipFile = _spy_class(real, extra)
    phys_pkg.ZipFile = _spy_class(real, saves)
    try:
        yield extra, saves
    finally:
        zipfile.ZipFile = real
        phys_pkg.ZipFile = old_save


def _invoke_create(spec: Path, out: Path):
    old_argv = sys.argv
    stdout, stderr = io.StringIO(), io.StringIO()
    sys.argv = ["docx_create.py", str(spec), str(out)]
    try:
        with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
            rc = docx_create.main()
    finally:
        sys.argv = old_argv
    payload = None
    text = stdout.getvalue()
    if text.strip().startswith("{"):
        payload = json.loads(text)
    return rc, payload, text, stderr.getvalue()


_RSID_ATTR_RE = re.compile(
    r"""(\bw:rsid[A-Za-z]*\s*=\s*["'])([0-9A-Fa-f]{8})(["'])""")
_RSID_ELEM_RE = re.compile(
    r"""(<w:rsid(?:Root)?\b[^>]*?\bw:val\s*=\s*["'])([0-9A-Fa-f]{8})(["'])""")


def _canonical_rsids(text: str) -> str:
    """Map remapped template rsids to stable tokens by first appearance.

    detemplate_structure draws a fresh pseudo-random pool on every unseeded
    run, so two equivalent outputs disagree on the hex values while keeping
    the same equality pattern.  Canonicalising restores a byte-comparable
    form without hiding any other difference.
    """
    mapping = {}

    def repl(match):
        value = match.group(2).upper()
        if value not in mapping:
            mapping[value] = "RSID%04d" % len(mapping)
        return match.group(1) + mapping[value] + match.group(3)

    text = _RSID_ATTR_RE.sub(repl, text)
    return _RSID_ELEM_RE.sub(repl, text)


def _semantic_snapshot(path: Path):
    with zipfile.ZipFile(str(path)) as zf:
        entries = [(info.filename, info.date_time, info.compress_type)
                   for info in zf.infolist()]
        parts = {}
        for name in zf.namelist():
            data = zf.read(name)
            if name.endswith((".xml", ".rels")):
                parts[name] = _canonical_rsids(data.decode("utf-8"))
            else:
                parts[name] = data
    return entries, parts


# --------------------------------------------------------------------------
# 1. the write count itself
# --------------------------------------------------------------------------
def test_create_after_save_rewrites_package_two_times_not_three(tmp_path, monkeypatch):
    monkeypatch.setenv("DOCX_META_NOW", PINNED_NOW)
    spec = _write_spec(tmp_path)
    out = tmp_path / "out.docx"

    with _zip_write_spy() as (extra, saves):
        rc, payload, _, stderr = _invoke_create(spec, out)

    assert rc == 0, stderr
    assert payload is not None and payload["ok"] is True
    # doc.save itself: one write, through python-docx's bound ZipFile alias.
    assert len(saves) == 1
    assert saves[0]["path"] == out and saves[0]["entries"] > 0
    assert saves[0]["raw_bytes"] > 0
    # After save: fix_zoom rewrite + the closing finalize_output.  The
    # intermediate scrub inside fix_docx was removed earlier (4 -> 3 writes),
    # and the closing finalize runs detemplate + scrub as one in-memory
    # pipeline with a single write, so it contributes one write, not two:
    # 2 post-save writes in total.
    assert len(extra) == 2
    entries = [event["entries"] for event in extra]
    assert all(n > 0 for n in entries)
    assert entries == sorted(entries, reverse=True)
    assert all(event["raw_bytes"] > 0 for event in extra)
    assert all(event["path"].parent == tmp_path for event in extra)
    assert all(event["path"].name != out.name for event in extra)
    # The final write emits every surviving member exactly once, and its raw
    # byte count is exactly the uncompressed size of the delivered package.
    with zipfile.ZipFile(str(out)) as zfinal:
        infos = zfinal.infolist()
    assert entries[1] == len(infos)
    assert extra[1]["raw_bytes"] == sum(info.file_size for info in infos)
    assert "patched 1" in stderr
    assert "<w:zoom" in _zip_text(out, "word/settings.xml")
    assert _only_zoom(out).get(PERCENT_ATTR) == "100"
    assert docx_utils.metadata_fingerprints(out)["markers"] == []
    assert docx_utils.structure_fingerprints(out)["markers"] == []


# --------------------------------------------------------------------------
# 2. final metadata / template cleanup after the single closing pass
# --------------------------------------------------------------------------
def test_create_final_cleanup_is_semantically_complete(tmp_path):
    spec = _write_spec(tmp_path, rich=True)
    out = tmp_path / "out.docx"
    proc = run_cli("docx_create.py", str(spec), str(out), text=True,
                   extra_env={"DOCX_META_NOW": PINNED_NOW})
    assert proc.returncode == 0, proc.stderr
    payload = json.loads(proc.stdout)
    assert payload["ok"] is True
    assert "patched 1" in proc.stderr

    meta = docx_utils.metadata_fingerprints(out)
    assert meta["markers"] == []
    assert meta["creator"] == "" and meta["last_modified_by"] == ""
    assert meta["description"] == "" and meta["title"] is None
    assert meta["application"] == "Microsoft Office Word"
    assert meta["app_version"] == "16.0000"
    assert meta["created"] == PINNED_NOW
    assert meta["modified"] == PINNED_NOW
    assert meta["thumbnail"] is False

    struct = docx_utils.structure_fingerprints(out)
    assert struct["markers"] == []
    assert struct["styles_with_effects"] is False
    assert struct["custom_xml_parts"] == []
    assert struct["template_rsids"] == []
    assert struct["zoom_best_fit"] is False

    with zipfile.ZipFile(str(out)) as zf:
        assert zf.testzip() is None
        names = zf.namelist()
        parts = {name: zf.read(name) for name in names}
    assert "word/stylesWithEffects.xml" not in names
    assert not any(name.startswith("customXml/") for name in names)
    assert "docProps/thumbnail.jpeg" not in names
    for name, data in parts.items():
        if name.endswith((".xml", ".rels")):
            _parse_xml(data.decode("utf-8"))          # every part well-formed

    settings_text = parts["word/settings.xml"].decode("utf-8")
    zooms = list(_parse_xml(settings_text).iter(ZOOM_TAG))
    assert len(zooms) == 1
    assert zooms[0].get(PERCENT_ATTR) == "100"
    assert zooms[0].get(VAL_ATTR) == "bestFit"
    assert settings_text.count("w:percent") == 1

    content_types = parts["[Content_Types].xml"].decode("utf-8")
    assert "/word/stylesWithEffects.xml" not in content_types
    assert "customXml" not in content_types
    assert 'PartName="/word/document.xml"' in content_types

    root_rels = list(_parse_xml(parts["_rels/.rels"].decode("utf-8")))
    assert all(not (rel.get("Type") or "").rstrip("/").endswith("/thumbnail")
               for rel in root_rels)
    assert {"word/document.xml", "docProps/core.xml", "docProps/app.xml"} <= {
        rel.get("Target") for rel in root_rels}

    doc_rels = list(_parse_xml(
        parts["word/_rels/document.xml.rels"].decode("utf-8")))
    for rel in doc_rels:
        haystack = (rel.get("Type") or "") + " " + (rel.get("Target") or "")
        assert "stylesWithEffects" not in haystack
        assert "customXml" not in haystack

    app_text = parts["docProps/app.xml"].decode("utf-8")
    assert "Microsoft Macintosh Word" not in app_text
    assert "<Application>Microsoft Office Word</Application>" in app_text
    assert "<AppVersion>16.0000</AppVersion>" in app_text
    assert "<Words>" not in app_text and "<Characters>" not in app_text

    reopened = docx.Document(str(out))
    assert [p.text for p in reopened.paragraphs[:2]] == [
        "Cleanup heading", "Cleanup body paragraph"]
    assert reopened.tables[0].cell(0, 0).text == "A"
    assert reopened.tables[0].cell(1, 1).text == "2"


# --------------------------------------------------------------------------
# 3. fix_docx switch: default still cleans; defer / explicit off do not
# --------------------------------------------------------------------------
def test_fix_docx_default_still_auto_finalizes_standalone(tmp_path, capsys):
    base = _make_base(tmp_path)
    assert "creator-python-docx" in docx_utils.metadata_fingerprints(base)["markers"]
    src = _with_body(base, tmp_path / "missing.docx",
                     '<w:zoom w:val="bestFit"/>')
    assert "creator-python-docx" in docx_utils.metadata_fingerprints(src)["markers"]

    assert fix_docx(src) == 0
    out = capsys.readouterr()
    assert "patched 1" in out.out and 'w:percent="100"' in out.out

    zoom = _only_zoom(src)
    assert zoom.get(PERCENT_ATTR) == "100"
    assert zoom.get(VAL_ATTR) == "bestFit"
    assert _zip_text(src, "word/settings.xml").count("w:percent") == 1
    assert docx_utils.metadata_fingerprints(src)["markers"] == []
    assert docx_utils.structure_fingerprints(src)["zoom_best_fit"] is False
    assert docx.Document(str(src)).paragraphs[0].text == "synthetic fix_zoom fixture"


def test_fix_docx_defer_and_explicit_switch_are_scoped(tmp_path):
    base = _make_base(tmp_path)

    # Scoped defer: zoom is repaired, the automatic scrub is skipped...
    src1 = _with_body(base, tmp_path / "defer.docx", '<w:zoom w:val="bestFit"/>')
    with defer_finalize():
        assert fix_docx(src1) == 0
    assert _only_zoom(src1).get(PERCENT_ATTR) == "100"
    assert "creator-python-docx" in docx_utils.metadata_fingerprints(src1)["markers"]
    # ...and the caller's own finalize_output performs that cleanup.
    assert docx_utils.finalize_output(src1)["scrubbed"] is True
    assert docx_utils.metadata_fingerprints(src1)["markers"] == []
    assert _only_zoom(src1).get(PERCENT_ATTR) == "100"

    # Explicit keyword-only switch, no context manager involved.
    src2 = _with_body(base, tmp_path / "explicit.docx", '<w:zoom w:val="bestFit"/>')
    assert fix_docx(src2, auto_finalize=False) == 0
    assert _only_zoom(src2).get(PERCENT_ATTR) == "100"
    assert "creator-python-docx" in docx_utils.metadata_fingerprints(src2)["markers"]

    # Explicit True wins over an enclosing defer scope.
    src3 = _with_body(base, tmp_path / "override.docx", '<w:zoom w:val="bestFit"/>')
    with defer_finalize():
        assert fix_docx(src3, auto_finalize=True) == 0
    assert _only_zoom(src3).get(PERCENT_ATTR) == "100"
    assert docx_utils.metadata_fingerprints(src3)["markers"] == []

    # Leaving the scope (normally or by exception) restores the default.
    with pytest.raises(RuntimeError):
        with defer_finalize():
            raise RuntimeError("boom")
    for name in ("after.docx", "after-exc.docx"):
        src = _with_body(base, tmp_path / name, '<w:zoom w:val="bestFit"/>')
        assert fix_docx(src) == 0
        assert _only_zoom(src).get(PERCENT_ATTR) == "100"
        assert docx_utils.metadata_fingerprints(src)["markers"] == []


# --------------------------------------------------------------------------
# 4. existing percent: untouched; output copy still cleans by default
# --------------------------------------------------------------------------
def test_fix_docx_keeps_existing_percent_and_copy_still_cleans_by_default(
        tmp_path, capsys):
    base = _make_base(tmp_path)
    body = '<w:zoom w:val="bestFit" w:percent="120"/>'

    # In place, already valid: no rewrite at all (bytes identical).
    src = _with_body(base, tmp_path / "inplace.docx", body)
    original_settings = _zip_text(src, "word/settings.xml")
    before = src.read_bytes()
    assert fix_docx(src) == 0
    assert src.read_bytes() == before
    assert "zoom element already valid" in capsys.readouterr().out

    # Output copy, default cleanup: settings preserved byte-for-byte while
    # the touched == 0 branch still calls finalize_output as it always did.
    src2 = _with_body(base, tmp_path / "copy-src.docx", body)
    dst2 = tmp_path / "copy-out.docx"
    assert "creator-python-docx" in docx_utils.metadata_fingerprints(src2)["markers"]
    assert fix_docx(src2, dst2) == 0
    assert _zip_text(dst2, "word/settings.xml") == original_settings
    assert _zip_text(dst2, "word/settings.xml").count("w:percent") == 1
    zoom = _only_zoom(dst2)
    assert zoom.get(PERCENT_ATTR) == "120" and zoom.get(VAL_ATTR) == "bestFit"
    assert docx_utils.metadata_fingerprints(dst2)["markers"] == []
    assert "creator-python-docx" in docx_utils.metadata_fingerprints(src2)["markers"]
    assert "creator-python-docx" not in docx_utils.metadata_fingerprints(dst2)["markers"]

    # Output copy inside a defer scope: same untouched copy, no scrub yet.
    src3 = _with_body(base, tmp_path / "defer-src.docx", body)
    dst3 = tmp_path / "defer-out.docx"
    with defer_finalize():
        assert fix_docx(src3, dst3) == 0
    assert dst3.read_bytes() == src3.read_bytes()
    assert _zip_text(dst3, "word/settings.xml") == original_settings
    assert "creator-python-docx" in docx_utils.metadata_fingerprints(dst3)["markers"]


# --------------------------------------------------------------------------
# 5. malformed settings / unreadable input: return codes and zero writes
# --------------------------------------------------------------------------
@pytest.mark.parametrize("mode", ["plain", "deferred", "explicit_false"])
def test_fix_docx_malformed_settings_keeps_exit_1_and_writes_nothing(
        tmp_path, capsys, mode):
    base = _make_base(tmp_path)
    bad = (f'<w:settings xmlns:w="{W_URI}">'
           '<w:zoom w:val="bestFit"></w:settings>')
    src = _with_settings_xml(base, tmp_path / "broken.docx", bad)
    before = src.read_bytes()

    if mode == "plain":
        rc = fix_docx(src)
    elif mode == "deferred":
        with defer_finalize():
            rc = fix_docx(src)
    else:
        rc = fix_docx(src, auto_finalize=False)

    assert rc == 1
    assert src.read_bytes() == before
    captured = capsys.readouterr()
    assert "not well-formed XML" in captured.err
    assert "patched" not in captured.out
    assert "already valid" not in captured.out


def test_defer_finalize_keeps_unreadable_input_exit_2_and_zero_writes(tmp_path):
    target = tmp_path / "not-a-zip.docx"
    target.write_bytes(b"not a zip package")
    before = target.read_bytes()
    with defer_finalize():
        assert fix_docx(target) == 2
    assert target.read_bytes() == before


# --------------------------------------------------------------------------
# 6. environment switches keep their meaning on the shorter create path
# --------------------------------------------------------------------------
@pytest.mark.parametrize(
    "extra_env, meta_clean, structure_markers",
    [
        pytest.param({}, True, [], id="defaults"),
        pytest.param({"DOCX_META_SCRUB": "off"}, False, [], id="scrub-off"),
        pytest.param({"DOCX_DETEMPLATE": "off"}, True,
                     ["styles-with-effects", "custom-xml", "template-rsid"],
                     id="detemplate-off"),
        pytest.param({"DOCX_META_SCRUB": "off", "DOCX_DETEMPLATE": "off"}, False,
                     ["styles-with-effects", "custom-xml", "template-rsid"],
                     id="both-off"),
    ],
)
def test_create_env_switches_keep_their_meaning(
        tmp_path, extra_env, meta_clean, structure_markers):
    spec = _write_spec(tmp_path)
    out = tmp_path / "out.docx"
    env = dict(extra_env, DOCX_META_NOW=PINNED_NOW)
    proc = run_cli("docx_create.py", str(spec), str(out), text=True,
                   extra_env=env)
    assert proc.returncode == 0, proc.stderr
    payload = json.loads(proc.stdout)
    assert payload["ok"] is True
    assert "patched 1" in proc.stderr

    # fix_docx still runs in every combination: zoom is always repaired.
    zoom = _only_zoom(out)
    assert zoom.get(PERCENT_ATTR) == "100"
    assert zoom.get(VAL_ATTR) == "bestFit"
    assert _zip_text(out, "word/settings.xml").count("w:percent") == 1

    meta = docx_utils.metadata_fingerprints(out)
    struct = docx_utils.structure_fingerprints(out)
    if meta_clean:
        assert meta["markers"] == []
        assert meta["creator"] == "" and meta["last_modified_by"] == ""
        assert meta["created"] == PINNED_NOW and meta["modified"] == PINNED_NOW
        assert meta["application"] == "Microsoft Office Word"
        assert meta["thumbnail"] is False
    else:
        assert meta["markers"] != []
        assert "creator-python-docx" in meta["markers"]
        assert "app-mac-word" in meta["markers"]
        assert "thumbnail" in meta["markers"]
        assert meta["creator"] == "python-docx"
        assert meta["thumbnail"] is True
        assert meta["created"] != PINNED_NOW
    assert struct["markers"] == structure_markers
    assert struct["zoom_best_fit"] is False
    # The package still reopens in python-docx either way.
    assert docx.Document(str(out)).paragraphs[0].text == "synthetic cleanup fixture"


# --------------------------------------------------------------------------
# 7. equivalence with the legacy chain on the identical saved package
# --------------------------------------------------------------------------
def test_create_output_matches_legacy_scrub_then_detemplate_chain(
        tmp_path, monkeypatch):
    monkeypatch.setenv("DOCX_META_NOW", PINNED_NOW)
    for key in ("DOCX_META_SCRUB", "DOCX_DETEMPLATE"):
        monkeypatch.delenv(key, raising=False)
    spec = _write_spec(tmp_path, rich=True)
    out = tmp_path / "out.docx"
    raw_saved = tmp_path / "raw-saved.docx"

    real_fix_docx = fix_zoom.fix_docx

    def capture_then_fix(path, *args, **kwargs):
        shutil.copyfile(str(path), str(raw_saved))
        return real_fix_docx(path, *args, **kwargs)

    monkeypatch.setattr(docx_create, "fix_docx", capture_then_fix)
    rc, payload, _, stderr = _invoke_create(spec, out)
    assert rc == 0, stderr
    assert payload is not None and payload["ok"] is True
    assert raw_saved.is_file()
    # raw_saved is exactly what doc.save() wrote, before any cleanup.
    assert "creator-python-docx" in docx_utils.metadata_fingerprints(raw_saved)["markers"]

    # The legacy sequence on that same saved package: fix_docx() with its
    # default automatic scrub, then finalize_output(detemplate=True), whose
    # detemplate pass is followed by the final metadata scrub.
    legacy = tmp_path / "legacy.docx"
    shutil.copyfile(str(raw_saved), str(legacy))
    with contextlib.redirect_stdout(io.StringIO()):
        assert real_fix_docx(legacy) == 0
    assert docx_utils.metadata_fingerprints(legacy)["markers"] == []
    detail = docx_utils.finalize_output(legacy, detemplate=True)
    assert detail["scrubbed"] is True
    assert "error" not in detail["detemplate"]

    new_snapshot = _semantic_snapshot(out)
    old_snapshot = _semantic_snapshot(legacy)
    assert new_snapshot[0] == old_snapshot[0]          # part order + ZipInfo
    assert set(new_snapshot[1]) == set(old_snapshot[1])
    assert new_snapshot[1] == old_snapshot[1]          # every part, rsids canonicalised

    for path in (out, legacy):
        assert docx_utils.metadata_fingerprints(path)["markers"] == []
        assert docx_utils.structure_fingerprints(path)["markers"] == []
