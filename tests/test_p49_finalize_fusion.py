# -*- coding: utf-8 -*-
"""P49-FINALIZE-FUSION: direct contracts for the fused finalize pipeline.

docx_create's closing finalize_output(detemplate=True) used to run
detemplate_structure and scrub_metadata as two whole-package read/modify/write
passes.  The fused pipeline reads the package once, runs detemplate on a
private copy, hands that post-detemplate state to scrub, and writes once.

These tests pin the optimisation itself (one read of the package, one write,
same directory temp, no leftover), semantic equivalence against the forced
sequential path (part order, ZipInfo, untouched bytes, core/app properties,
rsids/zoom, result shape), the fallback for replaced public stages, and the
failure matrix (refused detemplate, scrub validation failure, malformed XML,
bad timestamps, read errors, atomic write failure and environment switches).
"""
from __future__ import annotations

import copy
import re
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree

import docx
from docx import Document

SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_utils as u  # noqa: E402

PINNED = "2020-05-06T07:08:09Z"
W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

_RSID_ATTR_RE = re.compile(
    r"""(\bw:rsid[A-Za-z]*\s*=\s*["'])([0-9A-Fa-f]{8})(["'])""")
_RSID_ELEM_RE = re.compile(
    r"""(<w:rsid(?:Root)?\b[^>]*?\bw:val\s*=\s*["'])([0-9A-Fa-f]{8})(["'])""")


@pytest.fixture(autouse=True)
def _pinned_environment(monkeypatch):
    for key in ("DOCX_META_SCRUB", "DOCX_DETEMPLATE"):
        monkeypatch.delenv(key, raising=False)
    monkeypatch.setenv("DOCX_META_NOW", PINNED)


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------
def _fresh(tmp_path: Path, name: str = "base.docx", rich: bool = False) -> Path:
    doc = Document()
    if rich:
        doc.add_heading("P49 fusion heading", level=1)
        doc.add_paragraph("P49 fusion body paragraph")
        section = doc.sections[0]
        section.header.paragraphs[0].text = "P49 header canary"
        section.footer.paragraphs[0].text = "P49 footer canary"
        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "A"
        table.cell(0, 1).text = "B"
        table.cell(1, 0).text = "1"
        table.cell(1, 1).text = "2"
    else:
        doc.add_paragraph("P49 fusion fixture")
    path = tmp_path / name
    doc.save(str(path))
    return path


def _rewrite(src: Path, dst: Path, fn) -> Path:
    """Copy a package through fn(name, bytes) -> bytes|None, reusing ZipInfo."""
    with zipfile.ZipFile(str(src)) as zin, zipfile.ZipFile(str(dst), "w") as zout:
        zout.comment = zin.comment
        for info in zin.infolist():
            data = fn(info.filename, zin.read(info.filename))
            if data is not None:
                zout.writestr(info, data)
    return dst


def _with_extra(src: Path, dst: Path, name: str, payload: bytes,
                comment: bytes) -> Path:
    with zipfile.ZipFile(str(src)) as zin, zipfile.ZipFile(str(dst), "w") as zout:
        zout.comment = comment
        for info in zin.infolist():
            zout.writestr(info, zin.read(info.filename))
        extra = zipfile.ZipInfo(name, (2021, 12, 1, 10, 20, 30))
        extra.compress_type = zipfile.ZIP_DEFLATED
        extra.external_attr = 0o600 << 16
        zout.writestr(extra, payload)
    return dst


def _drop(src: Path, dst: Path, names) -> Path:
    drop = set(names)
    return _rewrite(src, dst, lambda n, d: None if n in drop else d)


def _part(path: Path, name: str) -> bytes:
    with zipfile.ZipFile(str(path)) as zf:
        return zf.read(name)


def _canonical_rsids(text: str) -> str:
    mapping = {}

    def repl(match):
        value = match.group(2).upper()
        if value not in mapping:
            mapping[value] = "RSID%04d" % len(mapping)
        return match.group(1) + mapping[value] + match.group(3)

    text = _RSID_ATTR_RE.sub(repl, text)
    return _RSID_ELEM_RE.sub(repl, text)


def _raw_snapshot(path: Path):
    with zipfile.ZipFile(str(path)) as zf:
        assert zf.testzip() is None
        entries = [
            (i.filename, i.date_time, i.compress_type, i.external_attr,
             i.create_system, i.create_version, i.extract_version,
             i.flag_bits, i.internal_attr, i.volume)
            for i in zf.infolist()
        ]
        parts = {name: zf.read(name) for name in zf.namelist()}
        return zf.comment, entries, parts


def _semantic_snapshot(path: Path):
    comment, entries, parts = _raw_snapshot(path)
    canonical = {}
    for name, data in parts.items():
        if name.endswith((".xml", ".rels")):
            canonical[name] = _canonical_rsids(data.decode("utf-8"))
        else:
            canonical[name] = data
    return comment, entries, canonical


def _install_zip_spy(monkeypatch):
    real = zipfile.ZipFile
    events = []

    class ZipSpy(real):
        def __init__(self, file, mode="r", *args, **kwargs):
            self._p49_event = None
            super().__init__(file, mode, *args, **kwargs)
            self._p49_event = {"path": Path(str(file)), "mode": mode,
                               "entries": 0, "raw_bytes": 0}
            events.append(self._p49_event)

        def writestr(self, zi, data, *args, **kwargs):
            if self._p49_event is not None and self._p49_event["mode"] != "r":
                self._p49_event["entries"] += 1
                if isinstance(data, (bytes, bytearray, memoryview)):
                    self._p49_event["raw_bytes"] += len(data)
                else:
                    self._p49_event["raw_bytes"] += len(
                        str(data).encode("utf-8"))
            return super().writestr(zi, data, *args, **kwargs)

    monkeypatch.setattr(zipfile, "ZipFile", ZipSpy)
    return events


def _writes(events):
    return [e for e in events if e["mode"] != "r"]


def _reads(events):
    return [e for e in events if e["mode"] == "r"]


def _without_path(result: dict) -> dict:
    out = copy.deepcopy(result)
    out.pop("path", None)
    return out


def _metadata(path: Path) -> dict:
    return u.metadata_fingerprints(path)


def _styles_referenced_fixture(tmp_path: Path):
    """A fresh package whose document.xml really references stylesWithEffects."""
    fresh = _fresh(tmp_path, "styles-src.docx")
    rels = _part(fresh, "word/_rels/document.xml.rels").decode("utf-8")
    rid = None
    for tag in re.findall(r"<Relationship\b[^>]*/>", rels):
        if "stylesWithEffects" in tag:
            match = re.search(r'Id="([^"]+)"', tag)
            assert match is not None
            rid = match.group(1)
    assert rid is not None
    inject = ('<w:bookmarkStart w:id="999" w:name="P49ref" '
              'r:id="%s"/>' % rid).encode("utf-8")

    def edit(name, data):
        if name != "word/document.xml":
            return data
        assert b"</w:body>" in data
        return data.replace(b"</w:body>", inject + b"</w:body>", 1)

    return _rewrite(fresh, tmp_path / "styles-refused.docx", edit), rid


BIB = (
    b'<b:Sources xmlns:b="http://schemas.openxmlformats.org/'
    b'officeDocument/2006/bibliography"><b:Source><b:Tag>P49</b:Tag>'
    b'<b:Title>P49 Canary Source</b:Title></b:Source></b:Sources>'
)


# ---------------------------------------------------------------------------
# 1. the optimisation itself: one whole-package read, one write
# ---------------------------------------------------------------------------
def test_fused_direct_finalize_reads_package_once_and_writes_once(tmp_path, monkeypatch):
    fresh = _fresh(tmp_path, rich=True)
    original_markers = _metadata(fresh)["markers"]
    assert "creator-python-docx" in original_markers
    assert "thumbnail" in original_markers
    events = _install_zip_spy(monkeypatch)

    res = u.finalize_output(fresh, detemplate=True)

    writes = _writes(events)
    reads = _reads(events)
    assert len(writes) == 1
    assert writes[0]["path"].parent == fresh.parent
    assert writes[0]["path"] != fresh
    # Two read opens: one full-package read by the pipeline, plus the final
    # metadata_fingerprints health read.  The old chain opened the package for
    # whole reads twice and for fingerprints twice.
    assert len(reads) == 2
    assert all(e["path"] == fresh for e in reads)

    with zipfile.ZipFile(str(fresh)) as zf:
        infos = zf.infolist()
    assert writes[0]["entries"] == len(infos)
    assert writes[0]["raw_bytes"] == sum(i.file_size for i in infos)

    assert set(res) == {"path", "removed", "set", "scrubbed", "detemplate"}
    assert res["path"] == str(fresh)
    assert res["scrubbed"] is True
    assert res["removed"] == original_markers
    assert set(res["detemplate"]) == {"removed", "changed", "rsids_mapped"}
    assert res["set"]["created"] == PINNED
    assert res["set"]["modified"] == PINNED
    assert res["set"]["application"] == "Microsoft Office Word"
    assert _metadata(fresh)["markers"] == []
    assert u.structure_fingerprints(fresh)["markers"] == []
    # Same-directory temp was atomically renamed away; no debris next to it.
    assert sorted(p.name for p in tmp_path.iterdir()) == [fresh.name]


def test_fused_scrub_receives_the_post_detemplate_state(tmp_path, monkeypatch):
    fresh = _fresh(tmp_path)
    _, _, original = _raw_snapshot(fresh)
    seen = {}
    real_apply = u._detemplate_apply
    real_scrub = u._scrub_blobs

    def apply_spy(blobs, **kwargs):
        seen["det_input"] = dict(blobs)
        return real_apply(blobs, **kwargs)

    def scrub_spy(src, blobs, **kwargs):
        seen["scrub_input"] = dict(blobs)
        result = real_scrub(src, blobs, **kwargs)
        seen["scrub_output"] = dict(result[0])
        return result

    monkeypatch.setattr(u, "_detemplate_apply", apply_spy)
    monkeypatch.setattr(u, "_scrub_blobs", scrub_spy)
    res = u.finalize_output(fresh, detemplate=True)
    assert res["scrubbed"] is True and "error" not in res["detemplate"]

    # Before detemplate: full original template structure.
    before = seen["det_input"]
    assert before["word/stylesWithEffects.xml"] == original["word/stylesWithEffects.xml"]
    assert "customXml/item1.xml" in before
    assert before["docProps/core.xml"] == original["docProps/core.xml"]
    # The mapping handed to scrub is the post-detemplate state: parts gone,
    # rsids remapped, zoom repaired; metadata is still pre-scrub.
    mid = seen["scrub_input"]
    assert "word/stylesWithEffects.xml" not in mid
    assert not any(n.startswith("customXml/") for n in mid)
    assert mid["word/document.xml"] != original["word/document.xml"]
    assert res["detemplate"]["rsids_mapped"] > 0
    assert '<w:zoom w:percent="100"/>' in mid["word/settings.xml"].decode("utf-8")
    assert mid["docProps/core.xml"] == original["docProps/core.xml"]
    assert mid["docProps/app.xml"] == original["docProps/app.xml"]
    # Scrub edited its own copy, preserving the structure edits, not before.
    after = seen["scrub_output"]
    assert "word/stylesWithEffects.xml" not in after
    assert not any(n.startswith("customXml/") for n in after)
    assert after["docProps/core.xml"] != original["docProps/core.xml"]
    assert before["word/stylesWithEffects.xml"] == original["word/stylesWithEffects.xml"]
    assert _metadata(fresh)["markers"] == []
    assert u.structure_fingerprints(fresh)["markers"] == []


# ---------------------------------------------------------------------------
# 2. semantic equivalence and byte canaries
# ---------------------------------------------------------------------------
def test_fused_matches_forced_legacy_sequential_chain(tmp_path, monkeypatch):
    src = _fresh(tmp_path, "source.docx", rich=True)
    fused = tmp_path / "fused.docx"
    legacy = tmp_path / "legacy.docx"
    src.replace(fused)
    legacy.write_bytes(fused.read_bytes())

    res_fused = u.finalize_output(fused, detemplate=True)
    assert res_fused["scrubbed"] is True and "error" not in res_fused["detemplate"]

    # Replace both public stages with recording wrappers to select the legacy
    # sequential branch; each wrapper calls the real implementation unchanged.
    real_det = u.detemplate_structure
    real_scrub = u.scrub_metadata
    calls = []

    def det_proxy(*args, **kwargs):
        calls.append("detemplate")
        return real_det(*args, **kwargs)

    def scrub_proxy(*args, **kwargs):
        calls.append("scrub")
        return real_scrub(*args, **kwargs)

    monkeypatch.setattr(u, "detemplate_structure", det_proxy)
    monkeypatch.setattr(u, "scrub_metadata", scrub_proxy)
    res_legacy = u.finalize_output(legacy, detemplate=True)

    assert calls == ["detemplate", "scrub"]
    assert res_legacy["path"] == str(legacy)
    assert _without_path(res_fused) == _without_path(res_legacy)
    snap_fused = _semantic_snapshot(fused)
    snap_legacy = _semantic_snapshot(legacy)
    assert snap_fused[0] == snap_legacy[0]          # archive comment
    assert snap_fused[1] == snap_legacy[1]          # order + ZipInfo attrs
    assert snap_fused[2] == snap_legacy[2]          # every part, rsid canonical
    assert _metadata(fused)["markers"] == []
    assert u.structure_fingerprints(fused)["markers"] == []
    assert _metadata(legacy)["markers"] == []
    assert u.structure_fingerprints(legacy)["markers"] == []


def test_fused_preserves_core_extras_untouched_bytes_order_and_zipinfo(tmp_path):
    fresh = _fresh(tmp_path, "fresh.docx", rich=True)
    core = _part(fresh, "docProps/core.xml")
    tail = b"</cp:coreProperties>"
    assert tail in core
    extras = (b"<cp:keywords>P49 fusion keywords</cp:keywords>"
              b"<cp:category>P49 fusion category</cp:category>")
    core2 = core.replace(tail, extras + tail, 1)
    stage = _rewrite(fresh, tmp_path / "stage.docx",
                     lambda n, d: core2 if n == "docProps/core.xml" else d)
    binary = bytes(range(256)) * 4 + bytes([0, 255, 80, 52, 57])
    comment = b"P49 archive comment canary"
    src = _with_extra(stage, tmp_path / "source.docx",
                      "word/media/p49_canary.bin", binary, comment)
    old_comment, old_entries, old_parts = _raw_snapshot(src)
    assert old_comment == comment
    assert old_parts["word/media/p49_canary.bin"] == binary
    old_attrs = {e[0]: e for e in old_entries}

    res = u.finalize_output(src, detemplate=True)
    assert res["scrubbed"] is True and "error" not in res["detemplate"]
    new_comment, new_entries, new_parts = _raw_snapshot(src)
    assert new_comment == comment
    removed = set(res["detemplate"]["removed"])
    assert "docProps/thumbnail.jpeg" not in removed   # scrub removes this one
    expected_names = [n for n in old_parts
                      if n not in removed and n != "docProps/thumbnail.jpeg"]
    assert [e[0] for e in new_entries] == expected_names
    assert set(new_parts) == set(expected_names)
    for entry in new_entries:
        assert entry == old_attrs[entry[0]]

    # Untouched parts keep their exact original bytes; only detemplate's
    # reported edits and scrub's four known outputs (core, app, root rels;
    # thumbnail is deleted, not rewritten) may differ.
    expected_changed = (set(res["detemplate"]["changed"])
                        | {"docProps/core.xml", "docProps/app.xml", "_rels/.rels"})
    actual_changed = {n for n in expected_names if new_parts[n] != old_parts[n]}
    assert actual_changed == expected_changed
    assert new_parts["word/media/p49_canary.bin"] == binary
    assert new_parts["word/styles.xml"] == old_parts["word/styles.xml"]
    assert new_parts["word/fontTable.xml"] == old_parts["word/fontTable.xml"]
    assert new_parts["word/theme/theme1.xml"] == old_parts["word/theme/theme1.xml"]

    # Custom core properties survive the scrub; fingerprint fields are clean.
    core_root = etree.fromstring(new_parts["docProps/core.xml"])
    values = {etree.QName(el).localname: (el.text or "")
              for el in core_root.iter() if isinstance(el.tag, str)}
    assert values.get("keywords") == "P49 fusion keywords"
    assert values.get("category") == "P49 fusion category"
    assert values.get("creator") == ""
    assert values.get("lastModifiedBy") == ""
    assert values.get("created") == PINNED
    assert values.get("modified") == PINNED
    assert "title" not in values
    meta = _metadata(src)
    assert meta["markers"] == []
    assert meta["created"] == PINNED and meta["modified"] == PINNED
    assert meta["thumbnail"] is False
    assert meta["application"] == "Microsoft Office Word"
    assert u.structure_fingerprints(src)["markers"] == []

    # Every XML/relationship part (and the binary canary's container) is
    # well-formed / readable, and python-docx reopens the delivered document.
    for name, data in new_parts.items():
        if name.endswith((".xml", ".rels")):
            etree.fromstring(data)
    reopened = docx.Document(str(src))
    assert reopened.paragraphs[0].text == "P49 fusion heading"
    assert reopened.paragraphs[1].text == "P49 fusion body paragraph"
    assert reopened.tables[0].cell(1, 1).text == "2"
    assert reopened.sections[0].header.paragraphs[0].text == "P49 header canary"
    assert reopened.sections[0].footer.paragraphs[0].text == "P49 footer canary"


def test_fused_preserves_existing_zoom_percent_120(tmp_path):
    fresh = _fresh(tmp_path, "zoom-base.docx")

    def set_percent(name, data):
        if name != "word/settings.xml":
            return data
        text = data.decode("utf-8")
        new, count = re.subn(
            r'<w:zoom\b[^>]*/>',
            '<w:zoom w:val="bestFit" w:percent="120"/>', text, count=1)
        assert count == 1
        return new.encode("utf-8")

    src = _rewrite(fresh, tmp_path / "zoom-120.docx", set_percent)
    res = u.finalize_output(src, detemplate=True)
    assert res["scrubbed"] is True and "error" not in res["detemplate"]
    settings = _part(src, "word/settings.xml").decode("utf-8")
    assert '<w:zoom w:val="bestFit" w:percent="120"/>' in settings
    assert 'w:percent="100"' not in settings
    assert settings.count("w:percent") == 1
    zooms = list(etree.fromstring(settings.encode("utf-8")).iter(
        "{%s}zoom" % W_URI))
    assert len(zooms) == 1
    assert zooms[0].get("{%s}percent" % W_URI) == "120"
    assert zooms[0].get("{%s}val" % W_URI) == "bestFit"
    struct = u.structure_fingerprints(src)
    assert struct["zoom_best_fit"] is False
    assert struct["markers"] == []
    assert _metadata(src)["markers"] == []


def test_fused_keeps_bibliography_store_and_reports_kept_token(tmp_path):
    fresh = _fresh(tmp_path, "bib-base.docx")
    assert "customXml/item1.xml" in _raw_snapshot(fresh)[2]
    src = _rewrite(fresh, tmp_path / "bib.docx",
                   lambda n, d: BIB if n == "customXml/item1.xml" else d)
    res = u.finalize_output(src, detemplate=True)
    assert res["scrubbed"] is True and "error" not in res["detemplate"]
    assert "custom-xml-kept:data" in res["detemplate"]["changed"]
    assert "customXml/item1.xml" not in res["detemplate"]["removed"]
    assert _part(src, "customXml/item1.xml") == BIB
    rels = etree.fromstring(_part(src, "word/_rels/document.xml.rels"))
    assert any((el.get("Target") or "").endswith("customXml/item1.xml")
               for el in rels)
    assert "customXml/item1.xml" in _raw_snapshot(src)[2]
    assert _metadata(src)["markers"] == []
    assert etree.fromstring(_part(src, "customXml/item1.xml")).tag.endswith("Sources")
    assert docx.Document(str(src)).paragraphs[0].text == "P49 fusion fixture"


def test_fused_referenced_styles_refusal_still_scrubs_metadata(tmp_path):
    src, rid = _styles_referenced_fixture(tmp_path)
    _, _, before = _raw_snapshot(src)
    original_markers = _metadata(src)["markers"]
    assert original_markers

    res = u.finalize_output(src, detemplate=True)

    assert res["scrubbed"] is True
    assert set(res["removed"]) == set(original_markers)
    error = res["detemplate"]["error"]
    assert rid in error and "still references relationship" in error
    assert "refusing to delete a part that is in use" in error
    _, _, after = _raw_snapshot(src)
    # detemplate refused before writing anything structural; scrub edited only
    # its own metadata targets.
    assert after["word/stylesWithEffects.xml"] == before["word/stylesWithEffects.xml"]
    assert after["customXml/item1.xml"] == before["customXml/item1.xml"]
    assert after["word/document.xml"] == before["word/document.xml"]
    assert "<w:zoom w:val=\"bestFit\"/>" in after["word/settings.xml"].decode("utf-8")
    assert _metadata(src)["markers"] == []
    struct = u.structure_fingerprints(src)
    assert struct["styles_with_effects"] is True
    assert "styles-with-effects" in struct["markers"]
    assert struct["zoom_best_fit"] is True


# ---------------------------------------------------------------------------
# 3. seam compatibility: replaced public stages still run sequentially
# ---------------------------------------------------------------------------
def test_wrapped_detemplate_selects_sequential_seam(tmp_path, monkeypatch):
    fresh = _fresh(tmp_path)
    real_det = u.detemplate_structure
    calls = []

    def proxy(*args, **kwargs):
        calls.append("detemplate")
        return real_det(*args, **kwargs)

    monkeypatch.setattr(u, "detemplate_structure", proxy)
    events = _install_zip_spy(monkeypatch)
    res = u.finalize_output(fresh, detemplate=True)

    assert calls == ["detemplate"]
    assert res["scrubbed"] is True and "error" not in res["detemplate"]
    # Sequential seam: detemplate write + scrub write = two write opens.
    assert len(_writes(events)) == 2
    assert _metadata(fresh)["markers"] == []
    assert u.structure_fingerprints(fresh)["markers"] == []


def test_wrapped_scrub_selects_sequential_seam(tmp_path, monkeypatch):
    fresh = _fresh(tmp_path)
    real_scrub = u.scrub_metadata
    calls = []

    def proxy(*args, **kwargs):
        calls.append("scrub")
        return real_scrub(*args, **kwargs)

    monkeypatch.setattr(u, "scrub_metadata", proxy)
    events = _install_zip_spy(monkeypatch)
    res = u.finalize_output(fresh, detemplate=True)

    assert calls == ["scrub"]
    assert res["scrubbed"] is True and "error" not in res["detemplate"]
    assert len(_writes(events)) == 2
    assert _metadata(fresh)["markers"] == []
    assert u.structure_fingerprints(fresh)["markers"] == []


def test_standalone_public_stages_keep_their_own_contracts(tmp_path):
    only_det = _fresh(tmp_path, "only-det.docx")
    dres = u.detemplate_structure(only_det)
    assert set(dres) == {"path", "removed", "changed", "rsids_mapped"}
    assert dres["removed"] and dres["changed"]
    assert u.structure_fingerprints(only_det)["markers"] == []
    assert "creator-python-docx" in _metadata(only_det)["markers"]

    only_scrub = _fresh(tmp_path, "only-scrub.docx")
    # The standalone scrub has never read DOCX_META_NOW (finalize does the
    # pinning); pass the fixed timestamps directly to pin its output here.
    sres = u.scrub_metadata(only_scrub, created=PINNED, modified=PINNED)
    assert set(sres) == {"path", "removed", "set"}
    assert sres["removed"] and sres["set"]["created"] == PINNED
    assert _metadata(only_scrub)["markers"] == []
    assert u.structure_fingerprints(only_scrub)["markers"] == list(
        u.STRUCTURE_MARKERS)


# ---------------------------------------------------------------------------
# 4. failure matrix: every failure is reported, original/det-only state and
#    temp hygiene stay coherent
# ---------------------------------------------------------------------------
@pytest.mark.parametrize("dropped,words", [
    (("docProps/core.xml",), "docProps/core.xml"),
    (("docProps/app.xml",), "docProps/app.xml"),
    (("docProps/core.xml", "docProps/app.xml"),
     "docProps/core.xml, docProps/app.xml"),
])
def test_fused_scrub_missing_part_persists_det_only_state(
        tmp_path, dropped, words):
    fresh = _fresh(tmp_path, "missing-base.docx")
    _, _, before = _raw_snapshot(fresh)
    src = _drop(fresh, tmp_path / "missing.docx", dropped)
    res = u.finalize_output(src, detemplate=True)

    assert res["scrubbed"] is False
    assert res["error"] == "%s has no %s to scrub" % (src, words)
    assert set(res) == {"scrubbed", "error", "detemplate"}
    assert set(res["detemplate"]) == {"removed", "changed", "rsids_mapped"}
    assert "word/stylesWithEffects.xml" in res["detemplate"]["removed"]
    _, _, after = _raw_snapshot(src)
    # The complete detemplate-only state landed (legacy first pass had
    # already replaced the package before scrub refused the missing core/app).
    assert "word/stylesWithEffects.xml" not in after
    assert not any(n.startswith("customXml/") for n in after)
    assert u.structure_fingerprints(src)["markers"] == []
    for name in dropped:
        assert name not in after
    for name in ("docProps/app.xml", "docProps/core.xml"):
        if name not in dropped:
            assert after[name] == before[name]
    assert sorted(p.name for p in tmp_path.iterdir()) == sorted(
        ["missing-base.docx", "missing.docx"])


def test_fused_malformed_app_reports_error_and_keeps_det_only_bytes(tmp_path):
    fresh = _fresh(tmp_path, "malformed-base.docx")
    bad = b"<Properties><broken"
    src = _rewrite(fresh, tmp_path / "malformed.docx",
                   lambda n, d: bad if n == "docProps/app.xml" else d)
    _, _, before = _raw_snapshot(src)
    res = u.finalize_output(src, detemplate=True)

    assert res["scrubbed"] is False
    assert "docProps/app.xml is not well-formed XML" in res["error"]
    assert set(res["detemplate"]) == {"removed", "changed", "rsids_mapped"}
    _, _, after = _raw_snapshot(src)
    # app.xml is still the exact malformed input; core.xml was not partially
    # scrubbed even though _scrub_blobs processed core before app raised.
    assert after["docProps/app.xml"] == bad == before["docProps/app.xml"]
    assert after["docProps/core.xml"] == before["docProps/core.xml"]
    assert after["docProps/thumbnail.jpeg"] == before["docProps/thumbnail.jpeg"]
    assert not any(n.startswith("customXml/") for n in after)
    assert "word/stylesWithEffects.xml" not in after
    assert u.structure_fingerprints(src)["markers"] == []
    assert "creator-python-docx" in _metadata(src)["markers"]
    for name in ("word/document.xml", "word/settings.xml", "word/_rels/document.xml.rels"):
        assert after[name] != before[name]  # detemplate state persisted
    assert sorted(p.name for p in tmp_path.iterdir()) == sorted(
        ["malformed-base.docx", "malformed.docx"])


@pytest.mark.parametrize("keyword", ["created", "modified"])
def test_fused_rejected_timestamp_argument_still_persists_det_only(
        tmp_path, keyword):
    fresh = _fresh(tmp_path)
    before = fresh.read_bytes()
    _, _, before_parts = _raw_snapshot(fresh)
    res = u.finalize_output(fresh, detemplate=True, **{keyword: "not-a-date"})

    assert res["scrubbed"] is False
    assert res["error"].startswith(keyword + " must look like YYYY-MM-DDTHH:MM:SSZ")
    assert set(res["detemplate"]) == {"removed", "changed", "rsids_mapped"}
    assert fresh.read_bytes() != before
    _, _, after_parts = _raw_snapshot(fresh)
    assert after_parts["docProps/core.xml"] == before_parts["docProps/core.xml"]
    assert after_parts["docProps/app.xml"] == before_parts["docProps/app.xml"]
    assert "word/stylesWithEffects.xml" not in after_parts
    assert u.structure_fingerprints(fresh)["markers"] == []
    assert "creator-python-docx" in _metadata(fresh)["markers"]
    assert sorted(p.name for p in tmp_path.iterdir()) == [fresh.name]


def test_fused_persistent_write_failure_is_atomic_single_attempt(tmp_path, monkeypatch):
    fresh = _fresh(tmp_path)
    before = fresh.read_bytes()
    events = _install_zip_spy(monkeypatch)
    replace_calls = []

    def locked(src, dst):
        replace_calls.append((src, dst))
        raise PermissionError("P49 simulated lock")

    monkeypatch.setattr(u.os, "replace", locked)
    res = u.finalize_output(fresh, detemplate=True)

    assert res["scrubbed"] is False
    assert "could not write" in res["error"] and "P49 simulated lock" in res["error"]
    # detemplate needed to persist changes; since the single replace failed,
    # nothing landed and it must not report success for phantom disk state.
    assert res["detemplate"] == {"error": res["error"]}
    assert len(replace_calls) == 1
    assert len(_writes(events)) == 1
    assert fresh.read_bytes() == before
    assert sorted(p.name for p in tmp_path.iterdir()) == [fresh.name]


def test_fused_write_failure_keeps_successful_noop_detemplate_report(tmp_path, monkeypatch):
    fresh = _fresh(tmp_path, "already-detemplated.docx")
    u.detemplate_structure(fresh)          # metadata still dirty, structure clean
    before = fresh.read_bytes()
    assert "creator-python-docx" in _metadata(fresh)["markers"]
    monkeypatch.setattr(
        u.os, "replace",
        lambda src, dst: (_ for _ in ()).throw(PermissionError("P49 lock")))

    res = u.finalize_output(fresh, detemplate=True)

    assert res["scrubbed"] is False and "could not write" in res["error"]
    assert res["detemplate"] == {"removed": [], "changed": [], "rsids_mapped": 0}
    assert fresh.read_bytes() == before
    assert sorted(p.name for p in tmp_path.iterdir()) == [fresh.name]


@pytest.mark.parametrize("kind", ["nonzip", "missing"])
def test_fused_unreadable_inputs_report_both_stage_errors_without_writing(
        tmp_path, kind, monkeypatch):
    events = _install_zip_spy(monkeypatch)
    target = tmp_path / ("notes.docx" if kind == "nonzip" else "absent.docx")
    if kind == "nonzip":
        target.write_bytes(b"not a zip package P49")
        before = target.read_bytes()
    res = u.finalize_output(target, detemplate=True)

    assert res["scrubbed"] is False
    assert res["error"].startswith(str(target))
    assert res["detemplate"]["error"].startswith(str(target))
    if kind == "nonzip":
        assert "is not a readable .docx (zip) package" in res["error"]
        assert "is not a readable .docx package" in res["detemplate"]["error"]
        assert target.read_bytes() == before
    else:
        assert res["error"] == str(target) + " does not exist or is not a file"
        assert "is not a readable .docx package" in res["detemplate"]["error"]
        assert not target.exists()
    assert _writes(events) == []
    assert sorted(p.name for p in tmp_path.iterdir()) == (
        ["notes.docx"] if kind == "nonzip" else [])


# ---------------------------------------------------------------------------
# 5. environment switches and pinned timestamps through the fused path
# ---------------------------------------------------------------------------
def test_fused_both_switches_off_returns_env_skip_without_read_or_write(
        tmp_path, monkeypatch):
    fresh = _fresh(tmp_path)
    before = fresh.read_bytes()
    monkeypatch.setenv("DOCX_META_SCRUB", " OFF ")
    monkeypatch.setenv("DOCX_DETEMPLATE", "False")
    events = _install_zip_spy(monkeypatch)

    res = u.finalize_output(fresh, detemplate=True)

    assert res == {"scrubbed": False, "skipped": "env"}
    assert events == []
    assert fresh.read_bytes() == before


def test_fused_detemplate_off_downgrades_only_structure(tmp_path, monkeypatch):
    fresh = _fresh(tmp_path)
    struct_before = u.structure_fingerprints(fresh)["markers"]
    assert struct_before
    monkeypatch.setenv("DOCX_DETEMPLATE", "off")
    events = _install_zip_spy(monkeypatch)

    res = u.finalize_output(fresh, detemplate=True)

    assert "detemplate" not in res
    assert res["scrubbed"] is True
    assert len(_writes(events)) == 1
    assert _metadata(fresh)["markers"] == []
    assert u.structure_fingerprints(fresh)["markers"] == struct_before


def test_fused_scrub_off_downgrades_only_metadata(tmp_path, monkeypatch):
    fresh = _fresh(tmp_path)
    _, _, before_parts = _raw_snapshot(fresh)
    monkeypatch.setenv("DOCX_META_SCRUB", "off")
    events = _install_zip_spy(monkeypatch)

    res = u.finalize_output(fresh, detemplate=True)

    assert res["scrubbed"] is False and res["skipped"] == "env"
    assert set(res["detemplate"]) == {"removed", "changed", "rsids_mapped"}
    assert len(_writes(events)) == 1
    _, _, after_parts = _raw_snapshot(fresh)
    assert after_parts["docProps/core.xml"] == before_parts["docProps/core.xml"]
    assert after_parts["docProps/app.xml"] == before_parts["docProps/app.xml"]
    assert "creator-python-docx" in _metadata(fresh)["markers"]
    assert u.structure_fingerprints(fresh)["markers"] == []


def test_fused_scrub_off_still_reports_detemplate_error(tmp_path, monkeypatch):
    src, rid = _styles_referenced_fixture(tmp_path)
    before = src.read_bytes()
    monkeypatch.setenv("DOCX_META_SCRUB", "off")
    events = _install_zip_spy(monkeypatch)

    res = u.finalize_output(src, detemplate=True)

    assert res["scrubbed"] is False and res["skipped"] == "env"
    assert rid in res["detemplate"]["error"]
    assert _writes(events) == []
    assert src.read_bytes() == before


def test_fused_without_detemplate_flag_only_scrubs(tmp_path):
    fresh = _fresh(tmp_path)
    struct_before = u.structure_fingerprints(fresh)["markers"]
    res = u.finalize_output(fresh)
    assert res["scrubbed"] is True and "detemplate" not in res
    assert _metadata(fresh)["markers"] == []
    assert u.structure_fingerprints(fresh)["markers"] == struct_before


def test_fused_env_pin_and_explicit_arguments_are_independent(tmp_path):
    one = _fresh(tmp_path, "one.docx", rich=True)
    r1 = u.finalize_output(one, detemplate=True)
    assert r1["scrubbed"] is True and r1["set"]["created"] == PINNED
    m1 = _metadata(one)
    assert (m1["created"], m1["modified"]) == (PINNED, PINNED)

    explicit_created = "2019-01-02T03:04:05Z"
    two = _fresh(tmp_path, "two.docx")
    r2 = u.finalize_output(two, detemplate=True, created=explicit_created)
    assert r2["scrubbed"] is True
    m2 = _metadata(two)
    assert (m2["created"], m2["modified"]) == (explicit_created, PINNED)

    explicit_modified = "2018-02-03T04:05:06Z"
    three = _fresh(tmp_path, "three.docx")
    r3 = u.finalize_output(three, detemplate=True, modified=explicit_modified)
    assert r3["scrubbed"] is True
    m3 = _metadata(three)
    assert (m3["created"], m3["modified"]) == (PINNED, explicit_modified)
    for path in (one, two, three):
        assert _metadata(path)["markers"] == []
        assert u.structure_fingerprints(path)["markers"] == []


def test_fused_malformed_env_now_is_ignored_uses_utc_now(tmp_path, monkeypatch):
    fresh = _fresh(tmp_path)
    monkeypatch.setenv("DOCX_META_NOW", "not-a-timestamp")
    monkeypatch.setattr(u, "_meta_utc_now", lambda: "2024-01-02T03:04:05Z")
    res = u.finalize_output(fresh, detemplate=True)
    assert res["scrubbed"] is True
    meta = _metadata(fresh)
    assert meta["created"] == "2024-01-02T03:04:05Z"
    assert meta["modified"] == "2024-01-02T03:04:05Z"
    assert meta["markers"] == []
    assert u.structure_fingerprints(fresh)["markers"] == []
