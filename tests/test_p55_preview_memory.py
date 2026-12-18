# -*- coding: utf-8 -*-
"""Retained-footprint and cumulative-work regressions for preview clips.

All fixtures are synthetic minimal PDFs built with PyMuPDF through the
project's lazy dependency check.
"""
from __future__ import annotations

import binascii
import struct
import zlib
from pathlib import Path
import sys

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import docx_preview as dp  # noqa: E402

PAGE_W = 595.304
PAGE_H = 841.89
CONTENT_WIDTH_MM = 146.51
RAW_WIDTH_MM = 158.75
RAW_WIDTH_PT = 450.0
VISIBLE_WIDTH_PT = 180.0


@pytest.fixture()
def fitz():
    reason = dp.py_mupdf_reason()
    if reason is not None:
        pytest.skip("PyMuPDF unavailable: %s" % reason)
    return dp._fitz()


def _png(color=(190, 40, 50), size=2):
    row = b"\x00" + bytes(color) * size
    raw = row * size

    def chunk(tag, data):
        return (struct.pack(">I", len(data)) + tag + data
                + struct.pack(">I", binascii.crc32(tag + data) & 0xffffffff))

    return (b"\x89PNG\r\n\x1a\n"
            + chunk(b"IHDR", struct.pack(">IIBBBBB", size, size, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


class MiniPdf:
    """One-page synthetic PDF factory with direct stream/resource control."""

    def __init__(self, fitzmod, tmp_path):
        self.fitz = fitzmod
        self.tmp_path = tmp_path
        self.doc = None
        self.page = None
        self.names = []

    def start(self, colors=((190, 40, 50),)):
        self.doc = self.fitz.open()
        self.page = self.doc.new_page(width=PAGE_W, height=PAGE_H)
        xrefs = []
        for index, color in enumerate(colors):
            xrefs.append(self.page.insert_image(
                self.fitz.Rect(0, 0, 10, 10),
                stream=_png(tuple((c + 23 * index) % 256 for c in color))))
        found = {item[0]: item[7] for item in self.page.get_images(full=True)}
        self.names = [found[xref] for xref in xrefs]
        return self

    def add_resource(self, name, xref):
        kind, value = self.doc.xref_get_key(self.page.xref, "Resources")
        if kind == "xref":
            owner = int(value.split()[0])
            self.doc.xref_set_key(owner, "XObject/" + name, "%d 0 R" % xref)
        else:
            self.doc.xref_set_key(self.page.xref, "Resources/XObject/" + name,
                                  "%d 0 R" % xref)

    def add_form(self, stream, *, name=None, bbox=(0, 0, 400, 200),
                 matrix=None, resources=None):
        xref = self.doc.get_new_xref()
        parts = ["<< /Type /XObject /Subtype /Form /BBox [%s]"
                 % " ".join(str(v) for v in bbox)]
        if matrix is not None:
            parts.append("/Matrix [%s]" % " ".join(str(v) for v in matrix))
        if resources is not None:
            parts.append("/Resources " + resources)
        parts.append(">>")
        self.doc.update_object(xref, " ".join(parts))
        self.doc.update_stream(xref, stream.encode("latin1"), compress=True)
        if name is not None:
            self.add_resource(name, xref)
        return xref

    def content(self, *parts):
        xref = self.doc.get_new_xref()
        self.doc.update_object(xref, "<<>>")
        self.doc.update_stream(xref, "".join(parts).encode("latin1"), compress=True)
        self.doc.xref_set_key(self.page.xref, "Contents", "%d 0 R" % xref)

    def save(self, name):
        path = self.tmp_path / name
        self.doc.save(str(path))
        self.doc.close()
        self.doc = None
        self.page = None
        return path


@pytest.fixture()
def mini(fitz, tmp_path):
    return MiniPdf(fitz, tmp_path)


def lint(path):
    return dp.lint_pdf(str(path), geometry={"content_width_mm": CONTENT_WIDTH_MM})


def _clipped_image_ops(mini):
    return ("q 0 0 200 500 re W n "
            "q 450 0 0 400 20 200 cm /%s Do Q Q " % mini.names[0])


def _assert_raw_fallback(report):
    assert report["image_over_width"] == [{
        "page": 1, "image": 0, "width_mm": RAW_WIDTH_MM,
        "content_width_mm": CONTENT_WIDTH_MM}]
    assert report["pages"][0]["image_count"] == 1
    assert report["pages"][0]["blank"] is False
    assert 1 not in report["blank_pages"]
    issues = [i for i in report["issues"] if i["code"] == "image-over-width"]
    assert len(issues) == 1 and issues[0]["severity"] == "error"


def test_default_footprint_limits_are_explicit():
    assert dp._MAX_GEOM_DRAW_RECORDS == 4096
    assert dp._MAX_GEOM_CACHE_ENTRIES == 4096
    assert dp._MAX_GEOM_ACTIVE_VERTICES == 4096
    assert dp._MAX_GEOM_GEOMETRY_WORK == 65536


def _repeated_clipped_ops(mini, count):
    return ("q 0 0 200 500 re W n "
            + ("q 450 0 0 400 20 200 cm /%s Do Q " % mini.names[0]) * count
            + "Q")


def test_default_draw_budget_exact_within_then_plus_one_raw_fallback(mini, fitz):
    n = dp._MAX_GEOM_DRAW_RECORDS
    mini.start()
    mini.content(_repeated_clipped_ops(mini, n))
    within = mini.save("draw_within.pdf")
    with fitz.open(str(within)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        draws = walker.walk()
        assert len(draws) == n and walker._draw_records_seen == n
        assert walker._active_geometry_vertices == 0
        assert walker._peak_geometry_vertices == 12  # root + path + clip
        raw = dp._image_boxes(page)
        effective = dp._effective_image_boxes(page, raw)
        assert len(effective) == n
        assert all(box[2] - box[0] == pytest.approx(VISIBLE_WIDTH_PT, abs=0.03)
                   for box in effective)
    report = lint(within)
    assert report["image_over_width"] == []
    assert report["pages"][0]["image_count"] == n

    mini.start()
    mini.content(_repeated_clipped_ops(mini, n + 1))
    over = mini.save("draw_over.pdf")
    with fitz.open(str(over)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="draw record budget"):
            walker.walk()
        # The partial list is diagnostic only; the caller must discard it all.
        assert len(walker.draws) == n
        assert walker._draw_records_seen == n + 1
        assert walker._active_geometry_vertices == 0
        raw = dp._image_boxes(page)
        assert len(raw) == n + 1
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    report = lint(over)
    assert len(report["image_over_width"]) == n + 1
    assert all(row["width_mm"] == RAW_WIDTH_MM
               for row in report["image_over_width"])
    assert report["pages"][0]["image_count"] == n + 1


def test_massive_repeated_image_do_stops_early_and_releases(mini, fitz):
    n = 20000
    assert n > dp._MAX_GEOM_DRAW_RECORDS
    mini.start()
    content = _repeated_clipped_ops(mini, n)
    mini.content(content)
    path = mini.save("massive_do.pdf")
    with fitz.open(str(path)) as doc:
        walker = dp._ImageClipWalker(doc, doc[0])
        with pytest.raises(dp._UnsupportedImageGeometry, match="draw record budget"):
            walker.walk()
        assert walker._draw_records_seen == dp._MAX_GEOM_DRAW_RECORDS + 1
        assert len(walker.draws) == dp._MAX_GEOM_DRAW_RECORDS
        assert walker._tokens_seen < n * 6
        assert walker._scan_units < len(content.encode("latin1"))
        assert walker._active_geometry_vertices == 0


def _nested_clip_cycles(mini):
    # Each cycle pins two new four-vertex polygons, then Q/Q returns to root.
    cycle = "q 0 0 100 100 re W n q 10 10 80 80 re W n Q Q "
    return cycle * 2


def test_q_releases_active_vertices_and_cumulative_work_never_refunds(mini, fitz, monkeypatch):
    mini.start()
    mini.content(_nested_clip_cycles(mini))
    path = mini.save("clip_cycles.pdf")
    with fitz.open(str(path)) as doc:
        page = doc[0]
        baseline = dp._ImageClipWalker(doc, page)
        assert baseline.walk() == []
        cost = baseline._geometry_work_units
        assert cost > 0
        assert baseline._peak_geometry_vertices == 16
        assert baseline._geometry_vertices_released == 36
        assert baseline._active_geometry_vertices == 0

        # Active capacity 16 is reused only because Q actually releases.
        monkeypatch.setattr(dp, "_MAX_GEOM_ACTIVE_VERTICES", 16)
        reused = dp._ImageClipWalker(doc, page)
        assert reused.walk() == []
        assert reused._peak_geometry_vertices == 16
        assert reused._active_geometry_vertices == 0
        assert reused._geometry_vertices_released == 36

        # Cumulative work includes earlier cycles and the rejected attempt.
        monkeypatch.setattr(dp, "_MAX_GEOM_GEOMETRY_WORK", cost)
        exact = dp._ImageClipWalker(doc, page)
        assert exact.walk() == []
        assert exact._geometry_work_units == cost
        assert exact._active_geometry_vertices == 0

        monkeypatch.setattr(dp, "_MAX_GEOM_GEOMETRY_WORK", cost - 1)
        rejected = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="geometry work budget"):
            rejected.walk()
        assert rejected._geometry_work_units == cost
        assert rejected._active_geometry_vertices == 0


@pytest.mark.parametrize("budget, allowed", [(12, True), (11, False)],
                         ids=["active-12-within", "active-11-over"])
def test_active_geometry_budget_boundary_and_raw_warning(
        mini, fitz, monkeypatch, budget, allowed):
    mini.start()
    mini.content(_clipped_image_ops(mini))
    path = mini.save("active_budget_%d.pdf" % budget)
    monkeypatch.setattr(dp, "_MAX_GEOM_ACTIVE_VERTICES", budget)
    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        if allowed:
            draws = walker.walk()
            assert walker._peak_geometry_vertices == 12
            assert draws[0]["effective_bbox"] != "fallback"
            assert walker._active_geometry_vertices == 0
            effective = dp._effective_image_boxes(page, raw)
            assert effective[0][2] - effective[0][0] == pytest.approx(
                VISIBLE_WIDTH_PT, abs=0.03)
        else:
            with pytest.raises(dp._UnsupportedImageGeometry,
                               match="active geometry vertex budget"):
                walker.walk()
            # A rejected reservation stays charged in work but not active.
            assert walker._active_geometry_vertices == 0
            assert walker._geometry_vertices_released == 8
            assert walker._peak_geometry_vertices == 8
            assert walker._geometry_work_units == 24
            assert walker.draws == []
            assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    report = lint(path)
    if allowed:
        assert report["image_over_width"] == []
    else:
        _assert_raw_fallback(report)


@pytest.mark.parametrize("delta, allowed", [(0, True), (-1, False)],
                         ids=["work-exact", "work-minus-one"])
def test_geometry_work_budget_boundary_and_raw_warning(
        mini, fitz, monkeypatch, delta, allowed):
    mini.start()
    mini.content(_clipped_image_ops(mini))
    path = mini.save("work_budget_%d.pdf" % abs(delta))
    with fitz.open(str(path)) as doc:
        baseline = dp._ImageClipWalker(doc, doc[0])
        baseline.walk()
        cost = baseline._geometry_work_units
        assert cost == 36  # root, path, clip allocation, both intersections
    monkeypatch.setattr(dp, "_MAX_GEOM_GEOMETRY_WORK", cost + delta)
    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        if allowed:
            draws = walker.walk()
            assert len(draws) == 1 and walker._geometry_work_units == cost
            assert walker._active_geometry_vertices == 0
            effective = dp._effective_image_boxes(page, raw)
            assert effective[0][2] - effective[0][0] == pytest.approx(
                VISIBLE_WIDTH_PT, abs=0.03)
        else:
            with pytest.raises(dp._UnsupportedImageGeometry, match="geometry work budget"):
                walker.walk()
            assert walker._geometry_work_units == cost
            assert walker._active_geometry_vertices == 0
            assert walker._geometry_vertices_released == 12
            assert walker._peak_geometry_vertices == 12
            assert walker.draws == []
            assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    report = lint(path)
    if allowed:
        assert report["image_over_width"] == []
    else:
        _assert_raw_fallback(report)


def test_cache_entry_limit_exact_within_and_partial_failure_uses_whole_raw(
        mini, fitz, monkeypatch):
    mini.start()
    form1 = mini.add_form("", name="F1", bbox=(0, 0, 700, 500))
    mini.content(_clipped_image_ops(mini) + "/F1 Do")
    within = mini.save("cache_within.pdf")
    monkeypatch.setattr(dp, "_MAX_GEOM_CACHE_ENTRIES", 4)
    with fitz.open(str(within)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        draws = walker.walk()
        assert len(draws) == 1
        assert walker._draw_records_seen == 1
        assert len(walker._xobject_cache) == 2  # image + F1
        assert list(walker._stream_cache) == [form1]
        assert list(walker._token_cache) == [form1]
        assert walker._token_cache[form1] == []
        assert walker._cache_entries == walker._cache_entry_charges == 4
        assert sum(len(c) for c in (walker._xobject_cache, walker._stream_cache,
                                    walker._token_cache)) == 4
        assert walker._active_geometry_vertices == 0
        raw = dp._image_boxes(page)
        effective = dp._effective_image_boxes(page, raw)
        assert effective[0][2] - effective[0][0] == pytest.approx(
            VISIBLE_WIDTH_PT, abs=0.03)
    assert lint(within)["image_over_width"] == []

    mini.start()
    mini.add_form("", name="F1", bbox=(0, 0, 700, 500))
    mini.add_form("", name="F2", bbox=(0, 0, 700, 500))
    mini.content(_clipped_image_ops(mini) + "/F1 Do /F2 Do")
    over = mini.save("cache_partial_failure.pdf")
    with fitz.open(str(over)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="cache entry budget"):
            walker.walk()
        assert len(walker.draws) == 1  # computed before the failure, never emitted
        assert walker._cache_entries == 4 and walker._cache_entry_charges == 5
        assert sum(len(c) for c in (walker._xobject_cache, walker._stream_cache,
                                    walker._token_cache)) == 4
        assert len(walker._xobject_cache) == 2  # rejected F2 lookup not published
        assert walker._active_geometry_vertices == 0
        raw = dp._image_boxes(page)
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    _assert_raw_fallback(lint(over))


def test_distinct_xobject_lookup_entries_are_separate_cache_charges(mini, fitz, monkeypatch):
    mini.start(colors=((190, 40, 50), (30, 170, 60), (70, 90, 210)))
    mapping = {item[7]: item[0] for item in mini.page.get_images(full=True)}
    assert len(set(mapping.values())) == 3
    mini.content(" ".join("/%s Do" % name for name in mini.names))
    within = mini.save("distinct_xobject_within.pdf")
    monkeypatch.setattr(dp, "_MAX_GEOM_CACHE_ENTRIES", 3)
    with fitz.open(str(within)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        draws = walker.walk()
        assert len({draw["xref"] for draw in draws}) == 3
        assert len(walker._xobject_cache) == 3
        assert walker._cache_entries == walker._cache_entry_charges == 3
        assert walker._active_geometry_vertices == 0
        raw = dp._image_boxes(page)
        assert len(dp._effective_image_boxes(page, raw)) == 3

    mini.start(colors=((190, 40, 50), (30, 170, 60), (70, 90, 210)))
    mapping = {item[7]: item[0] for item in mini.page.get_images(full=True)}
    mini.add_resource("Echo", mapping[mini.names[1]])
    mini.content(" ".join("/%s Do" % name for name in mini.names + ["Echo"]))
    over = mini.save("distinct_xobject_over.pdf")
    with fitz.open(str(over)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="cache entry budget"):
            walker.walk()
        # Echo reuses an xref but has its own resource name/cache key.
        assert len(walker.draws) == 3
        assert len({draw["xref"] for draw in walker.draws}) == 3
        assert len(walker._xobject_cache) == 3
        assert walker._cache_entries == 3 and walker._cache_entry_charges == 4
        assert walker._active_geometry_vertices == 0
        raw = dp._image_boxes(page)
        assert len(raw) == 4
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)


def test_zero_token_forms_still_charge_metadata_and_leave_no_active_state(
        mini, fitz, monkeypatch):
    mini.start()
    first = mini.add_form("", name="F1", bbox=(0, 0, 700, 500))
    second = mini.add_form("", name="F2", bbox=(0, 0, 700, 500))
    mini.content("/F1 Do /F2 Do")
    path = mini.save("zero_token_forms.pdf")
    monkeypatch.setattr(dp, "_MAX_GEOM_CACHE_ENTRIES", 3)
    with fitz.open(str(path)) as doc:
        walker = dp._ImageClipWalker(doc, doc[0])
        with pytest.raises(dp._UnsupportedImageGeometry, match="cache entry budget"):
            walker.walk()
        assert walker._cached_form_tokens == 0
        assert [first] == list(walker._token_cache)
        assert walker._token_cache[first] == []
        assert list(walker._stream_cache) == [first]
        assert list(walker._xobject_cache) == [(doc[0].xref, "F1")]
        assert second not in walker._stream_cache
        assert walker._cache_entries == 3 and walker._cache_entry_charges == 4
        assert walker._active_geometry_vertices == 0
        # Root context plus the first empty Form's inherited-context copy.
        assert walker._geometry_vertices_released == 8


def test_shared_nested_form_rebinds_caller_clips_and_releases_all_frames(mini, fitz):
    mini.start()
    shared = mini.add_form(
        "q 450 0 0 400 20 200 cm /%s Do Q" % mini.names[0],
        name="Shared", bbox=(0, 0, 700, 500))
    mini.content("q 0 0 200 500 re W n /Shared Do Q ",
                 "q 300 0 120 500 re W n /Shared Do Q")
    path = mini.save("shared_nested_clips.pdf")
    with fitz.open(str(path)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        draws = walker.walk()
        assert len(draws) == 2
        assert [d["xref"] for d in draws] == [draws[0]["xref"]] * 2
        assert all(d["effective_bbox"] != "fallback" for d in draws)
        widths = [d["effective_bbox"][2] - d["effective_bbox"][0] for d in draws]
        assert widths == pytest.approx([180.0, 120.0], abs=0.05)
        assert walker._lexical_scans == 2  # page + Shared once
        assert list(walker._token_cache) == [shared]
        assert walker._active_geometry_vertices == 0
        assert walker._peak_geometry_vertices == 12  # root + caller + child clip
        raw = dp._image_boxes(page)
        effective = dp._effective_image_boxes(page, raw)
        assert [box[2] - box[0] for box in effective] == pytest.approx(
            [180.0, 120.0], abs=0.05)
    report = lint(path)
    assert report["image_over_width"] == []
    assert report["pages"][0]["image_count"] == 2


def test_rotated_wstar_clip_and_flipped_image_keep_independent_geometry(mini, fitz):
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 0 0 150 500 re W* n q 0 400 -450 0 500 100 cm /%s Do Q Q " % image,
        "q -450 0 0 400 470 200 cm /%s Do Q" % image)
    path = mini.save("rotated_flipped.pdf")
    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        assert len(raw) == 2
        assert raw[0][2] - raw[0][0] == pytest.approx(450.0, abs=0.05)
        walker = dp._ImageClipWalker(doc, page)
        draws = walker.walk()
        assert all(d["effective_bbox"] != "fallback" for d in draws)
        widths = [d["effective_bbox"][2] - d["effective_bbox"][0] for d in draws]
        assert widths == pytest.approx([100.0, 450.0], abs=0.05)
        assert walker._active_geometry_vertices == 0
        effective = dp._effective_image_boxes(page, raw)
        assert [box[2] - box[0] for box in effective] == pytest.approx(
            [100.0, 450.0], abs=0.05)
    report = lint(path)
    assert report["image_over_width"] == [{
        "page": 1, "image": 1, "width_mm": RAW_WIDTH_MM,
        "content_width_mm": CONTENT_WIDTH_MM}]
    assert report["pages"][0]["image_count"] == 2


def test_wstar_evenodd_hole_is_not_guessed_and_keeps_raw_warning(mini, fitz):
    mini.start()
    mini.content(
        "q 0 100 500 200 re 150 150 200 100 re W* n ",
        "q 500 0 0 150 0 150 cm /%s Do Q Q" % mini.names[0])
    path = mini.save("wstar_hole.pdf")
    with fitz.open(str(path)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        draws = walker.walk()
        assert draws[0]["effective_bbox"] == "fallback"
        assert walker._active_geometry_vertices == 0
        raw = dp._image_boxes(page)
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    report = lint(path)
    assert report["image_over_width"] == [{
        "page": 1, "image": 0, "width_mm": 176.39,
        "content_width_mm": CONTENT_WIDTH_MM}]


def test_unbalanced_extra_Q_keeps_partial_out_of_effective_and_cleans_up(mini, fitz):
    mini.start()
    mini.content(_clipped_image_ops(mini) + "Q")
    path = mini.save("malformed_extra_q.pdf")
    with fitz.open(str(path)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="unbalanced Q"):
            walker.walk()
        assert len(walker.draws) == 1  # diagnostic partial, never emitted
        assert walker._active_geometry_vertices == 0
        assert walker._geometry_vertices_released == 12
        raw = dp._image_boxes(page)
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    _assert_raw_fallback(lint(path))


def _fanout_page(mini, depth):
    mini.start()
    leaf = mini.add_form("q 450 0 0 400 20 200 cm /%s Do Q" % mini.names[0],
                         name="L0", bbox=(0, 0, 700, 500))
    assert leaf
    previous = "L0"
    for level in range(1, depth + 1):
        name = "L%d" % level
        mini.add_form("/%s Do /%s Do" % (previous, previous), name=name,
                      bbox=(0, 0, 700, 500))
        previous = name
    mini.content("/%s Do" % previous)
    return mini.save("fanout_%d.pdf" % depth)


def test_nested_shared_form_fanout_is_cached_but_draw_budget_stops_fanout(
        mini, fitz, monkeypatch):
    normal = _fanout_page(mini, 8)  # 256 image draws from shared cached Forms
    with fitz.open(str(normal)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        draws = walker.walk()
        assert len(draws) == 256
        assert walker._active_geometry_vertices == 0
        assert walker._peak_geometry_vertices == 40  # root + L8..L0 active clips
        assert walker._lexical_scans == 10  # page + L0..L8, lexed once each
        assert len(walker._token_cache) == 9
        assert walker._cache_entries == walker._cache_entry_charges
        assert walker._cache_entries <= dp._MAX_GEOM_CACHE_ENTRIES
        assert walker._geometry_work_units <= dp._MAX_GEOM_GEOMETRY_WORK

    deep = _fanout_page(mini, 13)  # 8192 leaf draws if not stopped
    # Isolate draw-record bounding from the also-finite geometry-work budget.
    monkeypatch.setattr(dp, "_MAX_GEOM_GEOMETRY_WORK", 2_000_000)
    with fitz.open(str(deep)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="draw record budget"):
            walker.walk()
        assert len(walker.draws) == 4096
        assert walker._draw_records_seen == 4097
        assert walker._cache_entries == walker._cache_entry_charges
        assert len(walker._token_cache) == 14  # still one lexical entry per Form
        assert walker._active_geometry_vertices == 0
        raw = dp._image_boxes(page)
        assert len(raw) == 8192
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)


def test_q_restores_parent_clip_and_separate_walkers_own_their_state(mini, fitz):
    mini.start()
    mini.content(
        "q 0 0 200 500 re W n ",
        "q 20 0 50 500 re W n Q ",
        "q 450 0 0 400 20 200 cm /%s Do Q Q" % mini.names[0])
    path = mini.save("q_parent_restore.pdf")
    with fitz.open(str(path)) as doc:
        page = doc[0]
        first = dp._ImageClipWalker(doc, page)
        second = dp._ImageClipWalker(doc, page)
        draws = first.walk()
        # The inner Q restores the outer 200pt clip, not the inner 50pt one.
        assert draws[0]["effective_bbox"][2] - draws[0]["effective_bbox"][0] == pytest.approx(
            VISIBLE_WIDTH_PT, abs=0.05)
        assert first._peak_geometry_vertices == 16
        assert first._active_geometry_vertices == 0
        assert first._geometry_work_units == 56  # includes the discarded inner clip
        assert second._draw_records_seen == 0 and second._geometry_work_units == 0
        assert second._active_geometry_vertices == 0 and second.draws == []
        assert second._xobject_cache is not first._xobject_cache
        assert second._stream_cache is not first._stream_cache
        assert second.walk()[0]["effective_bbox"] == draws[0]["effective_bbox"]
        assert second._draw_records_seen == 1 and second._geometry_work_units == 56
        assert second._active_geometry_vertices == 0

        bad = MiniPdf(fitz, mini.tmp_path)
        bad.start()
        bad.content(_clipped_image_ops(bad) + "Q")
        malformed = bad.save("parent_restore_malformed.pdf")
        with fitz.open(str(malformed)) as bad_doc:
            failed = dp._ImageClipWalker(bad_doc, bad_doc[0])
            with pytest.raises(dp._UnsupportedImageGeometry, match="unbalanced Q"):
                failed.walk()
            assert failed._active_geometry_vertices == 0
        third = dp._ImageClipWalker(doc, page)
        assert third.walk()[0]["effective_bbox"] == draws[0]["effective_bbox"]
        assert third._draw_records_seen == 1 and third._geometry_work_units == 56
        assert third._active_geometry_vertices == 0
    assert lint(path)["image_over_width"] == []


def test_rejected_token_cache_publication_counts_attempt_but_retains_only_published_entries(
        mini, fitz, monkeypatch):
    mini.start()
    ops = "q 450 0 0 400 20 200 cm /%s Do Q" % mini.names[0]
    form = mini.add_form(ops, name="F1", bbox=(0, 0, 700, 500))
    mini.content("/%s Do /F1 Do" % mini.names[0])
    path = mini.save("token_publish_rejected.pdf")
    monkeypatch.setattr(dp, "_MAX_GEOM_CACHE_ENTRIES", 3)
    with fitz.open(str(path)) as doc:
        page = doc[0]
        with fitz.open(str(path)) as scratch:
            expected = dp._ImageClipWalker(scratch, scratch[0])._form_tokens(
                form, ops.encode("latin1"))
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="cache entry budget"):
            walker.walk()
        assert len(walker.draws) == 1  # direct image, never emitted after failure
        # Lookup for the direct image, Form lookup, and Form stream are published.
        assert walker._cache_entries == 3 and walker._cache_entry_charges == 4
        assert len(walker._xobject_cache) == 2
        assert list(walker._stream_cache) == [form]
        assert walker._token_cache == {}
        # Lexical diagnostics record attempted construction, not retained cache.
        assert walker._cached_form_tokens == len(expected) > 0
        assert walker._active_geometry_vertices == 0
        raw = dp._image_boxes(page)
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    report = lint(path)
    assert report["image_over_width"] == [{
        "page": 1, "image": 1, "width_mm": RAW_WIDTH_MM,
        "content_width_mm": CONTENT_WIDTH_MM}]
    assert report["pages"][0]["image_count"] == 2
