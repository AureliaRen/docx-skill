# -*- coding: utf-8 -*-
"""Regression tests for clipping-aware ``image-over-width`` geometry.

The synthetic fixtures are minimal PDFs built with PyMuPDF.  Pages without
PyMuPDF skip through the project's
normal availability check instead of importing ``fitz`` at module scope.
"""
from __future__ import annotations

import binascii
import math
import struct
import zlib

import pytest

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import docx_preview as dp  # noqa: E402

PAGE_W = 595.304
PAGE_H = 841.89
CONTENT_WIDTH_MM = 146.51


@pytest.fixture()
def fitz():
    reason = dp.py_mupdf_reason()
    if reason is not None:
        pytest.skip("PyMuPDF unavailable: %s" % reason)
    return dp._fitz()


def _png(color=(190, 40, 50), size=2):
    """A tiny valid RGB PNG; its pixels do not matter to placement checks."""
    row = b"\x00" + bytes(color) * size
    raw = row * size

    def chunk(tag, data):
        return (struct.pack(">I", len(data)) + tag + data
                + struct.pack(">I", binascii.crc32(tag + data) & 0xffffffff))

    return (b"\x89PNG\r\n\x1a\n"
            + chunk(b"IHDR", struct.pack(">IIBBBBB", size, size, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


class MiniPdf:
    """One-page PDF factory with direct control over streams and resources."""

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
            self.doc.xref_set_key(self.page.xref,
                                  "Resources/XObject/" + name,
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


def _width_warning(page, image, width_pt):
    return {
        "page": page,
        "image": image,
        "width_mm": round(width_pt / dp.PT_PER_MM, 2),
        "content_width_mm": CONTENT_WIDTH_MM,
    }


def test_convex_validator_accepts_diamond_but_rejects_self_intersection():
    diamond = [(0.0, -1.0), (1.0, 0.0), (0.0, 1.0), (-1.0, 0.0)]
    assert len(dp._geom_as_convex_clip(diamond)) == 4
    assert len(dp._geom_as_convex_clip(list(reversed(diamond)))) == 4

    cx, cy, radius = 297.652, 420.945, 260.0
    star = [(cx + radius * math.cos(math.radians(90 + 144 * k)),
             cy + radius * math.sin(math.radians(90 + 144 * k)))
            for k in range(5)]
    with pytest.raises(dp._UnsupportedImageGeometry, match="self-intersecting"):
        dp._geom_as_convex_clip(star)


def test_convex_validator_rejects_zero_turn_instead_of_dropping_vertex():
    polygon = [(0.0, 0.0), (1.0, 0.0), (2.0, 0.0), (2.0, 1.0), (0.0, 1.0)]
    with pytest.raises(dp._UnsupportedImageGeometry, match="zero or uncertain turn"):
        dp._geom_as_convex_clip(polygon)


# ------------------------------------------------------------- pure helpers
def test_convex_intersection_handles_rotated_polygon():
    diamond = [(0.0, -1.0), (1.0, 0.0), (0.0, 1.0), (-1.0, 0.0)]
    square = [(-2.0, -2.0), (2.0, -2.0), (2.0, 2.0), (-2.0, 2.0)]
    bbox = dp._geom_bbox(dp._geom_intersect(square, diamond))
    assert bbox == pytest.approx((-1.0, -1.0, 1.0, 1.0), abs=1e-6)
    assert dp._geom_bbox(dp._geom_intersect(diamond, diamond)) == pytest.approx(
        (-1.0, -1.0, 1.0, 1.0), abs=1e-6)


def test_content_lexer_ignores_operators_inside_strings_comments_and_arrays():
    data = (b"% q Q /Im Do\n(q /Im Do \\) Q) Tj <51> [q Q] << /a (Q) >>"
            b" /Im#30 Do")
    tokens = list(dp._pdf_content_tokens(data))
    assert [value for kind, value in tokens if kind == "op"] == ["Tj", "Do"]
    assert ("name", "Im0") in tokens


# -------------------------------------------------------- core width cases
def test_wide_raw_placement_clipped_inside_content_is_not_reported(mini):
    """(a) 600 pt placement, 310 pt visible through W n."""
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 90 100 310 120 re W n "
        "q 600 0 0 200 -100 100 cm /%s Do Q Q" % image)
    path = mini.save("clip_inside.pdf")
    report = lint(path)
    assert report["image_over_width"] == []
    assert not [i for i in report["issues"] if i["code"] == "image-over-width"]
    assert report["pages"][0]["image_count"] == 1
    assert report["pages"][0]["blank"] is False

    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        effective = dp._effective_image_boxes(page, raw)
    assert raw[0][2] - raw[0][0] == pytest.approx(600.0, abs=1e-3)
    assert effective[0] == pytest.approx(
        (90.0, PAGE_H - 220.0, 400.0, PAGE_H - 100.0), abs=1e-2)


def test_clipped_width_still_over_content_uses_effective_width(mini):
    """(b) 700 pt raw placement, 480 pt still visible -> warn with 480 pt."""
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 60 100 480 120 re W* n "
        "q 700 0 0 150 -100 100 cm /%s Do Q Q" % image)
    path = mini.save("clip_still_wide.pdf")
    report = lint(path)
    assert report["image_over_width"] == [_width_warning(1, 0, 480.0)]
    issues = [i for i in report["issues"] if i["code"] == "image-over-width"]
    assert len(issues) == 1
    assert issues[0]["severity"] == "error"
    assert "169.3 mm" in issues[0]["detail"]
    assert set(report["image_over_width"][0]) == {
        "page", "image", "width_mm", "content_width_mm"}
    assert set(report["pages"][0]) == {
        "page", "fill_ratio", "ink_ratio", "text_chars", "block_count",
        "image_count", "last_line", "blank"}


def test_unclipped_wide_image_still_reports_ds_shaped_placement(mini):
    """(c) 500 pt raw and visible: the pre-existing real warning survives."""
    mini.start()
    image = mini.names[0]
    mini.content("q 500 0 0 150 90 300 cm /%s Do Q" % image)
    path = mini.save("unclipped_wide.pdf")
    report = lint(path)
    assert report["image_over_width"] == [_width_warning(1, 0, 500.0)]
    assert report["image_over_width"][0]["width_mm"] == 176.39


def test_right_edge_clip_below_content_width_does_not_warn(mini):
    """(d) mechanics-shaped right-edge crop: 149.4 raw -> 105.6 mm visible."""
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 295.9 493.09 299.35 188.05 re W* n "
        "q 423.5 0 0 230.3 208.35 475.789 cm /%s Do Q Q" % image)
    path = mini.save("right_edge_narrow.pdf")
    report = lint(path)
    assert report["image_over_width"] == []
    assert not [i for i in report["issues"] if i["code"] == "image-over-width"]
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        effective = dp._effective_image_boxes(page, raw)
    assert raw[0][2] - raw[0][0] == pytest.approx(423.5, abs=0.01)
    assert effective[0] == pytest.approx(
        (295.9, PAGE_H - 681.14, 595.25, PAGE_H - 493.09), abs=0.02)
    visible_mm = round((effective[0][2] - effective[0][0]) / dp.PT_PER_MM, 2)
    assert visible_mm == 105.60


@pytest.mark.parametrize("slack_pt, warns", [(0.75, False), (1.5, True)])
def test_width_threshold_and_one_point_tolerance_are_unchanged(
        mini, slack_pt, warns):
    """Visible width is compared with the same 146.51 mm + 1 pt rule."""
    content_width_pt = CONTENT_WIDTH_MM * dp.PT_PER_MM
    clip_width = content_width_pt + slack_pt
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 50 100 %.6f 120 re W n "
        "q 700 0 0 150 -50 100 cm /%s Do Q Q" % (clip_width, image))
    path = mini.save("tolerance_%s.pdf" % slack_pt)
    report = lint(path)
    if warns:
        assert report["image_over_width"] == [
            _width_warning(1, 0, clip_width)]
    else:
        assert report["image_over_width"] == []


@pytest.mark.parametrize("paint_op", ["W n", "W* n"], ids=["nonzero", "evenodd"])
def test_self_intersecting_pentagram_clip_falls_back_and_still_warns(mini, paint_op):
    """Five same-sign turns do not by themselves establish convexity."""
    mini.start()
    image = mini.names[0]
    cx, cy, radius = PAGE_W / 2.0, PAGE_H / 2.0, 260.0
    points = [(cx + radius * math.cos(math.radians(90 + 144 * k)),
               cy + radius * math.sin(math.radians(90 + 144 * k)))
              for k in range(5)]
    star = " ".join(["%.6f %.6f m" % points[0]]
                    + ["%.6f %.6f l" % p for p in points[1:]] + ["h"])
    mini.content(
        "q %s %s q 900 0 0 500 0 170 cm /%s Do Q Q"
        % (star, paint_op, image))
    path = mini.save("pentagram_%s.pdf" % paint_op.replace(" ", "_").replace("*", "star"))
    with dp._fitz().open(str(path)) as doc:
        draws = dp._ImageClipWalker(doc, doc[0]).walk()
        assert draws[0]["effective_bbox"] == "fallback"
    report = lint(path)
    # Conservative fallback keeps the 900 pt raw placement -> 317.50 mm.
    assert report["image_over_width"] == [_width_warning(1, 0, 900.0)]
    assert report["pages"][0]["image_count"] == 1
    assert report["pages"][0]["blank"] is False


@pytest.mark.parametrize("label, path_ops, expect_fallback", [
    ("h_then_l",
     "20 300 m 580 300 l 580 500 l 20 500 l h 300 700 l", True),
    ("re_then_l",
     "20 300 560 200 re 300 700 l", True),
    ("h_then_m_control",
     "20 300 m 580 300 l 580 500 l 20 500 l h 300 700 m", True),
    ("closed_rectangle_control",
     "20 300 m 580 300 l 580 500 l 20 500 l h", False),
])
def test_closed_subpath_followed_by_l_starts_a_new_subpath(
        mini, label, path_ops, expect_fallback):
    """h and re reset the current point to the subpath start and close the subpath."""
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 0 300 595 40 re W n q %s W n "
        "q 600 0 0 300 0 250 cm /%s Do Q Q Q" % (path_ops, image))
    path = mini.save("%s.pdf" % label)
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        draw = dp._ImageClipWalker(doc, page).walk()[0]
        effective = dp._effective_image_boxes(page, raw)
    if expect_fallback:
        # A second zero-area/open subpath is not guessed: whole draw uses
        # the raw placement box -> 211.67 mm, so the real wide image still warns.
        assert draw["effective_bbox"] == "fallback"
        assert effective[0] == pytest.approx(raw[0], abs=1e-6)
        expected = _width_warning(1, 0, 600.0)
    else:
        # Removing the extra subpath leaves the 560 pt visible rectangle.
        assert draw["effective_bbox"] != "fallback"
        assert effective[0] == pytest.approx(
            (20.0, PAGE_H - 340.0, 580.0, PAGE_H - 300.0), abs=0.03)
        expected = _width_warning(1, 0, 560.0)
    report = lint(path)
    assert report["image_over_width"] == [expected]
    assert report["pages"][0]["image_count"] == 1


# ------------------------------------------------------ state stack and CTMs
def test_multiple_images_keep_independent_clip_stack_state(mini):
    """Repeated draws share one XObject but not one clip state."""
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 100 700 300 100 re W* n q 600 0 0 50 -100 720 cm /%s Do Q Q " % image,
        "q 520 0 0 50 50 600 cm /%s Do Q " % image,
        "q 80 500 470 100 re W n q 520 0 0 50 0 520 cm /%s Do Q Q " % image,
        "q 100 350 470 120 re W* n "
        "q 100 360 300 80 re W n q 700 0 0 50 -50 380 cm /%s Do Q Q " % image,
        "q 700 0 0 50 -50 340 cm /%s Do Q Q" % image)
    path = mini.save("multi_state.pdf")
    report = lint(path)
    assert report["image_over_width"] == [
        _width_warning(1, 1, 520.0),
        _width_warning(1, 2, 440.0),
        _width_warning(1, 4, 470.0),
    ]
    assert report["pages"][0]["image_count"] == 5
    assert report["pages"][0]["blank"] is False


def test_rotated_image_ctm_and_clip_are_tracked_in_document_order(mini):
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 100 150 350 450 re W* n "
        "q 0 700 -500 0 500 70 cm /%s Do Q Q" % image)
    path = mini.save("rotated_ctm.pdf")
    report = lint(path)
    assert report["image_over_width"] == []
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        effective = dp._effective_image_boxes(page, raw)
    # Rotated placement covers x=0..500, y=70..770 in PDF user space.
    assert raw[0] == pytest.approx(
        (0.0, PAGE_H - 770.0, 500.0, PAGE_H - 70.0), abs=0.03)
    assert effective[0] == pytest.approx(
        (100.0, PAGE_H - 600.0, 450.0, PAGE_H - 150.0), abs=0.03)
    assert effective[0][2] - effective[0][0] == pytest.approx(350.0, abs=0.03)


def test_flipped_image_ctm_keeps_visible_width(mini):
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 120 150 430 100 re W n "
        "q -500 0 0 200 600 100 cm /%s Do Q Q" % image)
    path = mini.save("flipped_ctm.pdf")
    report = lint(path)
    assert report["image_over_width"] == [_width_warning(1, 0, 430.0)]
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        effective = dp._effective_image_boxes(page, raw)
    assert raw[0] == pytest.approx(
        (100.0, PAGE_H - 300.0, 600.0, PAGE_H - 100.0), abs=0.03)
    assert effective[0] == pytest.approx(
        (120.0, PAGE_H - 250.0, 550.0, PAGE_H - 150.0), abs=0.03)


def test_diamond_clip_from_line_path_intersects_wide_image_placement(mini):
    """m/l/h builds a convex polygon; only its 300 pt central span remains."""
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 100 200 m 250 320 l 400 200 l 250 80 l h W* n "
        "q 600 0 0 200 0 100 cm /%s Do Q Q" % image)
    path = mini.save("diamond_clip.pdf")
    report = lint(path)
    assert report["image_over_width"] == []
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        effective = dp._effective_image_boxes(page, raw)
    assert raw[0][2] - raw[0][0] == pytest.approx(600.0, abs=0.03)
    assert effective[0] == pytest.approx(
        (100.0, PAGE_H - 300.0, 400.0, PAGE_H - 100.0), abs=0.05)


@pytest.mark.parametrize("own_resources", [True, False],
                         ids=["form-own-resources", "inherit-outer-resources"])
def test_nested_forms_bind_matrix_bbox_and_resources(mini, own_resources):
    """Outer clip 300 pt, page clip trims to 290 pt; later draw trims at page edge."""
    mini.start()
    image = mini.names[0]
    image_xref = mini.page.get_images(full=True)[0][0]
    inner_resources = (
        "<< /XObject << /%s %d 0 R >> >>" % (image, image_xref)
        if own_resources else None)
    inner = mini.add_form(
        "q 500 0 0 250 -50 -20 cm /%s Do Q" % image,
        bbox=(0, 0, 400, 200), resources=inner_resources)
    outer_resources = (
        "<< /XObject << /FmInner %d 0 R /%s %d 0 R >> >>"
        % (inner, image, image_xref))
    mini.add_form(
        "q 50 0 300 200 re W* n /FmInner Do Q",
        name="FmOuter", bbox=(0, 0, 400, 200),
        matrix=(1, 0, 0, 1, 20, 30), resources=outer_resources)
    mini.content(
        "q 80 100 350 180 re W* n /FmOuter Do Q "
        "q 600 0 0 80 -20 420 cm /%s Do Q" % image)
    path = mini.save("nested_%s.pdf" % own_resources)
    report = lint(path)
    # Later 600 pt placement starts at x=-20, so its visible page-clipped
    # width is 580 pt (the raw placement box still says 600 pt).
    assert report["image_over_width"] == [_width_warning(1, 1, 580.0)]
    assert report["pages"][0]["image_count"] == 2
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        effective = dp._effective_image_boxes(page, raw)
    assert raw[0][2] - raw[0][0] == pytest.approx(500.0, abs=0.03)
    assert effective[0] == pytest.approx(
        (80.0, PAGE_H - 230.0, 370.0, PAGE_H - 100.0), abs=0.03)
    assert raw[1][2] - raw[1][0] == pytest.approx(600.0, abs=0.03)
    assert effective[1] == pytest.approx(
        (0.0, raw[1][1], 580.0, raw[1][3]), abs=0.03)


# --------------------------------------------------------- fallback/semantics
def test_cropbox_offset_and_page_rotation_keep_coordinates_aligned(mini):
    """Page /Rotate and a non-zero-origin CropBox still clip correctly."""
    mini.start()
    image = mini.names[0]
    mini.doc.xref_set_key(mini.page.xref, "CropBox", "[50 60 500 700]")
    mini.doc.xref_set_key(mini.page.xref, "Rotate", "90")
    mini.content(
        "q 100 150 300 100 re W n "
        "q 700 0 0 100 0 200 cm /%s Do Q Q" % image)
    path = mini.save("crop_rotate.pdf")
    report = lint(path)
    assert report["image_over_width"] == []
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        effective = dp._effective_image_boxes(page, raw)
    # MuPDF reports unrotated coordinates relative to CropBox [50 60 500 700].
    assert raw[0] == pytest.approx((-50.0, 400.0, 650.0, 500.0), abs=0.05)
    assert effective[0] == pytest.approx(
        (50.0, 450.0, 350.0, 500.0), abs=0.05)


def test_fully_clipped_image_keeps_original_count_and_blank_semantics(mini):
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 500 700 50 50 re W* n "
        "q 400 0 0 100 0 0 cm /%s Do Q Q" % image)
    path = mini.save("fully_clipped.pdf")
    report = lint(path)
    assert report["image_over_width"] == []
    assert report["pages"][0]["image_count"] == 1
    assert report["pages"][0]["blank"] is False
    assert report["blank_pages"] == []
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        assert dp._effective_image_boxes(page, dp._image_boxes(page)) == [None]


def test_curved_clip_falls_back_to_raw_width(mini):
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 200 100 m 300 100 400 100 400 200 c 400 300 l 200 300 l h W* n "
        "q 600 0 0 200 0 100 cm /%s Do Q Q" % image)
    path = mini.save("curve_clip.pdf")
    report = lint(path)
    assert report["image_over_width"] == [_width_warning(1, 0, 600.0)]
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        assert dp._effective_image_boxes(page, raw) == pytest.approx(
            [raw[0]], abs=1e-6)


def test_multisubpath_wstar_falls_back_to_raw_width(mini):
    """Two rectangles under W* can form a hole; this shape is not guessed."""
    mini.start()
    image = mini.names[0]
    mini.content(
        "q 0 100 500 200 re 150 150 200 100 re W* n "
        "q 500 0 0 150 0 150 cm /%s Do Q Q" % image)
    path = mini.save("multisubpath_wstar.pdf")
    report = lint(path)
    assert report["image_over_width"] == [_width_warning(1, 0, 500.0)]
    with dp._fitz().open(str(path)) as doc:
        walker = dp._ImageClipWalker(doc, doc[0])
        assert walker.walk()[0]["effective_bbox"] == "fallback"


@pytest.mark.parametrize("bad_prefix", [
    "Q ",
    "q 10 20 30 cm ",
    "",
], ids=["unbalanced-Q", "bad-cm", "valid-control"])
def test_malformed_or_early_Q_content_never_breaks_lint(mini, bad_prefix):
    """Malformed content still warns from raw geometry; a valid page is the control."""
    mini.start()
    image = mini.names[0]
    mini.content(
        bad_prefix + "q 500 0 0 200 40 100 cm /%s Do Q" % image)
    path = mini.save("malformed_%s.pdf" % (bad_prefix.strip().replace(" ", "_") or "control"))
    with dp._fitz().open(str(path)) as doc:
        raw = dp._image_boxes(doc[0])
    raw_width = raw[0][2] - raw[0][0]
    report = lint(path)
    assert report["image_over_width"] == [_width_warning(1, 0, raw_width)]
    assert report["pages"][0]["image_count"] == 1
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw_now = dp._image_boxes(page)
        # The bad-cm stream can also confuse MuPDF into a huge placement;
        # the fallback must preserve exactly whatever raw boxes MuPDF reports.
        assert dp._effective_image_boxes(page, raw_now) == pytest.approx(
            list(raw_now), abs=1e-6)


def test_unexpected_walker_failure_falls_back_to_raw_boxes(mini, monkeypatch):
    mini.start()
    image = mini.names[0]
    mini.content("q 500 0 0 200 40 100 cm /%s Do Q" % image)
    path = mini.save("walker_failure.pdf")
    before = lint(path)
    assert before["image_over_width"] == [_width_warning(1, 0, 500.0)]

    def boom(self):
        raise RuntimeError("synthetic geometry failure")

    monkeypatch.setattr(dp._ImageClipWalker, "walk", boom)
    after = lint(path)
    assert after == before


def _clipped_wide_page(mini):
    """450 pt raw placement, 180 pt visible inside a 200 pt clip."""
    mini.start()
    image = mini.names[0]
    content = (
        "q 0 0 200 500 re W n q 450 0 0 400 20 200 cm /%s Do Q Q" % image)
    mini.content(content)
    return mini.save("budget_base.pdf"), content


def test_width_check_disabled_does_not_run_clip_analysis(mini, monkeypatch):
    path, _content = _clipped_wide_page(mini)
    raw_report = lint(path)
    assert raw_report["image_over_width"] == []
    called = []

    def fail_if_called(*args, **kwargs):
        called.append(True)
        raise AssertionError("clip analysis must be skipped without geometry")

    monkeypatch.setattr(dp, "_effective_image_boxes", fail_if_called)
    report = dp.lint_pdf(str(path), geometry={"content_width_mm": None})
    assert called == []
    codes = [i["code"] for i in report["issues"]]
    assert codes.count("content-width-unknown") == 1
    assert "image-over-width" not in codes
    assert report["image_over_width"] == []
    assert report["pages"][0]["image_count"] == 1
    assert report["pages"][0]["blank"] is False


def test_stream_byte_budget_falls_back_to_raw_boxes(mini, monkeypatch):
    path, content = _clipped_wide_page(mini)
    assert lint(path)["image_over_width"] == []
    # The decompressed page stream alone exceeds this per-stream allowance.
    monkeypatch.setattr(dp, "_MAX_GEOM_STREAM_BYTES", len(content.encode("latin1")) - 1)
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="page stream byte budget"):
            dp._ImageClipWalker(doc, page).walk()
        effective = dp._effective_image_boxes(page, raw)
    assert effective == pytest.approx(raw, abs=1e-6)
    report = lint(path)
    assert report["image_over_width"] == [_width_warning(1, 0, 450.0)]
    assert report["pages"][0]["image_count"] == 1
    assert report["pages"][0]["blank"] is False


def test_total_stream_budget_counts_page_and_form_streams(mini, monkeypatch):
    mini.start()
    image = mini.names[0]
    page_content = "q 0 0 200 500 re W n /Fm Do Q"
    form_content = "q 450 0 0 400 20 100 cm /%s Do Q" % image
    mini.add_form(form_content, name="Fm", bbox=(0, 0, 500, 700))
    mini.content(page_content)
    path = mini.save("total_budget_form.pdf")
    assert lint(path)["image_over_width"] == []
    # Each stream fits the per-stream allowance; their sum does not fit total.
    monkeypatch.setattr(dp, "_MAX_GEOM_STREAM_BYTES", 10000)
    monkeypatch.setattr(dp, "_MAX_GEOM_TOTAL_BYTES",
                        len(page_content.encode("latin1")) + 1)
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="total stream byte budget"):
            dp._ImageClipWalker(doc, page).walk()
        effective = dp._effective_image_boxes(page, raw)
    assert effective == pytest.approx(raw, abs=1e-6)
    assert lint(path)["image_over_width"] == [_width_warning(1, 0, 450.0)]


def test_token_budget_falls_back_to_raw_boxes(mini, monkeypatch):
    path, _content = _clipped_wide_page(mini)
    assert lint(path)["image_over_width"] == []
    monkeypatch.setattr(dp, "_MAX_GEOM_TOKENS", 5)
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="token budget"):
            dp._ImageClipWalker(doc, page).walk()
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    assert lint(path)["image_over_width"] == [_width_warning(1, 0, 450.0)]


def test_operand_budget_falls_back_to_raw_boxes(mini, monkeypatch):
    mini.start()
    image = mini.names[0]
    extra_operands = " ".join(["0"] * 12) + " n "
    mini.content(
        "q 0 0 200 500 re W n " + extra_operands
        + "q 450 0 0 400 20 200 cm /%s Do Q Q" % image)
    path = mini.save("operand_budget.pdf")
    assert lint(path)["image_over_width"] == []
    monkeypatch.setattr(dp, "_MAX_GEOM_OPERANDS", 8)
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="operand budget"):
            dp._ImageClipWalker(doc, page).walk()
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    assert lint(path)["image_over_width"] == [_width_warning(1, 0, 450.0)]


def test_clip_vertex_budget_falls_back_to_raw_boxes(mini, monkeypatch):
    mini.start()
    image = mini.names[0]
    polygon = "0 0 m 200 0 l 200 100 l 150 400 l 0 400 l h"
    mini.content(
        "q " + polygon + " W n q 450 0 0 400 20 200 cm /%s Do Q Q" % image)
    path = mini.save("vertex_budget.pdf")
    assert lint(path)["image_over_width"] == []
    monkeypatch.setattr(dp, "_MAX_GEOM_CLIP_VERTICES", 4)
    with dp._fitz().open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="clip vertex budget"):
            dp._ImageClipWalker(doc, page).walk()
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    assert lint(path)["image_over_width"] == [_width_warning(1, 0, 450.0)]

    too_many = [(2000.0 + math.cos(2 * math.pi * k / 257),
                 2000.0 + math.sin(2 * math.pi * k / 257)) for k in range(257)]
    with pytest.raises(dp._UnsupportedImageGeometry, match="clip vertex budget"):
        dp._geom_as_convex_clip(too_many)
