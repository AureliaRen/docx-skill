# -*- coding: utf-8 -*-
"""Synthetic PDF tests for simple non-convex clip-aware width checks."""
from __future__ import annotations

import binascii
import math
import struct
import sys
import zlib
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))

import docx_preview as dp  # noqa: E402

PAGE_W = 595.304
PAGE_H = 841.89
CONTENT_WIDTH_MM = 146.51
CONTENT_WIDTH_PT = CONTENT_WIDTH_MM * dp.PT_PER_MM
NARROW_L = [(180, 180), (420, 180), (420, 300), (260, 300), (260, 520), (180, 520)]
WIDE_L = [(80, 80), (520, 80), (520, 200), (240, 200), (240, 430), (80, 430)]
RIGHT_L = [(270, 80), (570, 80), (570, 240), (390, 240), (390, 450), (270, 450)]


@pytest.fixture()
def fitz():
    reason = dp.py_mupdf_reason()
    if reason is not None:
        pytest.skip('PyMuPDF unavailable: %s' % reason)
    return dp._fitz()


def _png(color=(190, 40, 50), size=2):
    row = b'\x00' + bytes(color) * size
    raw = row * size

    def chunk(tag, data):
        return (struct.pack('>I', len(data)) + tag + data
                + struct.pack('>I', binascii.crc32(tag + data) & 0xffffffff))
    return (b'\x89PNG\r\n\x1a\n'
            + chunk(b'IHDR', struct.pack('>IIBBBBB', size, size, 8, 2, 0, 0, 0))
            + chunk(b'IDAT', zlib.compress(raw)) + chunk(b'IEND', b''))


class MiniPdf:
    def __init__(self, fitzmod, tmp_path):
        self.fitz = fitzmod
        self.tmp_path = tmp_path

    def start(self, count=1):
        self.doc = self.fitz.open()
        self.page = self.doc.new_page(width=PAGE_W, height=PAGE_H)
        xrefs = [self.page.insert_image(
            self.fitz.Rect(0, 0, 10, 10),
            stream=_png(tuple((c + 23 * index) % 256 for c in (190, 40, 50))))
            for index in range(count)]
        found = {item[0]: item[7] for item in self.page.get_images(full=True)}
        self.xrefs = [int(xref) for xref in xrefs]
        self.names = [found[xref] for xref in xrefs]
        return self

    def add_resource(self, name, xref):
        kind, value = self.doc.xref_get_key(self.page.xref, 'Resources')
        if kind == 'xref':
            owner = int(value.split()[0])
            self.doc.xref_set_key(owner, 'XObject/' + name, '%d 0 R' % xref)
        else:
            self.doc.xref_set_key(self.page.xref,
                                  'Resources/XObject/' + name,
                                  '%d 0 R' % xref)

    def form(self, stream, *, bbox=(0, 0, 500, 500), name='F1', matrix=None):
        xref = self.doc.get_new_xref()
        parts = ['<< /Type /XObject /Subtype /Form /BBox [%s]'
                 % ' '.join(str(v) for v in bbox)]
        if matrix is not None:
            parts.append('/Matrix [%s]' % ' '.join(str(v) for v in matrix))
        parts.append('>>')
        self.doc.update_object(xref, ' '.join(parts))
        self.doc.update_stream(xref, stream.encode('latin1'), compress=True)
        self.add_resource(name, xref)
        return xref

    def content(self, text):
        xref = self.doc.get_new_xref()
        self.doc.update_object(xref, '<<>>')
        self.doc.update_stream(xref, text.encode('latin1'), compress=True)
        self.doc.xref_set_key(self.page.xref, 'Contents', '%d 0 R' % xref)

    def save(self, name):
        path = self.tmp_path / name
        self.doc.save(str(path))
        self.doc.close()
        self.doc = None
        return path


@pytest.fixture()
def mini(fitz, tmp_path):
    return MiniPdf(fitz, tmp_path)


def _poly(points, close=True):
    text = ' '.join('%s %s %s' % (x, y, 'm' if i == 0 else 'l')
                    for i, (x, y) in enumerate(points))
    return text + (' h' if close else '')


def _place(name, width, height, x, y):
    return 'q %s 0 0 %s %s %s cm /%s Do Q ' % (width, height, x, y, name)


def _clip(*paths, op='W'):
    return '%s %s n ' % (' '.join(paths), op)


def _lint(path):
    return dp.lint_pdf(str(path), geometry={'content_width_mm': CONTENT_WIDTH_MM})


def _warning(page, image, width_pt):
    return {'page': page, 'image': image,
            'width_mm': round(width_pt / dp.PT_PER_MM, 2),
            'content_width_mm': CONTENT_WIDTH_MM}


def _walk(path):
    fitz = dp._fitz()
    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        draws = walker.walk()
        return raw, draws, walker, dp._effective_image_boxes(page, raw)


def _raster_bbox(path):
    fitz = dp._fitz()
    with fitz.open(str(path)) as doc:
        pix = doc[0].get_pixmap(dpi=72, alpha=False, colorspace=fitz.csRGB)
    samples = pix.samples
    xs, ys = [], []
    for y in range(pix.height):
        base = y * pix.width * 3
        for x in range(pix.width):
            off = base + x * 3
            if (samples[off] < 245 or samples[off + 1] < 245
                    or samples[off + 2] < 245):
                xs.append(x)
                ys.append(y)
    assert xs
    return (min(xs), min(ys), max(xs) + 1, max(ys) + 1)


# ------------------------------------------------ pure validation/decomposition
def test_simple_clip_normalizes_repeats_and_exact_collinear_vertices():
    raw = [(80, 80), (260, 80), (260, 80), (520, 80), (520, 80),
           (520, 200), (240, 200), (240, 430), (80, 430), (80, 80)]
    charged = []
    normalized = dp._geom_as_simple_clip(raw, charged.append)
    assert len(normalized) == 6
    assert sum(charged) > 0
    assert dp._geom_signed_area2(normalized) > 0
    reverse = dp._geom_as_simple_clip(list(reversed(raw)))
    assert dp._geom_signed_area2(reverse) > 0
    assert abs(dp._geom_signed_area2(normalized)) == pytest.approx(
        abs(dp._geom_signed_area2(reverse)), abs=1e-6)
    # PDF closepath semantics: an unclosed three-point list is a triangle,
    # not a self-intersecting path requiring rejection.
    assert len(dp._geom_as_simple_clip([(0, 0), (10, 0), (10, 10)])) == 3


@pytest.mark.parametrize('points', [
    [(100, 100), (400, 300), (100, 500), (300, 150), (400, 500)],
    [(0, 0), (10, 10), (0, 10), (10, 0)],
    [(0, 0), (10, 0), (10, 10), (5, 5), (10, 10), (0, 10)],
], ids=['pentagram', 'bowtie', 'repeated-midpoint'])
def test_simple_clip_rejects_self_intersection_and_touching(points):
    with pytest.raises(dp._UnsupportedImageGeometry):
        dp._geom_as_simple_clip(points)
    with pytest.raises(dp._UnsupportedImageGeometry):
        dp._geom_triangulate_simple(dp._geom_as_simple_clip(points))


def test_simple_clip_rejects_reversal_and_numeric_uncertainty():
    with pytest.raises(dp._UnsupportedImageGeometry, match='collinear'):
        dp._geom_as_simple_clip([(0, 0), (10, 0), (5, 0), (5, 10)])
    with pytest.raises(dp._UnsupportedImageGeometry, match='uncertain|no provable'):
        dp._geom_as_simple_clip([(0, 0), (100, 0), (100, 100),
                                 (50, 1e-9), (0, 100)])
    with pytest.raises(dp._UnsupportedImageGeometry):
        dp._geom_as_simple_clip([(0, 0), (float('nan'), 1), (1, 1)])


def _rotate(points, degrees, sx=1.0, sy=1.0, tx=0.0, ty=0.0):
    angle = math.radians(degrees)
    co, si = math.cos(angle), math.sin(angle)
    return [(sx * (co * x - si * y) + tx, sy * (si * x + co * y) + ty)
            for x, y in points]


def _oracle_area2(points):
    return sum(x1 * y2 - y1 * x2 for (x1, y1), (x2, y2)
               in zip(points, points[1:] + points[:1]))


@pytest.mark.parametrize('name,base,degrees,cw', [
    ('L', [(50, 50), (450, 50), (450, 250), (200, 250), (200, 500), (50, 500)], 0, False),
    ('U', [(50, 50), (500, 50), (500, 500), (380, 500), (380, 180),
           (170, 180), (170, 500), (50, 500)], 37, False),
    ('comb', [(40, 40), (540, 40), (540, 400), (475, 400), (475, 150),
              (410, 150), (410, 400), (345, 400), (345, 150), (280, 150),
              (280, 400), (215, 400), (215, 150), (150, 150), (150, 400),
              (40, 400)], -123, True),
])
def test_triangulation_covers_concave_shapes_in_any_orientation(name, base, degrees, cw):
    points = _rotate(base, degrees, 0.9, 1.1, 80.0, -900.0)
    if cw:
        points = list(reversed(points))
    charged = []
    normalized = dp._geom_as_simple_clip(points, charged.append)
    triangles = dp._geom_triangulate_simple(normalized, charged.append)
    assert len(triangles) == len(normalized) - 2
    assert sum(charged) > len(normalized)
    assert sum(abs(_oracle_area2(tri)) for tri in triangles) / 2 == pytest.approx(
        abs(_oracle_area2(points)) / 2, rel=1e-8)
    vertices = [p for tri in triangles for p in tri]
    assert min(p[0] for p in vertices) == pytest.approx(min(p[0] for p in points))
    assert max(p[0] for p in vertices) == pytest.approx(max(p[0] for p in points))
    assert min(p[1] for p in vertices) == pytest.approx(min(p[1] for p in points))
    assert max(p[1] for p in vertices) == pytest.approx(max(p[1] for p in points))
    assert all(len(tri) == 3 for tri in triangles)


def test_conservative_intersection_keeps_positive_thin_overlap():
    subject = [(0.0, 0.0), (100.0, 0.0), (100.0, 1e-10), (0.0, 1e-10)]
    clip = [(-10.0, -10.0), (110.0, -10.0), (110.0, 10.0), (-10.0, 10.0)]
    assert dp._geom_intersect(subject, clip) == []  # legacy threshold
    visible = dp._geom_intersect_keep(subject, clip)
    assert len(visible) >= 3
    xs = [p[0] for p in visible]
    ys = [p[1] for p in visible]
    assert max(xs) - min(xs) == pytest.approx(100.0)
    assert max(ys) - min(ys) > 0.0
    with pytest.raises(dp._UnsupportedImageGeometry, match='uncertain clip operand'):
        dp._geom_intersect_keep(subject, [(0, 0), (1, 0), (2, 0)])


# ------------------------------------------------------------- real PDF checks
def test_nonconvex_clip_inside_page_suppresses_raw_overflow_warning(mini, fitz):
    mini.start()
    mini.content('q ' + _clip(_poly(NARROW_L))
                 + _place(mini.names[0], 500, 500, 150, 60) + 'Q')
    path = mini.save('p56_narrow.pdf')
    raw, draws, walker, effective = _walk(path)
    assert raw[0][2] - raw[0][0] == pytest.approx(500.0)
    assert raw[0][2] > PAGE_W
    assert effective[0][2] - effective[0][0] == pytest.approx(240.0, abs=1e-5)
    assert draws[0]['effective_bbox'] != 'fallback'
    assert walker._active_geometry_vertices == 0
    assert walker._peak_geometry_vertices > 0 and walker._geometry_work_units > 0
    rendered = _raster_bbox(path)
    assert rendered[0] == pytest.approx(180, abs=1.5)
    assert rendered[2] - rendered[0] == pytest.approx(240, abs=1.5)
    report = _lint(path)
    assert report['image_over_width'] == []
    assert report['blank_pages'] == []
    assert [row['image_count'] for row in report['pages']] == [1]
    assert report['pages'][0]['blank'] is False


def test_nonconvex_clip_still_too_wide_reports_effective_width(mini):
    mini.start()
    mini.content('q ' + _clip(_poly(WIDE_L))
                 + _place(mini.names[0], 620, 460, 20, 40) + 'Q')
    path = mini.save('p56_wide.pdf')
    raw, draws, walker, effective = _walk(path)
    assert raw[0][2] - raw[0][0] == pytest.approx(620.0)
    width = effective[0][2] - effective[0][0]
    assert width == pytest.approx(440.0, abs=1e-5)
    assert width > CONTENT_WIDTH_PT + dp.WIDTH_TOLERANCE_PT
    assert draws[0]['effective_bbox'] != 'fallback'
    assert walker._active_geometry_vertices == 0
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 0, 440.0)]
    assert report['image_over_width'][0]['width_mm'] != round(620.0 / dp.PT_PER_MM, 2)


def test_unclipped_wide_image_still_reports_raw_width(mini):
    mini.start()
    mini.content(_place(mini.names[0], 480, 360, 70, 120))
    path = mini.save('p56_unclipped.pdf')
    raw, draws, walker, effective = _walk(path)
    assert raw[0][2] - raw[0][0] == pytest.approx(480.0)
    assert effective == pytest.approx(raw, abs=1e-6)
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 0, 480.0)]
    assert report['pages'][0]['image_count'] == 1
    assert report['pages'][0]['blank'] is False


def test_right_aligned_nonconvex_clip_within_text_width_is_silent(mini):
    mini.start()
    mini.content('q ' + _clip(_poly(RIGHT_L))
                 + _place(mini.names[0], 450, 420, 120, 60) + 'Q')
    path = mini.save('p56_right.pdf')
    raw, draws, walker, effective = _walk(path)
    assert raw[0][2] - raw[0][0] == pytest.approx(450.0)
    assert effective[0][2] - effective[0][0] == pytest.approx(300.0, abs=1e-5)
    assert effective[0][2] == pytest.approx(570.0, abs=1e-5)
    assert effective[0][2] > CONTENT_WIDTH_PT
    report = _lint(path)
    assert report['image_over_width'] == []
    assert all(issue['code'] != 'image-over-width' for issue in report['issues'])
    assert report['pages'][0]['image_count'] == 1
    assert report['pages'][0]['blank'] is False


@pytest.mark.parametrize('op', ['W', 'W*'])
def test_simple_polygon_nonzero_and_evenodd_operators_agree(mini, op):
    mini.start()
    mini.content('q ' + _clip(_poly(WIDE_L), op=op)
                 + _place(mini.names[0], 620, 460, 20, 40) + 'Q')
    path = mini.save('p56_op_%s.pdf' % op.replace('*', 'star'))
    _raw, draws, walker, effective = _walk(path)
    assert effective[0][2] - effective[0][0] == pytest.approx(440.0, abs=1e-5)
    rendered = _raster_bbox(path)
    assert rendered[0] == pytest.approx(80, abs=1.5)
    assert rendered[2] - rendered[0] == pytest.approx(440, abs=1.5)
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 0, 440.0)]
    assert walker._active_geometry_vertices == 0


def test_q_pop_restores_outer_nonconvex_region_and_scopes_do_not_mix(mini):
    mini.start(count=3)
    child = [(100, 220), (220, 220), (220, 280),
             (160, 280), (160, 380), (100, 380)]
    text = ('q ' + _clip(_poly(WIDE_L))
            + 'q ' + _clip(_poly(child))
            + _place(mini.names[0], 620, 460, 20, 40) + 'Q '
            + _place(mini.names[1], 620, 460, 20, 40) + 'Q '
            + _place(mini.names[2], 450, 300, 100, 500))
    mini.content(text)
    path = mini.save('p56_restore.pdf')
    raw, draws, walker, effective = _walk(path)
    assert [d['xref'] for d in draws] == mini.xrefs
    assert len({d['xref'] for d in draws}) == 3
    widths = [box[2] - box[0] for box in effective]
    assert widths == pytest.approx([120.0, 440.0, 450.0], abs=1e-5)
    assert walker._active_geometry_vertices == 0
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 1, 440.0),
                                          _warning(1, 2, 450.0)]
    assert report['pages'][0]['image_count'] == 3


def _c_clip(left, right, lower=60, upper=260, spine=180):
    # Concave C: left spine plus upper and lower arms opening to the right.
    return [(left, lower), (right, lower), (right, lower + 80),
            (spine, lower + 80), (spine, lower + 110), (right, lower + 110),
            (right, upper), (left, upper)]


@pytest.mark.parametrize('left,right,warn', [(100, 390, False), (80, 500, True)],
                         ids=['nested-silent-290pt', 'nested-warn-420pt'])
def test_two_successive_concave_clips_build_region_and_q_restores_parent(
        mini, left, right, warn):
    mini.start(count=3)
    inner = _c_clip(left, right)
    # outer width 440 pt; inner intersection width (right-left) pt.
    expected_widths = [440.0, float(right - left), 440.0]
    text = ('q ' + _clip(_poly(WIDE_L))
            + _place(mini.names[0], 620, 460, 20, 40) + ' '
            + 'q ' + _clip(_poly(inner))
            + 'q ' + _clip(_poly(inner))  # repeated concave clip on saved region
            + _place(mini.names[1], 620, 460, 20, 40) + ' Q Q '
            + _place(mini.names[2], 620, 460, 20, 40) + 'Q')
    mini.content(text)
    path = mini.save('p56_nested_%d.pdf' % right)
    raw, draws, walker, effective = _walk(path)
    assert len(raw) == len(draws) == len(effective) == 3
    widths = [box[2] - box[0] for box in effective]
    assert widths == pytest.approx(expected_widths, abs=1e-5)
    assert all(d['effective_bbox'] != 'fallback' for d in draws)
    assert walker._active_geometry_vertices == 0
    assert walker._peak_geometry_vertices > 40
    # The repeated identical concave clip still performs charged intersections.
    assert walker._geometry_work_units > 500
    assert all(abs(box[2] - box[0]) == pytest.approx(w, abs=1e-5)
               for box, w in zip(effective, expected_widths))
    report = _lint(path)
    # The outer region in every case is 440 pt, which is wider than 146.51 mm
    # (415.05 pt + 1 pt tolerance). The inner repeat is only wider if requested.
    expected_warnings = [_warning(1, 0, 440.0), _warning(1, 2, 440.0)]
    if warn:
        expected_warnings = [_warning(1, 0, 440.0), _warning(1, 1, 420.0),
                             _warning(1, 2, 440.0)]
    assert report['image_over_width'] == expected_warnings
    assert report['pages'][0]['image_count'] == 3
    assert report['pages'][0]['blank'] is False


def test_complex_scope_closes_before_unclipped_image_uses_root(mini):
    mini.start(count=2)
    mini.content('q ' + _clip(_poly(NARROW_L))
                 + _place(mini.names[0], 500, 500, 150, 60) + 'Q '
                 + _place(mini.names[1], 480, 300, 70, 120))
    path = mini.save('p56_close.pdf')
    _raw, draws, walker, effective = _walk(path)
    assert [round(box[2] - box[0], 6) for box in effective] == [240.0, 480.0]
    assert walker._active_geometry_vertices == 0
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 1, 480.0)]


def test_shared_form_intersects_owned_region_and_does_not_mutate_parent(mini):
    mini.start()
    mini.form('q 600 0 0 600 -50 -50 cm /' + mini.names[0] + ' Do Q')
    child = [(100, 220), (220, 220), (220, 280),
             (160, 280), (160, 380), (100, 380)]
    text = ('q ' + _clip(_poly(WIDE_L)) + '/F1 Do '
            + 'q ' + _clip(_poly(child)) + '/F1 Do Q '
            + '/F1 Do Q')
    mini.content(text)
    path = mini.save('p56_shared_form.pdf')
    raw, draws, walker, effective = _walk(path)
    assert len(raw) == 3 and len(draws) == 3
    widths = [box[2] - box[0] for box in effective]
    assert widths == pytest.approx([420.0, 120.0, 420.0], abs=1e-5)
    assert len(walker._token_cache) == 1
    assert walker._lexical_scans == 2  # page plus shared Form once
    assert walker._active_geometry_vertices == 0
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 0, 420.0),
                                          _warning(1, 2, 420.0)]
    assert report['pages'][0]['image_count'] == 3


def test_nested_shared_forms_intersect_owned_regions_and_release_all_refs(mini, fitz):
    mini.start(count=2)
    leaf = 'q 500 0 0 500 -40 -40 cm /' + mini.names[1] + ' Do Q'
    mini.form(leaf, bbox=(0, 0, 400, 600), name='F2')
    # No own Resources: both Form lookups inherit the page's indirect ones.
    mini.form('q /F2 Do Q /F2 Do q /F2 Do Q', bbox=(0, 0, 400, 600), name='F1')
    mini.content('q ' + _clip(_poly(WIDE_L)) + '/F1 Do '
                 + _place(mini.names[0], 620, 460, 20, 40) + 'Q')
    path = mini.save('p56_nested_forms.pdf')
    raw, draws, walker, effective = _walk(path)
    assert len(raw) == len(draws) == len(effective) == 4
    widths = [box[2] - box[0] for box in effective]
    # Three leaf draws are cut by the outer nonconvex region and both Form
    # boxes to x=80..400. After the Forms return, the page draw still sees
    # only the parent nonconvex region x=80..520, not a narrowed child region.
    assert widths == pytest.approx([320.0, 320.0, 320.0, 440.0], abs=1e-5)
    assert [d['xref'] for d in draws] == [mini.xrefs[1]] * 3 + [mini.xrefs[0]]
    assert all(d['effective_bbox'] != 'fallback' for d in draws)
    assert len(walker._token_cache) == 2  # outer and leaf, each lexical once
    assert walker._active_geometry_vertices == 0
    assert walker._geometry_vertices_released > walker._peak_geometry_vertices > 0
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 3, 440.0)]
    assert report['pages'][0]['image_count'] == 4
    assert report['pages'][0]['blank'] is False


@pytest.mark.parametrize('transform', [
    ('rotate30', '0.8660254037844387 0.5 -0.5 0.8660254037844387 20 180'),
    ('flipx', '-1 0 0 1 650 0'),
    ('scale', '1.2 0 0 1.2 0 0'),
], ids=['rotate', 'flip', 'scale'])
def test_nonconvex_clip_under_rotation_flip_and_scale_matches_renderer(mini, transform):
    name, matrix = transform
    mini.start()
    mini.content('q %s cm ' % matrix + _clip(_poly(WIDE_L))
                 + _place(mini.names[0], 620, 460, 20, 40) + 'Q')
    path = mini.save('p56_transform_%s.pdf' % name)
    _raw, draws, walker, effective = _walk(path)
    box = effective[0]
    width = box[2] - box[0]
    assert draws[0]['effective_bbox'] != 'fallback'
    assert width > CONTENT_WIDTH_PT + dp.WIDTH_TOLERANCE_PT
    rendered = _raster_bbox(path)
    assert rendered[0] == pytest.approx(box[0], abs=1.6)
    assert rendered[2] == pytest.approx(box[2], abs=1.6)
    assert rendered[2] - rendered[0] == pytest.approx(width, abs=1.8)
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 0, width)]
    assert walker._active_geometry_vertices == 0


@pytest.mark.parametrize('shape,op', [
    ('100 100 m 400 300 l 100 500 l 300 150 l 400 500 l h', 'W'),
    ('100 100 m 400 300 l 100 500 l 300 150 l 400 500 l h', 'W*'),
    ('80 80 460 420 re 160 160 120 120 re', 'W*'),
    ('80 100 m 520 100 l 500 320 320 520 260 180 c h', 'W'),
], ids=['star-nonzero', 'star-evenodd', 'hole-multisubpath', 'curve'])
def test_unsupported_clip_shapes_fall_back_to_raw_warning(mini, shape, op):
    mini.start()
    mini.content('q ' + shape + ' ' + op + ' n '
                 + _place(mini.names[0], 480, 360, 70, 120) + 'Q')
    path = mini.save('p56_unsupported_%s_%s.pdf' % (op.replace('*', 'e'), shape[:2]))
    raw, draws, walker, effective = _walk(path)
    assert draws[0]['effective_bbox'] == 'fallback'
    assert effective == pytest.approx(raw, abs=1e-6)
    assert walker._active_geometry_vertices == 0
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 0, 480.0)]
    assert report['pages'][0]['image_count'] == 1


@pytest.mark.parametrize('body', [
    'q m W n ' + 'PLACE' + ' Q',
    'q 10 cm W n ' + 'PLACE' + ' Q',
    'q 20 20 m l W n ' + 'PLACE' + ' Q',
], ids=['missing-path-operands', 'bad-cm', 'bad-l'])
def test_malformed_clip_stream_does_not_break_lint(mini, fitz, body):
    mini.start()
    placement = _place(mini.names[0], 480, 360, 70, 120)
    mini.content(body.replace('PLACE', placement))
    path = mini.save('p56_malformed_%d.pdf' % len(body))
    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry):
            walker.walk()
        assert walker.draws == []
        assert walker._active_geometry_vertices == 0
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 0, raw[0][2] - raw[0][0])]
    assert report['pages'][0]['image_count'] == 1


# ------------------------------------------------------- cumulative geometry budgets
def test_nonconvex_active_vertex_exact_boundary_and_failed_cleanup(mini, fitz, monkeypatch):
    mini.start()
    mini.content('q ' + _clip(_poly(NARROW_L))
                 + _place(mini.names[0], 500, 500, 150, 60) + 'Q')
    path = mini.save('p56_active_budget.pdf')
    raw, draws, baseline, effective = _walk(path)
    peak = baseline._peak_geometry_vertices
    work = baseline._geometry_work_units
    assert peak > 12 and work > 100
    assert baseline._active_geometry_vertices == 0
    with monkeypatch.context() as patch:
        patch.setattr(dp, '_MAX_GEOM_ACTIVE_VERTICES', peak)
        _r, good, walker, eff = _walk(path)
        assert len(good) == 1 and walker._peak_geometry_vertices == peak
        assert eff[0][2] - eff[0][0] == pytest.approx(240.0, abs=1e-5)
        assert walker._active_geometry_vertices == 0
    with monkeypatch.context() as patch:
        patch.setattr(dp, '_MAX_GEOM_ACTIVE_VERTICES', peak - 1)
        with fitz.open(str(path)) as doc:
            page = doc[0]
            bad = dp._ImageClipWalker(doc, page)
            with pytest.raises(dp._UnsupportedImageGeometry,
                               match='active geometry vertex budget'):
                bad.walk()
            assert bad._active_geometry_vertices == 0
            assert 0 < bad._geometry_work_units < work  # early abort, charged work kept
            assert bad._geometry_vertices_released > 0  # cumulative releases include temp reservations
            assert dp._effective_image_boxes(page, dp._image_boxes(page)) == pytest.approx(
                dp._image_boxes(page), abs=1e-6)
    report = _lint(path)
    assert report['image_over_width'] == []  # active budget restored: real effective width 240


def test_nonconvex_work_exact_boundary_cumulative_and_failed_cleanup(mini, fitz, monkeypatch):
    mini.start()
    mini.content('q ' + _clip(_poly(NARROW_L))
                 + _place(mini.names[0], 500, 500, 150, 60) + 'Q')
    path = mini.save('p56_work_budget.pdf')
    raw, draws, baseline, effective = _walk(path)
    cost = baseline._geometry_work_units
    assert cost > 0
    with monkeypatch.context() as patch:
        patch.setattr(dp, '_MAX_GEOM_GEOMETRY_WORK', cost)
        _r, good, walker, eff = _walk(path)
        assert walker._geometry_work_units == cost
        assert walker._active_geometry_vertices == 0
        assert eff[0][2] - eff[0][0] == pytest.approx(240.0, abs=1e-5)
    with monkeypatch.context() as patch:
        patch.setattr(dp, '_MAX_GEOM_GEOMETRY_WORK', cost - 1)
        with fitz.open(str(path)) as doc:
            page = doc[0]
            bad = dp._ImageClipWalker(doc, page)
            with pytest.raises(dp._UnsupportedImageGeometry,
                               match='geometry work budget'):
                bad.walk()
            assert bad._geometry_work_units == cost
            assert bad._active_geometry_vertices == 0
            assert bad.draws == []
            assert dp._effective_image_boxes(page, dp._image_boxes(page)) == pytest.approx(
                dp._image_boxes(page), abs=1e-6)
    report = _lint(path)
    assert report['image_over_width'] == []  # real visible width is 240 pt, not raw 500


def test_repeated_nonconvex_scopes_release_vertices_but_never_refund_work(
        mini, fitz, monkeypatch):
    mini.start()
    cycles = 12
    mini.content(('q ' + _clip(_poly(NARROW_L))
                  + _place(mini.names[0], 500, 500, 150, 60) + 'Q ') * cycles)
    path = mini.save('p56_churn.pdf')
    raw, draws, baseline, effective = _walk(path)
    assert len(draws) == cycles and len(effective) == cycles
    assert baseline._active_geometry_vertices == 0
    peak = baseline._peak_geometry_vertices
    total = baseline._geometry_work_units
    assert total > cycles * 100
    with monkeypatch.context() as patch:
        patch.setattr(dp, '_MAX_GEOM_ACTIVE_VERTICES', peak)
        _r, good, walker, eff = _walk(path)
        assert len(good) == cycles and walker._peak_geometry_vertices == peak
        assert walker._active_geometry_vertices == 0
        assert all(box[2] - box[0] == pytest.approx(240.0, abs=1e-5) for box in eff)
    with monkeypatch.context() as patch:
        patch.setattr(dp, '_MAX_GEOM_GEOMETRY_WORK', total - 1)
        with fitz.open(str(path)) as doc:
            bad = dp._ImageClipWalker(doc, doc[0])
            with pytest.raises(dp._UnsupportedImageGeometry,
                               match='geometry work budget'):
                bad.walk()
            assert bad._geometry_work_units >= total
            assert bad._active_geometry_vertices == 0
    report = _lint(path)
    assert report['image_over_width'] == []  # all twelve effective widths 240 pt
    assert report['pages'][0]['image_count'] == cycles


def _comb(teeth):
    points = [(40, 40), (540, 40), (540, 700)]
    count = teeth * 2
    for index in range(1, count):
        x = 540 - 500 * index / count
        y = 700 if index % 2 == 0 else 400
        points.append((x, y))
    points.append((40, 400))
    return points


def test_many_concavities_default_work_overrun_falls_back_whole_page(mini, fitz):
    mini.start(count=2)
    comb = _comb(120)
    assert len(comb) == 243
    mini.content('q ' + _clip(_poly(NARROW_L)) + _place(mini.names[0], 500, 500, 150, 60) + 'Q '
                 + 'q ' + _clip(_poly(comb)) + _place(mini.names[1], 560, 620, 17, 80) + 'Q')
    path = mini.save('p56_comb_overrun.pdf')
    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        assert len(raw) == 2
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry,
                           match='geometry work budget'):
            walker.walk()
        assert walker._geometry_work_units > dp._MAX_GEOM_GEOMETRY_WORK == 65536
        assert walker._active_geometry_vertices == 0
        assert len(walker.draws) == 1  # second never emitted as a truncated record
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 0, 500.0),
                                          _warning(1, 1, 560.0)]
    assert report['pages'][0]['image_count'] == 2


def test_owned_form_region_released_when_token_cache_fails(mini, fitz, monkeypatch):
    mini.start()
    mini.form('q 600 0 0 600 -50 -50 cm /' + mini.names[0] + ' Do Q')
    mini.content('q ' + _clip(_poly(WIDE_L)) + '/F1 Do Q')
    path = mini.save('p56_form_cache_fail.pdf')
    raw0, draws0, baseline, eff0 = _walk(path)
    assert len(draws0) == 1 and eff0[0][2] - eff0[0][0] == pytest.approx(420.0, abs=1e-5)
    assert baseline._cache_entries >= 4
    with monkeypatch.context() as patch:
        patch.setattr(dp, '_MAX_GEOM_CACHE_ENTRIES', 2)
        with fitz.open(str(path)) as doc:
            page = doc[0]
            raw = dp._image_boxes(page)
            bad = dp._ImageClipWalker(doc, page)
            with pytest.raises(dp._UnsupportedImageGeometry, match='cache entry budget'):
                bad.walk()
            assert bad._active_geometry_vertices == 0
            assert bad.draws == []
            assert len(bad._token_cache) == 0
            assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 0, 420.0)]


def test_owned_form_region_released_when_child_stream_fails(mini, fitz):
    mini.start()
    # MuPDF tolerates the extra Q and reports the image; our stricter walker
    # raises after recording a diagnostic draw. Wrapper must raw-fallback entire page.
    mini.form('q 600 0 0 600 -50 -50 cm /' + mini.names[0] + ' Do Q Q',
              bbox=(0, 0, 500, 500))
    mini.content('q ' + _clip(_poly(WIDE_L)) + '/F1 Do Q')
    path = mini.save('p56_form_child_fail.pdf')
    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        assert len(raw) == 1
        bad = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match='unbalanced Q'):
            bad.walk()
        assert bad._active_geometry_vertices == 0
        assert len(bad.draws) == 1  # diagnostic partial is never emitted by wrapper
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    report = _lint(path)
    assert report['image_over_width'] == [_warning(1, 0, 600.0)]


def test_nonconvex_output_schema_keeps_original_lint_keys_and_count_semantics(mini):
    mini.start()
    mini.content('q ' + _clip(_poly(WIDE_L))
                 + _place(mini.names[0], 620, 460, 20, 40) + 'Q')
    path = mini.save('p56_schema.pdf')
    report = _lint(path)
    assert set(report) == {'page_count', 'min_fill', 'content_width_mm', 'pages',
                           'sparse_pages', 'blank_pages', 'image_over_width',
                           'table_split', 'orphan_last', 'issues'}
    assert set(report['pages'][0]) == {'page', 'fill_ratio', 'ink_ratio', 'text_chars',
                                       'block_count', 'image_count', 'last_line', 'blank'}
    assert report['image_over_width'] == [_warning(1, 0, 440.0)]
    assert report['content_width_mm'] == CONTENT_WIDTH_MM
    assert dp.WIDTH_TOLERANCE_PT == 1.0
