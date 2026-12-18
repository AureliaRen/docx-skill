# -*- coding: utf-8 -*-
"""Resource-budget regressions for the preview clipping interpreter.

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


def _assert_kept_non_width_fields(report, warnings, image_count=1):
    assert report["image_over_width"] == warnings
    assert report["pages"][0]["image_count"] == image_count
    assert report["pages"][0]["blank"] is False
    assert 1 not in report["blank_pages"]
    assert set(report["pages"][0]) == {
        "page", "fill_ratio", "ink_ratio", "text_chars", "block_count",
        "image_count", "last_line", "blank"}


def _raw_fallback_lint(path):
    report = lint(path)
    expected = [{"page": 1, "image": 0, "width_mm": 158.75,
                 "content_width_mm": CONTENT_WIDTH_MM}]
    _assert_kept_non_width_fields(report, expected)
    issues = [item for item in report["issues"] if item["code"] == "image-over-width"]
    assert len(issues) == 1
    assert issues[0]["severity"] == "error"
    assert "158.8 mm" in issues[0]["detail"]


def test_repeated_opaque_form_is_lexed_once_and_keeps_visible_width(mini, fitz):
    mini.start()
    literal = "(" + "A" * (1024 * 1024) + ")"
    form_xref = mini.add_form(literal, name="Fslow", bbox=(0, 0, 200, 200))
    page_content = _clipped_image_ops(mini) + "/Fslow Do " * 100
    mini.content(page_content)
    path = mini.save("opaque_repeat_100.pdf")

    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        draws = walker.walk()
        assert walker._lexical_scans == 2
        assert walker._cached_form_tokens == 1
        assert list(walker._token_cache) == [form_xref]
        assert len(walker._token_cache[form_xref]) == 1
        assert walker._scan_units == len(page_content) + len(literal)
        assert walker._tokens_seen == 320
        assert draws[0]["xref"] == page.get_images(full=True)[0][0]
        assert raw[0][2] - raw[0][0] == pytest.approx(RAW_WIDTH_PT, abs=0.03)
        effective = dp._effective_image_boxes(page, raw)
        assert effective[0][2] - effective[0][0] == pytest.approx(
            VISIBLE_WIDTH_PT, abs=0.03)
        assert draws[0]["effective_bbox"] != "fallback"

        # A second walker on the same document (and a second document) starts
        # with an empty cache; lexical state is never kept on the document.
        other = dp._ImageClipWalker(doc, page)
        assert other._token_cache == {}
        other.walk()
        assert other._lexical_scans == walker._lexical_scans == 2
        assert other._scan_units == walker._scan_units
        assert other._token_cache is not walker._token_cache
        assert len(walker._token_cache[form_xref]) == 1
    with fitz.open(str(path)) as second_doc:
        reopened = dp._ImageClipWalker(second_doc, second_doc[0])
        reopened.walk()
        assert reopened._lexical_scans == 2
        assert reopened._cached_form_tokens == 1
        assert reopened._scan_units == walker._scan_units
        assert reopened._token_cache is not walker._token_cache
    report = lint(path)
    _assert_kept_non_width_fields(report, [])
    assert not [item for item in report["issues"] if item["code"] == "image-over-width"]


def test_default_scan_budget_stops_large_literal_and_falls_back_to_raw(mini, fitz):
    mini.start()
    literal = "(" + "B" * (dp._MAX_GEOM_SCAN_UNITS + 1024) + ")"
    mini.add_form(literal, name="Fhuge", bbox=(0, 0, 200, 200))
    mini.content(_clipped_image_ops(mini) + "/Fhuge Do")
    path = mini.save("oversized_literal.pdf")

    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="scan budget"):
            walker.walk()
        # This ASCII literal fixture crosses by one unit.  The charge is made
        # per lexer batch, so other token shapes can pass the limit by more.
        assert walker._scan_units == dp._MAX_GEOM_SCAN_UNITS + 1
        assert walker._lexical_scans == 2
        assert walker._cached_form_tokens == 0
        assert walker._token_cache == {}
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    _raw_fallback_lint(path)


@pytest.mark.parametrize(
    "form_content, overrun",
    [
        ("(\\A) (" + "C" * 100000 + ")", 2),
        ("<" + "A" * 8192 + "> (" + "D" * 100000 + ")", 4096),
    ],
    ids=["escaped-pair-overshoots-by-2", "hex-block-overshoots-by-4096"],
)
def test_scan_charge_granularity_overshoots_then_stops_and_falls_back(
        mini, fitz, form_content, overrun):
    """A batch charge may overshoot; lint must stop there and use raw boxes."""
    limit = dp._MAX_GEOM_SCAN_UNITS
    full_form_charge = _charged_tokens(form_content.encode("ascii"))[1]
    assert full_form_charge > overrun
    mini.start()
    form_xref = mini.add_form(form_content, name="Fedge", bbox=(0, 0, 200, 200))
    head = _clipped_image_ops(mini)
    tail = "/Fedge Do"
    base_charge = _charged_tokens((head + tail).encode("latin1"))[1]
    padding = limit - 1 - base_charge
    assert padding > 0
    page_content = head + " " * padding + tail
    assert _charged_tokens(page_content.encode("latin1"))[1] == limit - 1
    mini.content(page_content)
    path = mini.save("scan_granularity_%d.pdf" % overrun)

    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="scan budget"):
            walker.walk()
        # The first batch that crosses the limit is charged as a whole, then
        # scanning aborts.  The large trailing literal is never reached.
        assert walker._scan_units == limit + overrun
        assert walker._scan_units < limit + full_form_charge
        assert walker._lexical_scans == 2  # page and the attempted Form
        assert walker._cached_form_tokens == 0
        assert walker._token_cache == {}
        assert form_xref not in walker._token_cache
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    _raw_fallback_lint(path)


def _charged_tokens(data):
    charged = 0

    def charge(units):
        nonlocal charged
        charged += units

    tokens = list(dp._pdf_content_tokens(data, charge))
    return tokens, charged


def test_large_nested_containers_charge_examined_bytes_not_yielded_tokens(mini, fitz):
    inner = b" (literal Q /Im Do) % ignored /Do\n <4142> << /K [ (nested) ] >> 0 "
    nested_array = b"[" * 20000 + inner + b"]" * 20000
    nested_dict = b"<< /K " * 5000 + inner + b" >>" * 5000
    for data in (nested_array, nested_dict):
        tokens, charged = _charged_tokens(data)
        assert tokens == [("obj", None)]
        assert charged == len(data)

    # MuPDF's renderer overflows its own operand stack on the 20,000-level
    # lexer fixture above.  The real PDF instead uses a renderable depth with
    # a large opaque nested payload, so lint can still inspect the page.
    renderable_nested = b"[" * 64 + b"(" + b"A" * 131072 + b")" + b"]" * 64
    mini.start()
    form_xref = mini.add_form(renderable_nested.decode("ascii"), name="Fnested",
                              bbox=(0, 0, 700, 700))
    page_content = _clipped_image_ops(mini) + "/Fnested Do"
    mini.content(page_content)
    path = mini.save("nested_container.pdf")
    with fitz.open(str(path)) as doc:
        page = doc[0]
        walker = dp._ImageClipWalker(doc, page)
        draws = walker.walk()
        assert walker._lexical_scans == 2
        assert walker._cached_form_tokens == 1
        assert len(walker._token_cache[form_xref]) == 1
        assert walker._scan_units == len(page_content) + len(renderable_nested)
        assert draws[0]["effective_bbox"] != "fallback"
        assert len(dp._effective_image_boxes(page, dp._image_boxes(page))) == 1
    _assert_kept_non_width_fields(lint(path), [])


def test_default_form_token_cache_cap_rejects_creation_and_falls_back(mini, fitz):
    mini.start()
    count = dp._MAX_GEOM_FORM_TOKENS + 1
    form_xref = mini.add_form("true " * count, name="Fmany", bbox=(0, 0, 700, 700))
    mini.content(_clipped_image_ops(mini) + "/Fmany Do")
    path = mini.save("form_token_cache_cap.pdf")

    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="form token cache budget"):
            walker.walk()
        assert walker._cached_form_tokens == dp._MAX_GEOM_FORM_TOKENS
        assert walker._lexical_scans == 2
        assert form_xref not in walker._token_cache
        assert walker._scan_units <= dp._MAX_GEOM_SCAN_UNITS + 1
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    _raw_fallback_lint(path)


def test_total_cached_token_budget_counts_new_forms_but_not_form_reentry(
        mini, fitz, monkeypatch):
    monkeypatch.setattr(dp, "_MAX_GEOM_FORM_TOKENS", 2)
    monkeypatch.setattr(dp, "_MAX_GEOM_CACHED_TOKENS", 3)
    mini.start()
    first = mini.add_form("true false", name="F1", bbox=(0, 0, 700, 700))
    second = mini.add_form("true false", name="F2", bbox=(0, 0, 700, 700))
    mini.content(_clipped_image_ops(mini) + "/F1 Do /F1 Do /F2 Do")
    path = mini.save("total_token_cache_budget.pdf")

    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="total cached token budget"):
            walker.walk()
        assert walker._lexical_scans == 3
        assert len(walker._token_cache[first]) == 2
        assert second not in walker._token_cache
        # Diagnostic charge is cumulative, not the number of published tokens.
        # It includes the two tokens tentatively consumed for rejected F2.
        assert walker._cached_form_tokens == 3
        assert sum(len(tokens) for tokens in walker._token_cache.values()) == 2
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    _raw_fallback_lint(path)


def test_failed_form_construction_stays_charged_but_is_not_published(mini, fitz):
    mini.start()
    good = mini.add_form("true false", name="Fgood", bbox=(0, 0, 700, 700))
    bad = mini.add_form(
        "true " * (dp._MAX_GEOM_FORM_TOKENS + 1), name="Fbad", bbox=(0, 0, 700, 700))
    mini.content(_clipped_image_ops(mini) + "/Fgood Do /Fgood Do /Fbad Do")
    path = mini.save("partially_built_form_not_published.pdf")

    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        with pytest.raises(dp._UnsupportedImageGeometry, match="form token cache budget"):
            walker.walk()
        retained = sum(len(tokens) for tokens in walker._token_cache.values())
        assert list(walker._token_cache) == [good]
        assert len(walker._token_cache[good]) == retained == 2
        assert bad not in walker._token_cache
        # The diagnostic counter records every charged token, including the
        # rejected construction.  Only the complete, published good Form counts
        # toward retained cache entries; retry/reentry does not add another charge.
        assert walker._cached_form_tokens == dp._MAX_GEOM_FORM_TOKENS + retained
        assert walker._cached_form_tokens - retained == 65536
        assert walker._lexical_scans == 3  # page, good Form, attempted bad Form
        assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    _raw_fallback_lint(path)


@pytest.mark.parametrize("depth, allowed", [(256, True), (257, False)],
                         ids=["q-256-within-budget", "q-257-over-budget"])
def test_q_state_stack_depth_is_bounded_with_raw_fallback(mini, fitz, depth, allowed):
    assert dp._MAX_GEOM_Q_DEPTH == 256
    mini.start()
    mini.content("q " * depth
                 + "0 0 200 500 re W n 450 0 0 400 20 200 cm /%s Do " % mini.names[0]
                 + "Q " * depth)
    path = mini.save("q_depth_%d.pdf" % depth)
    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        if allowed:
            draws = walker.walk()
            assert draws[0]["effective_bbox"] != "fallback"
            effective = dp._effective_image_boxes(page, raw)
            assert effective[0][2] - effective[0][0] == pytest.approx(
                VISIBLE_WIDTH_PT, abs=0.03)
        else:
            with pytest.raises(dp._UnsupportedImageGeometry,
                               match="graphics state nesting budget"):
                walker.walk()
            assert dp._effective_image_boxes(page, raw) == pytest.approx(raw, abs=1e-6)
    if allowed:
        _assert_kept_non_width_fields(lint(path), [])
    else:
        _raw_fallback_lint(path)


def test_cached_shared_form_rebinds_ctm_and_inherited_resources_per_call(mini, fitz):
    mini.start(colors=((190, 40, 50), (30, 170, 60)))
    images = mini.page.get_images(full=True)
    xref_a, xref_b = images[0][0], images[1][0]
    assert xref_a != xref_b
    # No Resources on Shared: the same cached `/Pic Do` token must resolve
    # against each caller's own resources on every execution.
    shared = mini.add_form(
        "q 500 0 0 200 -50 20 cm /Pic Do Q", bbox=(0, 0, 700, 300))
    resources_a = "<< /XObject << /Pic %d 0 R /Shared %d 0 R >> >>" % (xref_a, shared)
    resources_b = "<< /XObject << /Pic %d 0 R /Shared %d 0 R >> >>" % (xref_b, shared)
    form_a = mini.add_form("/Shared Do", name="FA", bbox=(0, 0, 700, 300),
                           resources=resources_a)
    form_b = mini.add_form("/Shared Do", name="FB", bbox=(0, 0, 700, 300),
                           matrix=(0.5, 0, 0, 0.5, 70, 80), resources=resources_b)
    mini.content("q 0 0 430 500 re W n /FA Do Q ",
                 "q 120 100 100 400 re W n /FB Do Q")
    path = mini.save("cached_shared_form_rebind.pdf")

    with fitz.open(str(path)) as doc:
        page = doc[0]
        raw = dp._image_boxes(page)
        walker = dp._ImageClipWalker(doc, page)
        draws = walker.walk()
        assert [draw["xref"] for draw in draws] == [xref_a, xref_b]
        assert len(walker._token_cache) == 3
        assert set(walker._token_cache) == {form_a, form_b, shared}
        assert walker._lexical_scans == 4  # page + FA + Shared + FB; reentry free
        assert walker._cached_form_tokens == sum(
            len(tokens) for tokens in walker._token_cache.values())
        raw_widths = [draw["raw_bbox"][2] - draw["raw_bbox"][0] for draw in draws]
        assert raw_widths == pytest.approx([500.0, 250.0], abs=0.05)
        effective = dp._effective_image_boxes(page, raw)
        widths = [box[2] - box[0] for box in effective]
        assert widths == pytest.approx([430.0, 100.0], abs=0.05)
        assert draws[0]["effective_bbox"] != "fallback"
        assert draws[1]["effective_bbox"] != "fallback"

    report = lint(path)
    expected = [{"page": 1, "image": 0, "width_mm": 151.69,
                 "content_width_mm": CONTENT_WIDTH_MM}]
    assert report["image_over_width"] == expected
    _assert_kept_non_width_fields(report, expected, image_count=2)


def test_stored_clip_polygon_growth_is_capped_without_touching_outer_state(monkeypatch):
    walker = dp._ImageClipWalker(None, None)
    page_rect = [(-100.0, -100.0), (100.0, -100.0), (100.0, 100.0), (-100.0, 100.0)]
    reach = 2.0 ** 0.5 * 100.0
    diamond = [(0.0, -reach), (reach, 0.0), (0.0, reach), (-reach, 0.0)]
    state = walker._state(dp._IDENTITY_MATRIX, page_rect)
    walker._apply_clip(state, [diamond], False, False)
    assert state["unknown"] is False and len(state["clip"]) == 8
    monkeypatch.setattr(dp, "_MAX_GEOM_CLIP_VERTICES", 7)
    saved_outer = list(state["clip"])
    inner = walker._copy_state(state)
    walker._apply_clip(inner, [diamond], False, False)
    assert inner["unknown"] is True
    assert len(inner["clip"]) <= dp._MAX_GEOM_CLIP_VERTICES
    assert state["clip"] == saved_outer and state["unknown"] is False
