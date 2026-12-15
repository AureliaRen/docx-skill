#!/usr/bin/env python3
# MIT License. Part of the Hermes docx skill.
r"""Health-check a .docx package and report issues as JSON.

Usage: docx_validate.py file.docx

Checks (health-check tier, NOT full XSD schema validation):
  - the file is a readable zip and python-docx can open it
  - required package parts exist ([Content_Types].xml, document.xml)
  - every relationship in every .rels file resolves to a part in the
    package (dangling image/hyperlink/etc. rels are reported; external
    targets such as hyperlinks are skipped)
  - r:embed / r:id references in document.xml resolve to relationships
  - embedded images are non-empty and start with known magic bytes
    (PNG/JPEG/GIF/BMP/TIFF/EMF/WMF/SVG); no PIL required
  - paragraph and run style ids referenced by the document exist in
    styles.xml
  - **structural sanity** of document.xml: a ``<w:drawing/>`` with neither
    ``wp:inline`` nor ``wp:anchor``, and a ``<w:p>`` / ``<w:tbl>`` sitting
    directly inside a ``<w:r>``.  Both make Word refuse the whole file while
    every reference in it still resolves, so the reference checks above cannot
    see them.  This is *not* XSD validation — it is only the two shapes that
    are cheap to detect and fatal in practice.
  - **OMML text that is a leftover LaTeX command**: an ``<m:t>`` whose whole
    text is one control sequence (``\eqno``, ``\textwidth``, ``\zzz``) —
    ``latex2mathml`` writes an unsupported command out as literal text instead
    of failing, and the formula renders showing the backslash.  Reported as
    ``omml_latex_residue`` (**warning**: Word opens these files, it merely
    draws the text, so this must not change ``ok`` or the exit code).  The
    scan is limited to ``m:t`` on purpose — a backslash in ``w:t`` is ordinary
    body text such as ``C:\Users\me`` — and a run must *equal* a command, not
    merely contain a backslash, so text-mode paths in ``m:t`` stay clean.
  - **OMML formulas with nothing inside them**: an ``<m:oMath>`` with **zero
    children**, where the source did have a formula.  ``latex2mathml`` turns
    ``\rule`` / ``\hspace`` and friends into ``<mspace>``, and
    ``MML2OMML.XSL`` has no template for it, so the whole math element comes
    out empty; Word then shows nothing (or an empty placeholder) at that spot.
    The conversion side has refused that whole family since P29, before it can
    become OMML, so this shape now only arrives from an older chain or a
    hand-built package - which is what the check is for.
    Reported as ``omml_empty_omath`` (**warning** for the same reason as the
    two OMML scans around it: Word opens the file — it merely draws a blank — so
    this must not move ``ok`` or the exit code).  It is a different question
    from the empty-*slot* scan below: that one is content inside a delimiter
    group, this one is the formula as a whole.

    All three OMML scans (the residue one above, this one, and the empty-slot
    one after it) walk the body **and** the other parts a document can carry
    a formula in: ``word/header*.xml``, ``word/footer*.xml``,
    ``word/footnotes.xml`` and ``word/endnotes.xml``.  A chapter formula in a
    running head is ordinary in a thesis and a formula in a footnote is
    ordinary everywhere, so a report that only opened ``word/document.xml``
    was answering a narrower question than the one its reader asks.  Parts
    are picked from the package's real member names, and a document without
    any of them is not scanned further - no issue, no ``count: 0`` noise.
  - **restricted run-property values** in every ``word/*.xml`` part: the
    enumerated children of ``<w:rPr>`` whose ``w:val`` comes from a closed
    value list.  Two severities, **decided by what Word 16.0 actually does with
    each value rather than by the schema** (see the comment block above
    ``_EFFECT_VALUES`` for the measurement table):
    ``invalid-run-property`` (**error**) for the ones that make Word refuse to
    open the file — ``w:highlight`` / ``w:vertAlign`` / ``w:effect`` — and
    ``nonstandard-run-property`` (**warning**) for ``w:u`` / ``w:color``,
    which Word opens happily and merely re-interprets.  A value outside the
    schema but tolerated by Word must not become an error: this report is
    consumed downstream, and a false error rejects a document that opens.
    The rule cuts both ways, so the tolerances are recorded too: ``w:vertAlign
    w:val="normal"`` opens (schema-illegal, so it is accepted) while
    ``w:effect w:val="ants"`` is **refused** (schema-legal, so it is an error).

  - **the application that last saved the package**: ``docProps/app.xml``'s
    ``<Application>``.  Word writes ``Microsoft Office Word``, WPS
    ``WPS Office_<version>_<GUID>``, LibreOffice ``LibreOffice/<version>$...``,
    and python-docx - this chain's own writer - carries the template's
    ``Microsoft Macintosh Word`` through unchanged, so the family test has to
    accept both Word spellings or it rejects this skill's own output.
    Anything outside the Word family reports ``renderer-not-word``
    (**warning**: the package opens and every other check here passes; what
    LibreOffice actually costs is the formula spacing written for Word, so the
    note is advice, not a verdict).  A missing or empty ``<Application>``
    answers ``unknown`` and reports nothing at all.

  - **a bare ``_`` / ``^`` left in body text**: a ``<w:t>`` outside every
    ``<m:oMath>`` whose text holds an underscore or a caret that Word will draw
    as an ordinary character where a subscript or superscript was meant.
    Reported as ``bare-script-marker`` (**warning** for the same reason as the
    OMML scans: Word opens the file and draws every glyph, so this must not
    move
    ``ok`` or the exit code).  The cause is the writer, not the converter:
    ``docx_create``'s ``text`` field is copied into the run verbatim and never
    goes through ``docx_mathify``, whose plain-script tier would have produced
    ``w:vertAlign``.  The check is deliberately not a rewrite - turning ``_``
    into a subscript would mangle ``snake_case`` - so identifier-shaped
    underscores (``keep_together``, ``user_id``) are excluded and merely
    counted
    in the detail; a marker with no base in front of it (``正则 ^abc``, a
    dunder ``__init__``) and one inside a URL are excluded too.  Beyond that
    ``^`` always counts, as does ``_`` followed by ``{`` and any underscore
    with a one-character side (``U_0``).  Scanned over the same five parts as
    the OMML checks, with ``m:oMath`` subtrees skipped.  A body with no such
    character gets no issue at all - no key, no ``count: 0`` noise.

  - **the writer's metadata fingerprints**: ``docProps/core.xml`` and
    ``docProps/app.xml`` still holding what python-docx's template ships
    (creator ``python-docx``, a ``python-docx`` description, ``Microsoft
    Macintosh Word`` / ``AppVersion 14.``, the 2013 template timestamps, the
    template thumbnail, an empty ``<dc:title/>``).  Reported as
    ``metadata-fingerprint`` (**warning**) listing every marker found: the
    document opens and renders identically, the fingerprint only tells a
    reader which generator produced it, so this must not move ``ok`` or the
    exit code - same tier as ``renderer-not-word`` above.  A package whose
    metadata cannot be read (not a zip, missing parts) reports nothing here;
    the errors above already cover it, and two issues for one cause is noise.

  - **cross-reference anchors**: a ``REF`` / ``PAGEREF`` field
    (``w:instrText`` starting with ``REF <name>`` or ``PAGEREF <name>``) or a
    ``w:hyperlink`` carrying ``w:anchor`` that names no ``w:bookmarkStart`` in
    the document body, reported as ``dangling-ref`` (**warning**: Word opens
    the package and shows the cached text; only the jump target is dead, so
    this must not move ``ok`` or the exit code).  Conversely a bookmark in
    Word's ``_Ref`` family (``_Ref`` + optional digits) that no field or
    hyperlink anchor references is reported as ``orphan-ref-bookmark``
    (**warning**, same reason: an unused bookmark is harmless to open).
    ``_Toc*`` and ordinary custom bookmarks are not in that family and stay
    silent.  Each finding is one aggregated issue per code: ``detail`` names
    every target / bookmark with its occurrence count, and the issue carries
    ``count`` and ``targets``.  The scan covers only the body's
    ``REF``/``PAGEREF`` instructions and hyperlink anchors - the same scope as
    ``docx_crossref.check_crossref_anchors`` - and relationship ids remain the
    business of ``unresolved-reference`` above.

  - **a CJK face that jumps between parts**: the body draws its Chinese in one
    font (``w:rFonts/@w:eastAsia``) and a header, footer, footnote or endnote
    draws it in another.  Reported as ``font-eastern-asia-mismatch``
    (**warning** for the same reason as ``omml_empty_slot`` /
    ``metadata-fingerprint`` / ``bare-script-marker``: Word opens the package
    and every glyph renders, so what is wrong is the *look*, not the file -
    this must not move ``ok`` or the exit code).  The measured case: a body at
    ``宋体`` with a header at ``楷体``, the visible after-effect of a font pass
    that never visited the auxiliary parts; the two faces have different stroke
    weights, so the running head reads as a different document at every page
    break, and the seam shows worst where Chinese and Latin meet.

    The comparison is **per-part dominance, never per-document variety**: a
    title in ``微软雅黑`` over a body in ``宋体`` is the normal division of
    labour - that is exactly how ``fix_fonts`` dispatches - so it must stay
    silent, and so must a part whose face is one the body already uses.  Only
    runs that *draw a CJK glyph* are counted (``eastAsia`` selects the face for
    CJK text; a Latin-only run carries it invisibly), and runs inside
    ``m:oMath`` are excluded by ancestry because ``math_omml`` stamps
    ``eastAsia=Times New Roman`` onto every formula run and would otherwise
    outvote the body.  **Run-level ``w:rFonts`` only**: a face that arrives
    from the paragraph's style (``Header`` -> ``styles.xml``) or from the theme
    (``w:eastAsiaTheme``) is not resolved, and the detail says so.  A package
    whose body holds no CJK run with an explicit value has no baseline and
    reports nothing - no key, no ``count: 0`` noise.
``word/document.xml`` (and ``word/styles.xml``) failing to parse is reported as
one ``bad-document-xml`` / ``bad-styles-xml`` issue instead of a traceback: the
package is a real .docx, so it is a document problem (exit 1, JSON on stdout),
not a usage error.

Output: {"ok": bool, "issues": [{"severity": "error"|"warning", ...}]}
Exit code 1 when any error-severity issue is found (warnings exit 0).
Exit code 2 when the path is not a readable .docx at all (one line on stderr).

Footer semantics are delegated to :mod:`docx_footer` (one implementation, two
entry points; ``docx_footer check`` is the detailed report).  Two codes come
from there:

* ``footer-textbox-overflow`` (**error**) — a floating text box holding the page
  line is narrower than the line needs, so the number is clipped.  This is
  content loss, not ugliness: a floating box does not re-flow, the glyphs are
  drawn past the box and cut by the margin.  See the severity note in
  :mod:`docx_footer` for why the estimate is allowed to raise an error at all.
* ``footer-no-page-field`` (**warning**) — ``<w:pgNumType>`` is set on a section
  that renders a non-empty footer, but that footer carries no PAGE field.  A
  warning rather than an error because it is a legal intermediate state (the
  counter is configured, the footer is filled later) and because the real corpus
  has four such documents that are simply *without* a footer, not *with a
  broken* one.

A footer part that cannot be read reports ``footer-check-skipped`` (warning)
instead of raising — this script must never trade its JSON report for a
traceback.
"""
from __future__ import annotations
import _bootstrap  # noqa: F401

import argparse
import json
import posixpath
import re
import sys
import zipfile

from lxml import etree

# 输入校验的三件套由 `docx_read` 单一拥有（`InputError` / `_check_input`），
# 这里只 import、不复制判定 —— 与 `docx_edit.py` / `docx_mathify.py` 同形。
from docx_read import InputError, _check_input
from docx_utils import LATEX_RESIDUE_RE, W, metadata_fingerprints, renderer_of
from docx_crossref import collect_ref_field_targets

R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
# ``wp:`` — the WordprocessingDrawing namespace that owns ``wp:inline`` /
# ``wp:anchor``.  A ``<w:drawing/>`` with neither child is the shape Word
# refuses outright (it has no idea where or how big the object is).  The
# DrawingML ``a:`` namespace is deliberately *not* used: ``a:blip`` presence is
# not required for a legal drawing (charts, shapes, text boxes).
WP = ("http://schemas.openxmlformats.org/drawingml/2006/"
      "wordprocessingDrawing")
# ``m:`` — the Office Math namespace.  Used by the three OMML scans below
# (empty delimiter slots, empty formulas, leftover LaTeX commands); every other
# check in this file is about the package or about ``w:`` markup.
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"

#: Children a ``<w:p>`` / ``<w:tbl>`` may never sit directly inside a run.
#: ``w:r`` holds run content (``w:t``, ``w:drawing``, ``w:br``, ``w:tab`` …);
#: a block-level element in there is XML that Word silently repairs or refuses,
#: and python-docx happily opens it — so no other check here would notice.
RUN_FORBIDDEN_CHILDREN = (f"{{{W}}}p", f"{{{W}}}tbl")

IMAGE_MAGIC = (
    b"\x89PNG\r\n\x1a\n", b"\xff\xd8\xff", b"GIF87a", b"GIF89a",
    b"BM", b"II*\x00", b"MM\x00*",
    b"\x01\x00\x00\x00",              # EMF
    b"\xd7\xcd\xc6\x9a", b"\x01\x00\x09\x00",  # WMF variants
    b"<?xml", b"<svg",
)


def _issue(issues, severity, code, detail):
    issues.append({"severity": severity, "code": code, "detail": detail})


# --- cross-reference anchors -----------------------------------------------
# One ``w:instrText`` can hold the whole instruction (`` REF _Ref1 \h ``); the
# token after REF/PAGEREF stops at whitespace or a field-switch backslash.
# The XML scan is done on the root already parsed by :func:`validate` rather
# than on a python-docx document so that a malformed reference cannot raise
# before the JSON report is produced.  Field instructions come from the same
# nesting-aware body scanner as ``check_crossref_anchors``.
#: Word's hidden reference bookmarks are ``_Ref`` followed by digits; the bare
#: ``_Ref`` spelling is accepted too.  ``_Reference`` / ``_Toc*`` are not it.
_REF_BOOKMARK_RE = re.compile(r"_Ref\d*\Z")


def _crossref_anchor_issues(doc_root):
    """Warnings for dead cross-reference targets and unreferenced _Ref bookmarks."""
    out: list[dict] = []
    body = doc_root.find(f"{{{W}}}body")
    if body is None:
        return out

    bookmark_counts: dict[str, int] = {}
    for bm in body.iter(f"{{{W}}}bookmarkStart"):
        name = bm.get(f"{{{W}}}name")
        if name:
            bookmark_counts[name] = bookmark_counts.get(name, 0) + 1

    # target -> [REF/PAGEREF field occurrences, hyperlink-anchor occurrences]
    ref_counts: dict[str, list[int]] = {}
    for target in collect_ref_field_targets(body):
        counts = ref_counts.setdefault(target, [0, 0])
        counts[0] += 1
    for link in body.iter(f"{{{W}}}hyperlink"):
        anchor = link.get(f"{{{W}}}anchor")
        if anchor:
            counts = ref_counts.setdefault(anchor, [0, 0])
            counts[1] += 1

    missing = [(t, ref_counts[t]) for t in sorted(ref_counts)
               if t not in bookmark_counts]
    if missing:
        total = sum(fields + links for _, (fields, links) in missing)
        listed = ", ".join(
            f"{target} ({fields + links} occurrence(s): {fields} "
            f"REF/PAGEREF field(s), {links} hyperlink anchor(s))"
            for target, (fields, links) in missing)
        out.append({
            "severity": "warning",
            "code": "dangling-ref",
            "detail": (
                f"{total} cross-reference(s) point to bookmark name(s) that "
                f"do not exist in the document body: {listed}. Word shows the "
                f"cached text, but the reference cannot jump. Fix: add the "
                f"missing bookmark(s) or repoint the field/hyperlink."),
            "count": total,
            "targets": [target for target, _ in missing],
        })

    orphans = [(name, bookmark_counts[name]) for name in sorted(bookmark_counts)
               if _REF_BOOKMARK_RE.match(name) and name not in ref_counts]
    if orphans:
        total = sum(n for _, n in orphans)
        listed = ", ".join(f"{name} ({n} bookmark occurrence(s))"
                           for name, n in orphans)
        out.append({
            "severity": "warning",
            "code": "orphan-ref-bookmark",
            "detail": (
                f"{len(orphans)} _Ref bookmark name(s) ({total} bookmark "
                f"occurrence(s)) are not referenced by any REF/PAGEREF "
                f"field or hyperlink anchor in the document body: {listed}. "
                f"Word's caption machinery leaves these behind when a "
                f"cross-reference is deleted. Fix: remove the stale bookmark "
                f"or point a reference at it."),
            "count": total,
            "targets": [name for name, _ in orphans],
        })
    return out


# ---------------------------------------------------------------------------
# restricted run-property values
# ---------------------------------------------------------------------------
# ``<w:rPr>`` has children whose ``w:val`` comes from a **closed** value list
# (wml.xsd enumerations).  An out-of-list value is not "ugly formatting": Word
# 16.0 refuses to open the whole package with 「文件可能已经损坏」 (COM
# ``Documents.Open`` → ``com_error 25272``, ``wdmain11.chm``).  Every reference
# in such a file still resolves and python-docx still opens it, so nothing else
# in this script can see it.
#
# --- the governing rule ----------------------------------------------------
#
# **severity follows Word's measured behaviour, not the schema.**  A value the
# schema forbids but Word opens must not become an error: this report feeds
# ``docx_edit`` / ``docx_template`` / ``docx_mathify``, and a false error makes
# them reject a document that opens fine.  Conversely a schema-legal value that
# Word refuses must be an error — the schema's opinion changes nothing about a
# file the user cannot open.
#
# Measured has *two* dimensions, and the second one is not decoration:
#
#   (a) does ``Documents.Open`` succeed at all — decides error vs. not;
#   (b) does the written value survive a Word round trip (``SaveAs2`` then read
#       the part back) — decides whether the value is really a legal *spelling*
#       (kept verbatim), a name for the default (dropped), or content Word
#       silently replaces (a defect worth reporting even though the file opens).
#
# --- the measurements (Word 16.0, Windows, COM) ----------------------------
#
# One freshly built document per value: base ``_smoke/in.docx`` with a single
# run's ``rPr`` patched.  ``save`` is what the value looked like after Word
# re-saved the opened document.
#
#   <w:highlight w:val="darkMagenta">   opens   save darkMagenta
#   <w:highlight w:val="DARK_MAGENTA">  REFUSED (com 0x800A1529 / -2147352567)
#   <w:highlight w:val="Magenta">       REFUSED   <- the camel case is part of
#   <w:highlight w:val="purple">        REFUSED      the value: only the exact
#   <w:highlight w:val="FF0000">        REFUSED      `darkMagenta` spelling is
#   <w:highlight w:val="darkMagento">   REFUSED      in ST_HighlightColor
#   <w:highlight/>  (no w:val)          REFUSED
#   <w:vertAlign w:val="baseline">      opens   save (dropped)
#   <w:vertAlign w:val="subscript">     opens   save subscript  Subscript=-1
#   <w:vertAlign w:val="superscript">   opens   save superscript  Super=-1
#   <w:vertAlign w:val="normal">        opens   save (dropped)  Super=0 Sub=0
#   <w:vertAlign w:val="Normal">        REFUSED  <- capital N is not it either
#   <w:vertAlign w:val="SUPERSCRIPT">   REFUSED
#   <w:vertAlign w:val="Baseline">      REFUSED  <- case, again
#   <w:vertAlign w:val="bogus">         REFUSED
#   <w:vertAlign/>  (no w:val)          REFUSED
#   <w:effect w:val="blinkBackground">  opens   save blinkBackground
#   <w:effect w:val="lights">           opens   save lights
#   <w:effect w:val="sparkle">          opens   save none   <- re-interpreted
#   <w:effect w:val="none">             opens   save none
#   <w:effect w:val="ants">             REFUSED  <- schema-legal, Word refuses
#   <w:effect w:val="blink">            REFUSED  <- not in ST_TextEffect at all
#   <w:effect w:val="BlinkBackground">  REFUSED
#   <w:effect/>     (no w:val)          REFUSED
#
#   <w:u w:val="SINGLE"> / "tripleWave" opens   save (dropped) <- re-interpreted
#   <w:u/>           (no w:val)         opens   save (dropped) = single
#   <w:color w:val="#FF0000">           opens   save FF0000    <- strips the #
#   <w:color w:val="F00"> / "red" /
#            "ZZZZZZ" / "" / missing     opens   <- re-interpreted
#
# --- what that buys, per element -------------------------------------------
#
#   error   — ``w:highlight`` / ``w:vertAlign`` / ``w:effect``: an out-of-list
#             value makes Word refuse the file (dimension (a)).  ``error``
#             matches the ``empty-drawing`` / ``invalid-nesting`` precedent: the
#             same class of "the file does not open".
#   warning — ``w:u`` / ``w:color``: out-of-schema, Word opens and merely
#             re-interprets.  Still worth naming — a validator silent about a
#             hand-written ``w:color="red"`` teaches the wrong lesson — but it
#             must not change ``ok`` or the exit code.
#
# Two values moved *into* the legal sets on the strength of dimension (a) alone,
# because Word opening them is the fact the contract cares about:
#
#   * ``w:vertAlign w:val="normal"`` — **not** in ST_VerticalAlignRun, yet Word
#     opens it and treats it exactly like baseline (Superscript=0, Subscript=0),
#     then drops the element on save.  It is also ``docx_crossref.VERT_ALIGN``'s
#     spelling of "no offset at all" and therefore the default of
#     ``--vert-align``: reporting it as an error rejected the repo's own
#     documented default.  It is legal here for that reason, not because the
#     schema grew a member.  (P21; the comment block used to *say* it opens
#     while the rule table said error — comment and code disagreed.)
#   * ``w:effect w:val="ants"`` — the reverse case: it **is** in ST_TextEffect
#     and Word still refuses the package.  It is therefore *not* in the legal
#     set.  Under-reporting a value Word opens is the accepted trade; quietly
#     accepting a value Word refuses is not, so this one is an error by
#     measurement even though the schema disagrees.  (The old code listed
#     ``ants`` as legal and explained the gap in prose instead — the review was
#     right that "deliberately missed" has to look different from "legal".)
#
# --- one neighbouring check, measured, deliberately left as an error ---------
#
# ``missing-style`` (an undefined ``w:pStyle`` / ``w:rStyle``) also opens — but
# Word *substitutes* a different style id on save (measured: ``NoSuchStyleXyz``
# came back as ``aa``), i.e. the page is silently re-formatted.  That is
# dimension (b) failing, not a value Word merely re-spells, so it stays an
# error and is out of scope for the two fingerprinted sets above.
#
# --- where the value lists come from (none re-typed here) -------------------
#
#   * ``ST_HighlightColor`` — ``docx_edit.HIGHLIGHT_VALUES`` (the authority the
#     ``char-format`` command validates against; 17 values, and its comment
#     explains why ``WD_COLOR_INDEX`` is an alias source rather than the gate).
#     Note that ``w:val="none"`` is a member: it means "explicitly no
#     highlight", which is why ``none`` is legal here and *absent* ``w:val``
#     is not.
#   * ``ST_Underline`` — ``WD_UNDERLINE``'s ``xml_value``s from python-docx,
#     the same library the writer commands use.
#   * ``ST_VerticalAlignRun`` **plus** Word's tolerated ``normal`` —
#     ``docx_crossref.VERT_ALIGN``, the repo's single table for ``w:vertAlign``.
#     Both its keys and its non-``None`` values are ``w:val`` strings Word
#     opens; ``normal`` maps to ``None`` (no element) on the write side, which
#     is why taking only the values used to lose it.
#   * ``ST_TextEffect`` — not modelled anywhere in the repo, so it is spelled
#     out below, **minus** ``ants`` (measured refusal above).
#
# ``RPR_ORDER`` is imported from ``docx_crossref`` only to assert that every
# element named below is really an ``rPr`` child — the repo's single order table
# is also the single list of what an ``rPr`` may contain, so a typo such as
# ``w:higlight`` fails loudly at import time instead of silently checking a
# element that never exists.
#: ST_TextEffect minus the one value Word refuses to open (``ants``).  The
#: schema list is longer than this on purpose: see the measurement table above.
_EFFECT_VALUES = ("blinkBackground", "lights", "sparkle", "none")

_COLOR_STRICT = re.compile(r"^(?:auto|[0-9A-Fa-f]{6})$")

#: One LaTeX control sequence: backslash, ASCII letters, optional ``*``
#: (``\eqno``, ``\textwidth``, ``\vspace*``).  Anchored, and applied to a
#: **whitespace-separated token**, never to a bare substring.
#:
#: ``latex2mathml`` emits an unsupported control sequence as its own inline
#: element, so in **math mode** the ``<m:t>`` it lands in holds exactly the
#: command — but in **text mode** (``\text{…}``) it is merged into one run with
#: the neighbouring words: ``\text{a \zzz b}`` becomes the single ``<m:t>``
#: ``a\xa0\zzz\xa0b``.  Two different shapes, so neither "match the whole run"
#: nor "search for a backslash anywhere" covers both:
#:
#:   * whole-run match  — misses every text-mode leak (the run is not just the
#:     command); ``\text{a \zzz b}`` measured as **not** reported.
#:   * substring search — fires on ordinary path content: ``C:\Users\me`` has a
#:     ``\Users`` fragment that is a path component, not a command.
#:
#: Splitting the run on whitespace and anchoring **the token** covers both.
#: ``str.split()`` splits on every space character including NBSP (``\\xa0``),
#: which is what ``latex2mathml`` uses to space text mode — so ``a\xa0\zzz\xa0b``
#: yields ``["a", "\\zzz", "b"]`` and the command stands alone, while
#: ``C:\Users\me`` is a single token that starts with ``C:`` and never matches.
#:
#: Known boundaries, measured rather than assumed away:
#:
#:   * a backslash **glued** to the preceding word is not separated by any
#:     whitespace (``\text{a\zzz b}`` → token ``a\zzz``), so it is not
#:     reported.  Catching it would mean going back to substring matching,
#:     i.e. re-introducing the path false positives below; layer 1 of
#:     ``math_omml`` still refuses every command it knows by name.
#:   * a single-segment path fragment that stands alone as its own word is
#:     indistinguishable from a command (``\text{见 \Users 目录}`` → token
#:     ``\Users``).  This is the price of covering text mode at all; measured
#:     as the only new false positive class, and it is a warning, not an error.
#:   * a command with punctuation glued to it in text mode is not reported
#:     (``\text{a \zzz, b}`` → token ``\zzz,``; likewise ``(\zzz)`` and
#:     ``\zzz{x}``).  Splitting on punctuation as well was tried and made
#:     nothing better: it fixes none of these (the brace form puts ``\zzz{x``
#:     in one token either way) while it would start splitting path content.
#:     So the rule stays "whitespace-separated token", which is the converter
#:     spelling that actually occurs: text mode separates words with NBSP.
#:
#: The set of commands ``latex2mathml`` does not know is unbounded, so this is a
#: shape test, never a list of forbidden names.


def _legal_highlight() -> tuple:
    """``ST_HighlightColor``, taken from `docx_edit`, never re-typed here."""
    from docx_edit import HIGHLIGHT_VALUES
    return tuple(HIGHLIGHT_VALUES)


def _legal_underline() -> tuple:
    """``ST_Underline`` from python-docx's ``WD_UNDERLINE.xml_value``s."""
    from docx.enum.text import WD_UNDERLINE
    vals = {getattr(m, "xml_value", None) for m in WD_UNDERLINE}
    return tuple(sorted(v for v in vals if v))


def _legal_vert_align() -> tuple:
    """``ST_VerticalAlignRun`` **as Word accepts it**: keys + values of ``VERT_ALIGN``.

    Both sides of that table are ``w:val`` spellings Word opens, and they are
    not the same set: ``baseline`` / ``superscript`` / ``subscript`` are the
    schema members (they appear on both sides), while ``normal`` appears only as
    a key — the write side maps it to ``None`` ("no element at all"), because
    baseline is the OOXML default.  A hand-written ``<w:vertAlign w:val="normal"/>``
    is nonetheless measured to open (Word reads it as baseline, then drops it on
    save), and ``normal`` is ``--vert-align``'s default value in
    :mod:`docx_crossref`, so taking only the table's *values* rejected the
    repo's own default spelling.  Measured, not assumed: see the block above
    ``_EFFECT_VALUES``.
    """
    from docx_crossref import VERT_ALIGN
    return tuple(sorted({v for v in VERT_ALIGN.values() if v} | set(VERT_ALIGN)))


def _restricted_run_rules():
    """``tag`` -> ``(severity, legal values, needs w:val)``.

    Built lazily so that a sibling module that will not import degrades to
    "this one check is skipped" instead of killing the whole report — the same
    contract the footer wiring below already has.
    """
    rules = {}
    try:
        rules["highlight"] = ("error", _legal_highlight(), True)
    except Exception:                              # noqa: BLE001 - by design
        pass
    try:
        rules["vertAlign"] = ("error", _legal_vert_align(), True)
    except Exception:                              # noqa: BLE001 - by design
        pass
    rules["effect"] = ("error", _EFFECT_VALUES, True)
    try:
        rules["u"] = ("warning", _legal_underline(), False)
    except Exception:                              # noqa: BLE001 - by design
        pass
    rules["color"] = ("warning", None, False)      # value checked by regex
    try:
        from docx_crossref import RPR_ORDER
    except Exception:                              # noqa: BLE001 - by design
        return rules
    for tag in list(rules):
        if tag not in RPR_ORDER:                   # pragma: no cover - typo guard
            del rules[tag]
    return rules


_RUN_PROPERTY_CODE = {
    "error": "invalid-run-property",
    "warning": "nonstandard-run-property",
}

#: ``word/*.xml`` parts whose ``<w:rPr>`` children reach Word's parser.
#: Measured: an illegal ``w:highlight`` in *any* of these makes ``Documents.Open``
#: fail — ``stylesWithEffects.xml`` and ``numbering.xml`` included.  Parts are
#: picked by name rather than by "every word/*.xml" so that ``word/comments.xml``,
#: ``word/footnotes.xml`` and the header/footer parts are covered too (they are
#: named ``word/header1.xml`` … and do carry ``rPr``), while theme/fontTable,
#: which cannot hold run properties, are skipped without a parse.
_RUN_PROPERTY_PARTS = re.compile(
    r"^word/(?:document|styles|stylesWithEffects|numbering|settings|"
    r"comments|commentsExtended|footnotes|endnotes|"
    r"header\d*|footer\d*|glossary/document)\.xml$")


def _check_run_property_values(zf, names, issues) -> None:
    """Report out-of-list ``w:val`` on restricted ``<w:rPr>`` children.

    Two decisions worth keeping:

    * **A missing ``w:val`` is not automatically a problem.**  ``<w:u/>`` means
      ``single`` (measured: Word opens it) and ``<w:color/>`` means ``auto``
      (also fine), so for those two the element is only checked when a value is
      present.  ``<w:highlight/>`` / ``<w:vertAlign/>`` / ``<w:effect/>`` have no
      schema default (each ``w:val`` is ``use="required"``) and Word refuses the
      file, so for them absence is the error.
    * **Only the element's own name is inspected.**  ``w:u`` carries ``w:color``
      too; that attribute is a *colour*, not the underline kind, so it is not
      looked up in ``ST_Underline``.
    """
    rules = _restricted_run_rules()
    if not rules:
        return
    for part in sorted(names):
        if not _RUN_PROPERTY_PARTS.match(part):
            continue
        try:
            root = etree.fromstring(zf.read(part))
        except etree.XMLSyntaxError:
            # Already reported as bad-document-xml / bad-styles-xml where it
            # matters; a second complaint about the same broken part is noise.
            continue
        val_attr = f"{{{W}}}val"
        for rpr in root.iter(f"{{{W}}}rPr"):
            for child in rpr:
                if not isinstance(child.tag, str):
                    continue                     # comment / PI node
                tag = child.tag
                if not tag.startswith(f"{{{W}}}"):
                    continue
                local = tag.split("}")[1]
                rule = rules.get(local)
                if rule is None:
                    continue
                severity, legal, needs_val = rule
                code = _RUN_PROPERTY_CODE[severity]
                value = child.get(val_attr)
                if value is None:
                    if needs_val:
                        _issue(issues, severity, code,
                               f"{part}: <w:{local}> has no w:val, which Word "
                               f"refuses to open")
                    continue
                if legal is None:                 # w:color
                    if not _COLOR_STRICT.match(value):
                        _issue(issues, severity, code,
                               f"{part}: <w:{local} w:val={value!r}> is not six "
                               f"hex digits or 'auto'; Word opens the file but "
                               f"re-interprets the colour")
                    continue
                if value not in legal:
                    _issue(issues, severity, code,
                           f"{part}: <w:{local} w:val={value!r}> is not a legal "
                           f"value; legal: {', '.join(legal)}")


def _rel_target(base_part: str, target: str) -> str:
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, target)).lstrip("/")


def _rels_owner(rels_name: str) -> str:
    """``word/_rels/document.xml.rels`` -> ``word/document.xml``.

    The part a .rels file describes is named by the file stem, *not* by its
    parent directory.  Keeping the two straight matters because a package has
    many .rels files sharing one directory (``document``, ``header1``,
    ``footer1``, ``comments``, ``footnotes``, ``endnotes``, ``fontTable`` …);
    keying them all by ``word`` makes them overwrite each other, and the winner
    then depends on set-iteration order (i.e. on ``PYTHONHASHSEED``).

    ``_rels/.rels`` describes the package itself and maps to ``""``.
    """
    rels_dir = posixpath.dirname(rels_name)
    stem = posixpath.basename(rels_name)[: -len(".rels")]
    if posixpath.basename(rels_dir) != "_rels":
        # Not a conforming location; fall back to "the directory above".
        return posixpath.normpath(posixpath.join(rels_dir, "..")).rstrip(".") \
            .strip("/")
    parent = posixpath.dirname(rels_dir)
    if not stem:  # ``_rels/.rels`` -> the package root
        return ""
    return posixpath.join(parent, stem) if parent else stem


# ---------------------------------------------------------------------------
# which parts the three OMML scans walk
# ---------------------------------------------------------------------------
# ``word/document.xml`` is not the only part that carries ``<m:oMath>``: a
# header, a footer, a footnote and an endnote are each their own part, and
# each is an ordinary place for a formula.  Scanning only the body meant the
# report said "no OMML problems" about every part it never opened - true of
# the body, misleading as a description of the document.
#
# Parts are picked by **member name from the package**, never by a hard-coded
# ``header1.xml``: how many of them exist is a property of this document, not
# of the format.  Same selection idiom as ``_RUN_PROPERTY_PARTS`` above (a
# name regex over ``sorted(names)``, then ``zf.read``), so this file keeps one
# answer to "which parts do I look at", not two.  An absent part is simply
# not in ``names`` and is not scanned - a document with no header is the
# normal case.
_OMML_PARTS = re.compile(
    r"^word/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$")


def _omml_part_roots(zf, names, issues, doc_root):
    """``[(part, root), ...]`` for every OMML-bearing part, body first.

    ``doc_root`` is handed in because :func:`validate` has already parsed the
    body; reading it again would only re-run the same error branch.

    A part that will not parse is reported **once** as
    ``omml-part-unreadable`` (warning) and skipped.  That is this file's
    existing contract for "the package is readable but this one part is not"
    - ``footer-part-unreadable`` says the same thing for the footer checker,
    and a health check must not trade its JSON report for a traceback.
    Warning rather than error on purpose: this scan's business is formulas,
    and a part it could not read must not be the reason a document that every
    other check passed gets rejected.  The *body* keeps its own
    ``bad-document-xml`` (error, exit 1) - that one is decided in
    :func:`validate` before this function is called.
    """
    parts = [("word/document.xml", doc_root)]
    for part in sorted(names):
        if part == "word/document.xml" or not _OMML_PARTS.match(part):
            continue
        try:
            parts.append((part, etree.fromstring(zf.read(part))))
        except etree.XMLSyntaxError as exc:
            _issue(issues, "warning", "omml-part-unreadable",
                   f"{part}: {exc}; OMML in this part was not scanned")
    return parts


def _part_breakdown(hits) -> str:
    """``[("word/document.xml", 1)]`` -> ``"word/document.xml (1)"``.

    The per-part split is what makes the warning actionable: "one empty
    slot" does not say which of five parts to open, and the repair
    (re-convert or delete the formula) is done per part.  A body-only
    document still reads the way it always did, because the list then holds
    one entry.
    """
    return ", ".join(f"{part} ({count})" for part, count in hits)


# ---------------------------------------------------------------------------
# bare script markers left in body text
# ---------------------------------------------------------------------------
# ``docx_create``'s ``text`` field does **not** go through ``docx_mathify``:
# the string is written into the run verbatim.  So a paragraph whose source
# said ``(m0-qt)^(-f/q)`` keeps a literal caret, and ``I_xi-z`` keeps a
# literal underscore - Word draws two ordinary characters, not a superscript
# and a subscript.  Nothing else in this file notices: the package is legal,
# every reference resolves, and the ``w:vertAlign`` scan further up only
# inspects ``w:rPr`` values that already exist.
#
# This is a **check gap, not a capability gap** - ``docx_mathify``'s
# plain-script tier can turn ``^`` / ``_`` into ``w:vertAlign``.  The repair
# therefore never belongs here: rewriting ``_`` into a subscript automatically
# would mangle ``snake_case``, ``BEFORE_MARKER`` and every code fragment, which
# is why the conversion side is deliberately not given that job (PLAN 3.2).
#
# --- why warning, not error -----------------------------------------------
# Same tier as ``omml_empty_slot`` / ``metadata-fingerprint`` above: Word opens
# these files and renders every run; what is wrong is the *typography*, not the
# package.  This report feeds pass/fail decisions downstream, so a naming
# problem must not reject a document that opens.
#
# --- what counts as a lost script marker ----------------------------------
# ``_`` and ``^`` are also ordinary characters in ordinary text:
# ``snake_case``, ``BEFORE_MARKER``, a URL, a regex ``^abc``, an XOR
# expression.  Reporting every one of them would put a warning on every
# document that mentions a Python identifier, and a report that cries wolf gets
# ignored.  Three questions separate a lost marker from ordinary text, and all
# three have to say "yes":
#
# 1. **Does it attach to a base?**  A superscript or subscript is drawn onto
#    the glyph before it, so a marker needs a preceding character that is not
#    whitespace, not an opening delimiter ``( [ {`` and not another
#    underscore.  This is what keeps ``正则 ^abc`` (a caret at token start
#    anchors a regex) and ``__init__`` (a dunder name) out of the report -
#    there is nothing to raise.
# 2. **Is the token a URL?**  ``https://example.com/a_b_c`` holds underscores
#    that are part of the path.  A token containing ``://`` or opening with
#    ``www.`` is skipped whole; the test is on the token, not on the marker's
#    neighbours, because a URL's separators make every "identifier" test fail.
# 3. **Is the underscore inside an identifier?**  An ASCII alphanumeric word of
#    at least two characters on *each* side.  ``keep_together``,
#    ``width_frac`` and ``user_id`` are then left alone, while ``U_0``,
#    ``R_1`` and ``x_1`` (one character on one side) stay in the report -
#    a one-character side is exactly what a real subscript looks like.
#    ``\\sigma_1`` also stays: its left side is ``sigma`` but its right
#    side is a single digit.
#
# ``^`` needs no further test beyond (1) and (2): once a caret has a base,
# body prose has no other use for it.  The shapes actually observed are
# ``E=mc^2``, ``e^{-x}``, ``(m0-qt)^(-f/q)`` and ``\\sigma_x^2``
# (1800-document corpus scan).  ``_`` followed by ``{`` is also taken as a
# script group (``i_{L}``, ``U_{R}``) without asking (3).
#
# Runs that only carry exempt markers are **not** dropped silently: they are
# counted apart and named in the detail ("N further run(s) carry only
# identifier-shaped markers ... and were not counted"), so the reader knows the
# scan saw them and chose to stay quiet instead of wondering whether it did.
_BARE_MARKER_RE = re.compile(r"[_^]")

#: Characters that cannot carry a superscript: whitespace is tested separately,
#: the rest are openers.  Underscores are handled on both sides - see
#: :func:`_marker_has_support`.
_BASE_EXCLUDED = frozenset("([{")

#: A URL token.  Anchored at the token, because the point is "this whole word
#: is a link" - a scheme separator is unambiguous and needs no URL parser.
_URL_TOKEN_RE = re.compile(r"(?:[A-Za-z][A-Za-z0-9+.\-]*://|www\.)\S*$")


def _marker_has_support(text: str, index: int) -> bool:
    """Can a superscript or subscript be attached at *index* at all?

    Two ways to fail the test, both about the **characters in contact** rather
    than about the word:

    * nothing to attach to - the position is at the start of the run, after
      whitespace, after an opening delimiter, or after another underscore;
    * a doubled underscore - ``__init__``, ``a__b``.  A pair of underscores is
      a name separator in every notation that uses it (Python dunder names, a
      doubled marker), and a real subscript is never written twice.

    Checking the neighbour on the right as well as the left is what makes
    ``__init__`` come out clean: its *last* underscore has five letters in
    front of it and would otherwise pass the identifier test below.
    """
    if index == 0:
        return False
    if text[index - 1] == "_" or text[index + 1:index + 2] == "_":
        return False
    prev = text[index - 1]
    return not prev.isspace() and prev not in _BASE_EXCLUDED


def _whitespace_token(text: str, index: int) -> str:
    """The whitespace-delimited token of *text* that contains *index*."""
    start = index
    while start > 0 and not text[start - 1].isspace():
        start -= 1
    end = index
    while end + 1 < len(text) and not text[end + 1].isspace():
        end += 1
    return text[start:end + 1]


def _is_url_token(text: str, index: int) -> bool:
    """Does the token around *index* look like a URL (see rule 2 above)?"""
    token = _whitespace_token(text, index)
    return bool(_URL_TOKEN_RE.match(token))


def _identifier_underscore(text: str, index: int) -> bool:
    """Is the ``_`` at *index* part of an identifier such as ``snake_case``?

    "Identifier" is decided by **character runs, not by vocabulary**: a word of
    at least two ASCII alphanumerics on both sides.  ``snake_case``,
    ``BEFORE_MARKER`` and ``user_id`` qualify; ``U_0`` and ``\\sigma_1`` do
    not,
    because a one-character side is exactly what a real subscript looks like
    (``x_1``, ``R_1``).  No dictionary is consulted, so a CJK or Greek
    neighbour counts as "not an ASCII identifier word" - which errs towards
    reporting, the safe direction for a warning.
    """
    left = 0
    while index - left - 1 >= 0:
        char = text[index - left - 1]
        if not (char.isascii() and char.isalnum()):
            break
        left += 1
    right = 0
    while index + 1 + right < len(text):
        char = text[index + 1 + right]
        if not (char.isascii() and char.isalnum()):
            break
        right += 1
    return left >= 2 and right >= 2


def _bare_script_offsets(text: str) -> list:
    """Offsets in *text* that are a lost script marker (see above)."""
    offsets = []
    for match in _BARE_MARKER_RE.finditer(text):
        index = match.start()
        if not _marker_has_support(text, index):
            continue
        if _is_url_token(text, index):
            continue
        if match.group() == "^" or text[index + 1:index + 2] == "{":
            offsets.append(index)
        elif not _identifier_underscore(text, index):
            offsets.append(index)
    return offsets


def _bare_script_sample(text: str, index: int, width: int = 20) -> str:
    """A short window of *text* around *index*, for the ``samples`` list.

    A whole paragraph is not a sample, and the marker alone says nothing about
    what the reader should look at - so the window keeps a little context on
    each side and collapses whitespace.  That is what the neighbouring
    ``omml_latex_residue`` samples do in spirit: three short names, not the
    whole formula.
    """
    start = max(0, index - width)
    end = min(len(text), index + width + 1)
    snippet = " ".join(text[start:end].split())
    head = "..." if start else ""
    tail = "..." if end < len(text) else ""
    return head + snippet + tail


def _inside_math(node) -> bool:
    """Is *node* inside an ``<m:oMath>`` subtree?

    Asked by **walking the ancestors**, not by collecting ``id()`` values:
    lxml recreates element proxies on access, so an ``id()`` set built from one
    iteration does not reliably match nodes found in the next - the same trap
    that made ``fix_fonts`` count phantom formulas (PLAN 3.1).
    """
    parent = node.getparent()
    while parent is not None:
        if parent.tag == f"{{{M}}}oMath":
            return True
        parent = parent.getparent()
    return False


def _renderer_detail(renderer: dict) -> str:
    """The ``renderer-not-word`` sentence: what was found, what it costs, fix.

    The consequence is per family on purpose.  Only LibreOffice was measured
    to lose something (P36-B: five formulas targeting 1 pt through 1 em all
    came back at the same 1.600 pt gap, so ``w:spacing`` and the NBSP that
    carries it are both dropped inside OMML); WPS 12.1 honours the same
    ``w:spacing`` Word does.  Saying "WPS loses spacing too" would be a
    finding this project does not have - and a reader who checks it once and
    finds it false stops trusting the rest of the report.

    The raw ``<Application>`` string goes in verbatim: it is the evidence,
    and the reader who wants to argue with the verdict needs to see the exact
    value it was derived from.
    """
    if renderer["kind"] == "libreoffice":
        consequence = (
            "LibreOffice drops the inter-character ``w:spacing`` inside OMML "
            "formulas - formulas targeting 1 pt, 3 pt and 4.5 pt were measured "
            "coming back at one and the same 1.600 pt gap - so formula spacing "
            "written for Word does not survive a round trip through it.")
    else:
        consequence = (
            "WPS honours ``w:spacing`` inside OMML formulas (measured on "
            "12.1.0.29690), but it is not Word, and layout details Word alone "
            "implements may still shift.")
    return (f"docProps/app.xml records ``{renderer['application']}`` as the "
            f"application that last saved this package, so the file was not "
            f"saved by Microsoft Word (detected: {renderer['kind']}). "
            f"{consequence} Fix: open the file in Word (or WPS) and save it "
            f"again before delivery.")


def _metadata_detail(report: dict) -> str:
    """The ``metadata-fingerprint`` sentence: which markers, why, and the fix.

    Every marker is listed in its fixed order rather than counted, because the
    reader's next question is always "which ones" - a count sends them back to
    the source to find out, and each family has a different cause (template
    identity vs. timestamps vs. the thumbnail).  The advice names the two
    repairs that actually work: this skill's own ``scrub_metadata()``, or a
    re-save through Word/WPS, both of which rewrite core.xml and app.xml
    wholesale.  Renaming the file does not remove any of them.
    """
    return ("docProps/core.xml and docProps/app.xml still carry the writer's "
            "template fingerprints (" + ", ".join(report["markers"]) + "), so "
            "the package advertises the generator that built it instead of its "
            "author. Run docx_utils.scrub_metadata() or re-save through a "
            "writer (Word/WPS) before delivery.")


def validate(path: str) -> dict:
    issues: list[dict] = []

    try:
        zf = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile) as exc:
        _issue(issues, "error", "not-a-zip", str(exc))
        return {"ok": False, "issues": issues}

    names = set(zf.namelist())
    bad = zf.testzip()
    if bad is not None:
        _issue(issues, "error", "corrupt-member", f"CRC check failed: {bad}")

    for required in ("[Content_Types].xml", "word/document.xml"):
        if required not in names:
            _issue(issues, "error", "missing-part",
                   f"required part absent: {required}")
    if issues and any(i["severity"] == "error" for i in issues):
        return {"ok": False, "issues": issues}

    # --- which application last saved this package -------------------------
    # ``docProps/app.xml``'s ``<Application>`` is the **last writer's**
    # signature, not a promise about who will render the file: Word writes
    # ``Microsoft Office Word``, WPS ``WPS Office_<version>_<GUID>``,
    # LibreOffice ``LibreOffice/<version>$...``, and python-docx - this chain's
    # own writer - copies the template's ``Microsoft Macintosh Word`` through
    # unchanged.  Every real save by Word/WPS/LO rewrites it; python-docx never
    # does, so a file edited here keeps the last real renderer's name (stale,
    # but stale in the right direction).  Detection therefore has to read
    # "who last touched it", never "who produced it".
    #
    # The measured reason to care (P36-B): LibreOffice 26.8 drops the
    # inter-character ``w:spacing`` inside OMML formulas - five formulas
    # targeting 1 pt through 1 em all came back at one 1.600 pt gap - while
    # Word 16 and WPS 12.1 both honour it.  A document written here and
    # round-tripped through LO therefore loses spacing a reader of the source
    # has no way to suspect.
    #
    # Severity is **warning** for the reason spelled out above the OMML scans:
    # every check in this file still passes, Word still opens the document, and
    # this report feeds pass/fail decisions downstream - a renderer note must
    # not reject a file that is fine.  So ``ok`` and the exit code do not move.
    # ``kind == "unknown"`` says nothing at all: "the part is missing / empty /
    # unreadable" is not evidence about the renderer, and emitting a warning
    # for it would put noise in front of every hand-built or stripped package.
    #
    # Placed after the required-part gate rather than immediately after
    # ``names`` so a package too broken to check does not also collect a
    # cosmetic verdict, and so an unreadable package never leads with a warning.
    renderer = renderer_of(path)
    if renderer["kind"] not in ("word", "unknown"):
        _issue(issues, "warning", "renderer-not-word",
               _renderer_detail(renderer))

    # --- writer fingerprints (P37-D) --------------------------------------
    # ``renderer-not-word`` above is about *who last saved*; this one is about
    # *what the template left behind*.  Both are read from docProps/, both are
    # warnings for the same reason: the package opens, every content check
    # here passes, and neither fact changes how the file renders.  A metadata
    # fingerprint just tells a reader (or a reviewer of a thesis) which chain
    # produced the document - which is exactly what a deliverable should not
    # volunteer.  ``metadata_fingerprints`` never raises and answers empty
    # markers for a package it cannot read, so an unreadable file gets no
    # second complaint on top of the errors above.
    fingerprints = metadata_fingerprints(path)
    if fingerprints["markers"]:
        _issue(issues, "warning", "metadata-fingerprint",
               _metadata_detail(fingerprints))

    # --- relationships resolve ------------------------------------------
    # Keyed by the **part that owns the .rels file**, not by its parent
    # directory.  ``word/_rels/document.xml.rels`` belongs to
    # ``word/document.xml``; ``word/_rels/header1.xml.rels`` belongs to
    # ``word/header1.xml``.  Collapsing both to ``"word"`` (the old behaviour)
    # put seven parts into one dictionary slot, so whichever .rels was read last
    # won — and since ``names`` is a *set*, that order depends on
    # ``PYTHONHASHSEED``.  The symptom was a false ``unresolved-reference`` on
    # perfectly valid files, decided at random per process: measured on
    # ``source-snapshot/test_unpack/full_test_input.docx``, seeds 0/3/4/5
    # reported two errors while seeds 1/2 reported ``ok:true``.
    rel_ids_by_source: dict[str, dict] = {}
    for rels_name in sorted(names):
        if not rels_name.endswith(".rels"):
            continue
        try:
            root = etree.fromstring(zf.read(rels_name))
        except etree.XMLSyntaxError as exc:
            _issue(issues, "error", "bad-rels-xml", f"{rels_name}: {exc}")
            continue
        source_part = _rels_owner(rels_name)
        ids = {}
        for rel in root.iter(f"{{{PR}}}Relationship"):
            rid, target = rel.get("Id"), rel.get("Target", "")
            mode = rel.get("TargetMode", "Internal")
            ids[rid] = target
            if mode == "External":
                continue
            # ``source_part`` is the *owning part* (a file path, e.g.
            # ``word/document.xml``); ``_rel_target`` resolves against its
            # directory.  The old ``source_part + "/x"`` hack only existed
            # because the old key was a bare directory.
            resolved = _rel_target(source_part, target)
            if resolved not in names:
                _issue(issues, "error", "dangling-rel",
                       f"{rels_name}: {rid} -> {target} (missing part)")
        # Two .rels files never own the same part, so this is a plain insert —
        # but merge rather than overwrite, so a duplicated member (legal in a
        # ZIP, only the first is read) cannot silently drop ids.
        rel_ids_by_source.setdefault(source_part or "_package", {}).update(ids)

    # --- r:id / r:embed references in document.xml -----------------------
    # An XMLSyntaxError here means the *package* is real but its main part is
    # not well-formed — a document problem, not a usage error.  It is folded
    # into one issue so the JSON contract on stdout survives and the caller
    # gets ``ok:false`` + exit 1 instead of nineteen lines of lxml internals.
    # Every later check reads ``doc_root``, so this returns immediately.
    try:
        doc_root = etree.fromstring(zf.read("word/document.xml"))
    except etree.XMLSyntaxError as exc:
        _issue(issues, "error", "bad-document-xml",
               f"word/document.xml: {exc}")
        return {"ok": False, "issues": issues}
    doc_rels = rel_ids_by_source.get("word/document.xml", {})
    for el in doc_root.iter():
        for attr in (f"{{{R}}}id", f"{{{R}}}embed", f"{{{R}}}link"):
            rid = el.get(attr)
            if rid and rid not in doc_rels:
                _issue(issues, "error", "unresolved-reference",
                       f"document.xml references {rid} with no relationship")

    # --- structural sanity of the body ------------------------------------
    # Everything above resolves *references*; none of it looks at the shape of
    # the markup.  Two shapes are worth naming because Word rejects them while
    # the file still passes every check above:
    #
    #   * ``<w:drawing/>`` with no ``wp:inline`` / ``wp:anchor`` — the classic
    #     after-effect of deleting an inline shape while a picture part is
    #     replaced: the run keeps an empty drawing, and Word refuses to open
    #     the document with "unreadable content".
    #   * a block element (``<w:p>`` / ``<w:tbl>``) directly inside a run.
    #
    # Scope discipline: only these two, only in document.xml, and only when the
    # shape is unambiguous.  A drawing with ``wp:anchor`` but no ``wp:inline`` is
    # legal (floating objects), and a drawing inside ``mc:AlternateContent``
    # still has one of the two children — so neither is touched.
    for drawing in doc_root.iter(f"{{{W}}}drawing"):
        if (drawing.find(f"{{{WP}}}inline") is None
                and drawing.find(f"{{{WP}}}anchor") is None):
            _issue(issues, "error", "empty-drawing",
                   "document.xml: <w:drawing> has neither wp:inline nor "
                   "wp:anchor; Word refuses the file")

    for run in doc_root.iter(f"{{{W}}}r"):
        for child_tag in RUN_FORBIDDEN_CHILDREN:
            for child in run.iterchildren(child_tag):
                local = child_tag.split("}")[1]
                _issue(issues, "error", "invalid-nesting",
                       f"document.xml: <w:{local}> nested directly inside "
                       f"<w:r>; that is not valid run content")

    # --- embedded images decode ------------------------------------------
    for name in [n for n in names
                 if n.startswith("word/media/") and not n.endswith("/")]:
        data = zf.read(name)
        if not data:
            _issue(issues, "error", "empty-image", name)
        elif not any(data.startswith(m) for m in IMAGE_MAGIC):
            _issue(issues, "warning", "unknown-image-format",
                   f"{name}: unrecognized magic bytes")

    # --- styles referenced exist ------------------------------------------
    defined = set()
    if "word/styles.xml" in names:
        # Same contract as document.xml above: a broken styles part is a
        # document problem (issue + exit 1), never a traceback.
        try:
            styles_root = etree.fromstring(zf.read("word/styles.xml"))
        except etree.XMLSyntaxError as exc:
            _issue(issues, "error", "bad-styles-xml",
                   f"word/styles.xml: {exc}")
            styles_root = None
        if styles_root is not None:
            defined = {s.get(f"{{{W}}}styleId")
                       for s in styles_root.iter(f"{{{W}}}style")}
    for tag, attr in ((f"{{{W}}}pStyle", f"{{{W}}}val"),
                      (f"{{{W}}}rStyle", f"{{{W}}}val"),
                      (f"{{{W}}}tblStyle", f"{{{W}}}val")):
        for el in doc_root.iter(tag):
            sid = el.get(attr)
            if sid and sid not in defined:
                _issue(issues, "error", "missing-style",
                       f"style id referenced but not defined: {sid}")

    # --- restricted run-property values -----------------------------------
    # Runs after the structural checks and before the footer wiring: it needs
    # the package's part list only, so it works even when document.xml parsed
    # but a header did not (those parts are skipped individually above).
    _check_run_property_values(zf, names, issues)

    # --- cross-reference anchors ------------------------------------------
    # A REF / PAGEREF instruction or a hyperlink's w:anchor must name a
    # bookmark in the body; an unreferenced Word _Ref* bookmark is the stale
    # half of the same relationship.  Warnings only: the package opens and the
    # cached text renders.  The scan uses the already-parsed body root, walks
    # instrText recursively (so fields nested in w:hyperlink are seen), and
    # never touches r:id checks above.
    issues.extend(_crossref_anchor_issues(doc_root))

    # --- the parts the three OMML scans walk ------------------------------
    # Body first, then every other part that can carry a formula.  The three
    # scans below all walk this one list, so each part is read (and an
    # unreadable part reported) exactly once.  Selecting them here rather
    # than three times keeps the list — and any ``omml-part-unreadable``
    # warning — from being produced once per scan.
    omml_parts = _omml_part_roots(zf, names, issues, doc_root)

    # --- OMML delimiters with an empty slot -------------------------------
    # A ``<m:d>`` (delimiter group) holding an empty ``<m:e/>`` is drawn by Word
    # as a blank square.  It comes from ``MML2OMML.XSL``: a leading unary sign
    # inside ``\left( … \right)`` is read as the slot separator (``m:sepChr``),
    # so the slot in front of it stays empty.  ``scripts/math_omml.py`` repairs
    # the MathML before the XSLT runs, and ``assert_legal`` rejects what it
    # cannot repair — this check is for documents that were produced before
    # that repair existed, or by another tool entirely.
    #
    # Severity is **warning** on purpose: this report feeds *pass/fail*
    # decisions downstream, and a document that opens (Word does open these; it
    # just draws an empty box) must not be rejected by a health check.  So the
    # exit code never changes, and a document with no ``<m:d>`` at all gets no
    # issue at all — no key, no noise.
    empty_slots = 0
    slot_parts: list[tuple[str, int]] = []
    for part, part_root in omml_parts:
        in_part = 0
        for delim in part_root.iter(f"{{{M}}}d"):
            for child in delim:
                if child.tag == f"{{{M}}}e" and len(child) == 0:
                    in_part += 1
        if in_part:
            empty_slots += in_part
            slot_parts.append((part, in_part))
    if empty_slots:
        # Same shape as every other issue in this file (severity / code / detail),
        # plus ``count``: that number is what a caller acts on ("how many squares"),
        # and it is not recoverable from the prose.  ``parts`` says *where* they
        # are, because "one empty slot" without a part name sends the reader
        # looking through five files.
        issues.append({
            "severity": "warning",
            "code": "omml_empty_slot",
            "detail": (f"{empty_slots} ``<m:d>`` slot(s) with an "
                       f"empty ``<m:e/>`` in {_part_breakdown(slot_parts)}; "
                       f"Word draws each as a blank square. "
                       f"Cause: a leading unary sign in a delimiter group is "
                       f"read as the slot separator (``m:sepChr``) by "
                       f"MML2OMML.XSL."),
            "count": empty_slots,
            "parts": [part for part, _ in slot_parts],
        })

    # --- OMML formulas that are empty as a whole ---------------------------
    # A different question from the ``<m:d>`` scan just above, and the two must
    # not be folded into one code: that one asks "is a *slot* inside a delimiter
    # group blank" (the formula has content, one box inside it draws empty);
    # this one asks "is the *formula itself* empty" — an ``<m:oMath>`` with
    # **zero children**, where Word then draws nothing at all in the body.
    #
    # The cause is the same class of gap as the residue scan below, one layer
    # earlier: ``latex2mathml`` maps ``\rule``, ``\hspace`` and their family
    # (also ``\vspace``, ``\hphantom``) to ``<mspace>``, and
    # ``MML2OMML.XSL`` carries no template for ``mspace`` — the node is dropped
    # and the surrounding math element is left with nothing inside it.  An empty
    # group ``{}`` and a ``\def`` that is defined but never used produce the
    # same shape.  Measured with ``work/p28c/docx/out-rule-bare.docx``: this
    # check used to come back ``{"ok": true, "issues": []}``, exit 0.
    #
    # P29 note: the converter refuses ``\rule`` / ``\hspace`` and the rest of
    # that family before conversion, so the current chain cannot produce this
    # shape any more - see the division of labour a few lines below.
    #
    # Severity is **warning** for exactly the reason spelled out above the
    # empty-slot scan: this report feeds pass/fail decisions downstream, Word
    # opens these documents (it only draws a blank where the formula should be),
    # and a health check must not reject a file that opens.  So ``ok`` and the
    # exit code do not move, and a document with no empty math element gets no
    # issue at all — no key, no ``count: 0`` noise.
    #
    # Division of labour with the converter side: ``math_omml`` refuses these
    # control sequences **before** they become OMML, which treats the cause;
    # this scan is for documents that already exist — produced by an older
    # skill, by another tool, or before that refusal shipped.  Same reason as
    # the residue scan for staying a local implementation with no import from
    # ``math_omml``: this script must run where the conversion chain (and
    # Office's XSL) is absent.
    empty_omaths = 0
    omath_parts: list[tuple[str, int]] = []
    for part, part_root in omml_parts:
        in_part = 0
        for omath in part_root.iter(f"{{{M}}}oMath"):
            if len(omath) == 0:
                in_part += 1
        if in_part:
            empty_omaths += in_part
            omath_parts.append((part, in_part))
    if empty_omaths:
        # Same shape as every other issue in this file (severity / code / detail),
        # plus ``count``: how many empty formulas there are, which a caller acts on
        # and cannot recover from the prose.  ``parts`` carries the per-part split
        # for the same reason the empty-slot scan above does: the repair is done
        # in one part at a time.
        # The ``Fix`` line below leans on the converter side, which has refused
        # this whole family of commands since P29; this scan is the after-the-fact
        # half for documents that already exist (see the block above).
        issues.append({
            "severity": "warning",
            "code": "omml_empty_omath",
            "detail": (f"{empty_omaths} ``<m:oMath>`` element(s) have no "
                       f"children at all in {_part_breakdown(omath_parts)}; "
                       f"Word shows nothing (or an "
                       f"empty placeholder) where the formula should be. "
                       f"Cause: latex2mathml turns ``\\rule`` / ``\\hspace`` "
                       f"(and the rest of that family) into ``<mspace>``, for "
                       f"which MML2OMML.XSL has no template, so the whole math "
                       f"element comes out empty; an empty group ``{{}}`` or a "
                       f"``\\def`` that is never used leaves the same shape. "
                       f"Fix: re-convert the source with the current chain "
                       f"(it refuses these commands) or delete the empty "
                       f"formula."),
            "count": empty_omaths,
            "parts": [part for part, _ in omath_parts],
        })

    # --- OMML text carrying leftover LaTeX commands -----------------------
    # ``latex2mathml`` does not fail on a control sequence it does not know:
    # it emits the command **as literal text**, which ``MML2OMML.XSL`` copies
    # into ``<m:t>``.  The formula then renders as ``\eqno`` / ``\textwidth``
    # in the body of the document, while the whole chain reports success —
    # conversion raises nothing, ``docx_mathify`` counts only exceptions in
    # ``stats["failed"]``, and ``math_omml.assert_legal`` inspects structure,
    # never text.  Measured on three documents produced that way: every one of
    # them came back ``{"ok": true, "issues": []}``, exit 0.
    #
    # This is the **after-the-fact** half of that guard.  The converter side
    # rejects such input before it becomes OMML, which treats the cause; this
    # scan is for documents that already exist — produced by an older skill, by
    # another tool, or before that refusal shipped.
    #
    # Deliberately a **local implementation, not an import** from
    # ``math_omml``.  This script's whole design is "the package is examined
    # without the conversion chain": it reads parts with the stdlib (``zipfile``
    # + lxml) and must keep working on a machine where the conversion
    # dependencies are absent or half-installed.  ``math_omml`` imports
    # ``latex2mathml`` at module scope and needs ``MML2OMML.XSL`` from Office;
    # importing it here would drag both onto a health check.  So the pattern is
    # duplicated rather than shared: one line of regex is a fair price for an
    # import edge that would otherwise exist only to save it.
    #
    # Severity is **warning** for the reason spelled out above the empty-slot
    # scan: this report feeds pass/fail decisions downstream, and Word opens
    # these documents — it merely draws the backslash text.  Content that
    # shows the wrong thing is worth naming, but it must not reject a file
    # that opens.  So ``ok`` and the exit code do not move, and a document
    # with no residue gets no issue at all (no key, no ``count: 0`` noise).
    #
    # Why ``<m:t>`` and only ``<m:t>``: a backslash in ``<w:t>`` is ordinary
    # body text — ``C:\Users\me`` in a paragraph is correct content, not
    # residue — so the scan must not reach outside the math namespace.  Inside
    # it, Word's markup does not spell backslash commands, so a run that *is*
    # one came through from LaTeX.  Note the ``is``: the scan asks whether a run
    # equals a command, not whether one appears somewhere in it — see
    # ``LATEX_RESIDUE_RE``, which also records the boundaries it accepts.
    residue_runs = 0
    residue_parts: list[tuple[str, int]] = []
    residue_cmds: list[str] = []
    for part, part_root in omml_parts:
        runs_in_part = 0
        for math_text in part_root.iter(f"{{{M}}}t"):
            # Anchored match against each whitespace-separated **token**, not
            # against the whole run and not a substring search.  ``split()``
            # also splits on NBSP, which is how the converter spaces text mode,
            # so a command inside ``\text{…}`` still stands alone as a token.
            # See ``LATEX_RESIDUE_RE`` for the two shapes this reconciles and
            # the two boundaries it accepts.
            hits = [tok for tok in (math_text.text or "").split()
                    if LATEX_RESIDUE_RE.match(tok)]
            if not hits:
                continue
            runs_in_part += 1
            for cmd in hits:
                if cmd not in residue_cmds:  # de-duplicated, part order
                    residue_cmds.append(cmd)
        if runs_in_part:
            residue_runs += runs_in_part
            residue_parts.append((part, runs_in_part))
    if residue_runs:
        # Same shape as every other issue here (severity / code / detail), plus
        # ``count`` (how many math runs are wrong — the number a caller acts on),
        # ``samples`` (the first three distinct command names, so the report
        # says *which* commands without dumping the whole document) and
        # ``parts`` (which parts they are in).  Still **one issue for the whole
        # document**, not one per run or per part: the caller needs "is this
        # formula broken", and a 40-command formula would otherwise bury every
        # other finding.
        issues.append({
            "severity": "warning",
            "code": "omml_latex_residue",
            "detail": (f"{residue_runs} ``<m:t>`` run(s) in "
                       f"{_part_breakdown(residue_parts)} are a "
                       f"LaTeX command name rendered as literal text "
                       f"({len(residue_cmds)} distinct); Word shows the "
                       f"backslash text in the formula. Cause: latex2mathml "
                       f"emits an unsupported control sequence as plain "
                       f"text instead of failing, and MML2OMML.XSL copies "
                       f"it into ``<m:t>``."),
            "count": residue_runs,
            "samples": residue_cmds[:3],
            "parts": [part for part, _ in residue_parts],
        })

    # --- bare script markers in body text ---------------------------------
    # ``docx_create`` writes its ``text`` field into the run verbatim, so a
    # source line meant as “(m0-qt)^(-f/q)” keeps a literal caret and Word
    # draws an ordinary character where a superscript was meant.  The package
    # is legal, every reference resolves and no ``w:rPr`` is out of range, so
    # nothing above can see it - this is the only check that reads what the
    # run *says*.
    #
    # Severity is **warning** for the reason spelled out above the OMML scans:
    # Word opens these files and draws every glyph, so a health check must not
    # reject them.  ``ok`` and the exit code do not move, and a document whose
    # body carries no ``_`` / ``^`` at all gets no issue - no key, no
    # ``count: 0`` noise.
    #
    # Scope is ``w:t`` **outside** ``m:oMath``.  Inside a formula ``^`` and
    # ``_`` are how the source is spelled, not what the reader sees, and the
    # OMML case is already covered by the three scans above.  The five parts
    # are the same list those scans walk, for the same reason: a chapter
    # formula in a running head is ordinary in a thesis, and a stray ``_`` in a
    # footnote is just as visible as one in the body.
    #
    # The conversion is deliberately *not* where this is fixed: turning ``_``
    # into a subscript automatically would mangle ``snake_case`` /
    # ``BEFORE_MARKER`` / every code fragment, and this project already decided
    # that (PLAN 3.2).  So the report names the spot and the repair, and leaves
    # the author to choose ``latex`` or ``runs`` with ``superscript`` /
    # ``subscript``.
    bare_runs = 0
    bare_markers = 0
    bare_parts: list[tuple[str, int]] = []
    bare_samples: list[str] = []
    bare_identifier_runs = 0
    for part, part_root in omml_parts:
        runs_in_part = 0
        for text_el in part_root.iter(f"{{{W}}}t"):
            text = text_el.text or ""
            if "_" not in text and "^" not in text:
                continue
            if _inside_math(text_el):
                continue
            offsets = _bare_script_offsets(text)
            if not offsets:
                # Only identifier-shaped markers (``keep_together``).  Counted
                # so the report can say it looked and stayed quiet, never
                # reported as a finding.
                bare_identifier_runs += 1
                continue
            runs_in_part += 1
            bare_markers += len(offsets)
            # One sample per **run**, not per marker: a run holding four
            # markers would otherwise fill all three slots with windows of the
            # same sentence, and the 2nd and 3rd teach the reader nothing.
            sample = _bare_script_sample(text, offsets[0])
            if sample not in bare_samples and len(bare_samples) < 3:
                bare_samples.append(sample)
        if runs_in_part:
            bare_runs += runs_in_part
            bare_parts.append((part, runs_in_part))
    if bare_runs:
        # Same shape as every other issue here (severity / code / detail), plus
        # ``count`` (how many ``w:t`` runs carry a lost marker - the number a
        # caller acts on), ``samples`` (at most three windows, so the report
        # names the spots without dumping the document) and ``parts`` (which
        # files to open).  One issue for the whole package, not one per run:
        # a document built from 29 such paragraphs would otherwise bury every
        # other finding.
        #
        # The detail says out loud that this is **not** a conversion failure
        # and that identifier-shaped runs were skipped: both are the first two
        # questions a reader asks, and a bare count leaves them to guess.
        identifier_note = ""
        if bare_identifier_runs:
            identifier_note = (
                f" {bare_identifier_runs} further run(s) carry only "
                f"identifier-shaped markers (``snake_case``, "
                f"``BEFORE_MARKER``, file names) and were **not** counted.")
        issues.append({
            "severity": "warning",
            "code": "bare-script-marker",
            "detail": (
                f"{bare_runs} body ``<w:t>`` run(s) in "
                f"{_part_breakdown(bare_parts)} hold a bare ``_`` or ``^`` "
                f"({bare_markers} marker(s)); Word draws those as ordinary "
                f"characters, not as a superscript or subscript. "
                f"This is **not** a conversion error: ``docx_create`` writes "
                f"its ``text`` field into the run verbatim and never runs "
                f"``docx_mathify``, whose plain-script tier would have turned "
                f"them into ``w:vertAlign``. "
                f"Fix: write the passage as a ``latex`` block (``x^2`` / "
                f"``U_r``) or split it into ``runs`` carrying "
                f"``superscript`` / ``subscript``; leave genuine identifiers "
                f"(``snake_case``) as they are."
                f"{identifier_note}"),
            "count": bare_runs,
            "samples": bare_samples,
            "parts": [part for part, _ in bare_parts],
        })

    # --- a CJK face that jumps between parts ------------------------------
    # ``fix_fonts`` used to walk only ``word/document.xml`` and
    # ``word/styles.xml``, so a header kept whatever face it had while the body
    # was rewritten.  The package stays legal and every glyph renders, which is
    # why nothing above notices: this is a **look** defect, like
    # ``metadata-fingerprint``, and stays a warning for the same reason.
    #
    # The comparison is across parts, never inside one.  A heading at 微软雅黑
    # over a body at 宋体 is exactly how ``fix_fonts`` dispatches and must not
    # be reported - so the question is not "does this document use more than
    # one face" but "does a part draw its CJK in a different face from the
    # body".  The body's face is the mode of its non-formula runs; a part
    # whose mode differs is reported.
    #
    # Formula runs are skipped on both sides: ``math_omml.apply_math_font``
    # writes ``eastAsia=Times New Roman`` onto every ``m:r``, and in a
    # formula-heavy document they outnumber the prose - measured on this
    # repo's corpus that pulls the body's mode to Times New Roman, which is
    # not a CJK face at all.  Ancestry decides, not ``id()`` (a proxy is
    # rebuilt between visits; PLAN 3.1).
    #
    # **Run-level only.**  A face that arrives through ``w:eastAsiaTheme`` or
    # the style chain is not resolved here, and the detail says so: measured
    # on 400 documents, only 4 declare ``eastAsia`` in ``styles.xml`` and only
    # 1 in body runs, so this check is a guard against a specific mistake,
    # not a survey of every face a document uses.
    def _cjk_mode(root) -> tuple[str | None, int]:
        """``(mode, count)`` of explicit ``w:eastAsia`` on non-formula runs."""
        seen: dict[str, int] = {}
        for r in root.iter(f"{{{W}}}r"):
            node = r.getparent()
            while node is not None and node.tag != f"{{{M}}}oMath":
                node = node.getparent()
            if node is not None:
                continue                      # inside a formula: TNR, not prose
            for rf in r.iter(f"{{{W}}}rFonts"):
                face = rf.get(f"{{{W}}}eastAsia")
                if face:
                    seen[face] = seen.get(face, 0) + 1
        if not seen:
            return None, 0
        face, count = max(seen.items(), key=lambda kv: kv[1])
        return face, count

    body_face, body_count = _cjk_mode(doc_root)
    if body_count:
        odd: list[tuple[str, str]] = []
        for part, part_root in omml_parts:
            if part == "word/document.xml":
                continue
            face, count = _cjk_mode(part_root)
            if face and face != body_face:
                odd.append((part, face))
        if odd:
            issues.append({
                "severity": "warning",
                "code": "font-eastern-asia-mismatch",
                "detail": (
                    f"{len(odd)} part(s) draw Chinese in a different face "
                    f"from the body ({body_face}): "
                    + ", ".join(f"{p} at {f}" for p, f in odd)
                    + ". The glyphs render, so the package is fine, but a "
                      "running head in another face reads as a different "
                      "document on every page. Fix: run "
                      "``fix_fonts.py`` (it covers headers, footers, "
                      "footnotes and endnotes) or align the faces by hand. "
                      "Run-level ``w:rFonts`` only: a face that arrives "
                      "through ``w:eastAsiaTheme`` or the style chain is "
                      "not resolved here."),
                "count": len(odd),
                "parts": [p for p, _ in odd],
            })
    # --- footer semantics -------------------------------------------------
    # Everything above asks "does this name resolve to a part" and "is this
    # markup shaped legally".  None of it asks whether the *content* of a
    # footer survives being rendered, and a footer pushed into a 4.56 pt wide
    # floating text box passes every check in this file: legal XML, resolving
    # rels, a real PAGE field.  Measured on the document that started P17:
    # ``{"ok": true, "issues": []}`` while the page number was clipped at two
    # digits.  So the whole footer semantics live in `docx_footer` and this is
    # only the wiring — one implementation, two entry points.
    #
    # "Cannot read it" must not become a traceback: `footer_issues` swallows
    # its own failures into a warning, so a broken footer part degrades to
    # ``footer-check-skipped`` instead of losing the report.  The import is
    # guarded for the same reason — a sibling module that will not import (an
    # incomplete install, a name that moved) must not turn every document into
    # a crash of *this* script.
    try:
        from docx_footer import footer_issues
    except Exception as exc:                       # noqa: BLE001 - by design
        _issue(issues, "warning", "footer-check-skipped",
               "docx_footer unavailable (%s: %s)" % (type(exc).__name__, exc))
    else:
        issues.extend(footer_issues(path))

    # --- python-docx can open it ------------------------------------------
    try:
        from docx import Document
        Document(path)
    except Exception as exc:
        _issue(issues, "error", "python-docx-open-failed", str(exc))

    ok = not any(i["severity"] == "error" for i in issues)
    return {"ok": ok, "issues": issues}


def main() -> int:
    ap = argparse.ArgumentParser(
        description="Health-check a .docx (not XSD schema validation).")
    ap.add_argument("path", help="the .docx file to check")
    args = ap.parse_args()

    # ---- 双契约：输入错误退 2，内容问题仍退 1（P9-C）---------------------
    # 本脚本是全仓唯一一个「1 有正当语义」的 CLI：`ok:false` + `issues` 是它的
    # 正常产出，`1` 表示**文档是真的、但内容有 error**。所以这里只把「输入根本
    # 不是包」这三档提到 2，**内容那一档的 JSON 输出一个字都不动**。
    #
    # 旧行为（实测 2026-11-11）：三档全部落进 `validate()` 的 `zipfile.ZipFile`
    # except 分支，被收成一条 `not-a-zip` issue → **exit 1 + JSON**。于是
    # 「路径写错了」和「文档坏了」在调用方眼里是同一件事，唯一区别是 issue 的
    # code —— 而任何 `if rc: 报错` 的调用方都会把它当成文档问题去修文档。
    #
    # stdout 在拒绝路径上必须为空：成功与「内容有问题」两条路都会打 JSON，
    # 空的 stdout 才不会被 `json.loads` 读成一个空报告。
    try:
        _check_input(args.path)
    except InputError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2

    report = validate(args.path)
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
