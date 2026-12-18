#!/usr/bin/env python3
# MIT License. Part of the Hermes docx skill.
"""Render a .docx the way a reader sees it: PDF, per-page PNG, layout lint JSON.

Usage::

    docx_preview.py IN.docx [--pdf OUT.pdf] [--pages DIR] [--dpi 110]
                            [--lint] [--min-fill 0.40] [--json | --text]

Three capabilities, all optional and composable (at least one is required):

``--pdf OUT.pdf``
    Convert with a headless LibreOffice (``soffice --convert-to pdf``).  The
    conversion is **synchronous**: ``subprocess.run`` waits for the child, so
    the PDF exists (or does not) when the call returns.  The old PowerShell
    advice ``Start-Process soffice ...`` without ``-Wait`` is the reason this
    bullet exists: it returns immediately, the exit code is empty, and the
    "converted" file is still being written.
``--pages DIR``
    One PNG per PDF page, named ``page-001.png`` … (``page-%03d.png``), at
    ``--dpi`` (default 110, the same default as
    ``tools/word_accept.py:probe_word``).
``--lint``
    A layout report: fill ratio per page, half-empty pages, blank pages,
    images wider than the text block, tables split across a page break, and a
    lone character on a page's last line.

Why this file exists
--------------------
Before it, the only way to *see* a generated .docx was: export to PDF by hand,
convert each page to PNG by hand, then look at the pictures.  That loop ate
most of a 13-round iteration on a real assignment -- every round paid the same
tax, and nothing in the repository could answer "is page 4 half empty?".  The
lint half of this tool answers it in one command.

Rendering shape is deliberately identical to
``tools/word_accept.py:_render_pngs`` (``:1585-1611``) and
``tools/word_accept.py:_pdf_from_word`` (``:1568-1582``): the same
``page-%03d.png`` names, the same ``limit=400`` overflow guard, the same
``get_pixmap(dpi=...)`` call, and the same footer text band
(``y >= 0.88 * page height``).  Two independent ``fitz`` implementations drift;
one shape does not.  See ``docs/reports/P12-R1B-PREVIEW.md`` §2 for the exact
差异表.

Exit codes (D-024 four-tier convention, ``3`` is not used here)
--------------------------------------------------------------
``0``  success.  Lint findings are *output*, not failure: a report that names
       three half-empty pages is a successful run.
``2``  usage / input error -- the path does not exist, is a directory, is not a
       ZIP package, is not a Word package, or the argv contradicts itself.
       Refused **before** anything is read or written: stdout stays empty and
       stderr holds exactly one ``error:``-prefixed line.
``1``  the input is a real document but this machine cannot process it: no
       LibreOffice, no PyMuPDF, the conversion failed, or the PDF LibreOffice
       produced has zero pages.

Layering
--------
``fitz`` is imported **inside** functions, never at module scope.  The reason is
pinned by ``tests/test_word_accept_xml.py:149-164``: a module-level
``import fitz`` cannot even be *imported* on a runner without PyMuPDF, so the
render tests could not be skipped -- they would fail at collection time.  The
same ban covers ``win32com`` / ``pythoncom`` / ``lxml``: this tool never drives
Word and never parses DOCX XML.
"""
from __future__ import annotations
import _bootstrap  # noqa: F401

import argparse
import contextlib
import io
import json
import math
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

# 输入校验三件套由 `docx_read` 单一拥有（D-028）：这里只 import、不复制判定。
# `docx_validate.py` / `docx_edit.py` / `docx_mathify.py` 同形。
from docx_read import InputError, _check_input, _open_document

# 正文宽度的唯一实现（`docx_create.py:199`）。P12-C 的 `width_frac` 也用它，
# 两处必须同一个数，否则「图片超宽」与「图片按 fraction 缩放」会互相打脸。
from docx_create import content_width_mm

# --------------------------------------------------------------------- constants
PAGE_DPI = 110
"""Default PNG resolution.  Same as ``word_accept.probe_word(dpi=110)``."""

PAGE_LIMIT = 400
"""Overflow guard copied from ``word_accept._render_pngs(limit=400)``: a
document with 900 pages is a mistake, not something to rasterise for six
minutes."""

FOOTER_BAND_START = 0.88
"""Body text ends above ``0.88 * page height``; below that is the footer.

Copied from ``word_accept._render_pngs`` (which reads the footer *from* that
band).  Here the same constant is used in the opposite direction: footer
content is **excluded** from the fill ratio and from the "last line" check,
because a page number sitting at the bottom of an otherwise empty page would
otherwise make that page look full.
"""

DEFAULT_MIN_FILL = 0.40
"""``--min-fill`` default: below this share of the page is "half empty".

0.40 is the number the P12 report asked for.  A dense A4 body page measures
roughly 0.75-0.90 by :func:`_fill_ratio`, a page holding two lines of text
roughly 0.02-0.05, so the threshold sits in a wide gap rather than on a cliff.
"""

DEFAULT_MARGIN_MM = 25.4
"""Fallback top/bottom margin when the section does not report one."""

DEFAULT_MAX_TAIL_GAP = 60.0
"""``--max-tail-gap`` default, in mm: a page whose body ink stops more than
60 mm above the bottom of the text block is reported as a ``gap_page``.

60 mm is the value the P17 report asked for, and it was chosen against the real
corpus, not from taste: an A4 page with 25.4 mm margins has a 246 mm text block,
so 60 mm of tail white means the last quarter of the page is empty — visible to
a reader, and well past the few millimetres a normal last line leaves.  Measured
on the corpus in ``docs/reports/P17-B-LAYOUT.md``: full pages sat at 0-25 mm,
the genuinely half-used pages at 120-170 mm, so the threshold sits in a wide
valley.  The companion ``fill_ratio`` (a *ratio*) is deliberately left alone:
that one is scale-free and already has consumers.
"""

PT_PER_MM = 72.0 / 25.4
"""1 mm in PostScript points (PDF user units)."""

HEADER_TOLERANCE_PT = 1.0
"""How far **above** the text-block top a block must end to count as a header.

A block whose bottom edge lands on the text-block top is body text starting at
the margin; requiring a full point of clearance keeps a first line that
coincides with the margin (float rounding puts ``70.85 <= 70.85`` on a knife
edge) and still catches every real header, which sits in the margin itself --
the measured corpus header ended 12.15 pt above it.  Erring this way is safe:
a header that escapes the cut produces a *visible* negative ``head_gap_mm``,
while a wrongly deleted body line is silent.

(Note: the string above is documentation for a *reader*, not a real docstring —
these are floats, and a float has no ``__doc__`` slot.  Same convention as
``PT_PER_MM`` above: the literal sits directly under its assignment so the
constant and its rationale stay together.)
"""

WIDTH_TOLERANCE_PT = 1.0
"""Images are flagged only when they exceed the text block by more than a
point: margins round-trip through twips (a 20 mm margin reads back as
20.0015 mm), so an exactly-full-width image must not be reported."""

SPLIT_TOLERANCE_PT = 8.0
"""How close to the margin a table edge must sit to count as "ran off the
page".  LibreOffice shifts a table by a few points depending on row padding."""

DEFAULT_TIMEOUT = 180
"""Seconds allowed for one ``soffice`` conversion."""

SOFFICE_ENV = "SOFFICE_PATH"

SOFFICE_CANDIDATES = (
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/usr/bin/soffice",
    "/usr/local/bin/soffice",
    "/usr/lib/libreoffice/program/soffice",
    "/opt/libreoffice/program/soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
)


class PreviewError(Exception):
    """The document is fine, this machine is not (or the conversion failed).

    Distinct from :class:`docx_read.InputError` on purpose: ``InputError`` means
    "you named the wrong thing" (exit 2, refuse before doing anything), while
    this means "your document is real but I cannot render it here" (exit 1,
    after the input was accepted).  Keeping them apart is what makes the two
    exit codes honest instead of decorative.
    """


# ------------------------------------------------------------------- dependencies
def _fitz():
    """Import PyMuPDF lazily and return the module.

    **Never** at module scope -- see the module docstring.  A local import also
    means the "PyMuPDF missing" path is a clean ``exit 1`` with one line on
    stderr instead of an import-time traceback that no ``skipif`` can catch.
    """
    import fitz

    return fitz


def py_mupdf_reason() -> str | None:
    """``None`` when PyMuPDF is importable, else the one-line reason.

    Returning the reason rather than a bool keeps the diagnostic honest: "no
    PyMuPDF" and "PyMuPDF is installed but broken" are different repairs.
    """
    try:
        _fitz()
    except Exception as exc:  # ImportError, or a broken shared library
        return "PyMuPDF (fitz) is not importable: %s" % _one_line(exc)
    return None


def find_soffice() -> tuple[str | None, str | None]:
    """Locate the LibreOffice binary.  Returns ``(path, reason_when_missing)``.

    ``SOFFICE_PATH`` wins over every candidate and **disables the fallback**:
    when it is set, an unusable value is an error rather than a hint.  That is
    what makes the failure path testable -- point it at a path that does not
    exist and the tool must refuse instead of quietly finding the real
    LibreOffice next to it.
    """
    override = os.environ.get(SOFFICE_ENV, "").strip()
    if override:
        if Path(override).is_file():
            return override, None
        return None, ("%s=%s is not an existing file" % (SOFFICE_ENV, override))
    for candidate in SOFFICE_CANDIDATES:
        if Path(candidate).is_file():
            return candidate, None
    for name in ("soffice", "soffice.exe", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found, None
    return None, (
        "no LibreOffice found; looked at %s and at PATH. Set %s to the soffice "
        "binary, or install LibreOffice." % (", ".join(SOFFICE_CANDIDATES),
                                             SOFFICE_ENV))


def _one_line(exc_or_text) -> str:
    """Collapse anything to a single line -- stderr must be exactly one line."""
    return " ".join(str(exc_or_text).split())


def _same_file_alias(path_a, path_b) -> bool:
    """True when *path_a* and *path_b* can name the same filesystem object.

    Two independent checks, because each covers aliases the other misses:

    * canonical spelling -- ``Path.resolve()`` folds relative/absolute
      spellings, ``..`` segments and symlinks, and ``os.path.normcase`` folds
      case on Windows.  This needs no existing output file.
    * ``os.path.samefile`` -- asks the OS for the identity of two existing
      files, which is the only way to catch hard links (different paths, same
      inode).  It is tried only when the spellings differ, and any stat
      failure simply means "not the same known file".
    """
    try:
        real_a = os.path.normcase(str(Path(path_a).resolve()))
        real_b = os.path.normcase(str(Path(path_b).resolve()))
        if real_a == real_b:
            return True
    except (OSError, RuntimeError):
        # Unresolvable spelling (e.g. a symlink loop): let samefile decide.
        pass
    try:
        return os.path.samefile(path_a, path_b)
    except (OSError, ValueError):
        return False


def _tail(proc, limit: int = 300) -> str:
    """Last ``limit`` characters of a finished process' output, as one line.

    LibreOffice is chatty and sometimes writes the useful sentence in the middle
    of a Java stack trace; keep the tail and drop everything else so the error
    stays one line.
    """
    text = " ".join(((proc.stdout or "") + " " + (proc.stderr or "")).split())
    return text[-limit:] if len(text) > limit else text


# ----------------------------------------------------------------------- convert
def convert_to_pdf(docx_path: str, out_dir, soffice: str,
                   timeout: int = DEFAULT_TIMEOUT) -> tuple[str, float]:
    """``soffice --headless --convert-to pdf`` into *out_dir*.

    Returns ``(pdf_path, seconds)``.  Raises :class:`PreviewError` when the
    conversion fails, when LibreOffice exits 0 without writing a PDF, or when
    what it wrote is not a PDF (a zero-byte file happens when the profile is
    locked by another instance -- hence the throw-away
    ``-env:UserInstallation`` below).

    ``subprocess.run`` is *the* synchronous wait: it does not return until the
    child has exited.  The P10 landmine was
    ``Start-Process soffice -ArgumentList ...`` without ``-Wait``, which returns
    at once, leaves ``$LASTEXITCODE`` empty, and hands you a half-written file.
    There is no equivalent mistake available here.
    """
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    # A throw-away profile per run: a second soffice sharing the default profile
    # blocks (or silently converts nothing).  as_uri() gives file:///C:/... on
    # Windows and file:///tmp/... elsewhere.
    profile = Path(tempfile.mkdtemp(prefix="docx-preview-lo-"))
    cmd = [
        soffice,
        "--headless",
        "--norestore",
        "--nologo",
        "--nolockcheck",
        "-env:UserInstallation=" + profile.as_uri(),
        "--convert-to", "pdf",
        "--outdir", str(out),
        str(docx_path),
    ]
    started = time.time()
    try:
        # ``encoding="utf-8"`` is mandatory, exactly as in
        # ``docx_template.py:_run_node``.  With bare ``text=True`` subprocess
        # decodes the child's pipes with ``locale.getpreferredencoding(False)``
        # -- cp936 on a Chinese Windows -- and soffice echoes the *path* it is
        # converting, so a Chinese directory name lands in the pipe as UTF-8
        # and the decode raises inside subprocess' own reader thread:
        #
        #     UnicodeDecodeError: 'gbk' codec can't decode byte 0xaf in
        #     position 46: illegal multibyte sequence
        #
        # The damage is worse than a crash: the exception kills the reader
        # thread, so ``_tail(proc)`` then sees an empty pipe, the real error
        # message is lost, and the process still exits 0 -- a false green.
        #
        # Measured on this machine (LibreOffice 25.8, cp936 console, UTF-8
        # mode off): soffice stdout and stderr are **UTF-8**, e.g.
        # ``b'...\\xe4\\xb8\\xad\\xe6\\x96\\x87\\xe7\\x9b\\xae\\xe5\\xbd\\x95...'``
        # decodes cleanly as UTF-8 and fails as cp936.  ``errors="replace"``
        # is the belt-and-braces rule: whatever a locale-localised soffice
        # build emits, this call must never raise UnicodeDecodeError.
        proc = subprocess.run(cmd, capture_output=True, text=True,
                              encoding="utf-8", errors="replace",
                              timeout=timeout, check=False)
    except subprocess.TimeoutExpired:
        raise PreviewError(
            "soffice did not finish within %d s converting %s"
            % (timeout, Path(docx_path).name)) from None
    except OSError as exc:
        raise PreviewError("cannot run soffice (%s): %s"
                           % (soffice, _one_line(exc))) from None
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    seconds = round(time.time() - started, 2)

    produced = out / (Path(docx_path).stem + ".pdf")
    if not produced.is_file():
        others = sorted(out.glob("*.pdf"))
        produced = others[0] if others else None
    if produced is None:
        raise PreviewError(
            "soffice exited %s but wrote no PDF: %s"
            % (proc.returncode, _tail(proc) or "(no output)"))
    if not _pdf_looks_valid(produced):
        raise PreviewError(
            "soffice wrote %s but it is not a PDF (%d bytes): %s"
            % (produced.name, produced.stat().st_size, _tail(proc) or "(no output)"))
    return str(produced), seconds


def _pdf_looks_valid(path) -> bool:
    """Cheap structural check: non-empty and starts with ``%PDF-``.

    This is the "exit code is not evidence" guard.  A conversion that returns 0
    while leaving a 0-byte or HTML-error file behind is the exact false green
    this check exists to refuse.
    """
    p = Path(path)
    try:
        if p.stat().st_size <= 0:
            return False
        with p.open("rb") as fh:
            return fh.read(5) == b"%PDF-"
    except OSError:
        return False


def pdf_page_count(pdf_path) -> int:
    """Page count, read through PyMuPDF.  Raises when the PDF cannot be opened."""
    fitz = _fitz()
    with fitz.open(str(pdf_path)) as pdf:
        return pdf.page_count


# ------------------------------------------------------------------------- pages
def render_pngs(pdf_path, png_dir, dpi: int = PAGE_DPI,
                limit: int = PAGE_LIMIT):
    """Per-page PNG.  Returns ``(paths, page_count, footers, truncated)``.

    Shape copied from ``tools/word_accept.py:_render_pngs`` (``:1585-1611``) so
    the two stay recognisably the same code:

    * the file name is ``page-%03d.png``, so page 7 sorts before page 10 and a
      shell glob is already in reading order;
    * ``page.get_pixmap(dpi=dpi).save(...)`` -- the same one-call raster;
    * ``limit`` caps the work and reports ``truncated`` instead of pretending
      the document had fewer pages;
    * the footer band is ``fitz.Rect(0, 0.88h, w, h)`` read with
      ``get_text("text", clip=band)``, which is also what the lint uses to keep
      page numbers out of the fill ratio.

    Differences from that function, both deliberate: this one *raises*
    :class:`PreviewError` instead of collecting an ``errors`` list (a CLI has
    somewhere to put the exit code), and it reports ``truncated``.
    """
    fitz = _fitz()
    out_dir = Path(png_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    paths = []
    footers = []
    pages = 0
    truncated = False
    try:
        with fitz.open(str(pdf_path)) as pdf:
            pages = pdf.page_count
            for i, page in enumerate(pdf, 1):
                if i > limit:
                    truncated = True
                    break
                target = out_dir / ("page-%03d.png" % i)
                page.get_pixmap(dpi=dpi).save(str(target))
                paths.append(str(target))
                band = fitz.Rect(0, page.rect.height * FOOTER_BAND_START,
                                 page.rect.width, page.rect.height)
                footers.append(" ".join(page.get_text("text", clip=band).split()))
    except Exception as exc:
        raise PreviewError("PNG rendering failed: %s" % _one_line(exc)) from None
    return paths, pages, footers, truncated


# -------------------------------------------------------------------------- lint
def _issue(issues, severity: str, code: str, detail: str) -> None:
    """One finding, in ``docx_validate._issue()``'s contract.

    ``{"severity": "error"|"warning", "code": ..., "detail": ...}`` -- the same
    three keys, the same two severities, so a caller that already understands a
    ``docx_validate`` report needs no second parser.  ``severity`` here is about
    how a reader would feel, not about the exit code: this tool exits 0 whenever
    it produced the report.
    """
    issues.append({"severity": severity, "code": code, "detail": detail})


def _body_blocks(page, header_band: bool = True,
                 body_top_pt: float | None = None) -> list[dict]:
    """Body text/image blocks, with the running header and footer removed.

    ``get_text("blocks")`` returns ``(x0, y0, x1, y1, text, block_no, type)``.
    A block that *starts* inside the footer band is footer content (page number,
    "第 3 页 共 8 页") and is dropped -- see :data:`FOOTER_BAND_START`.

    A block that ends **strictly above the text-block top** is a running header
    and is dropped too.  That cut is anchored on the document's own top margin
    (``body_top_pt``) and not on a fixed fraction of the page, because a
    fraction cannot tell a header from a body line: on A4 the 12% band ends at
    101 pt while a legitimate first body line starting at a 36 pt margin ends at
    92 pt, so a fraction-based cut would silently delete the first line of every
    tightly-margined document.  Measured, and pinned by
    ``test_a_body_line_near_the_top_is_not_mistaken_for_a_header``.

    When *body_top_pt* is None the header cut is skipped rather than guessed:
    the only safe fallback is the pre-P18 reading, and a missed header shows up
    as a negative ``head_gap_mm`` which is visible, whereas a deleted body line
    is not.

    *header_band* is a testing seam: pass ``False`` to reproduce the pre-P18
    reading and prove the cut is what changed it.
    """
    height = page.rect.height
    cutoff = height * FOOTER_BAND_START
    blocks = []
    for block in page.get_text("blocks"):
        x0, y0, x1, y1, text, _no, btype = block[:7]
        if y0 >= cutoff:
            continue
        if header_band and body_top_pt is not None \
                and y1 <= body_top_pt - HEADER_TOLERANCE_PT:
            continue
        blocks.append({"x0": x0, "y0": y0, "x1": x1, "y1": y1,
                       "text": text, "type": btype})
    return blocks


def _merged_height(blocks) -> float:
    """Total height of the **merged** bbox intervals of *blocks*, in points.

    Merged, not summed: overlapping boxes inside one paragraph must count once,
    otherwise a page reports more than 1.0 and two pages cannot be compared.
    """
    spans = sorted((b["y0"], b["y1"]) for b in blocks if b["y1"] > b["y0"])
    covered = 0.0
    cur0 = cur1 = None
    for y0, y1 in spans:
        if cur1 is None:
            cur0, cur1 = y0, y1
        elif y0 > cur1:
            covered += cur1 - cur0
            cur0, cur1 = y0, y1
        else:
            cur1 = max(cur1, y1)
    if cur1 is not None:
        covered += cur1 - cur0
    return covered


def _fill_ratio(blocks, page_height: float) -> float:
    """How far down the page its content reaches: ``span / page height``.

    ``span`` is the vertical extent of the **union** of the block boxes
    (:func:`_merged_height` applied to the whole set: bottommost ``y1`` minus
    topmost ``y0``), so this answers "how much of the page does the content
    occupy" -- the question a half-empty page fails.

    Why not ``sum(block heights) / page height``: that number is dominated by
    **line spacing**, which has nothing to do with how full the page is.  A
    completely full A4 page set at 1.5 spacing measures ``0.38`` that way, so an
    absolute threshold of ``0.40`` (the :data:`DEFAULT_MIN_FILL` the P12 report
    asked for) would flag every healthy page and the detector would be useless.
    Measured on a real LibreOffice render: full page ``0.958``, two-line page
    ``0.017`` -- the threshold sits in a wide valley between them.  The ink
    measure is still reported, as ``ink_ratio``, and is explicitly *not* the
    number the threshold is applied to.
    """
    if page_height <= 0 or not blocks:
        return 0.0
    top = min(b["y0"] for b in blocks)
    bottom = max(b["y1"] for b in blocks)
    span = max(0.0, bottom - top)
    return round(min(1.0, span / page_height), 3)


def _ink_ratio(blocks, page_height: float) -> float:
    """Share of the page height covered by ink, ignoring the gaps between lines.

    Informational only: this is the literal "bbox union height / page height"
    reading, and it is line-spacing dependent (see :func:`_fill_ratio`), so it is
    reported but never thresholded.
    """
    if page_height <= 0 or not blocks:
        return 0.0
    return round(min(1.0, _merged_height(blocks) / page_height), 3)


def _last_line(blocks) -> str:
    """The last text line of the page body, stripped.  ``""`` when there is none.

    "Last" is decided by the lowest ``y1``, and within that block by the last
    non-empty ``splitlines()`` entry -- a paragraph block holds several lines, so
    taking ``text`` whole would answer a different question.
    """
    text_blocks = [b for b in blocks if b["text"].strip()]
    if not text_blocks:
        return ""
    last = max(text_blocks, key=lambda b: b["y1"])
    lines = [line.strip() for line in last["text"].splitlines() if line.strip()]
    return lines[-1] if lines else ""


def _first_line(blocks) -> str:
    """The first text line of the page body, stripped.  ``""`` when there is none.

    The mirror of :func:`_last_line`: "first" is the smallest ``y0``, and within
    that block the first non-empty ``splitlines()`` entry.  Used to answer the
    question a bare gap measurement cannot — *is the following page starting a
    fresh paragraph, or is it the rest of something that got pushed over?*
    """
    text_blocks = [b for b in blocks if b["text"].strip()]
    if not text_blocks:
        return ""
    first = min(text_blocks, key=lambda b: b["y0"])
    lines = [line.strip() for line in first["text"].splitlines() if line.strip()]
    return lines[0] if lines else ""


def _text_bottom_mm(blocks) -> float | None:
    """Lowest ink on the page, in mm from the page's top edge.

    ``None`` for a page with no body blocks at all -- "nothing was printed here"
    is not the same reading as "ink ends at 0 mm", and a caller that folds them
    together reports a blank page as a huge tail gap.

    *Blocks* come from :func:`_body_blocks`, so footer content (page numbers)
    is already excluded; a page number at the bottom of an otherwise empty page
    must not count as body ink.
    """
    if not blocks:
        return None
    return round(max(b["y1"] for b in blocks) / PT_PER_MM, 2)


def _head_gap_mm(blocks, body_top_pt: float) -> float | None:
    """Blank between the top of the text block and the first line, in mm.

    Positive when the first line starts below the text-block top (normal), and
    **negative** when content starts above it — a paragraph with negative
    space-before, or a header word LibreOffice placed in the body layer.  The
    sign is kept rather than clamped: a negative value is evidence, not noise.
    """
    if not blocks:
        return None
    top = min(b["y0"] for b in blocks)
    return round((top - body_top_pt) / PT_PER_MM, 2)


def _tail_gap_mm(blocks, body_bottom_pt: float) -> float | None:
    """Blank between the lowest ink and the bottom of the text block, in mm.

    This is the number a person measures with a ruler when a page looks
    half-used: 8.3 cm of white paper above the bottom margin.  ``None`` when the
    page has no body blocks — see :func:`_text_bottom_mm`.

    Can be **negative** when content overflows the bottom margin (a table that
    would not split, a figure pushed down); kept signed for the same reason as
    :func:`_head_gap_mm`.

    Units: ``body_bottom_pt`` is points (say, 720.0 for a 792 pt page with a
    25.4 mm bottom margin) and the result is millimetres, so the conversion
    happens once, here.  Doing it at the call site mixes a millimetre reading
    with a point reading and flips the sign — which is exactly how the first
    version of this function reported a full page as ``-170 mm``.
    """
    bottom = _text_bottom_mm(blocks)
    if bottom is None:
        return None
    return round(body_bottom_pt / PT_PER_MM - bottom, 2)


def _image_boxes(page) -> list[tuple]:
    """Raw placement boxes of the images on this page, in points.

    These are the un-clipped boxes reported by MuPDF, kept unchanged for
    ``image_count`` and ``blank``.  Width checks use
    :func:`_effective_image_boxes` instead.
    """
    try:
        infos = page.get_image_info()
    except Exception:
        return []
    boxes = []
    for info in infos:
        bbox = info.get("bbox")
        if bbox:
            boxes.append(tuple(float(v) for v in bbox))
    return boxes


# --------------------------------------------------- clipped image geometry
# PDF image XObjects paint the unit square transformed by the current CTM.
# MuPDF's get_image_info()/get_bboxlog() report that full placement even when
# an enclosing ``W n`` / ``W* n`` clip hides most of it.  The small interpreter
# below follows only the graphics state that affects an image's visible box:
# q/Q, cm, clipping paths and Do (including nested Form XObjects).  It is not
# a renderer: unsupported clip shapes mark the current state unknown and that
# draw keeps its raw placement box, the pre-existing conservative behaviour.

_GEOM_EPS = 1e-7
_IDENTITY_MATRIX = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
_MAX_FORM_DEPTH = 32
_MAX_GEOM_STREAM_BYTES = 16 * 1024 * 1024
_MAX_GEOM_TOTAL_BYTES = 32 * 1024 * 1024
_MAX_GEOM_TOKENS = 2_000_000
# Interpreter-local budgets (one walker, normally one page).  Scan units are
# bytes examined by the lexer, including opaque strings/arrays/dicts/comments.
# Cached-token limits bound the lists kept for Forms; token execution is still
# charged separately for every call.  None of these bound MuPDF's own work.
_MAX_GEOM_SCAN_UNITS = 2_000_000
_MAX_GEOM_FORM_TOKENS = 65_536
_MAX_GEOM_CACHED_TOKENS = 131_072
_MAX_GEOM_Q_DEPTH = 256
_MAX_GEOM_OPERANDS = 4096
_MAX_GEOM_CLIP_VERTICES = 256
# Retained-footprint limits.  Geometry limits are per walker (page):
# active vertices span distinct clip polygons referenced by saved q frames
# and active Form frames plus vertices in paths under construction.  Work
# units are cumulative and never refunded by Q, pop or a failed allocation;
# they count clip-intersection operands/results and new geometry allocations.
# Draw records and cache entries have separate, published-entry limits.
# These counters bound the interpreter's Python objects, not allocator bytes,
# MuPDF decompression/parsing or the caller's raw-box and info lists.
_MAX_GEOM_DRAW_RECORDS = 4096
_MAX_GEOM_CACHE_ENTRIES = 4096
_MAX_GEOM_ACTIVE_VERTICES = 4096
_MAX_GEOM_GEOMETRY_WORK = 65_536


class _UnsupportedImageGeometry(Exception):
    """Internal signal to fall back to raw placement boxes for this page."""


class _GeomBudgetExceeded(_UnsupportedImageGeometry):
    """A charged geometric budget was crossed; never swallow this locally."""


def _geom_apply(matrix, x, y):
    a, b, c, d, e, f = matrix
    return (a * x + c * y + e, b * x + d * y + f)


def _geom_multiply(first, second):
    """Matrix equivalent to applying *first*, then *second*."""
    a, b, c, d, e, f = first
    A, B, C, D, E, F = second
    return (A * a + C * b, B * a + D * b,
            A * c + C * d, B * c + D * d,
            A * e + C * f + E, B * e + D * f + F)


def _geom_area(poly):
    total = 0.0
    for index, (x1, y1) in enumerate(poly):
        x2, y2 = poly[(index + 1) % len(poly)]
        total += x1 * y2 - x2 * y1
    return total * 0.5


def _geom_same(a, b):
    return abs(a[0] - b[0]) <= _GEOM_EPS and abs(a[1] - b[1]) <= _GEOM_EPS


def _geom_clean(poly):
    out = []
    for point in poly:
        if not out or not _geom_same(out[-1], point):
            out.append(point)
    if len(out) > 1 and _geom_same(out[0], out[-1]):
        out.pop()
    return out


def _geom_as_convex_clip(poly):
    """Return a strictly convex, simple polygon; ``[]`` for an empty path.

    Local turn signs alone do not prove convexity (a pentagram has five
    same-sign turns yet self-intersects).  Reject zero/uncertain turns,
    non-convex turns, and any pair of non-adjacent edges that meets or is
    too close to classify.  ``_UnsupportedImageGeometry`` makes callers keep
    the raw placement instead of under-estimating the visible geometry.
    Curves are rejected before they reach this helper.
    """
    points = _geom_clean(poly)
    if len(points) < 3:
        return []
    if len(points) > _MAX_GEOM_CLIP_VERTICES:
        raise _UnsupportedImageGeometry("clip vertex budget")
    if not all(math.isfinite(x) and math.isfinite(y) for x, y in points):
        raise _UnsupportedImageGeometry("non-finite clipping path")
    count = len(points)
    max_edge_sq = 0.0
    for index in range(count):
        a = points[index]
        b = points[(index + 1) % count]
        dx, dy = b[0] - a[0], b[1] - a[1]
        max_edge_sq = max(max_edge_sq, dx * dx + dy * dy)
    tol = _GEOM_EPS * max(1.0, max_edge_sq)
    signs = set()
    for index in range(count):
        prev = points[index - 1]
        cur = points[index]
        nxt = points[(index + 1) % count]
        cross = ((cur[0] - prev[0]) * (nxt[1] - cur[1])
                 - (cur[1] - prev[1]) * (nxt[0] - cur[0]))
        if not math.isfinite(cross) or abs(cross) <= tol:
            raise _UnsupportedImageGeometry("zero or uncertain turn")
        signs.add(1 if cross > 0 else -1)
    if len(signs) != 1:
        raise _UnsupportedImageGeometry("non-convex clipping path")

    def orient(a, b, c):
        return ((b[0] - a[0]) * (c[1] - a[1])
                - (b[1] - a[1]) * (c[0] - a[0]))

    for i in range(count):
        a = points[i]
        b = points[(i + 1) % count]
        for j in range(i + 1, count):
            # Adjacent edges share exactly one expected endpoint.
            if j == i + 1 or (i == 0 and j == count - 1):
                continue
            c = points[j]
            d = points[(j + 1) % count]
            sides = (orient(a, b, c), orient(a, b, d),
                     orient(c, d, a), orient(c, d, b))
            if any(not math.isfinite(v) or abs(v) <= tol for v in sides):
                raise _UnsupportedImageGeometry("touching or uncertain edges")
            if ((sides[0] > 0) != (sides[1] > 0)
                    and (sides[2] > 0) != (sides[3] > 0)):
                raise _UnsupportedImageGeometry("self-intersecting clipping path")
    if abs(_geom_area(points)) <= tol:
        raise _UnsupportedImageGeometry("uncertain clip area")
    return points


def _geom_segment_hit(a, b, c, d):
    """Intersection of line a->b with line c->d (used while clipping)."""
    rx, ry = b[0] - a[0], b[1] - a[1]
    sx, sy = d[0] - c[0], d[1] - c[1]
    denom = rx * sy - ry * sx
    if abs(denom) <= _GEOM_EPS:
        return b
    t = ((c[0] - a[0]) * sy - (c[1] - a[1]) * sx) / denom
    t = min(1.0, max(0.0, t))
    return (a[0] + t * rx, a[1] + t * ry)


def _geom_intersect(subject, clip):
    """Intersect two convex polygons (Sutherland-Hodgman)."""
    if not subject or not clip:
        return []
    area = _geom_area(clip)
    if abs(area) <= _GEOM_EPS:
        return []
    sign = 1.0 if area > 0 else -1.0
    out = list(subject)
    count = len(clip)
    for index in range(count):
        if not out:
            return []
        a = clip[index]
        b = clip[(index + 1) % count]
        ex, ey = b[0] - a[0], b[1] - a[1]

        def side(point):
            return sign * (ex * (point[1] - a[1]) - ey * (point[0] - a[0]))

        inp = out
        out = []
        prev = inp[-1]
        prev_in = side(prev) >= -_GEOM_EPS
        for cur in inp:
            cur_in = side(cur) >= -_GEOM_EPS
            if cur_in:
                if not prev_in:
                    out.append(_geom_segment_hit(prev, cur, a, b))
                out.append(cur)
            elif prev_in:
                out.append(_geom_segment_hit(prev, cur, a, b))
            prev, prev_in = cur, cur_in
        out = _geom_clean(out)
    if len(out) < 3 or abs(_geom_area(out)) <= _GEOM_EPS:
        return []
    return out


def _geom_bbox(poly):
    if not poly:
        return None
    xs = [p[0] for p in poly]
    ys = [p[1] for p in poly]
    box = (min(xs), min(ys), max(xs), max(ys))
    if box[2] - box[0] <= _GEOM_EPS or box[3] - box[1] <= _GEOM_EPS:
        return None
    return box


def _geom_signed_area2(poly):
    """Twice the signed area, evaluated relative to the first vertex."""
    if len(poly) < 3:
        return 0.0
    x0, y0 = poly[0]
    total = 0.0
    for index in range(1, len(poly)):
        ax, ay = poly[index][0] - x0, poly[index][1] - y0
        bx, by = poly[(index + 1) % len(poly)][0] - x0, poly[(index + 1) % len(poly)][1] - y0
        total += ax * by - ay * bx
    return total


def _geom_point_segment_dist_sq(point, a, b):
    dx, dy = b[0] - a[0], b[1] - a[1]
    length_sq = dx * dx + dy * dy
    if length_sq == 0.0:
        return (point[0] - a[0]) ** 2 + (point[1] - a[1]) ** 2
    t = ((point[0] - a[0]) * dx + (point[1] - a[1]) * dy) / length_sq
    t = min(1.0, max(0.0, t))
    px, py = a[0] + t * dx, a[1] + t * dy
    return (point[0] - px) ** 2 + (point[1] - py) ** 2


def _geom_segments_dist_sq(a, b, c, d):
    return min(_geom_point_segment_dist_sq(a, c, d),
               _geom_point_segment_dist_sq(b, c, d),
               _geom_point_segment_dist_sq(c, a, b),
               _geom_point_segment_dist_sq(d, a, b))


def _geom_as_simple_clip(poly, charge=None):
    """Normalize one all-straight, simple clipping polygon of either turn.

    Consecutive repeated endpoints and exactly collinear vertices between
    their neighbours are removed.  A numerically uncertain turn/touch raises
    instead of guessing.  The returned counter-clockwise polygon is used
    only for the non-convex path, so the frozen convex fast path keeps its
    original accounting and behaviour.
    """
    spend = _geom_no_spend if charge is None else charge
    points = []
    for point in poly:
        spend(1)
        x, y = float(point[0]), float(point[1])
        if not (math.isfinite(x) and math.isfinite(y)):
            raise _UnsupportedImageGeometry('non-finite simple clipping path')
        if points and _geom_same(points[-1], (x, y)):
            continue
        points.append((x, y))
    if len(points) > 1 and _geom_same(points[0], points[-1]):
        points.pop()
    if len(points) < 3:
        raise _UnsupportedImageGeometry('degenerate simple clipping path')
    if len(points) > _MAX_GEOM_CLIP_VERTICES:
        raise _UnsupportedImageGeometry('clip vertex budget')
    while len(points) >= 3:
        kept = []
        removed = False
        count = len(points)
        for index in range(count):
            spend(1)
            prev = points[index - 1]
            cur = points[index]
            nxt = points[(index + 1) % count]
            cross = ((cur[0] - prev[0]) * (nxt[1] - cur[1])
                     - (cur[1] - prev[1]) * (nxt[0] - cur[0]))
            if not math.isfinite(cross):
                raise _UnsupportedImageGeometry('non-finite clipping turn')
            if cross == 0.0:
                dot = ((cur[0] - prev[0]) * (nxt[0] - cur[0])
                       + (cur[1] - prev[1]) * (nxt[1] - cur[1]))
                if dot <= 0.0:
                    raise _UnsupportedImageGeometry('overlapping collinear clipping edges')
                removed = True
                continue
            kept.append(cur)
        points = kept
        if len(points) < 3:
            raise _UnsupportedImageGeometry('degenerate simple clipping path')
        if not removed:
            break
    x0, y0 = points[0]
    scale_sq = max((x - x0) ** 2 + (y - y0) ** 2 for x, y in points)
    tol = _GEOM_EPS * max(1.0, scale_sq)
    area2 = _geom_signed_area2(points)
    if not math.isfinite(area2) or abs(area2) <= max(_GEOM_EPS, tol):
        raise _UnsupportedImageGeometry('uncertain clipping area')
    count = len(points)
    for index in range(count):
        spend(1)
        prev = points[index - 1]
        cur = points[index]
        nxt = points[(index + 1) % count]
        cross = ((cur[0] - prev[0]) * (nxt[1] - cur[1])
                 - (cur[1] - prev[1]) * (nxt[0] - cur[0]))
        if not math.isfinite(cross) or abs(cross) <= tol:
            raise _UnsupportedImageGeometry('zero or uncertain simple turn')
    for i in range(count):
        a = points[i]
        b = points[(i + 1) % count]
        for j in range(i + 1, count):
            if j == i + 1 or (i == 0 and j == count - 1):
                continue
            spend(1)
            c = points[j]
            d = points[(j + 1) % count]
            o1 = ((b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0]))
            o2 = ((b[0] - a[0]) * (d[1] - a[1]) - (b[1] - a[1]) * (d[0] - a[0]))
            o3 = ((d[0] - c[0]) * (a[1] - c[1]) - (d[1] - c[1]) * (a[0] - c[0]))
            o4 = ((d[0] - c[0]) * (b[1] - c[1]) - (d[1] - c[1]) * (b[0] - c[0]))
            if not all(math.isfinite(v) for v in (o1, o2, o3, o4)):
                raise _UnsupportedImageGeometry('non-finite clipping edge test')
            if ((o1 > 0.0 and o2 < 0.0) or (o1 < 0.0 and o2 > 0.0)) \
                    and ((o3 > 0.0 and o4 < 0.0) or (o3 < 0.0 and o4 > 0.0)):
                raise _UnsupportedImageGeometry('self-intersecting clipping path')
            if min(abs(o1), abs(o2), abs(o3), abs(o4)) <= tol:
                spend(1)
                if _geom_segments_dist_sq(a, b, c, d) <= tol:
                    raise _UnsupportedImageGeometry('touching or uncertain clipping edges')
    if area2 < 0.0:
        points.reverse()
    return points


def _geom_triangulate_simple(points, charge=None):
    """Ear-clip a validated CCW simple polygon into a complete triangle fan."""
    spend = _geom_no_spend if charge is None else charge
    n = len(points)
    if n < 3 or n > _MAX_GEOM_CLIP_VERTICES:
        raise _UnsupportedImageGeometry('triangulation size')
    x0, y0 = points[0]
    scale_sq = max((x - x0) ** 2 + (y - y0) ** 2 for x, y in points)
    tol = _GEOM_EPS * max(1.0, scale_sq)

    def cross(a, b, c):
        return ((b[0] - a[0]) * (c[1] - a[1])
                - (b[1] - a[1]) * (c[0] - a[0]))
    indices = list(range(n))
    triangles = []
    while len(indices) > 3:
        m = len(indices)
        found = False
        for pos in range(m):
            spend(1)
            a = points[indices[pos - 1]]
            b = points[indices[pos]]
            c = points[indices[(pos + 1) % m]]
            if cross(a, b, c) <= tol:
                continue
            empty = True
            for other_pos in range(m):
                if other_pos in (pos, (pos - 1) % m, (pos + 1) % m):
                    continue
                spend(1)
                p = points[indices[other_pos]]
                if min(cross(a, b, p), cross(b, c, p),
                       cross(c, a, p)) >= -tol:
                    empty = False
                    break
            if empty:
                triangles.append((a, b, c))
                del indices[pos]
                found = True
                break
        if not found:
            raise _UnsupportedImageGeometry('no provable ear')
    spend(1)
    a, b, c = (points[indices[0]], points[indices[1]], points[indices[2]])
    if cross(a, b, c) <= tol:
        raise _UnsupportedImageGeometry('degenerate final ear')
    triangles.append((a, b, c))
    spend(n)
    expected = _geom_signed_area2(points)
    total = sum(cross(*tri) for tri in triangles)
    if len(triangles) != n - 2 or abs(total - expected) > tol \
            or total <= tol:
        raise _UnsupportedImageGeometry('uncertain triangulation area')
    return triangles


def _geom_clean_exact(poly):
    """Remove only exact repeated vertices, preserving genuinely thin slivers."""
    out = []
    for point in poly:
        if not out or point[0] != out[-1][0] or point[1] != out[-1][1]:
            out.append(point)
    if len(out) > 1 and out[0][0] == out[-1][0] and out[0][1] == out[-1][1]:
        out.pop()
    return out


def _geom_intersect_keep(subject, clip):
    """Convex clipping that retains positive tiny overlaps, never snaps them away.

    The clip must be a validated convex polygon in any orientation.  A
    positive-area result is returned even below the legacy area threshold;
    only an exactly zero-area/empty intersection is discarded.  Uncertain
    near-parallel crossing arithmetic raises instead of shrinking the box.
    """
    if not subject or not clip:
        return []
    # Evaluate twice-area relative to the first vertex: unlike a shoelace
    # sum around the origin, this keeps the orientation reliable after a
    # large translation CTM.
    area2 = _geom_signed_area2(clip)
    if not math.isfinite(area2) or abs(area2) <= _GEOM_EPS:
        raise _UnsupportedImageGeometry('uncertain clip operand')
    sign = 1.0 if area2 > 0.0 else -1.0
    out = list(subject)
    for index in range(len(clip)):
        if not out:
            return []
        a = clip[index]
        b = clip[(index + 1) % len(clip)]
        ex, ey = b[0] - a[0], b[1] - a[1]

        def side(point):
            return sign * (ex * (point[1] - a[1]) - ey * (point[0] - a[0]))
        incoming = out
        out = []
        prev = incoming[-1]
        prev_side = side(prev)
        prev_in = prev_side >= -_GEOM_EPS
        for cur in incoming:
            cur_side = side(cur)
            cur_in = cur_side >= -_GEOM_EPS
            if cur_in != prev_in:
                rx, ry = cur[0] - prev[0], cur[1] - prev[1]
                denom = rx * ey - ry * ex
                denom_tol = _GEOM_EPS * max(1.0, math.hypot(rx, ry) * math.hypot(ex, ey))
                if not math.isfinite(denom) or abs(denom) <= denom_tol:
                    raise _UnsupportedImageGeometry('uncertain convex edge crossing')
                t = ((a[0] - prev[0]) * ey - (a[1] - prev[1]) * ex) / denom
                if not math.isfinite(t):
                    raise _UnsupportedImageGeometry('non-finite convex crossing')
                t = min(1.0, max(0.0, t))
                out.append((prev[0] + t * rx, prev[1] + t * ry))
            if cur_in:
                out.append(cur)
            prev, prev_in = cur, cur_in
        out = _geom_clean_exact(out)
    if len(out) < 3:
        return []
    area2 = _geom_signed_area2(out)
    if not math.isfinite(area2):
        raise _UnsupportedImageGeometry('non-finite convex intersection')
    if area2 == 0.0:
        return []
    return out


def _geom_parse_matrix(text):
    values = [float(v) for v in text.strip().strip('[]').replace(',', ' ').split()]
    if len(values) != 6 or not all(math.isfinite(v) for v in values):
        raise _UnsupportedImageGeometry("bad matrix")
    return tuple(values)


def _pdf_name_decode(raw):
    out = bytearray()
    index = 0
    while index < len(raw):
        if raw[index:index + 1] == b'#' and index + 2 < len(raw):
            try:
                out.append(int(raw[index + 1:index + 3], 16))
                index += 3
                continue
            except ValueError:
                pass
        out.extend(raw[index:index + 1])
        index += 1
    return out.decode('latin-1')


def _geom_no_spend(_units):
    return None


def _pdf_skip_literal_string(data, index, spend=None):
    """*index* points just after '('; return index just after its ')'."""
    if spend is None:
        spend = _geom_no_spend
    depth = 1
    length = len(data)
    while index < length and depth:
        ch = data[index]
        if ch == 0x5C:  # backslash escapes the next byte
            step = 2 if index + 1 < length else 1
            index += step
            spend(step)
            continue
        if ch == 0x28:
            depth += 1
        elif ch == 0x29:
            depth -= 1
        index += 1
        spend(1)
    return index


def _pdf_skip_hex(data, index, spend=None):
    """*index* points just after '<'; return index after '>' or at EOF."""
    if spend is None:
        spend = _geom_no_spend
    length = len(data)
    while index < length:
        end = min(length, index + 4096)
        found = data.find(b'>', index, end)
        if found >= 0:
            spend(found - index + 1)
            return found + 1
        spend(end - index)
        index = end
    return length


def _pdf_skip_nested(data, index, open_len, close_seq, spend=None):
    """Skip an array/dict starting at *index* (after its opening token)."""
    if spend is None:
        spend = _geom_no_spend
    depth = 1
    length = len(data)
    open_seq = data[index - open_len:index]
    close_len = len(close_seq)
    while index < length and depth:
        ch = data[index]
        if ch == 0x25:  # '%' comment
            while index < length and data[index] not in (0x0A, 0x0D):
                index += 1
                spend(1)
            continue
        if ch == 0x28:
            spend(1)
            index = _pdf_skip_literal_string(data, index + 1, spend)
            continue
        if ch == 0x3C and data[index:index + 2] != b'<<':
            spend(1)
            index = _pdf_skip_hex(data, index + 1, spend)
            continue
        if data[index:index + open_len] == open_seq:
            depth += 1
            index += open_len
            spend(open_len)
            continue
        if data[index:index + close_len] == close_seq:
            depth -= 1
            index += close_len
            spend(close_len)
            continue
        index += 1
        spend(1)
    return index


def _pdf_content_tokens(data, charge=None):
    """Yield (kind, value) tokens from a PDF content stream (bytes).

    Only the lexical structure matters here: strings/arrays/dicts are skipped
    as opaque operands so parentheses cannot hide or invent an operator.
    Inline images (BI) are reported as an operator; the interpreter treats
    them as unsupported and falls back without reading their binary data.
    With *charge*, every examined byte (including skipped opaque objects
    and comments) is charged before the lexer advances; over-budget scans
    stop at the boundary instead of relying on yielded-token count alone.
    """
    if isinstance(data, str):
        data = data.encode('latin-1', 'replace')
    spend = _geom_no_spend if charge is None else charge
    ws = b'\x00\t\x0a\x0c\x0d '
    delims = b'()<>[]{}/%'
    length = len(data)
    index = 0
    while index < length:
        ch = data[index]
        if ch in ws:
            index += 1
            spend(1)
            continue
        if ch == 0x25:  # '%' comment
            while index < length and data[index] not in (0x0A, 0x0D):
                index += 1
                spend(1)
            continue
        if ch == 0x2F:  # '/' name
            start = index + 1
            index = start
            spend(1)
            while index < length and data[index] not in ws and data[index] not in delims:
                index += 1
                spend(1)
            yield ('name', _pdf_name_decode(data[start:index]))
            continue
        if ch == 0x28:  # '(' literal string
            spend(1)
            index = _pdf_skip_literal_string(data, index + 1, spend)
            yield ('obj', None)
            continue
        if ch == 0x3C:  # '<' hex string or '<<' dictionary
            if data[index:index + 2] == b'<<':
                spend(2)
                index = _pdf_skip_nested(data, index + 2, 2, b'>>', spend)
            else:
                spend(1)
                index = _pdf_skip_hex(data, index + 1, spend)
            yield ('obj', None)
            continue
        if ch == 0x5B:  # '[' array
            spend(1)
            index = _pdf_skip_nested(data, index + 1, 1, b']', spend)
            yield ('obj', None)
            continue
        if ch in b'{}])>':
            index += 1
            spend(1)
            yield ('obj', None)
            continue
        start = index
        while index < length and data[index] not in ws and data[index] not in delims:
            index += 1
            spend(1)
        word = data[start:index].decode('latin-1')
        try:
            value = float(word)
        except ValueError:
            if word in ('true', 'false', 'null'):
                yield ('obj', None)
            else:
                yield ('op', word)
        else:
            yield ('num', value)


class _GeomPolygon(list):
    """Tracked clip polygon; list behaviour is kept for geometry helpers."""

    __slots__ = ('refs',)

    def __init__(self, points):
        super().__init__(points)
        self.refs = 0


class _GeomRegion:
    """Reference-counted union of convex parts forming one clip region."""

    __slots__ = ('parts', 'refs', 'vertices')

    def __init__(self, parts, owned=False):
        self.parts = tuple(parts)
        self.refs = 1 if owned else 0
        self.vertices = sum(len(part) for part in self.parts)


class _ImageClipWalker:
    """Walk page/Form streams and collect each image draw's clipped box."""

    def __init__(self, doc, page):
        self.doc = doc
        self.page = page
        self.draws = []
        self._stream_cache = {}
        self._token_cache = {}
        self._xobject_cache = {}
        self._total_stream_bytes = 0
        # Diagnostics and budgets are per walker (normally one page).  The
        # token cache holds lexical results only, never graphics state.
        self._tokens_seen = 0
        self._scan_units = 0
        self._lexical_scans = 0
        self._cached_form_tokens = 0
        # Footprint diagnostics.  ``_cache_entries`` counts published
        # dict entries; ``_cache_entry_charges`` also counts a rejected one.
        self._cache_entries = 0
        self._cache_entry_charges = 0
        self._draw_records_seen = 0
        self._active_geometry_vertices = 0
        self._peak_geometry_vertices = 0
        self._geometry_vertices_released = 0
        self._geometry_work_units = 0

    def _charge_cache_entry(self):
        """Charge one attempted dict publication, including a rejected one."""
        self._cache_entry_charges += 1
        if self._cache_entries >= _MAX_GEOM_CACHE_ENTRIES:
            raise _UnsupportedImageGeometry('cache entry budget')
        self._cache_entries += 1

    def _get(self, xref, key):
        try:
            return self.doc.xref_get_key(xref, key)
        except Exception as exc:
            raise _UnsupportedImageGeometry('xref lookup failed: %s' % exc)

    def _resource_owner(self, xref):
        current = xref
        seen = set()
        while current and current not in seen:
            seen.add(current)
            kind, _value = self._get(current, 'Resources')
            if kind != 'null':
                return current
            pkind, pvalue = self._get(current, 'Parent')
            if pkind != 'xref':
                break
            try:
                current = int(pvalue.split()[0])
            except (ValueError, IndexError):
                break
        raise _UnsupportedImageGeometry('no page resources')

    def _lookup_xobject(self, owner, name):
        key = (owner, name)
        if key in self._xobject_cache:
            return self._xobject_cache[key]
        kind, value = self._get(owner, 'Resources/XObject/' + name)
        if kind != 'xref':
            raise _UnsupportedImageGeometry('unresolved XObject ' + name)
        try:
            xref = int(value.split()[0])
        except (ValueError, IndexError):
            raise _UnsupportedImageGeometry('bad XObject reference')
        subtype_kind, subtype = self._get(xref, 'Subtype')
        if subtype_kind != 'name':
            raise _UnsupportedImageGeometry('XObject has no subtype')
        result = (xref, subtype.lstrip('/'))
        self._charge_cache_entry()
        self._xobject_cache[key] = result
        return result

    def _stream(self, xref):
        if xref not in self._stream_cache:
            try:
                data = bytes(self.doc.xref_stream(xref) or b'')
            except Exception as exc:
                raise _UnsupportedImageGeometry('stream read failed: %s' % exc)
            if len(data) > _MAX_GEOM_STREAM_BYTES:
                raise _UnsupportedImageGeometry('stream byte budget')
            if self._total_stream_bytes + len(data) > _MAX_GEOM_TOTAL_BYTES:
                raise _UnsupportedImageGeometry('total stream byte budget')
            self._total_stream_bytes += len(data)
            self._charge_cache_entry()
            self._stream_cache[xref] = data
        return self._stream_cache[xref]

    def _charge_scan(self, units):
        """Charge examined source bytes; reject when the running total exceeds budget."""
        self._scan_units += units
        if self._scan_units > _MAX_GEOM_SCAN_UNITS:
            raise _UnsupportedImageGeometry('scan budget')

    def _form_tokens(self, xref, data):
        """Lex a Form once and cache only its immutable lexical tokens."""
        cached = self._token_cache.get(xref)
        if cached is not None:
            return cached
        tokens = []
        self._lexical_scans += 1
        for token in _pdf_content_tokens(data, self._charge_scan):
            # Check before retaining each token: both the per-Form list and
            # the sum across Forms for this walker have explicit ceilings.
            if len(tokens) >= _MAX_GEOM_FORM_TOKENS:
                raise _UnsupportedImageGeometry('form token cache budget')
            if self._cached_form_tokens >= _MAX_GEOM_CACHED_TOKENS:
                raise _UnsupportedImageGeometry('total cached token budget')
            tokens.append(token)
            self._cached_form_tokens += 1
        self._charge_cache_entry()
        self._token_cache[xref] = tokens
        return tokens

    def _charge_geometry_work(self, units):
        """Charge cumulative work; no operator releases this counter."""
        self._geometry_work_units += units
        if self._geometry_work_units > _MAX_GEOM_GEOMETRY_WORK:
            raise _GeomBudgetExceeded('geometry work budget')

    def _reserve_active_vertices(self, count):
        self._charge_geometry_work(count)
        if self._active_geometry_vertices + count > _MAX_GEOM_ACTIVE_VERTICES:
            raise _GeomBudgetExceeded('active geometry vertex budget')
        self._active_geometry_vertices += count
        self._peak_geometry_vertices = max(self._peak_geometry_vertices,
                                           self._active_geometry_vertices)

    def _intersect_geometry(self, subject, clip):
        """Intersect convex polygons and charge operands and result."""
        self._charge_geometry_work(len(subject) + len(clip))
        result = _geom_intersect(subject, clip)
        self._charge_geometry_work(len(result))
        return result

    def _intersect_geometry_reserved(self, subject, clip):
        """Intersect convex polygons; return with its result vertices reserved.

        The worst-case Sutherland result (subject vertices + clip edges) is
        reserved before allocating it.  Each side test of the clip-edge passes
        is charged as work; neither that cumulative charge nor unused reserved
        vertices can roll back.  On failure no reservation survives.
        """
        self._charge_geometry_work(len(clip) * (len(subject) + len(clip) + 1))
        max_vertices = len(subject) + len(clip)
        self._reserve_active_vertices(max_vertices)
        try:
            result = _geom_intersect_keep(subject, clip)
            if len(result) > max_vertices:
                raise _UnsupportedImageGeometry('unexpected convex result size')
        except BaseException:
            self._release_vertices(max_vertices)
            raise
        self._release_vertices(max_vertices - len(result))
        return result

    def _acquire_polygon(self, points):
        """Return a reference-counted polygon/region, reserving storage once."""
        if isinstance(points, (_GeomPolygon, _GeomRegion)):
            poly = points
        else:
            poly = _GeomPolygon(points)
        count = poly.vertices if isinstance(poly, _GeomRegion) else len(poly)
        if poly.refs == 0 and count:
            self._reserve_active_vertices(count)
        poly.refs += 1
        return poly

    def _release_polygon(self, poly):
        poly.refs -= 1
        if poly.refs == 0:
            count = poly.vertices if isinstance(poly, _GeomRegion) else len(poly)
            self._release_vertices(count)

    def _release_vertices(self, count):
        self._active_geometry_vertices -= count
        self._geometry_vertices_released += count

    def _release_state(self, state):
        poly = state.get('clip')
        if isinstance(poly, (_GeomPolygon, _GeomRegion)):
            self._release_polygon(poly)
        state['clip'] = []

    def _replace_state_clip(self, state, points):
        """Install a new polygon while keeping accounting transactional."""
        old = state.get('clip')
        if isinstance(old, (_GeomPolygon, _GeomRegion)):
            self._release_polygon(old)
        state['clip'] = []
        if points:
            state['clip'] = self._acquire_polygon(points)

    def _state(self, ctm, clip, unknown=False):
        if clip:
            clip = self._acquire_polygon(clip)
        return {'ctm': ctm, 'clip': clip, 'unknown': unknown}

    def _copy_state(self, state):
        return self._state(state['ctm'], state['clip'], state['unknown'])

    @staticmethod
    def _rect_poly(ctm, x0, y0, x1, y1):
        return [_geom_apply(ctm, x, y) for x, y in
                ((x0, y0), (x1, y0), (x1, y1), (x0, y1))]

    def _clip_region_with_convex(self, region, clip_poly):
        """Intersect every active convex part; return an owned region or None."""
        held = []
        try:
            for subject in region.parts:
                result = self._intersect_geometry_reserved(subject, clip_poly)
                if result:
                    held.append(result)
        except BaseException:
            for result in held:
                self._release_vertices(len(result))
            raise
        if not held:
            return None
        return _GeomRegion(held, owned=True)

    def _apply_nonconvex_clip(self, state, raw_path):
        """Normalize and ear-clip one simple concave path under the geometry budgets."""
        try:
            points = _geom_as_simple_clip(raw_path, self._charge_geometry_work)
        except _GeomBudgetExceeded:
            raise
        except _UnsupportedImageGeometry:
            state['unknown'] = True
            return
        tri_vertices = 3 * (len(points) - 2)
        self._reserve_active_vertices(tri_vertices)
        held = []
        try:
            try:
                triangles = _geom_triangulate_simple(points, self._charge_geometry_work)
                if len(triangles) != len(points) - 2 \
                        or sum(len(tri) for tri in triangles) != tri_vertices:
                    raise _UnsupportedImageGeometry('incomplete triangulation')
                old = state['clip']
                subjects = old.parts if isinstance(old, _GeomRegion) else (old,)
                for subject in subjects:
                    for triangle in triangles:
                        result = self._intersect_geometry_reserved(subject, triangle)
                        if result:
                            held.append(result)
            except _GeomBudgetExceeded:
                raise
            except _UnsupportedImageGeometry:
                state['unknown'] = True
                return
            new_clip = _GeomRegion(held, owned=True) if held else []
            old = state.get('clip')
            if isinstance(old, (_GeomPolygon, _GeomRegion)):
                self._release_polygon(old)
            state['clip'] = new_clip
            held = []  # the published region now owns the reservations
        finally:
            self._release_vertices(tri_vertices)
            for result in held:
                self._release_vertices(len(result))

    def _apply_clip(self, state, subpaths, has_curve, even_odd):
        if state['unknown'] or not state['clip']:
            return
        if has_curve or len(subpaths) != 1:
            state['unknown'] = True
            return
        try:
            clip_poly = _geom_as_convex_clip(subpaths[0])
        except _UnsupportedImageGeometry:
            self._apply_nonconvex_clip(state, subpaths[0])
            return
        if not clip_poly:
            self._replace_state_clip(state, [])
            return
        if isinstance(state['clip'], _GeomRegion):
            region = self._clip_region_with_convex(state['clip'], clip_poly)
            old = state['clip']
            self._release_polygon(old)
            state['clip'] = region if region is not None else []
            return
        clipped = self._intersect_geometry(state['clip'], clip_poly)
        if len(clipped) > _MAX_GEOM_CLIP_VERTICES:
            # Intersecting convex polygons can add edges.  Do not let saved
            # q states accumulate unbounded clip polygons; this scope becomes
            # unknown (raw for its draws), while an enclosing Q may restore a
            # known outer scope.
            self._replace_state_clip(state, [])
            state['unknown'] = True
            return
        try:
            self._replace_state_clip(state, clipped)
        except _UnsupportedImageGeometry:
            state['unknown'] = True
            raise

    def _record_image(self, state, xref):
        self._draw_records_seen += 1
        if len(self.draws) >= _MAX_GEOM_DRAW_RECORDS:
            raise _UnsupportedImageGeometry('draw record budget')
        quad = [_geom_apply(state['ctm'], x, y) for x, y in
                ((0.0, 0.0), (1.0, 0.0), (1.0, 1.0), (0.0, 1.0))]
        raw_box = _geom_bbox(quad)
        if state['unknown']:
            effective = 'fallback'
        elif not state['clip']:
            effective = None
        elif isinstance(state['clip'], _GeomRegion):
            effective = None
            for part in state['clip'].parts:
                visible = self._intersect_geometry_reserved(part, quad)
                try:
                    if visible:
                        xs = [point[0] for point in visible]
                        ys = [point[1] for point in visible]
                        box = (min(xs), min(ys), max(xs), max(ys))
                        if effective is None:
                            effective = box
                        else:
                            effective = (min(effective[0], box[0]),
                                         min(effective[1], box[1]),
                                         max(effective[2], box[2]),
                                         max(effective[3], box[3]))
                finally:
                    if visible:
                        self._release_vertices(len(visible))
        else:
            visible = self._intersect_geometry(quad, state['clip'])
            effective = _geom_bbox(visible)
        self.draws.append({'xref': xref, 'raw_bbox': raw_box,
                           'effective_bbox': effective})

    def _run_form(self, state_data, owner, depth, active_forms):
        xref = state_data['xref']
        if depth >= _MAX_FORM_DEPTH or xref in active_forms:
            raise _UnsupportedImageGeometry('form recursion limit')
        stream = self._stream(xref)
        kind, value = self._get(xref, 'Matrix')
        matrix = _IDENTITY_MATRIX if kind == 'null' else _geom_parse_matrix(value)
        kind, value = self._get(xref, 'BBox')
        if kind != 'array':
            raise _UnsupportedImageGeometry('form has no BBox')
        bbox = [float(v) for v in value.strip().strip('[]').replace(',', ' ').split()]
        if len(bbox) != 4 or not all(math.isfinite(v) for v in bbox):
            raise _UnsupportedImageGeometry('bad form BBox')
        new_ctm = _geom_multiply(matrix, state_data['state']['ctm'])
        clip = state_data['state']['clip']
        unknown = state_data['state']['unknown']
        owned_clip = None
        try:
            if not unknown and clip:
                form_poly = self._rect_poly(new_ctm, *bbox)
                try:
                    form_clip = _geom_as_convex_clip(form_poly)
                except _UnsupportedImageGeometry:
                    unknown = True
                else:
                    if isinstance(clip, _GeomRegion):
                        owned_clip = self._clip_region_with_convex(clip, form_clip)
                        clip = []
                    else:
                        clipped = self._intersect_geometry(clip, form_clip)
                        if len(clipped) > _MAX_GEOM_CLIP_VERTICES:
                            unknown = True
                            clip = []
                        else:
                            clip = clipped
            res_kind, _ = self._get(xref, 'Resources')
            child_owner = xref if res_kind != 'null' else owner
            tokens = self._form_tokens(xref, stream)
        except BaseException:
            if owned_clip is not None:
                self._release_polygon(owned_clip)
            raise
        self._run_stream(tokens, new_ctm, clip, unknown, child_owner,
                         depth + 1, active_forms | {xref}, owned_clip=owned_clip)

    def _run_stream(self, tokens, ctm, clip, unknown, owner, depth, active_forms,
                    owned_clip=None):
        stack = []
        operands = []
        subpaths = []
        current = None
        current_closed = False
        path_vertices = 0
        path_overflow = False
        has_curve = False
        pending_clip = None
        path_charge = 0
        # Every live frame and its unfinished path are released on normal
        # return and on every exception.  A Form's saved q frames are local
        # to this invocation; Q releases one frame immediately at the pop.
        try:
            if owned_clip is not None:
                stack.append({'ctm': ctm, 'clip': owned_clip, 'unknown': unknown})
                owned_clip = None
            else:
                stack.append(self._state(ctm, clip, unknown))
            # `tokens` is either the page's one-shot charged generator or the
            # cached Form list.  Fresh locals keep each call independent.
            for kind, value in tokens:
                self._tokens_seen += 1
                if self._tokens_seen > _MAX_GEOM_TOKENS:
                    raise _UnsupportedImageGeometry('token budget')
                if kind != 'op':
                    operands.append((kind, value))
                    if len(operands) > _MAX_GEOM_OPERANDS:
                        raise _UnsupportedImageGeometry('operand budget')
                    continue
                op = value
                state = stack[-1]
                if op == 'q':
                    if len(stack) - 1 >= _MAX_GEOM_Q_DEPTH:
                        raise _UnsupportedImageGeometry('graphics state nesting budget')
                    stack.append(self._copy_state(state))
                elif op == 'Q':
                    if len(stack) <= 1:
                        raise _UnsupportedImageGeometry('unbalanced Q')
                    self._release_state(stack.pop())
                elif op == 'cm':
                    try:
                        matrix = tuple(float(v[1]) for v in operands[-6:])
                        if len(matrix) != 6 or any(k != 'num' for k, _ in operands[-6:]) \
                                or not all(math.isfinite(v) for v in matrix):
                            raise ValueError
                    except (ValueError, TypeError):
                        raise _UnsupportedImageGeometry('bad cm operands')
                    state['ctm'] = _geom_multiply(matrix, state['ctm'])
                elif op in ('W', 'W*'):
                    pending_clip = (op == 'W*')
                elif op in ('n', 'f', 'F', 'f*', 'S', 's', 'B', 'B*', 'b', 'b*'):
                    if pending_clip is not None:
                        if path_overflow:
                            raise _UnsupportedImageGeometry('clip vertex budget')
                        self._apply_clip(state, subpaths, has_curve, pending_clip)
                    subpaths = []
                    current = None
                    current_closed = False
                    path_vertices = 0
                    path_overflow = False
                    has_curve = False
                    pending_clip = None
                    if path_charge:
                        self._release_vertices(path_charge)
                        path_charge = 0
                elif op == 're':
                    try:
                        x, y, w, h = [float(v[1]) for v in operands[-4:]]
                        if any(k != 'num' for k, _ in operands[-4:]):
                            raise ValueError
                    except (ValueError, TypeError):
                        raise _UnsupportedImageGeometry('bad re operands')
                    pts = self._rect_poly(state['ctm'], x, y, x + w, y + h)
                    if not path_overflow and path_vertices + 4 <= _MAX_GEOM_CLIP_VERTICES:
                        self._reserve_active_vertices(4)
                        path_charge += 4
                        subpaths.append(pts)
                    else:
                        path_overflow = True
                        subpaths = []
                        if path_charge:
                            self._release_vertices(path_charge)
                            path_charge = 0
                    path_vertices += 4
                    current = pts[0]
                    current_closed = True
                elif op in ('m', 'l'):
                    try:
                        x, y = float(operands[-2][1]), float(operands[-1][1])
                        if operands[-2][0] != 'num' or operands[-1][0] != 'num':
                            raise ValueError
                    except (ValueError, TypeError, IndexError):
                        raise _UnsupportedImageGeometry('bad path operands')
                    point = _geom_apply(state['ctm'], x, y)
                    if op == 'l' and current is None:
                        raise _UnsupportedImageGeometry('l without current point')
                    if op == 'm':
                        added = 1
                    elif current_closed:
                        added = 2
                    else:
                        added = 1
                    if not path_overflow and path_vertices + added <= _MAX_GEOM_CLIP_VERTICES:
                        self._reserve_active_vertices(added)
                        path_charge += added
                        if op == 'm':
                            subpaths.append([point])
                        elif current_closed:
                            # A line after a closed subpath starts a new subpath at
                            # the old start point (current after h/re); never splice.
                            subpaths.append([current, point])
                        else:
                            subpaths[-1].append(point)
                    else:
                        path_overflow = True
                        subpaths = []
                        if path_charge:
                            self._release_vertices(path_charge)
                            path_charge = 0
                    path_vertices += added
                    current = point
                    if op == 'm' or current_closed:
                        current_closed = False
                elif op in ('c', 'v', 'y'):
                    has_curve = True
                    need = {'c': 6, 'v': 4, 'y': 4}[op]
                    try:
                        vals = operands[-need:]
                        if len(vals) != need or any(k != 'num' for k, _ in vals):
                            raise ValueError
                        point = _geom_apply(state['ctm'], float(vals[-2][1]), float(vals[-1][1]))
                    except (ValueError, TypeError):
                        raise _UnsupportedImageGeometry('bad curve operands')
                    current = point
                    current_closed = False
                elif op == 'h':
                    if not path_overflow and current is not None and subpaths and subpaths[-1]:
                        if not current_closed:
                            start = subpaths[-1][0]
                            if len(subpaths[-1]) >= 2 and not _geom_same(subpaths[-1][-1], start):
                                if path_vertices >= _MAX_GEOM_CLIP_VERTICES:
                                    path_overflow = True
                                    subpaths = []
                                    if path_charge:
                                        self._release_vertices(path_charge)
                                        path_charge = 0
                                else:
                                    self._reserve_active_vertices(1)
                                    subpaths[-1].append(start)
                                    path_vertices += 1
                                    path_charge += 1
                            current = start
                            current_closed = True
                elif op == 'Do':
                    if not operands or operands[-1][0] != 'name':
                        raise _UnsupportedImageGeometry('bad Do operand')
                    name = operands[-1][1]
                    if owner is None:
                        raise _UnsupportedImageGeometry('no resource owner')
                    xref, subtype = self._lookup_xobject(owner, name)
                    if subtype == 'Image':
                        self._record_image(state, xref)
                    elif subtype == 'Form':
                        self._run_form({'xref': xref, 'state': state},
                                       owner, depth, active_forms)
                    else:
                        raise _UnsupportedImageGeometry('unsupported XObject subtype')
                elif op == 'BI':
                    raise _UnsupportedImageGeometry('inline image')
                operands = []
        finally:
            if owned_clip is not None:
                self._release_polygon(owned_clip)
            for frame in stack:
                self._release_state(frame)
            if path_charge:
                self._release_vertices(path_charge)

    def walk(self):
        owner = self._resource_owner(self.page.xref)
        try:
            crop = self.page.cropbox
            width, height = float(crop.width), float(crop.height)
            if width <= 0 or height <= 0:
                raise _UnsupportedImageGeometry('empty page box')
            # get_image_info() uses unrotated coordinates relative to CropBox.
            # page.cropbox is top-down in the PDF MediaBox frame, so its y0
            # is measured from the MediaBox top: PDF crop top in user space
            # is mediabox.y1 - cropbox.y0 (not cropbox.y1).
            mediabox = self.page.mediabox
            to_page = (1.0, 0.0, 0.0, -1.0, -float(crop.x0),
                       float(mediabox.y1) - float(crop.y0))
            page_clip = [(0.0, 0.0), (width, 0.0), (width, height), (0.0, height)]
            contents = bytes(self.page.read_contents() or b'')
            if len(contents) > _MAX_GEOM_STREAM_BYTES:
                raise _UnsupportedImageGeometry('page stream byte budget')
            if len(contents) > _MAX_GEOM_TOTAL_BYTES:
                raise _UnsupportedImageGeometry('total stream byte budget')
            self._total_stream_bytes = len(contents)
            self._lexical_scans += 1
            tokens = _pdf_content_tokens(contents, self._charge_scan)
            self._run_stream(tokens, to_page, page_clip, False, owner, 0, set())
        except Exception as exc:
            if isinstance(exc, _UnsupportedImageGeometry):
                raise
            raise _UnsupportedImageGeometry(str(exc))
        return self.draws


def _effective_image_boxes(page, raw_boxes):
    """Visible boxes for width checks, one per raw image placement.

    Returns boxes clipped to the page box and the active PDF clipping path.
    ``None`` marks an image whose visible area is empty (fully clipped).
    Alignment with MuPDF's image list is verified by count, xref and raw
    placement box; any mismatch or unsupported stream falls back to the raw
    boxes, so existing lint behaviour survives unusual PDFs.
    """
    if not raw_boxes:
        return []
    try:
        infos = page.get_image_info(xrefs=True)
        if len(infos) != len(raw_boxes):
            return list(raw_boxes)
        doc = getattr(page, 'parent', None)
        if doc is None:
            return list(raw_boxes)
        draws = _ImageClipWalker(doc, page).walk()
    except Exception:
        return list(raw_boxes)
    if len(draws) != len(infos):
        return list(raw_boxes)
    effective = []
    for info, raw, draw in zip(infos, raw_boxes, draws):
        info_xref = int(info.get('xref', 0) or 0)
        if info_xref and info_xref != draw['xref']:
            return list(raw_boxes)
        check = draw['raw_bbox']
        if check is not None:
            mismatch = max(abs(check[i] - raw[i]) for i in range(4))
            if mismatch > 0.5:
                return list(raw_boxes)
        eff = draw['effective_bbox']
        effective.append(raw if eff == 'fallback' else eff)
    return effective


def _table_boxes(page) -> list[tuple]:
    """Bounding boxes of the tables PyMuPDF's table finder sees, in points.

    ``find_tables()`` writes an advisory line to **stdout** (``Consider using the
    pymupdf_layout package ...``) the first time it runs in a process.  That
    would land in the middle of this tool's JSON, so stdout is captured around
    the call.  Returns ``[]`` on any failure: this is a heuristic layer, and a
    PDF whose ruling lines confuse the finder must degrade to "no table
    evidence" rather than fail the whole lint.
    """
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            finder = page.find_tables()
    except Exception:
        return []
    boxes = []
    for table in getattr(finder, "tables", []):
        bbox = getattr(table, "bbox", None)
        if bbox:
            boxes.append(tuple(float(v) for v in bbox))
    return boxes


def _page_geometry(doc) -> dict:
    """Text-block width and top/bottom margins of the first section, in mm.

    Multi-section documents are approximated by their first section.  The
    alternative -- mapping every PDF page back to the section that produced it
    -- needs a page-to-section map Word itself would have to supply, and the
    error it introduces is a few millimetres on the *tolerance* of a width
    check, not on the check itself.

    ``content_width_mm`` comes from ``docx_create.content_width_mm`` (the single
    implementation, also used by ``width_frac``); a document whose section has
    no page width at all reports ``None`` and the width check is skipped with a
    warning instead of inventing a number.
    """
    geometry = {"content_width_mm": None, "top_margin_mm": None,
                "bottom_margin_mm": None}
    try:
        section = doc.sections[0]
    except (AttributeError, IndexError):
        return geometry
    try:
        geometry["content_width_mm"] = content_width_mm(section)
    except Exception:
        geometry["content_width_mm"] = None
    for key, attr in (("top_margin_mm", "top_margin"),
                      ("bottom_margin_mm", "bottom_margin")):
        margin = getattr(section, attr, None)
        try:
            geometry[key] = round(float(margin.mm), 2) if margin is not None else None
        except Exception:
            geometry[key] = None
    # Flag the one case the approximation is actually wrong for.  `_page_geometry`
    # returns the FIRST section because the PDF gives no page→section map, and
    # that is fine while every section shares the same margins: the header cut
    # and the text-block bottom are then the same lines on every page.  Once
    # margins differ, `head_gap_mm` on a later section is measured against the
    # wrong text-block top and a running header can read as body ink.  Reporting
    # the condition is honest; silently approximating is what got missed.
    try:
        margins = set()
        for s in doc.sections:
            m = (getattr(s, "top_margin", None),
                 getattr(s, "bottom_margin", None),
                 getattr(s, "left_margin", None),
                 getattr(s, "right_margin", None))
            margins.add(tuple(None if v is None else round(v.mm, 2)
                              for v in m))
        geometry["sections"] = len(doc.sections)
        geometry["section_margins_differ"] = len(margins) > 1
    except Exception:
        geometry["sections"] = None
        geometry["section_margins_differ"] = None
    return geometry


def lint_pdf(pdf_path, geometry=None, min_fill: float = DEFAULT_MIN_FILL,
             max_orphan_chars: int = 2, gaps: bool = False,
             max_tail_gap: float = DEFAULT_MAX_TAIL_GAP,
             tail_gap_skip_last: bool = False,
             header_band: bool = True) -> dict:
    """Layout report for a PDF.  Pure reading: nothing is written.

    Checks, and what each one can and cannot see:

    ``fill_ratio`` / ``sparse_pages``
        Per page, the union of body-block heights divided by page height (see
        :func:`_fill_ratio`).  ``sparse_pages`` lists the pages below
        ``min_fill``.  **This is the half-empty-page detector** -- the defect
        that cost eight of thirteen rounds, because a page holding two lines of
        text looks fine in a paragraph-by-paragraph reading and looks broken in
        a PDF.
    ``blank_pages``
        No text **and** no image.  A full-page figure is therefore not blank
        (it has an image block); a page with only a stray paragraph mark is.
    ``image_over_width``
        An image whose **visible** drawing is wider than the text block,
        measured against ``content_width_mm`` from the DOCX section.  The
        visible box is the image placement intersected with the active PDF
        clipping path (and page box); un-clipped placement boxes still drive
        ``image_count`` / ``blank``.  Needs the geometry; when the document
        reports no page width the check is skipped and one
        ``content-width-unknown`` warning says so, rather than guessing.
    ``table_split``
        **Heuristic, and it can be wrong both ways.**  A table is reported as
        split when, on page *n*, some table's bottom edge reaches the bottom
        margin (within :data:`SPLIT_TOLERANCE_PT`) *and* page *n+1* has a table
        whose top edge reaches the top margin.  False positive: a table that
        happens to end exactly at the bottom margin, followed by a *different*
        table that starts at the top of the next page.  False negative: a table
        split without ruled lines (PyMuPDF finds tables by ruling lines and text
        alignment), or a split hidden by a repeated header row that the finder
        merges.  Verify by looking at the two PNGs before acting on it.
    ``orphan_last``
        The last body line of a page holds at most ``max_orphan_chars``
        characters while the page holds more text than that line.  This catches
        the classic widow -- one character carried onto the next page -- and
        will also catch a legitimate two-character closing line (``完。``,
        ``"]"``).  **Heuristic.**  The footer band is excluded first, so a page
        number is never mistaken for an orphan.

    ``gaps=True`` additionally reports **absolute** lengths, which
    ``fill_ratio`` cannot express (a ratio says "this page is 30% full"; the
    question that gets asked is "how many centimetres of paper are blank"):

    ``text_bottom_mm`` / ``tail_gap_mm`` / ``head_gap_mm``
        Per page: the lowest ink measured from the page's top edge, the blank
        between that ink and the bottom of the text block, and the blank
        between the top of the text block and the first line.  All in mm, all
        signed where a page overflows its margins.  ``None`` -- never ``0`` --
        for a page with no body blocks, because "no ink" and "ink at 0 mm" are
        different readings.
    ``next_page_lead``
        The first 40 characters of the next page's first body line.  This is
        the *association* a bare number cannot give: a page with 120 mm of tail
        white whose successor opens mid-sentence is content that ran out, while
        one whose successor opens with a fresh heading (or a table) is a block
        that got pushed whole onto the next page.  Same reading, different fix.
    ``gap_pages`` / ``tail-gap`` issues
        Pages whose ``tail_gap_mm`` exceeds ``max_tail_gap``.  Thresholded on an
        absolute length on purpose: ``fill_ratio`` is scale-free and therefore
        cannot say "8.3 cm", which is the number a reader actually measures.

    Severity: ``blank-page`` and ``image-over-width`` are ``error`` (a reader
    sees a broken page); ``sparse-page``, ``table-split``, ``orphan-last``,
    ``tail-gap`` and ``content-width-unknown`` are ``warning``.

    **Every key added by** ``gaps=True`` **is absent when it is** ``False``, so a
    caller that already parses a ``--lint`` report sees byte-identical output.
    That is why the two switches are separate rather than one flag: ``--lint``
    has consumers (this repository's own round reports among them), and
    silently widening its schema would break them for no gain.
    """
    fitz = _fitz()
    geometry = geometry or {}
    content_width_mm_value = geometry.get("content_width_mm")
    content_width_pt = (float(content_width_mm_value) * PT_PER_MM
                        if content_width_mm_value else None)
    top_margin_mm = float(geometry.get("top_margin_mm")
                          or DEFAULT_MARGIN_MM)
    top_pt = top_margin_mm * PT_PER_MM
    bottom_margin_mm = float(geometry.get("bottom_margin_mm")
                             or DEFAULT_MARGIN_MM)
    # Only the top margin is needed by `table_split`, which asks "does the next
    # page open with a table" -- a top-edge question.  The bottom margin is not
    # used there: LibreOffice stops a split table wherever its last row ends,
    # measured 11 pt short of the bottom margin on a real split.  `gaps` does
    # need it, and for a different question: where the *text block* bottoms out
    # (page height - bottom margin), which is the line a person holds a ruler
    # against when they say "8.3 cm of blank paper".

    pages: list[dict] = []
    issues: list[dict] = []
    sparse: list[int] = []
    blanks: list[int] = []
    over: list[dict] = []
    splits: list[dict] = []
    orphans: list[dict] = []
    heights: list[float] = []
    lowest_bottom: list[float | None] = []
    table_boxes: list[list[tuple]] = []
    gap_pages: list[dict] = []
    first_lines: list[str] = []

    if content_width_pt is None:
        _issue(issues, "warning", "content-width-unknown",
               "the document reports no section page width, so image widths "
               "were not checked against the text block")

    # Geometry is read from the first section only (see `_page_geometry`); once
    # sections disagree on margins that approximation affects `head_gap_mm` and
    # the text-block bottom on later sections.  Say so instead of letting a
    # plausible number stand for a measurement it is not.
    if geometry.get("section_margins_differ"):
        _issue(issues, "warning", "section-margins-differ",
               "sections %s have different margins, but the layout geometry is "
               "taken from section 1; head_gap_mm and tail_gap_mm on later "
               "sections may be measured against the wrong text-block edges"
               % geometry.get("sections", "?"))

    with fitz.open(str(pdf_path)) as pdf:
        count = pdf.page_count
        for number, page in enumerate(pdf, 1):
            height = page.rect.height
            heights.append(height)
            blocks = _body_blocks(page, header_band=header_band,
                                  body_top_pt=top_pt)
            images = _image_boxes(page)
            # Width-only geometry must be read before _table_boxes(): MuPDF's
            # table finder can change the page's reported CropBox as a side
            # effect, which would misalign a later clip walk with raw boxes.
            effective_images = (_effective_image_boxes(page, images)
                                if content_width_pt is not None else None)
            ratio = _fill_ratio(blocks, height)
            ink = _ink_ratio(blocks, height)
            text = "".join(b["text"] for b in blocks)
            chars = len(text.strip())
            last_line = _last_line(blocks)
            boxes = _table_boxes(page)
            table_boxes.append(boxes)
            lowest_bottom.append(max((b["y1"] for b in blocks), default=None))

            text_bottom = _text_bottom_mm(blocks) if gaps else None
            head_gap = (_head_gap_mm(blocks, top_pt) if gaps else None)
            tail_gap = (_tail_gap_mm(blocks, height - bottom_margin_mm * PT_PER_MM)
                        if gaps else None)
            if gaps:
                first_lines.append(_first_line(blocks))

            is_blank = chars == 0 and not images
            page_row = {
                "page": number,
                "fill_ratio": ratio,
                "ink_ratio": ink,
                "text_chars": chars,
                "block_count": len(blocks),
                "image_count": len(images),
                "last_line": last_line,
                "blank": is_blank,
            }
            if gaps:
                page_row["text_bottom_mm"] = text_bottom
                page_row["tail_gap_mm"] = tail_gap
                page_row["head_gap_mm"] = head_gap
            pages.append(page_row)

            if is_blank:
                blanks.append(number)
                _issue(issues, "error", "blank-page",
                       "page %d holds neither text nor an image" % number)
            elif ratio < min_fill:
                sparse.append(number)
                _issue(issues, "warning", "sparse-page",
                       "page %d: fill_ratio %.3f < %.2f (content covers %.1f%% "
                       "of the page height; %d char(s) in %d block(s))"
                       % (number, ratio, min_fill, ratio * 100.0, chars,
                          len(blocks)))

            # Absolute tail white.  Kept apart from `sparse-page` on purpose:
            # a page can be genuinely full in ratio terms and still leave a big
            # tail if the text starts far down the page, and a two-line page
            # leaves a huge tail while scoring a tiny ratio -- the two numbers
            # answer different questions, so both are reported and neither
            # suppresses the other.  A blank page is excluded: its tail gap is
            # the whole text block, which is already reported as `blank-page`
            # and would otherwise double-count the same defect.
            if gaps and not is_blank and tail_gap is not None \
                    and tail_gap > max_tail_gap \
                    and not (tail_gap_skip_last and number == count):
                gap_pages.append({"page": number, "tail_gap_mm": tail_gap,
                                  "text_bottom_mm": text_bottom})
                _issue(issues, "warning", "tail-gap",
                       "page %d: body ink stops at %.1f mm from the page top, "
                       "leaving %.1f mm blank above the bottom margin "
                       "(> %.1f mm)"
                       % (number, text_bottom or 0.0, tail_gap, max_tail_gap))

            if content_width_pt is not None:
                # Raw boxes still drive image counting and blank-page semantics.
                for index, box in enumerate(effective_images):
                    if box is None:
                        continue
                    width_pt = box[2] - box[0]
                    if width_pt > content_width_pt + WIDTH_TOLERANCE_PT:
                        width_mm = round(width_pt / PT_PER_MM, 2)
                        over.append({
                            "page": number,
                            "image": index,
                            "width_mm": width_mm,
                            "content_width_mm": content_width_mm_value,
                        })
                        _issue(issues, "error", "image-over-width",
                               "page %d image %d is %.1f mm wide but the text "
                               "block is %.1f mm" % (number, index, width_mm,
                                                     float(content_width_mm_value)))

            if 0 < len(last_line) <= max_orphan_chars and chars > len(last_line):
                orphans.append({"page": number, "text": last_line})
                _issue(issues, "warning", "orphan-last",
                       "page %d ends with a lone %r on its last line"
                       % (number, last_line))

        for index in range(count - 1):
            # "page n ends with a table" = the lowest body block on page n sits
            # inside one of page n's table boxes.  Comparing the table's own
            # bottom edge against the bottom margin does **not** work: LibreOffice
            # stops the table where the rows stop, which measured 11 pt short of
            # the margin on a real split.
            ends_in_table = (
                lowest_bottom[index] is not None
                and any(box[1] <= lowest_bottom[index] <= box[3] + SPLIT_TOLERANCE_PT
                        for box in table_boxes[index]))
            starts_with_table = any(
                box[1] <= top_pt + SPLIT_TOLERANCE_PT
                for box in table_boxes[index + 1])
            if ends_in_table and starts_with_table:
                splits.append({"page": index + 1, "next": index + 2})
                _issue(
                    issues, "warning", "table-split",
                    "page %d ends with a table and page %d opens with one "
                    "(heuristic: verify against the two PNGs)" % (
                        index + 1, index + 2,
                    ),
                )

    # Cross-page association for `gaps`: attach each page's successor lead line.
    # Done after the loop because the lead of page n is page n+1's first line,
    # which is not known while page n is being summarised.
    if gaps:
        for index, page_row in enumerate(pages):
            if index + 1 < len(first_lines):
                lead = first_lines[index + 1]
                page_row["next_page_lead"] = lead[:40] if lead else ""
            else:
                page_row["next_page_lead"] = None   # last page: no successor

    result = {
        "page_count": count,
        "min_fill": min_fill,
        "content_width_mm": content_width_mm_value,
        "pages": pages,
        "sparse_pages": sparse,
        "blank_pages": blanks,
        "image_over_width": over,
        "table_split": splits,
        "orphan_last": orphans,
        "issues": issues,
    }
    if gaps:
        # Only present when asked for -- see the docstring: `--lint` already has
        # consumers and its schema must not grow under them.
        result["gap_pages"] = gap_pages
        result["max_tail_gap_mm"] = max_tail_gap
        result["bottom_margin_mm"] = bottom_margin_mm
        # `head_gap_mm` is measured against the top of the text block, so the
        # top margin is what lets a caller check the number instead of trusting
        # it: first_line_y = top_margin_mm + head_gap_mm.  Without it the only
        # way to reconcile a surprising `head_gap_mm` was to re-render the page,
        # which is exactly the work `--gaps` exists to remove.
        result["top_margin_mm"] = top_margin_mm
    return result


# --------------------------------------------------------------------------- CLI
def _parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="docx_preview.py",
        description="Render a .docx as PDF + per-page PNG and lint the layout.")
    ap.add_argument("path", help="the .docx file to preview")
    ap.add_argument("--pdf", metavar="OUT.pdf",
                    help="write the converted PDF here (default: a temporary "
                         "file, deleted afterwards)")
    ap.add_argument("--pages", metavar="DIR",
                    help="write one page-%%03d.png per page into DIR")
    ap.add_argument("--dpi", type=int, default=PAGE_DPI,
                    help="PNG resolution (default %d)" % PAGE_DPI)
    ap.add_argument("--lint", action="store_true",
                    help="report the layout: fill ratio, half-empty pages, "
                         "blank pages, oversized images, split tables, "
                         "orphaned last lines")
    ap.add_argument("--gaps", action="store_true",
                    help="also report absolute page-tail lengths in mm "
                         "(text_bottom_mm / tail_gap_mm / head_gap_mm), the "
                         "next page's opening line, and pages whose tail white "
                         "exceeds --max-tail-gap")
    ap.add_argument("--max-tail-gap", type=float, default=DEFAULT_MAX_TAIL_GAP,
                    metavar="MM",
                    help="a page whose body ink stops more than MM above the "
                         "bottom of the text block is a gap_page "
                         "(default %.0f)" % DEFAULT_MAX_TAIL_GAP)
    ap.add_argument("--skip-last-page-gap", action="store_true",
                    help="do not report the final page's tail white as a "
                         "gap_page.  A document ends where its last sentence "
                         "ends, so the last page is half empty by definition; "
                         "whether that counts as a defect is the caller's "
                         "call, which is why it is a flag and not the default")
    ap.add_argument("--no-header-band", action="store_true",
                    help="count running headers as body ink (pre-P18 reading). "
                         "Only useful to reproduce the old negative "
                         "head_gap_mm; the default excludes them")
    ap.add_argument("--min-fill", type=float, default=DEFAULT_MIN_FILL,
                    metavar="RATIO",
                    help="pages below this share of ink are 'sparse' "
                         "(default %.2f)" % DEFAULT_MIN_FILL)
    ap.add_argument("--max-orphan-chars", type=int, default=2,
                    metavar="N",
                    help="a last line of at most N characters is an orphan "
                         "(default 2)")
    ap.add_argument("--timeout", type=int, default=DEFAULT_TIMEOUT,
                    metavar="SECONDS",
                    help="soffice conversion timeout (default %d)"
                         % DEFAULT_TIMEOUT)
    ap.add_argument("--json", action="store_true",
                    help="print one JSON object on stdout (machine-readable)")
    ap.add_argument("--text", action="store_true",
                    help="print human-readable lines on stdout (the default)")
    return ap


def _usage_error(message: str) -> int:
    """Exit 2: one ``error:``-prefixed line on stderr, empty stdout."""
    print("error: " + message, file=sys.stderr)
    return 2


def _cannot_process(message: str) -> int:
    """Exit 1: the document is real, the environment or the conversion failed."""
    print("error: " + message, file=sys.stderr)
    return 1


_PDF_OVERWRITES_INPUT = (
    "--pdf must not name the input document (same file or alias); "
    "choose a different output path")


def main(argv=None) -> int:
    ap = _parser()
    args = ap.parse_args(argv)

    # ---- refusals first: nothing below this line has read or written anything
    if args.json and args.text:
        return _usage_error("--json and --text are mutually exclusive")
    # `--gaps` counts as a capability in its own right: it produces the whole
    # lint report (the gap fields are extra keys on it), so demanding `--lint`
    # alongside it would be asking for the same flag twice.  It also *implies*
    # --lint's work, so `args.lint` is set below rather than making `--gaps`
    # alone emit a reduced report that no caller expects.
    if args.gaps:
        args.lint = True
    if not (args.pdf or args.pages or args.lint or args.gaps):
        return _usage_error("nothing to do: give at least one of "
                            "--pdf OUT.pdf, --pages DIR, --lint, --gaps")
    if not 20 <= args.dpi <= 600:
        return _usage_error("--dpi must be between 20 and 600, got %d" % args.dpi)
    if not 0.0 <= args.min_fill <= 1.0:
        return _usage_error("--min-fill must be within 0..1, got %r"
                            % args.min_fill)
    if args.max_orphan_chars < 0:
        return _usage_error("--max-orphan-chars must be >= 0, got %d"
                            % args.max_orphan_chars)
    if args.max_tail_gap < 0:
        return _usage_error("--max-tail-gap must be >= 0, got %r"
                            % args.max_tail_gap)
    if args.timeout <= 0:
        return _usage_error("--timeout must be > 0, got %d" % args.timeout)

    try:
        _check_input(args.path)
        doc = _open_document(args.path)
    except InputError as exc:
        return _usage_error(str(exc))

    # --pdf is an output path.  When it names the input file -- by the same
    # spelling, a relative/absolute variant, different case, a symlink or a
    # hard link -- converting and moving the PDF over it would destroy the
    # source DOCX.  Refuse as a usage error before any conversion or write.
    if args.pdf and _same_file_alias(args.path, args.pdf):
        return _usage_error(_PDF_OVERWRITES_INPUT)

    # ---- preconditions, in the order the work happens: convert first, then
    # read the PDF back. The order is load-bearing, not cosmetic. Asking for
    # PyMuPDF first reported the *second* blocker on a machine that had
    # neither, so the one line the user got named the wrong thing to install
    # (a GitHub runner has no LibreOffice and no PyMuPDF; it said "no fitz").
    # Whichever comes first is the one they must fix first, so it has to be
    # the one the message names.
    soffice, why = find_soffice()
    if soffice is None:
        return _cannot_process(why or "no LibreOffice found")
    reason = py_mupdf_reason()
    if reason:
        return _cannot_process(reason)

    work = Path(tempfile.mkdtemp(prefix="docx-preview-"))
    try:
        geometry = _page_geometry(doc) if args.lint else {}
        try:
            produced, seconds = convert_to_pdf(args.path, work, soffice,
                                               args.timeout)
        except PreviewError as exc:
            return _cannot_process(str(exc))

        # Verify before anything is moved to a user-supplied path: a PDF with
        # zero pages is a failed conversion, not a product.
        try:
            page_count = pdf_page_count(produced)
        except Exception as exc:
            return _cannot_process("cannot open the converted PDF: %s"
                                   % _one_line(exc))
        if page_count <= 0:
            return _cannot_process("the converted PDF has 0 pages")

        pdf_path = produced
        if args.pdf:
            target = Path(args.pdf)
            # The target could have become an alias while soffice was running;
            # check again immediately before the first user-visible write.
            if _same_file_alias(args.path, args.pdf):
                return _usage_error(_PDF_OVERWRITES_INPUT)
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(produced, target)
            pdf_path = str(target)

        report: dict = {
            "ok": True,
            "input": str(Path(args.path).resolve()),
            "pdf": {
                "path": str(Path(pdf_path).resolve()) if args.pdf else None,
                "page_count": page_count,
                "bytes": Path(pdf_path).stat().st_size,
                "seconds": seconds,
                "kept": bool(args.pdf),
            },
        }

        if args.pages:
            try:
                paths, pages_seen, footers, truncated = render_pngs(
                    pdf_path, args.pages, args.dpi)
            except PreviewError as exc:
                return _cannot_process(str(exc))
            report["pages"] = {
                "dir": str(Path(args.pages).resolve()),
                "count": len(paths),
                "page_count": pages_seen,
                "dpi": args.dpi,
                "truncated": truncated,
                "files": paths,
                "footers": footers,
            }

        if args.lint:
            try:
                report["lint"] = lint_pdf(pdf_path, geometry=geometry,
                                          min_fill=args.min_fill,
                                          max_orphan_chars=args.max_orphan_chars,
                                          gaps=args.gaps,
                                          max_tail_gap=args.max_tail_gap,
                                          tail_gap_skip_last=args.skip_last_page_gap,
                                          header_band=not args.no_header_band)
            except PreviewError as exc:
                return _cannot_process(str(exc))
            except Exception as exc:
                return _cannot_process("layout lint failed: %s"
                                       % _one_line(exc))

        if args.json:
            print(json.dumps(report, ensure_ascii=False))
        else:
            _print_text(report)
        return 0
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _print_text(report: dict) -> None:
    """Human-readable summary.  One fact per line, greppable, no decoration."""
    pdf = report.get("pdf") or {}
    if pdf.get("path"):
        print("pdf: %d page(s), %d bytes, %.2fs -> %s"
              % (pdf["page_count"], pdf["bytes"], pdf["seconds"], pdf["path"]))
    else:
        print("pdf: %d page(s) converted (not kept; pass --pdf to keep it)"
              % pdf.get("page_count", 0))
    pages = report.get("pages")
    if pages:
        print("pages: %d png(s), dpi=%d -> %s"
              % (pages["count"], pages["dpi"], pages["dir"]))
        if pages["truncated"]:
            print("pages: TRUNCATED at %d of %d page(s)" % (pages["count"],
                                                            pages["page_count"]))
    lint = report.get("lint")
    if lint:
        print("lint: %d issue(s), %d page(s), content_width_mm=%s"
              % (len(lint["issues"]), lint["page_count"],
                 lint["content_width_mm"]))
        print("lint: sparse_pages=%s blank_pages=%s"
              % (lint["sparse_pages"], lint["blank_pages"]))
        # `gap_pages` only exists when --gaps was passed; printing an empty
        # list for a --lint run would imply the check ran and found nothing.
        if "gap_pages" in lint:
            print("gaps: max_tail_gap_mm=%.1f gap_pages=%s"
                  % (lint["max_tail_gap_mm"],
                     [row["page"] for row in lint["gap_pages"]]))
            for row in lint["pages"]:
                tail = row.get("tail_gap_mm")
                print("  page %d: text_bottom_mm=%s tail_gap_mm=%s"
                      " head_gap_mm=%s next_page_lead=%r"
                      % (row["page"], row.get("text_bottom_mm"), tail,
                         row.get("head_gap_mm"), row.get("next_page_lead", "")))
        for issue in lint["issues"]:
            print("  %s %s %s" % (issue["severity"], issue["code"],
                                  issue["detail"]))


if __name__ == "__main__":
    sys.exit(main())
