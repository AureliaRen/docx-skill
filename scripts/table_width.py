"""Set fixed table geometry on an unpacked .docx: tblW + gridCol + tcW together.

How OOXML actually resolves column widths (measured with Word/WPS, 2026-10-27):

  * ``tblLayout`` absent (autofit) → renderer honours each cell's ``<w:tcW>``
    as a width *hint*; columns come out proportional to tcW.
  * ``tblLayout w:type="fixed"``  → renderer lays out purely from
    ``<w:tblGrid><w:gridCol>`` and **ignores tcW**.  If the grid is the default
    equal split, every column renders the same width no matter what tcW says.

That second case is the trap: python-docx's ``table.autofit = False`` writes
``tblLayout=fixed``, so setting ``cell.width`` alone silently produces equal
columns.  Setting all three places keeps them consistent:

    <w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="TOTAL"/>
              <w:tblLayout w:type="fixed"/>
           <w:tblGrid><w:gridCol w:w="W1"/><w:gridCol w:w="W2"/>...
           <w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="W1"/>

Usage:
    # report the current geometry of every table
    python table_width.py report unpacked/

    # set column widths in cm, uniformly
    python table_width.py set unpacked/ --table 1 --widths 2.4,4.2,2.4,5.6

    # same width for all columns of all tables
    python table_width.py set unpacked/ --all --widths 3.5,3.5,3.5

    # copy the widths already set on cells into the grid, then pin everything
    python table_width.py sync unpacked/

    # split the text width evenly across all columns of every table
    python table_width.py auto unpacked/ --content-width 14.6

    # read-only: is any table wider than the page's text block?
    python table_width.py check unpacked/ --page-width 16
    python table_width.py check unpacked/ --page-width 16cm --json

Notes:
  * ``--content-width`` is the usable text width in cm (A4 minus margins);
    ``auto`` splits it evenly across columns.
  * All w:w values here are dxa (twentieths of a point); 1 cm = 566.93 dxa.
  * Row heights are left alone; this script only touches horizontal geometry.

``check`` (read-only) — the overflow detector
---------------------------------------------
``report`` prints ``total = 10800 dxa (19.05 cm)`` and exits 0 no matter how
wide that is; it has no notion of "too wide" because it is not told what the
text block is.  ``check`` supplies that missing half::

    python table_width.py check unpacked/ --page-width 16
    python table_width.py check unpacked/ --page-width 16cm --json
    python table_width.py check unpacked/ --page-width 16 --table 3

``--page-width`` accepts ``16``, ``16cm``, ``16 cm``, ``160mm``, ``6.3in`` and
``453.5pt``; the unit defaults to cm.  **It has no default and this script will
not guess one.**  ``auto``'s ``--content-width 14.6`` is the *default text width
it writes with* — a different question from "how wide is this page", and using
it here would report every table in a 16 cm text block as compliant.  Without
``--page-width`` each table still reports its own widths and ``overflow`` is
``null`` (not ``false``: "not judged" is not "judged fine").

Which total is compared: ``tblGrid``'s ``gridCol`` sum when the grid carries
widths (it is the authority under ``tblLayout=fixed``), otherwise the first
row's ``tcW`` sum (the authority under autofit).  ``source`` says which one was
used.  The one sentence worth memorising is in every human report and in the
``hint`` field: **tblLayout=fixed 时只认 tblGrid，改 tcW 无效**.

Exit codes:
  * ``0``  done.  ``report`` on a document that genuinely has no tables is
    still ``0`` — reading an empty result is a real answer.  ``check`` with no
    overflow, or with no ``--page-width`` to judge against, is also ``0``.
  * ``1``  usage error, or nothing was written (e.g. a mutating action on a
    document with no tables reports ``no tables found; nothing written``), or
    ``word/document.xml`` does not exist at all.  For ``check`` specifically,
    ``1`` means **a table was found wider than --page-width** (the grep
    convention: a finding is not a crash).
  * ``2``  the document could not be used: ``word/document.xml`` exists but is
    not an unpacked Word body part, or is not well-formed XML;
    also an explicit ``--widths`` list that carries *more* values than the
    table has columns — dropping the extras would be silent data loss.
    Nothing is written in either case.  For ``check``, a bad ``--page-width``
    (not a number, negative, zero) or a ``--table`` outside ``1..N`` is also
    ``2``: the arguments are wrong, nothing is read and nothing is written.

``--widths`` may carry fewer values than the table has columns: the last value
is repeated to fill the rest (a deliberate convenience, see ``references/
table-geometry.md``).  That padding is announced on stderr as
``padded N column(s)`` so it never happens behind the caller's back.
"""
import _bootstrap  # noqa: F401
import argparse
import json
import math
import sys
from pathlib import Path

from docx_utils import (
    ET, wtag, register_all, parse, write, fix_root,
    insert_ordered, cm_to_dxa, TBLPR_ORDER,
)


def _tables(root):
    return list(root.iter(wtag("tbl")))


def _ensure_tblpr(tbl):
    tblPr = tbl.find(wtag("tblPr"))
    if tblPr is None:
        tblPr = ET.Element(wtag("tblPr"))
        tbl.insert(0, tblPr)
    return tblPr


def _ensure_grid(tbl, n_cols):
    grid = tbl.find(wtag("tblGrid"))
    if grid is None:
        grid = ET.Element(wtag("tblGrid"))
        tblPr = tbl.find(wtag("tblPr"))
        idx = list(tbl).index(tblPr) + 1 if tblPr is not None else 0
        tbl.insert(idx, grid)
    cols = grid.findall(wtag("gridCol"))
    while len(cols) < n_cols:
        gc = ET.Element(wtag("gridCol"))
        grid.append(gc)
        cols = grid.findall(wtag("gridCol"))
    while len(cols) > n_cols:
        grid.remove(cols[-1])
        cols = grid.findall(wtag("gridCol"))
    return grid


def _row_cells(tr):
    return tr.findall(wtag("tc"))


def _cell_span(tc):
    """Horizontal span of a cell (gridSpan), default 1."""
    tcPr = tc.find(wtag("tcPr"))
    if tcPr is None:
        return 1
    gs = tcPr.find(wtag("gridSpan"))
    if gs is None:
        return 1
    try:
        return max(1, int(gs.get(wtag("val"), "1")))
    except ValueError:
        return 1


def _col_count(tbl):
    """Column count from the widest row, honouring gridSpan."""
    n = 0
    for tr in tbl.findall(wtag("tr")):
        spans = sum(_cell_span(tc) for tc in _row_cells(tr))
        n = max(n, spans)
    grid = tbl.find(wtag("tblGrid"))
    if grid is not None:
        n = max(n, len(grid.findall(wtag("gridCol"))))
    return n


def _set_tbl_width(tblPr, dxa):
    el = tblPr.find(wtag("tblW"))
    if el is None:
        el = ET.Element(wtag("tblW"))
        insert_ordered(tblPr, el, TBLPR_ORDER)
    el.set(wtag("type"), "dxa")
    el.set(wtag("w"), str(dxa))


def _set_fixed_layout(tblPr):
    el = tblPr.find(wtag("tblLayout"))
    if el is None:
        el = ET.Element(wtag("tblLayout"))
        insert_ordered(tblPr, el, TBLPR_ORDER)
    el.set(wtag("type"), "fixed")


def _apply_widths(tbl, widths_dxa):
    """Write gridCol + every tcW from an explicit per-column list."""
    n = len(widths_dxa)
    grid = _ensure_grid(tbl, n)
    for gc, w in zip(grid.findall(wtag("gridCol")), widths_dxa):
        gc.set(wtag("w"), str(w))

    tblPr = _ensure_tblpr(tbl)
    _set_tbl_width(tblPr, sum(widths_dxa))
    _set_fixed_layout(tblPr)

    for tr in tbl.findall(wtag("tr")):
        ci = 0
        for tc in _row_cells(tr):
            span = _cell_span(tc)
            w = sum(widths_dxa[ci:ci + span]) if ci < n else widths_dxa[-1]
            tcPr = tc.find(wtag("tcPr"))
            if tcPr is None:
                tcPr = ET.Element(wtag("tcPr"))
                tc.insert(0, tcPr)
            tcW = tcPr.find(wtag("tcW"))
            if tcW is None:
                tcW = ET.Element(wtag("tcW"))
                insert_ordered(tcPr, tcW, "tcPr")
            tcW.set(wtag("type"), "dxa")
            tcW.set(wtag("w"), str(w))
            ci += span


def _cell_tcw_value(tc):
    """Raw ``w:tcW`` of one cell in dxa, or ``None`` when absent/non-dxa."""
    tcPr = tc.find(wtag("tcPr"))
    tcW = tcPr.find(wtag("tcW")) if tcPr is not None else None
    if tcW is None or tcW.get(wtag("type")) not in (None, "dxa"):
        return None
    try:
        return int(tcW.get(wtag("w")))
    except (TypeError, ValueError):
        return None


def _split_width(value, span):
    """Split *value* dxa over *span* grid columns without losing a twip.

    ``divmod`` gives the quotient and the remainder; the remainder is handed
    out one twip at a time to the leading columns.  For every integer *value*
    and ``span >= 1`` the parts are integers and sum back to *value* exactly
    (6001 over 2 -> [3001, 3000]; 6001 over 3 -> [2001, 2000, 2000]).
    """
    if span <= 1:
        return [value]
    base, rem = divmod(value, span)
    return [base + 1] * rem + [base] * (span - rem)


def _read_tcw_checked(tbl):
    """Expand every row's ``tcW`` into per-grid-column integer widths.

    Returns ``(widths, reason, had_tcw)``:

      * ``(list[int], None, True)`` — every row supplied usable dxa widths and
        all rows agree on one grid;
      * ``(None, reason, True)`` — some tcW was present, but the rows were
        insufficient or contradicted each other.  The caller skips the table;
      * ``(None, reason, False)`` — no cell carries a dxa tcW at all; the
        historical ``tblGrid`` fallback applies.

    A cell with ``gridSpan=s`` covers ``s`` grid columns, so its width is
    spread over them with :func:`_split_width` instead of being emitted as a
    single ``v / s`` entry.  Rows are tied together through prefix sums: a
    cell covering columns ``a..b-1`` with width ``v`` states
    ``prefix[b] - prefix[a] = v``.  Boundaries pinned by any row fix the widths
    between them; a run merged in every row is filled by an even split, which
    is where the remainder lands in the leading columns.
    """
    rows = tbl.findall(wtag("tr"))
    n = _col_count(tbl)
    if not rows or n <= 0:
        return None, "no rows to read tcW from", False

    had_tcw = False
    parsed_rows = []          # (row_number, [(start, end, value), ...] | None, problem)
    for ri, tr in enumerate(rows, 1):
        cells = []
        ci = 0
        problem = None
        for cell_no, tc in enumerate(_row_cells(tr), 1):
            span = max(1, _cell_span(tc))
            v = _cell_tcw_value(tc)
            if v is not None:
                had_tcw = True
            if v is None:
                problem = ("insufficient tcW info: row %d cell %d has no"
                           " usable dxa width" % (ri, cell_no))
                break
            if v <= 0:
                problem = ("insufficient tcW info: row %d cell %d has"
                           " non-positive tcW %d" % (ri, cell_no, v))
                break
            cells.append((ci, ci + span, v))
            ci += span
        if problem is None and ci != n:
            problem = ("insufficient tcW info: row %d covers %d of %d grid"
                       " columns" % (ri, ci, n))
        parsed_rows.append((ri, cells if problem is None else None, problem))

    if not had_tcw:
        return None, "no usable tcW widths found", False
    bad = next((problem for _, _, problem in parsed_rows if problem), None)
    if bad is not None:
        return None, bad, True

    # Prefix sums p[0..n]: every cell adds p[b] - p[a] = v.
    adj = [[] for _ in range(n + 1)]
    for _ri, cells, _ in parsed_rows:
        for a, b, v in cells:
            adj[a].append((b, v))
            adj[b].append((a, -v))
    pot = [None] * (n + 1)
    pot[0] = 0
    stack = [0]
    while stack:
        a = stack.pop()
        for b, delta in adj[a]:
            want = pot[a] + delta
            if pot[b] is None:
                pot[b] = want
                stack.append(b)
            elif pot[b] != want:
                return None, ("contradictory tcW widths: column boundary %d"
                              " works out to both %d and %d dxa"
                              " (rows disagree)" % (b, pot[b], want)), True
    if pot[n] is None:
        return None, ("insufficient tcW info: rows do not cover the whole"
                      " grid"), True

    widths = []
    i = 0
    while i < n:
        j = i + 1
        while j < n and pot[j] is None:
            j += 1
        run = pot[j] - pot[i]
        k = j - i
        if run < k:
            return None, ("contradictory tcW widths: %d dxa over %d columns"
                          " leaves no positive integer width" % (run, k)), True
        widths.extend(_split_width(run, k))
        i = j
    if (len(widths) != n or any(w <= 0 for w in widths)
            or sum(widths) != pot[n]):
        return None, ("contradictory tcW widths: derived column widths are"
                      " not positive integers summing to the table total"), True
    return widths, None, True


def _read_tcw(tbl):
    """Per-column integer widths from the rows' ``<w:tcW>`` (dxa).

    This is what a python-docx author actually set with ``cell.width`` — the
    value worth preserving when repairing a table.  A ``gridSpan=s`` cell is
    expanded into ``s`` column entries whose integer sum equals its ``tcW``
    exactly.  ``[]`` means the rows were insufficient or contradictory; callers
    that write must use :func:`_read_tcw_checked` to get the reason.
    """
    widths, _reason, _had_tcw = _read_tcw_checked(tbl)
    return widths if widths is not None else []


def _sync_widths(tbl, n):
    """Widths ``sync`` may write, or ``(None, reason)`` to skip the table.

    Cell widths win when every row supplies them consistently.  Only when no
    cell carries a dxa tcW does the old fallback to ``tblGrid`` apply, and
    then only if the grid covers all *n* columns with positive values.  The
    short list is never padded with its last value.
    """
    widths, why, had_tcw = _read_tcw_checked(tbl)
    if widths is not None:
        return list(widths), None
    if had_tcw:
        return None, why
    grid = _read_grid(tbl)
    if not grid or len(grid) != n or any(w is None or w <= 0 for w in grid):
        return None, "no usable widths to sync from"
    return grid, None


def _read_grid(tbl):
    """Per-column widths from <w:tblGrid> (dxa or None)."""
    grid = tbl.find(wtag("tblGrid"))
    if grid is None:
        return []
    vals = []
    for gc in grid.findall(wtag("gridCol")):
        try:
            vals.append(int(gc.get(wtag("w"))))
        except (TypeError, ValueError):
            vals.append(None)
    return vals


def _read_widths(tbl):
    """Best-effort per-column widths already present in the file (dxa or None)."""
    vals = _read_grid(tbl)
    if vals and any(vals):
        return vals
    return _read_tcw(tbl)


DXA_PER_CM = 1440.0 / 2.54
"""1440 dxa per inch, 2.54 cm per inch — the same ratio as ``cm_to_dxa``."""

FIXED_HINT = ("tblLayout=fixed 时只认 tblGrid，改 tcW 无效 "
              "(tblLayout=fixed renders from tblGrid only; editing tcW has no "
              "effect — run 'sync' to copy tcW into the grid, or 'set' to give "
              "the widths explicitly)")


def _extract_page_width_from_sectpr(root):
    """Read the text-block width from ``<w:sectPr>`` in the document body.

    Returns ``(width_cm, source_note)`` on success, or ``(None, reason)`` when
    the value cannot be determined.  The caller decides whether to treat the
    absence as an error or to keep ``page_width_cm`` unset.

    The text block is ``pgSz/@w:w - pgMar/@w:left - pgMar/@w:right``, all in
    twips (dxa).  When multiple sections exist, the **first** section's values
    are used -- a multi-section document with different page sizes is rare, and
    reporting one clear number beats averaging or picking the worst case.  The
    ``source_note`` says which section was read so the human output can be
    honest about it.
    """
    body = root.find(wtag("body"))
    if body is None:
        return None, "no <w:body> in document"

    # sectPr can live in two places:
    #   1. Inside <w:pPr> at a section break;
    #   2. As the last child of <w:body> (the final / only section).
    # Collect in document order; take the first usable one.
    sects = []
    for pPr in body.iter(wtag("pPr")):
        sp = pPr.find(wtag("sectPr"))
        if sp is not None:
            sects.append(sp)
    body_sect = body.find(wtag("sectPr"))
    if body_sect is not None:
        sects.append(body_sect)

    if not sects:
        return None, "no <w:sectPr> found in document"

    for idx, sect in enumerate(sects):
        pgSz = sect.find(wtag("pgSz"))
        pgMar = sect.find(wtag("pgMar"))
        if pgSz is None:
            continue
        w_val = pgSz.get(wtag("w"))
        if w_val is None:
            continue
        try:
            page_w = int(w_val)
        except ValueError:
            continue
        left = right = 0
        if pgMar is not None:
            l_val = pgMar.get(wtag("left"))
            r_val = pgMar.get(wtag("right"))
            try:
                left = int(l_val) if l_val else 0
            except ValueError:
                left = 0
            try:
                right = int(r_val) if r_val else 0
            except ValueError:
                right = 0
        text_w_dxa = page_w - left - right
        if text_w_dxa <= 0:
            continue
        text_w_cm = round(text_w_dxa / DXA_PER_CM, 2)
        note = ("section %d: pgSz=%d - left=%d - right=%d = %d dxa"
                % (idx + 1, page_w, left, right, text_w_dxa))
        return text_w_cm, note

    return None, "<w:sectPr> present but no usable pgSz/@w:w found"


_PAGE_WIDTH_UNITS = (
    ("cm", 1.0), ("mm", 0.1), ("in", 2.54), ("pt", 2.54 / 72.0),
)


def _parse_page_width(text):
    """``"16"`` / ``"16cm"`` / ``"160mm"`` / ``"6.3in"`` / ``"453.5pt"`` → cm float.

    Returns ``(cm, None)`` on success and ``(None, reason)`` on a bad value.  The
    unit is optional and defaults to cm, because ``--page-width 16`` is what a
    person types first.  A bare suffix is matched case-insensitively so ``16CM``
    works too.

    Rejecting non-positive widths matters more than it looks: ``0`` would make
    every table "overflow" and a negative value would make every table compliant
    — two silent wrong answers instead of one error.
    """
    raw = text.strip()
    if not raw:
        return None, "empty value"
    lowered = raw.lower().replace(" ", "")
    factor = 1.0
    for suffix, unit_cm in _PAGE_WIDTH_UNITS:
        if lowered.endswith(suffix) and len(lowered) > len(suffix):
            factor = unit_cm
            lowered = lowered[: -len(suffix)]
            break
    try:
        value = float(lowered)
    except ValueError:
        return None, "not a number: %r" % text
    if value != value or value in (float("inf"), float("-inf")):
        return None, "not a finite number: %r" % text
    cm = value * factor
    if cm <= 0:
        return None, "must be greater than 0, got %r" % text
    return cm, None


def _parse_positive_width_cm(text):
    """One user-supplied width in cm -> ``(value, None)`` or ``(None, reason)``.

    ``--content-width`` and every value of ``--widths`` go through this
    single gate before anything is parsed into a document or written back.
    Zero, negative, NaN/Inf and non-numbers are usage errors: a zero or
    negative width would otherwise be written into ``gridCol`` / ``tcW`` /
    ``tblW`` and silently ruin the table geometry.
    """
    raw = text.strip() if isinstance(text, str) else str(text)
    if not raw:
        return None, "empty value (expected a positive number in cm)"
    try:
        value = float(raw)
    except ValueError:
        return None, "not a number: %r (expected a positive number in cm)" % text
    if not math.isfinite(value):
        return None, "not a finite number: %r" % text
    if value <= 0:
        return None, "must be greater than 0, got %r" % text
    return value, None


def _parse_content_width(text):
    """``--content-width``: finite, > 0, and representable as at least 1 dxa."""
    value, why = _parse_positive_width_cm(text)
    if value is None:
        return None, why
    try:
        dxa = cm_to_dxa(value)
    except (OverflowError, ValueError):
        return None, "too large to convert to dxa: %r" % text
    if not isinstance(dxa, int) or dxa <= 0:
        return None, ("%r cm is too small: rounds to %s dxa; need a positive"
                      " integer number of dxa" % (text, dxa))
    return value, None


def _parse_explicit_widths(text):
    """``--widths`` list in cm -> ``(dxa_list, None)`` or ``(None, reason)``.

    Blank entries between commas are ignored (``2.4,`` == ``2.4``), but a list
    with no value at all is rejected.  Every value must pass
    :func:`_parse_positive_width_cm` and convert to a positive integer dxa.
    """
    parts = [p.strip() for p in text.split(",") if p.strip()]
    if not parts:
        return None, "empty list (expected comma-separated widths in cm, e.g. 2.4,4.2)"
    widths = []
    for i, part in enumerate(parts, 1):
        value, why = _parse_positive_width_cm(part)
        if value is None:
            return None, "value %d: %s" % (i, why)
        try:
            dxa = cm_to_dxa(value)
        except (OverflowError, ValueError):
            return None, "value %d: %r is too large to convert to dxa" % (i, part)
        if not isinstance(dxa, int) or isinstance(dxa, bool) or dxa <= 0:
            return None, ("value %d: %r cm rounds to %s dxa, not a positive"
                          " integer" % (i, part, dxa))
        widths.append(dxa)
    return widths, None


class _OneLineArgumentParser(argparse.ArgumentParser):
    """argparse surface whose errors honour the one-line ``error:`` contract."""

    def error(self, message):
        print("error: %s" % message, file=sys.stderr)
        self.exit(2)


def _check_widths(tbl):
    """``(per_column_dxa_list, source)`` — the widths this table will render at.

    **Two knobs, and which one wins depends on whether ``tblW`` states a width.**
    Not a reading of the spec: measured on Word 16.0 with ``Table.Columns(i)``
    after layout, on seven tables that differ in one knob at a time
    (``work/probe_table_knobs.py``).  A 3 × 5 cm grid, text block 15.24 cm:

    =============  ==============  ============  ============  ==========
    case           tblW            tblGrid       tcW           Word
    =============  ==============  ============  ============  ==========
    base_15        dxa 15.00       15.00         15.00          15.00
    tcw_19         dxa 15.00       15.00         **19.05**      15.00
    tblw_19        **dxa 19.05**   15.00         19.05          19.05
    auto_19        auto            15.00         **19.05**      19.05
    now_19         absent          15.00         **19.05**      19.05
    grid45         **dxa 15.00**   45.00         45.00          15.00
    nolayout_19    auto            —             19.05          15.62
    =============  ==============  ============  ============  ==========

    So, under ``tblLayout=fixed``:

    * ``tblW`` states a dxa width → **``tblW`` wins outright**.  ``tcw_19`` shows
      tcW ignored; ``grid45`` shows the grid ignored too, even at 45 cm.
    * ``tblW`` is ``auto`` or absent → **``tcW`` wins** (``auto_19``, ``now_19``);
      the grid is only how Word records what the cells asked for.
    * With no ``tblLayout`` at all Word autofits to the text block
      (``nolayout_19`` → 15.62 cm), so no static reading is authoritative; the
      tcW reading is used and the caller is told the layout was autofit.

    Two earlier attempts at this function were wrong in opposite directions and
    both looked plausible from a handful of samples:

    * "fixed ⇒ tblGrid" — ``auto_19`` renders 19.05 cm while the grid says 15.00
      (a 4 cm false negative on the *common* python-docx shape);
    * "take the widest of the three" — ``tcw_19`` then reports 19.05 for a table
      Word renders at 15.00 (a false positive).

    Neither could be settled by reasoning about the schema.  Two minutes of
    controlled probes settled it; that is the lesson, not the rule.

    ``source`` names the knob that won, so a surprising total is traceable.
    """
    grid = _read_grid(tbl)
    grid_clean = [w for w in grid if w]
    tblPr = tbl.find(wtag("tblPr"))
    layout = tblPr.find(wtag("tblLayout")) if tblPr is not None else None
    layout_type = layout.get(wtag("type")) if layout is not None else None
    fixed = layout_type == "fixed"
    tcw = [w for w in _read_tcw(tbl) if w]

    def _stated_tblw():
        """``tblW`` as a total in dxa, or ``None`` when it does not state one."""
        el = tblPr.find(wtag("tblW")) if tblPr is not None else None
        if el is None:
            return None
        if el.get(wtag("type")) not in (None, "auto", "dxa"):
            return None                      # pct / nil: not a dxa total
        raw = el.get(wtag("w"))
        try:
            value = int(raw)
        except (TypeError, ValueError):
            return None
        return value or None

    stated = _stated_tblw()
    n_cols = len(grid_clean) or len(tcw) or 1

    if fixed:
        if stated is not None:
            # tblW wins; split it evenly so the per-column list stays usable.
            return [int(round(stated / n_cols))] * n_cols, "tblW"
        if tcw:
            return tcw, "tcW"
        if grid_clean:
            return grid_clean, "tblGrid"
        return [], None

    # No tblLayout, or autofit: the cells drive the width, and Word scales the
    # result to the text block, so the tcW reading is the honest maximum.
    if tcw:
        return tcw, "tcW"
    if stated is not None:
        return [int(round(stated / n_cols))] * n_cols, "tblW"
    if grid_clean:
        return grid_clean, "tblGrid"
    return [], None


def _check_table(tbl, idx, page_width_cm):
    """One table's overflow verdict, as a plain dict (JSON-safe)."""
    rows = tbl.findall(wtag("tr"))
    n = _col_count(tbl)
    tblPr = tbl.find(wtag("tblPr"))
    layout_el = tblPr.find(wtag("tblLayout")) if tblPr is not None else None
    layout_type = layout_el.get(wtag("type")) if layout_el is not None else None
    layout = "fixed" if layout_type == "fixed" else "autofit"

    widths, source = _check_widths(tbl)
    total_cm = round(sum(widths) / DXA_PER_CM, 2) if widths else None

    overflow = None
    overflow_by_cm = None
    if page_width_cm is not None and total_cm is not None:
        overflow = total_cm > page_width_cm + 1e-9
        overflow_by_cm = round(total_cm - page_width_cm, 2)

    return {
        "table": idx,
        "rows": len(rows),
        "cols": n,
        "layout": layout,
        "source": source,
        "total_dxa": sum(widths) if widths else None,
        "total_cm": total_cm,
        "page_width_cm": (round(page_width_cm, 2)
                          if page_width_cm is not None else None),
        "overflow": overflow,
        "overflow_by_cm": overflow_by_cm,
    }


def _print_check(results, page_width_cm, page_width_source=None):
    """Human-readable ``check`` output — same shape as ``_report``."""
    if page_width_cm is None:
        print("page width: not provided — overflow cannot be judged")
        print("  (pass --page-width 16 or --page-width 16cm; omitting it tries"
              " auto-detection from the document's sectPr)")
    else:
        source_label = {"explicit": "from --page-width",
                        "document": "from document sectPr"}.get(
                            page_width_source, page_width_source or "unknown")
        print(f"page width: {page_width_cm:.2f} cm ({source_label})")
    print()
    for row in results:
        print(f"table {row['table']}: {row['rows']} rows x {row['cols']} cols"
              f"  layout={row['layout']}")
        if row["total_cm"] is None:
            print("  total     = (no usable widths found — no tblGrid, no tcW)")
            continue
        print(f"  total     = {row['total_dxa']} dxa ({row['total_cm']:.2f} cm)"
              f"  from {row['source']}")
        if row["overflow"] is None:
            print("  overflow  = ? (page width unknown)")
        elif row["overflow"]:
            print(f"  overflow  = YES  +{row['overflow_by_cm']:.2f} cm over the"
                  f" {row['page_width_cm']:.2f} cm text block")
        else:
            print(f"  overflow  = no   {abs(row['overflow_by_cm']):.2f} cm of"
                  f" slack in the {row['page_width_cm']:.2f} cm text block")
        print()
    print("hint: " + FIXED_HINT)


def _report(tbl, idx):
    rows = tbl.findall(wtag("tr"))
    n = _col_count(tbl)
    tblPr = tbl.find(wtag("tblPr"))
    layout = tblPr.find(wtag("tblLayout")) if tblPr is not None else None
    tblW = tblPr.find(wtag("tblW")) if tblPr is not None else None
    print(f"table {idx}: {len(rows)} rows x {n} cols")
    print(f"  tblW      = {tblW.get(wtag('w')) if tblW is not None else '(none)'}"
          f"  type={tblW.get(wtag('type')) if tblW is not None else '-'}")
    print(f"  tblLayout = {layout.get(wtag('type')) if layout is not None else '(none)'}")
    ws = _read_widths(tbl)
    if ws:
        cm = [f"{(w / 1440 * 2.54):.2f}" if w else "?" for w in ws]
        print(f"  gridCol   = {ws}  ({', '.join(cm)} cm)")
        print(f"  total     = {sum(w for w in ws if w)} dxa"
              f"  ({(sum(w for w in ws if w) / 1440 * 2.54):.2f} cm)")
    else:
        print("  gridCol   = (none set) — widths will not be honoured")

    # tcW vs gridCol: only worth flagging when the gap is visible.
    # Rounding from cm→dxa is ±1; a real mismatch (e.g. equal-split grid vs
    # explicit widths) is off by hundreds.
    #
    # A cell with gridSpan=N covers N grid columns and its tcW is the sum of
    # theirs, so comparing it against a single grid column is meaningless --
    # that produces a false "mismatch" on any table with merged cells, and
    # following the advice would corrupt the grid. Compare only spanning-1
    # cells, and advance the column cursor by the span.
    TOL = 20   # dxa ≈ 0.35 mm — far below anything a reader would notice
    first = rows[0] if rows else None
    layout_fixed = (layout is not None and layout.get(wtag("type")) == "fixed")
    mismatch = False
    if first is not None:
        ci = 0
        for tc in _row_cells(first):
            span = _cell_span(tc)
            tcPr = tc.find(wtag("tcPr"))
            tcW = tcPr.find(wtag("tcW")) if tcPr is not None else None
            have = tcW.get(wtag("w")) if tcW is not None else None
            if span == 1:
                want = ws[ci] if ci < len(ws) else None
                if have and want and abs(int(have) - int(want)) > TOL:
                    mismatch = True
                    dh, dw = int(have), int(want)
                    print(f"  ! col {ci + 1}: tcW={dh} ({dh / 1440 * 2.54:.2f} cm)"
                          f" != gridCol={dw} ({dw / 1440 * 2.54:.2f} cm)")
            else:
                covered = ws[ci:ci + span]
                total = sum(w for w in covered if w)
                note = "" if have is None else f", tcW={int(have)}"
                print(f"  . col {ci + 1}-{ci + span}: merged cell"
                      f" (gridSpan={span}, grid total={total}{note})")
            ci += span
    if mismatch and layout_fixed:
        print("  ! tblLayout=fixed ignores tcW — columns render from gridCol only."
              "  Run 'sync' to copy tcW into the grid.")


def main():
    ap = _OneLineArgumentParser(description="Fix table column widths in an unpacked docx")
    ap.add_argument("action", choices=["report", "set", "sync", "auto", "check"])
    ap.add_argument("unpacked_dir")
    ap.add_argument("--table", type=int, default=None,
                    help="1-based table index (default: all)")
    ap.add_argument("--all", action="store_true", help="apply to every table")
    ap.add_argument("--widths", default=None,
                    help="comma-separated column widths in cm, e.g. 2.4,4.2,2.4,5.6 "
                         "(each value must be a finite number > 0)")
    # Kept as a string, not `type=float`: every value is checked by
    # `_parse_content_width` so 0 / negative / nan / inf / "abc" all become the
    # same one-line exit-2 usage error instead of a traceback or a written 0.
    ap.add_argument("--content-width", default=None, metavar="CM",
                    help="usable text width in cm for 'auto' (default 14.6 = A4 - 3.17cm margins; "
                         "must be a finite number > 0)")
    # `check` only.  Kept as a string, not `type=float`: "16cm" is the spelling a
    # person actually types, and argparse's float would reject it with a usage
    # dump instead of the one-line error this script's exit-2 contract promises.
    ap.add_argument("--page-width", default=None, metavar="CM",
                    help="text-block width for 'check', e.g. 16 or 16cm "
                         "(omit to auto-detect from the document's sectPr; "
                         "without either, overflow cannot be judged)")
    ap.add_argument("--json", action="store_true",
                    help="'check': print one JSON object on stdout")
    args = ap.parse_args()

    # ---- width arguments, validated before anything is read or written -----
    content_width = 14.6
    if args.content_width is not None:
        content_width, why = _parse_content_width(args.content_width)
        if content_width is None:
            print(f"error: --content-width {why}", file=sys.stderr)
            return 2
    explicit = None
    if args.widths is not None:
        explicit, why = _parse_explicit_widths(args.widths)
        if explicit is None:
            print(f"error: --widths {why}", file=sys.stderr)
            return 2

    # ---- `check`'s own arguments, validated before anything is read ---------
    # D-030: a bad argument is refused *before* the document is opened, so a
    # typo in --page-width can never be reported as a problem with the file.
    page_width_cm = None
    page_width_source = "explicit" if args.page_width is not None else None
    if args.page_width is not None:
        if args.action != "check":
            print("error: --page-width is only meaningful with 'check'",
                  file=sys.stderr)
            return 2
        page_width_cm, why = _parse_page_width(args.page_width)
        if page_width_cm is None:
            print(f"error: --page-width {why}", file=sys.stderr)
            return 2
    if args.json and args.action != "check":
        print("error: --json is only meaningful with 'check'", file=sys.stderr)
        return 2

    # ---- 输入校验（P9-C）-------------------------------------------------
    # 本脚本的输入是**解包目录**而不是 .docx，三档坏输入在这里平移成：
    #   路径不存在 → 解包目录根本不在
    #   是目录     → 传进来的是文件，`<file>/word/document.xml` 必然不存在
    #   非 zip     → 目录在，但缺 `word/document.xml`（解包没解全 / 解错了目录）
    # 旧版三者共用一句 `error: <p>/word/document.xml not found` + **exit 1**，
    # 与「文档有问题」混为一谈。本脚本对「目录对、XML 坏了」已经退 2
    # （`ET.ParseError` / 非 `<w:document>` 根元素），输入本身不对更该退 2。
    root_dir = Path(args.unpacked_dir)
    if not root_dir.exists():
        print(f"error: {root_dir}: no such file", file=sys.stderr)
        return 2
    if not root_dir.is_dir():
        print(f"error: not a directory: {root_dir}", file=sys.stderr)
        return 2

    doc_xml = root_dir / "word" / "document.xml"
    if not doc_xml.is_file():
        print(f"error: {root_dir} is not an unpacked .docx: "
              f"{doc_xml} is missing", file=sys.stderr)
        return 2

    register_all()
    try:
        tree = parse(doc_xml)
    except ET.ParseError as exc:
        # Truncated unzip, half-downloaded .docx, an HTML error page saved as
        # .docx: all land here.  Report it -- a traceback scrolls past and the
        # caller is left believing the document is simply table-free.
        print(f"error: {doc_xml} is not well-formed XML: {exc}", file=sys.stderr)
        return 2
    except OSError as exc:
        print(f"error: cannot read {doc_xml}: {exc}", file=sys.stderr)
        return 2
    root = tree.getroot()

    # Word's body part always has the shape <w:document> ... <w:body>.  A part
    # that parses but does not match it (the wrong file out of an unpack, a
    # stray styles.xml, an XML document from some other schema) contains no
    # <w:tbl> either -- which is exactly what "no tables found" must not mean.
    if root.tag != wtag("document") or root.find(wtag("body")) is None:
        got = root.tag.rsplit("}", 1)[-1]
        print(f"error: {doc_xml} is not a Word document part"
              f" (root <{got}>, expected <w:document> containing <w:body>)",
              file=sys.stderr)
        return 2

    # ---- auto-detect page width from sectPr when --page-width omitted ------
    if args.action == "check" and page_width_cm is None:
        auto_cm, auto_note = _extract_page_width_from_sectpr(root)
        if auto_cm is not None:
            page_width_cm = auto_cm
            page_width_source = "document"
            if not args.json:
                print(f"page width: {auto_cm:.2f} cm (auto-detected from {auto_note})",
                      file=sys.stderr)
        else:
            # Keep original behaviour: overflow stays null, exit 0.
            # But now we can say *why* instead of just "not provided".
            if not args.json:
                print(f"page width: could not auto-detect ({auto_note})",
                      file=sys.stderr)
                print("  (pass --page-width 16 or --page-width 16cm to judge"
                      " overflow explicitly)", file=sys.stderr)

    tables = _tables(root)
    if not tables:
        if args.action in ("report", "check"):
            # An empty reading is a real answer for a read-only command.
            if args.json:
                print(json.dumps({"ok": True, "tables": [], "overflow": [],
                                  "page_width_cm": (round(page_width_cm, 2)
                                                    if page_width_cm is not None
                                                    else None),
                                  "hint": FIXED_HINT}, ensure_ascii=False))
            else:
                print("no tables found")
            return 0
        # For a mutating action the same empty result is *not* success: not a
        # single width was written, so exit 0 would let a caller believe the
        # geometry had been pinned.
        print("no tables found; nothing written", file=sys.stderr)
        return 1

    if args.action == "check":
        targets_check = tables
        if args.table is not None:
            if not (1 <= args.table <= len(tables)):
                # 2, not 1: the caller named a table that does not exist, and
                # nothing was read past this point.  (The mutating path below
                # keeps its historical 1 — changing it here would break callers
                # that already handle it.)
                print(f"error: table {args.table} out of range (1..{len(tables)})",
                      file=sys.stderr)
                return 2
            targets_check = [tables[args.table - 1]]
        results = [_check_table(t, i, page_width_cm)
                   for i, t in enumerate(targets_check,
                                         args.table if args.table else 1)]
        overflowing = [r for r in results if r["overflow"]]
        if args.json:
            print(json.dumps({
                "ok": not overflowing,
                "page_width_cm": (round(page_width_cm, 2)
                                  if page_width_cm is not None else None),
                "page_width_given": page_width_cm is not None,
                "page_width_source": page_width_source if page_width_cm is not None else None,
                "tables": results,
                "overflow": [r["table"] for r in overflowing],
                "hint": FIXED_HINT,
            }, ensure_ascii=False))
        else:
            _print_check(results, page_width_cm, page_width_source)
        return 1 if overflowing else 0

    if args.action == "report":
        for i, t in enumerate(tables, 1):
            _report(t, i)
            print()
        return 0

    targets = []
    if args.table:
        if not (1 <= args.table <= len(tables)):
            print(f"error: table {args.table} out of range (1..{len(tables)})", file=sys.stderr)
            return 1
        targets = [tables[args.table - 1]]
    elif args.all or not args.table:
        targets = tables

    # Plan first, write second: a bad argument or an unusable table must leave
    # the tree (and therefore the file) untouched.  `explicit` / `content_width`
    # were already validated before the document was opened.
    plan = []  # (table_number, tbl, per-column dxa widths)
    for ti, tbl in enumerate(targets, 1):
        n = _col_count(tbl)
        # An explicit --widths list is per-column, and the two mismatches are
        # not the same kind of thing:
        #   * too many values -> the extras would be dropped silently = data
        #     loss, so refuse (nothing has been written yet);
        #   * too few        -> the last value is repeated (documented
        #     convenience), but say so on stderr: an unannounced pad invents
        #     widths the caller never asked for.
        padded = 0
        if explicit is not None and args.action in ("set", "auto"):
            if len(explicit) > n:
                print(f"error: table {ti}: --widths has {len(explicit)} values"
                      f" but the table has {n} columns; refusing to drop the"
                      f" extra {len(explicit) - n}",
                      file=sys.stderr)
                return 2
            padded = n - len(explicit)
            if padded:
                print(f"warning: table {ti}: --widths has {len(explicit)} values"
                      f" but the table has {n} columns; padded {padded} column(s)"
                      f" with {explicit[-1] / 1440 * 2.54:.2f} cm",
                      file=sys.stderr)
        if args.action == "set":
            if not explicit:
                print("error: 'set' requires --widths", file=sys.stderr)
                return 1
            widths = list(explicit) + [explicit[-1]] * padded
        elif args.action == "sync":
            # Copy the author's tcW values into the grid.  Merged cells are
            # expanded by gridSpan; insufficient or contradictory rows are
            # skipped and reported instead of being padded with the last value.
            widths, why = _sync_widths(tbl, n)
            if widths is None:
                print(f"skip table {ti}: {why}", file=sys.stderr)
                continue
        else:  # auto
            if explicit is not None:
                widths = list(explicit) + [explicit[-1]] * padded
            else:
                try:
                    each = cm_to_dxa(content_width / n)
                except (OverflowError, ValueError):
                    each = 0
                if each <= 0:
                    print(f"error: --content-width {content_width} cm is too"
                          f" small for table {ti} ({n} columns): each column"
                          f" would round to 0 dxa", file=sys.stderr)
                    return 2
                widths = [each] * n
        plan.append((ti, tbl, widths))

    if not plan:
        # Every target was skipped: nothing was written, so exit 0 would claim
        # the geometry had been pinned.
        return 1

    for ti, tbl, widths in plan:
        n = len(widths)
        _apply_widths(tbl, widths)
        cm = ", ".join(f"{w / 1440 * 2.54:.2f}" for w in widths)
        print(f"table {ti}: set {n} cols -> {cm} cm (total "
              f"{sum(widths) / 1440 * 2.54:.2f} cm, fixed layout)")

    write(tree, doc_xml)
    fix_root(doc_xml)
    print(f"written: {doc_xml}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
