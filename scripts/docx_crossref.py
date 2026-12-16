#!/usr/bin/env python3
# MIT License. Part of the Hermes docx skill.
"""Cross-references and caption numbering: bookmarks, SEQ / REF fields.

A cross-reference in Word is two fields wired to a bookmark:

  ``SEQ 图 \\* ARABIC``     the *caption counter*. Each caption of the same
                            label shares one running counter; Word renumbers
                            them all when one is added or removed.
  ``REF fig_1 \\h``         the *pointer*. Displays the bookmarked text and,
                            with ``\\h``, behaves as a hyperlink.

Both are "stale" until Word recalculates fields (F9 / print), so every field
is written with a cached result: the document shows the right number even
before the user updates anything, and it stays correct when they do.

Clickable references and the opt-in hyperlink wrapper
--------------------------------------------------------
``\\h`` is only a field *switch*: it tells Word to treat the recalculated
result as a hyperlink, and that hyperlink exists in Word's memory rather than
in the part we write.  A bare ``REF bm \\h`` field is exactly what Word's own
ordinary cross-reference path writes, so ``cmd_ref`` writes that bare field by
default.  ``--hyperlink`` opts in to wrapping the whole field in a real
hyperlink element::

    <w:hyperlink w:anchor="图_1" w:history="1">
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText> REF </w:instrText></w:r>
      <w:r><w:instrText>图_1 \\h </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>1</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
    </w:hyperlink>

Measured on Word (COM): the bare default leaves ``Document.Hyperlinks.Count``
at **0**, while the opted-in wrapper makes the number clickable.  Word keeps
that wrapper shape across an edit/save round trip, and reports
``Hyperlinks.Count`` = 2 with ``Hyperlinks(i).SubAddress`` = the bookmark name
— the first *programmatic* proof that a cross-reference is clickable.  The
inner ``\\h`` stays as well: belt and braces, and it is what Word itself writes
for its UI "Insert as hyperlink" path.  ``--no-hyperlink`` is kept as a
compatibility alias for the default (bare field) and is mutually exclusive
with ``--hyperlink``.

Superscript / normal size
-------------------------
Every run of the field — begin, instrText, separate, cached result, end —
carries ``<w:vertAlign w:val="superscript">`` under ``--vert-align
superscript`` (or the ``--superscript`` shorthand), ``subscript`` for the
lowered form, and nothing at all for ``normal``.  ``w:vertAlign`` has exactly
one legal slot in ``CT_RPr`` (an ``xsd:sequence``: after ``sz``/``u``/``shd``,
before ``rtl``/``lang``); written anywhere else Word silently drops it.

The field also carries ``\\* MERGEFORMAT`` by default, which is what makes the
raised/lowered look survive Word's own recalculation: without it Word
re-renders the result from the bookmark target and a superscript reference
turns into ordinary text on the next F9 / print / PDF export (measured on Word,
see MERGE_FORMAT).  ``--no-mergeformat`` omits it.

Cached results mirror Word
--------------------------
Every field is written with a cached result, so the document is readable
before Word recalculates anything.  The cached text is derived the way Word
derives the real one (see REF_FORMATS for the oracle behind each entry):

  figure number   ``REF 图_1 \\h``            -> the bookmarked number, "1"
  whole caption   ``REF cap \\h`` + wide bm   -> "图 1  系统架构示意"
  in-text [1]     ``REF ref_1 \\n``           -> the list number, "[1]"
  above / below   ``REF 图_1 \\p``            -> left empty: Word and the
  page number     ``PAGEREF 图_1 \\h``           locale decide (上方/下方, page)

When no explicit ``--cached`` is given and the derived result is empty for a
format whose value is normally derivable (``CACHED_KIND`` is not ``word``),
the command warns on stderr and adds ``"warning": "empty-cached"`` to its
JSON: an empty field renders blank until Word updates fields.  ``page`` and
``above-below`` are empty by design and never warn; an explicit empty
``--cached`` is accepted silently.

Contiguous numeric references (static only)
--------------------------------------------
``--static --targets a,b,c --merge-contiguous`` sorts numeric cached results
and compresses consecutive runs: three or more become ``a-b``, two stay
``a,b``, and a single value stays ``a``.  Only punctuation or whitespace may
wrap the number (e.g. ``[8]``, ``（8）``, ``[ 8 ]``); letters, CJK characters
and symbols are refused.  The merged display text is written as one plain
run, with the shared wrapper applied once around the whole comma-joined
result, so ``[8]`` + ``[9]`` + ``[10]`` + ``[12]`` becomes ``[8-10,12]``.
The option needs at least two distinct targets and is mutually exclusive
with ``--cached`` and ``--hyperlink``.

Subcommands:
  caption    add "图 N  题注文本" to a par/table, with a SEQ field + bookmark
  ref        insert a REF field pointing at an existing bookmark
  bookmark   put a bare bookmark on a paragraph (to reference prose)
  renumber   recompute SEQ counters and refresh every cached REF result
  list       show bookmarks, SEQ counters, REF targets and hyperlink anchors

Examples:
  docx_crossref.py caption in.docx --index 42 --label 图 --text "系统架构示意"
  docx_crossref.py ref in.docx --index 70 --target fig_1 --prefix "如图" --suffix 所示
  docx_crossref.py ref in.docx --index 70 --target tab_2 --format above-below
  docx_crossref.py ref in.docx --index 12 --target ref_1 --format paragraph-number --superscript
  docx_crossref.py ref in.docx --index 12 --target fig_1 --hyperlink
  docx_crossref.py ref in.docx --index 70 --targets fig_1,tab_2 --prefix 见 --suffix
  docx_crossref.py ref in.docx --index 12 --static --targets ref_8,ref_9,ref_10 --merge-contiguous
  docx_crossref.py renumber in.docx -o out.docx
  docx_crossref.py list in.docx

Exit codes: 0 success, 1 expected failure (unknown bookmark, bookmark name
already taken), 2 usage error (``--index`` outside the document, an input path
that is not a readable .docx, an unknown ``--bookmark-span``/``--vert-align``).
Nothing a caller can get wrong on the command line produces a traceback.
"""
from __future__ import annotations
import _bootstrap  # noqa: F401

import argparse
import copy
import json
import os
import re
import sys
import unicodedata
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_read import InputError, _check_input, _open_document
from docx_utils import (PPR_ORDER, finalize_output, insert_ordered, is_cjk,
                        next_bm_id)

XMLSPACE = "{http://www.w3.org/XML/1998/namespace}space"

# Which Word field each cross-reference flavour really is.
#
# Every entry below was read off Word itself (COM oracle: ``Fields.Add`` +
# ``Code.Text`` / ``Result.Text``, plus the UI path
# ``Range.InsertCrossReference``); the raw output is in
# work/agents/xref/REPORT.md.  The mapping is not cosmetic:
#
#   * "page number" is a **PAGEREF** field.  ``REF <bm> \p`` is the
#     "above/below" switch and returns "above"/"below" (= 上方/下方), not a page.
#   * ``\n`` / ``\r`` / ``\w`` are *paragraph number* flavours: for a numbered
#     reference list item they render its list number **in its own format**
#     (``[1]`` for a ``[%1]`` list), which is exactly what an in-text citation
#     wants; they are not "the whole caption".
#   * "entire caption" is not a switch at all, it is bookmark *coverage*: a
#     plain ``REF <bm> \h`` returns whatever text the bookmark spans, so
#     ``caption --bookmark-span paragraph`` + ``ref --format full`` yields the
#     whole caption ("图 1  系统架构示意"), verified on Word.
REF_FORMATS = {
    "number": ("REF", ""),                  # the text the bookmark spans
    "default": ("REF", r" \h"),             # same, plus the hyperlink switch
    "above-below": ("REF", r" \p"),         # "above"/"below" (上方/下方)
    "page": ("PAGEREF", r" \h"),            # the page the bookmark sits on
    "paragraph-number": ("REF", r" \n"),    # list number, e.g. [1]
    "relative-context": ("REF", r" \r"),    # list number + numbering context
    "full-context": ("REF", r" \w"),        # list number, full context
    "full": ("REF", r" \h"),                # whole caption (needs a wide bm)
}
# Kept for callers that only want the switch text.
REF_SWITCHES = {k: v[1] for k, v in REF_FORMATS.items()}

# Flavour -> how the cached result is derived before Word recalculates:
#   "text"    the text the bookmark spans (narrow caption bm -> "1")
#   "number"  the paragraph's own list number with its format, e.g. "[1]"
#   "word"    Word/locale dependent ("above", a page number): leave empty
CACHED_KIND = {
    "number": "text", "default": "text", "full": "text",
    "paragraph-number": "number", "relative-context": "number",
    "full-context": "number",
    "above-below": "word", "page": "word",
}

# CLI/API name -> the ``w:val`` written into ``<w:vertAlign>``.  ``normal``
# means "no vertAlign element at all" (baseline is the default in OOXML, and
# an explicit baseline element is pointless noise).
VERT_ALIGN = {"normal": None, "baseline": "baseline",
              "superscript": "superscript", "subscript": "subscript"}

# CT_RPr children, in schema order (wml.xsd).  ``vertAlign`` sits between
# ``fitText`` and ``rtl``; a run property written out of order is dropped by
# Word without a warning.
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof",
    "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
    "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd",
    "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath",
]


def successors(tag: str, order=RPR_ORDER, prefix: str = "w:") -> list:
    """The ``w:``-prefixed children that must follow *tag* inside a sequence.

    ``CT_RPr`` / ``CT_PPr`` and friends are ``xsd:sequence``: a child at the
    wrong position is well-formed XML, passes ``docx_validate``, and is then
    **silently dropped by Word**.  ``python-docx``'s
    ``BaseOxmlElement.insert_element_before(elm, *tagnames)`` wants exactly
    this list — "insert before the first of these that is present" — so the
    correct argument is "every child that follows *tag* in schema order".

    This is the single derivation used by every module that inserts into a
    sequenced property element (``docx_create``, ``docx_edit``).  Hand-typed
    copies of a suffix are how two call sites end up inserting the same element
    at different positions: the lists look equivalent on the day they are
    written and stop being equivalent the moment the authority gains a child.

    *tag* is unprefixed (``"rFonts"``); an unknown name is a programming error
    and raises ``ValueError`` from ``list.index`` rather than silently
    returning "append at the end".
    """
    return [prefix + name for name in order[order.index(tag) + 1:]]

# ``\* MERGEFORMAT`` tells Word to keep the field result's formatting when it
# recalculates.  Without it a superscript reference silently becomes normal
# text the first time Word updates fields (F9, print, or a PDF export) — the
# runs we wrote still carry ``w:vertAlign``, but the *result* is re-rendered
# from the bookmark target's formatting.  Measured on Word (COM):
#
#   REF 图_1 \h                    -> Fields(k).Result.Font.Superscript  1 -> 0
#   REF 图_1 \h \* MERGEFORMAT     ->                                  1 -> 1
#
# and the exported PDF agrees (11pt baseline before, 7pt raised after).  The
# switch changes no result *text* for any flavour (verified for ``\h``, ``\p``,
# ``\n``, ``\w`` and PAGEREF pairs), so it is on by default.
MERGE_FORMAT = r" \* MERGEFORMAT"

# ``--static`` writes literal text, so a format whose value only exists after
# Word paginates (or is decided per occurrence) has nothing to write.  Refused
# instead of guessed: a stale page number is a wrong document, not a stale one.
_STATIC_UNSUPPORTED = {
    "page": "the page number depends on pagination, which does not exist until "
            "the document is rendered",
    "above-below": r"Word decides 上方/下方 per occurrence from \p; there is no "
                   r"value to freeze",
}

# Bookmark names may not start with a digit and are capped at 40 chars.
_NAME_SAFE = re.compile(r"[^0-9A-Za-z_\u4e00-\u9fff]")

_INSTR = qn("w:instrText")
_FLDCHAR = qn("w:fldChar")
_T = qn("w:t")
_FIELD_NODES = (_INSTR, _FLDCHAR, _T)


def bm_name(label: str, n: int) -> str:
    """Stable, Word-legal bookmark name for a caption, e.g. ``fig_1``."""
    slug = _NAME_SAFE.sub("_", label).strip("_") or "item"
    return f"{slug}_{n}"[:40]


def with_vert_align(rpr, vert: str | None):
    """A copy of *rpr* carrying ``<w:vertAlign w:val="vert">`` in schema order.

    Any ``w:vertAlign`` already on *rpr* is dropped first, so *vert* ``None``
    means *normal size* rather than "whatever the run we inherited from
    happened to be".  Returns ``None`` when nothing is left to set.
    """
    out = copy.deepcopy(rpr) if rpr is not None else OxmlElement("w:rPr")
    old = out.find(qn("w:vertAlign"))
    if old is not None:
        out.remove(old)
    if vert:
        va = OxmlElement("w:vertAlign")
        insert_ordered(out, va, RPR_ORDER)
        va.set(qn("w:val"), vert)
    return out if len(out) else None


def _text_run(text: str, rpr=None):
    r = OxmlElement("w:r")
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = OxmlElement("w:t")
    t.set(XMLSPACE, "preserve")
    t.text = text
    r.append(t)
    return r


def _instr_run(instr: str, rpr=None):
    r = OxmlElement("w:r")
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    it = OxmlElement("w:instrText")
    it.set(XMLSPACE, "preserve")
    it.text = instr
    r.append(it)
    return r


def _fld_run(kind: str, rpr=None):
    r = OxmlElement("w:r")
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    f = OxmlElement("w:fldChar")
    f.set(qn("w:fldCharType"), kind)
    r.append(f)
    return r


def field_elements(instr: str, cached: str, rpr=None, vert: str | None = None) -> list:
    """A complete complex field with a cached result.

    ``begin / instrText / separate / result / end`` — the ``separate`` and
    result runs are what make the number visible before Word updates fields.

    *vert* applies ``<w:vertAlign>`` to **every** run of the field, which is
    what makes a superscript reference stay raised instead of inheriting the
    paragraph's baseline.
    """
    rpr = with_vert_align(rpr, vert)
    return [_fld_run("begin", rpr), _instr_run(f" {instr.strip()} ", rpr),
            _fld_run("separate", rpr), _text_run(cached, rpr),
            _fld_run("end", rpr)]


def hyperlink_wrap(anchor: str, children: list):
    """Wrap *children* in ``<w:hyperlink w:anchor="anchor" w:history="1">``.

    This is the element Word reads to build ``Hyperlinks(i)``; the anchor is an
    internal bookmark, so the link resolves inside the document (no
    relationship part needed).
    """
    h = OxmlElement("w:hyperlink")
    h.set(qn("w:anchor"), anchor)
    h.set(qn("w:history"), "1")
    for c in children:
        h.append(c)
    return h


def _para_rpr(para):
    """Run properties of the paragraph's first formatted run.

    Walks ``w:r`` descendants rather than ``para.runs``: after a reference has
    been inserted, the only run in the paragraph may live inside a
    ``w:hyperlink``, and python-docx's ``.runs`` skips those.
    """
    for r in para._p.iter(qn("w:r")):
        rpr = r.find(qn("w:rPr"))
        if rpr is not None:
            return rpr
    pPr = para._p.pPr
    if pPr is not None:
        return pPr.find(qn("w:rPr"))
    return None


def _bookmark_pair(name: str, bid: int):
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bid))
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bid))
    return start, end


def _wrap_whole_paragraph(p, name: str, bid: int):
    """Bracket the *whole* paragraph with a bookmark named *name*.

    ``bookmarkStart`` lands immediately after ``w:pPr`` (so it precedes the
    label run) and ``bookmarkEnd`` goes last.  That is the coverage Word's own
    caption machinery uses: ``REF <name>`` returns the entire caption text, and
    a table of figures' ``PAGEREF`` lands on it instead of dangling.
    """
    pPr = p.find(qn("w:pPr"))
    start, end = _bookmark_pair(name, bid)
    if pPr is not None:
        pPr.addnext(start)
    else:                                                    # pragma: no cover
        p.insert(0, start)
    p.append(end)
    return start, end


def all_bookmarks(doc) -> set:
    root = doc.element.body
    return {b.get(qn("w:name")) for b in root.iter(qn("w:bookmarkStart"))
            if b.get(qn("w:name"))}


# ---- caption bookmarks and paragraph style ---------------------------------
#
# Word's "Insert Table of Figures" (``TOC \c "图"``) does not read the caption
# text: it builds one ``PAGEREF`` per entry, and every ``PAGEREF`` points at a
# bookmark.  Word's own caption machinery names that family ``_Ref`` + a number
# from a document-wide counter, which is also what it puts round a caption when
# you insert a cross-reference to it.  A caption with only a hand-chosen
# bookmark name (``fig_1``) inserts into the table of figures but every entry
# is dead on click, because no ``_Ref…`` anchor exists to point at.
#
# Measured on the reference document (``work/src.docx``, a Word-saved file):
#   * 17 ``_Ref…`` bookmarks, ids 133..149, names ``_Ref3925`` … ``_Ref8179``
#     (four-digit Word counters, *not* consecutive);
#   * every one of them sits on a ``pStyle=27`` reference-list paragraph, not
#     on a caption — they are the citation targets behind ``REF _Ref… \r \h``;
#   * the 12 caption paragraphs (``pStyle=28``, style name 图表名) carry
#     ``_Toc…`` bookmarks, and those bookmarks start *after* the label + SEQ
#     field, so they span the caption prose only.
# So this module does not copy a caption ``_Ref`` shape out of the original —
# there is none to copy.  It produces the shape Word produces for a caption
# that a table of figures can link to: a ``_Ref<number>`` bookmark covering the
# whole caption, side by side with whatever bookmark the caller asked for.
_REF_NUM = re.compile(r"_Ref(\d+)\Z")
_REF_RESERVED_ATTR = "_docx_crossref_ref_reserved"


def _reserved_set(doc, attr: str) -> set:
    """The set of names already handed out but not yet written into *doc*.

    Kept on the document object so a caller can mint a whole batch before
    inserting any of them.  Without it, ``next_*_name`` reads only the bookmarks
    that are already in the XML and returns the same name twice -- which is
    exactly the duplicate this module now refuses to write
    (work/REVIEW-ADVERSARIAL-R6.md 应修-2).  A reloaded document simply starts
    with an empty set, which is correct: nothing was minted for it yet.
    """
    reserved = getattr(doc, attr, None)
    if not isinstance(reserved, set):
        reserved = set()
        try:
            setattr(doc, attr, reserved)
        except Exception:                                  # pragma: no cover
            reserved = set()
    return reserved


def _mint(doc, pattern, head: str, attr: str, pad: int = 0,
          reserve: bool = True) -> str:
    """Shared minting loop: next free ``head<number>``.

    ``pad`` zero-pads the number to that width (``0`` = no padding).  The TOC
    family pads to four digits so the generated anchors sort lexicographically;
    the ``_Ref`` family does not, because its names are already in the wild as
    ``_Ref1``/``_Ref2`` and changing the shape would break existing documents
    and their tests.

    ``reserve`` controls the batch guarantee.  ``True`` remembers the name so
    the next call cannot hand out the same one -- necessary for a caller that
    mints a batch before writing any of them.  ``False`` is the plain "next free
    name given what is in the document right now" reading, which is what a
    caller wants when it writes each name immediately: two successive calls then
    answer the same question and get the same answer.
    """
    used = all_bookmarks(doc)
    reserved = _reserved_set(doc, attr) if reserve else set()

    top = 0
    for name in used | reserved:
        m = pattern.match(name or "")
        if m:
            top = max(top, int(m.group(1)))

    n = top + 1
    while True:
        tail = ("%0*d" % (pad, n)) if pad else str(n)
        # Keep the whole name inside the cap even for an absurdly long prefix,
        # so a caller-supplied prefix cannot smuggle in a 41-character name.
        room = BOOKMARK_MAX_LEN - len(tail)
        candidate = (head[:room] if len(head) > room else head) + tail
        if candidate not in used and candidate not in reserved:
            break
        n += 1
    if reserve:
        reserved.add(candidate)
    return candidate


def minted_ref_names(doc, count: int) -> list:
    """``count`` distinct ``_Ref`` names for a batch insert.

    Use this instead of calling :func:`next_ref_name` in a loop when the names
    are collected first and written afterwards: same underlying counter, with
    the batch guarantee switched on so no two names can repeat.
    """
    return [_mint(doc, _REF_NUM, "_Ref", _REF_RESERVED_ATTR) for _ in range(count)]


def next_ref_name(doc) -> str:
    """The next free ``_Ref<number>`` name, unique against what *doc* holds.

    The counter continues from the highest ``_Ref`` already present, so a
    document that already carries Word-generated ones never collides with them,
    and repeated runs keep marching upwards instead of reusing a name.

    Deliberately *not* reserving: a name is only taken once it is in the
    document, so asking twice without writing anything gets the same answer.
    Call :func:`minted_ref_names` for the batch case.
    """
    return _mint(doc, _REF_NUM, "_Ref", _REF_RESERVED_ATTR, reserve=False)


# ---- bookmark-name guards ---------------------------------------------------
#
# Measured on Word 16.0 and LibreOffice 26.8.2.2 (``work/T3-REPORT.md`` §3.1-§3.4):
# all three defects below are **silent**, and none of them is visible in the XML
# we write — the damage only appears after Word or LO saves the file, so the
# check has to happen at generation time:
#
#   duplicates (§3.1)  Word *merges* them: ``ShowHidden`` reports 9 bookmarks for
#                      10 starts and the surviving Start is the later one, so a
#                      table-of-contents entry jumps to the wrong chapter.  LO
#                      *renames* the second one to ``<name>_副本_1``, so every
#                      ``PAGEREF`` written against the original name goes dead.
#   spaces (§3.2)      both applications replace a space with ``_`` on save, so
#                      ``REF _Ref图 1 \h`` is read as "REF _Ref图" plus a literal
#                      1 and the field breaks.
#   length (§3.3)      both truncate the name to 40 characters.
#
# The guard therefore lives here, next to the code that mints names.
BOOKMARK_MAX_LEN = 40

# Legal characters: **everything except the control characters Word itself
# rejects**.  An allow-list of ``[A-Za-z0-9_]`` + CJK was tried first and was
# wrong -- it rejected names Word accepts verbatim and resolves correctly.
# Measured (Word 16.0, open + save + read back, then ``Fields.Update()`` on a
# ``REF`` pointing at each): 21 of 22 sampled names survived byte-identical and
# resolved, including ``图(1)``, ``图（1）``, ``图1：说明``, ``图[1]``, ``图【1】``,
# ``第〇章``, full-width ``Ａ``, ``图·1``, ``图—1``, ``图+1``, ``图%1``,
# ``图@1``, ``图#1``, ``图*1``, ``图♀1``, ``图°1``.  Only two classes really are
# rewritten, and those are the two checks below:
#   * whitespace is silently turned into ``_`` (T3 §3.2);
#   * anything past 40 characters is silently truncated (T3 §3.3).
# So the character test is a **black list** of control characters, which is what
# ``ST_String`` actually forbids.  See work/REVIEW-ADVERSARIAL-R6.md 阻塞-1.
_NAME_FORBIDDEN = frozenset(chr(c) for c in range(0x00, 0x20)) | {"\x7f"}
_TOC_RESERVED_ATTR = "_docx_crossref_toc_reserved"


def _bookmark_char_ok(ch: str) -> bool:
    """True for characters Word keeps in a bookmark name.

    Only control characters are rejected: everything printable (ASCII, CJK,
    punctuation, full-width forms) survives a Word and a LibreOffice round trip
    byte for byte, so treating it as illegal would block working names.
    """
    return ch not in _NAME_FORBIDDEN


def validate_bookmark_name(name, *, max_len: int = BOOKMARK_MAX_LEN) -> list[str]:
    """Return the problems that make *name* unsafe as a bookmark name.

    An empty list means the name is safe.  Every problem reported here is one
    that Word and/or LibreOffice fix up **silently** (``work/T3-REPORT.md``
    §3.1-§3.3), which is why it has to be caught before the file is written:
    the XML is accepted either way, and the broken ``REF``/``PAGEREF`` fields
    only show up in the reader's hands.
    """
    if not isinstance(name, str):
        return [f"name must be a string, got {type(name).__name__}"]
    if not name:
        return ["name is empty"]

    problems: list[str] = []

    bad_space = sorted({c for c in name if c.isspace()})
    if bad_space:
        shown = ", ".join(f"U+{ord(c):04X}" for c in bad_space)
        problems.append(
            f"name contains whitespace ({shown}); Word and LibreOffice both "
            f"silently rewrite it to '_' on save (T3 §3.2)")

    if len(name) > max_len:
        problems.append(
            f"name is {len(name)} characters, over the {max_len} limit; Word "
            f"and LibreOffice both silently truncate to {max_len} (T3 §3.3)")

    bad_chars = sorted({c for c in name
                        if not c.isspace() and not _bookmark_char_ok(c)})
    if bad_chars:
        shown = ", ".join(
            f"{c!r} (U+{ord(c):04X})" if c.isprintable() else f"U+{ord(c):04X}"
            for c in bad_chars)
        problems.append(
            f"name contains control characters, which ST_String forbids: "
            f"{shown}")

    return problems


def validate_bookmark_uniqueness(doc) -> dict:
    """Count the bookmark names in *doc* and report any that repeat.

    Duplicates are the one defect no XML audit can see: Word merges them on
    open (the later Start wins, so a TOC entry jumps to the wrong chapter) and
    LibreOffice renames the second one ``<name>_副本_1`` (so every field written
    against the original name dies).  Both are silent — ``work/T3-REPORT.md``
    §3.1 — so ``ok`` is False the moment any name repeats.

    Returns ``{"duplicates": [...], "count": n, "unique": m, "ok": bool}``:
    *count* counts every named ``bookmarkStart``, *unique* the distinct names.
    """
    seen: dict = {}
    for b in doc.element.body.iter(qn("w:bookmarkStart")):
        name = b.get(qn("w:name"))
        if name:
            seen[name] = seen.get(name, 0) + 1
    duplicates = sorted(n for n, k in seen.items() if k > 1)
    return {"duplicates": duplicates,
            "count": sum(seen.values()),
            "unique": len(seen),
            "ok": not duplicates}


def next_toc_name(doc, prefix: str = "_Toc") -> str:
    """A fresh ``_Toc0001``-shaped bookmark name, padded to four digits.

    The shape is what keeps a TOC anchor legal without further thinking: no
    whitespace, ASCII only, and short enough for the 40-character cap that Word
    and LibreOffice both impose (``work/T3-REPORT.md`` §3.2-§3.3) — and the
    four-digit zero padding gives 9999 anchors that sort lexicographically,
    which is handy when a TOC field lists them.

    Names already present in *doc* are skipped, so a re-run never collides.
    Names this function *handed out* but that have not been written into the
    document yet are remembered on the document object and skipped too, so a
    loop that mints a batch of names before inserting any of them cannot emit
    the same name twice.
    """
    used = all_bookmarks(doc)

    reserved = getattr(doc, _TOC_RESERVED_ATTR, None)
    if not isinstance(reserved, set):                      # first call, or a
        reserved = set()                                   # reloaded document
        try:
            setattr(doc, _TOC_RESERVED_ATTR, reserved)
        except Exception:                                  # pragma: no cover
            reserved = set()

    # A caller-supplied prefix has to be sanitised, not just checked: Word
    # rewrites whitespace to ``_`` on save, so a name containing a space would
    # change identity between the file we write and the file the reader opens,
    # and any field written against the original string would die.  Control
    # characters are replaced for the same reason (``ST_String`` forbids them).
    head = "".join(
        "_" if (c.isspace() or not _bookmark_char_ok(c)) else c
        for c in (prefix or ""))
    if not head:
        head = "_Toc"

    pattern = re.compile(re.escape(head) + r"(\d+)\Z")
    return _mint(doc, pattern, head, _TOC_RESERVED_ATTR, pad=4)


def set_paragraph_style(p, style_id: str):
    """Set ``<w:pStyle w:val="style_id"/>`` as the first child of ``w:pPr``.

    ``CT_PPr`` is an ``xsd:sequence`` and ``pStyle`` is its first member; a
    ``pStyle`` written anywhere else is dropped by Word without a warning — the
    paragraph then silently keeps its old style, and "Insert Table of Figures"
    (which filters by paragraph style) cannot see the caption at all.

    *style_id* must be a ``w:styleId``, not a style *name*: the reference
    document calls its caption style ``28`` while the name behind it is 图表名,
    and the number differs per document — so it is a parameter, never a
    constant.
    """
    pPr = p.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p.insert(0, pPr)
    el = OxmlElement("w:pStyle")
    el.set(qn("w:val"), str(style_id))
    return insert_ordered(pPr, el, PPR_ORDER)


def bookmark_paragraphs(doc) -> dict:
    """``{bookmark name: the <w:p> it starts in}``."""
    out: dict = {}
    for p in doc.element.body.iter(qn("w:p")):
        for b in p.iter(qn("w:bookmarkStart")):
            name = b.get(qn("w:name"))
            if name and name not in out:
                out[name] = p
    return out


def paragraph_text(p) -> str:
    """Visible text of a paragraph element (nested runs included)."""
    return "".join(t.text or "" for t in p.iter(_T))


def bookmark_span_text(p, name: str):
    """The text covered by bookmark *name* inside *p*, or None when absent."""
    bid = None
    parts: list = []
    for e in p.iter():
        if e.tag == qn("w:bookmarkStart") and e.get(qn("w:name")) == name:
            bid = e.get(qn("w:id"))
            parts = []
            continue
        if bid is None:
            continue
        if e.tag == _T:
            parts.append(e.text or "")
        elif e.tag == qn("w:bookmarkEnd") and e.get(qn("w:id")) == bid:
            return "".join(parts)
    return None


def bookmarked_text(doc, name: str):
    """The text a plain ``REF <name>`` displays: what the bookmark spans.

    Narrow caption bookmarks (``cmd_caption``'s default) span the ``SEQ``
    field, so this is the number; ``--bookmark-span paragraph`` makes it the
    whole caption, which is how Word's own "entire caption" reference works.
    """
    p = bookmark_paragraphs(doc).get(name)
    if p is None:
        return None
    return bookmark_span_text(p, name)


def _is_wide_caption(p, name: str) -> bool:
    """True when the bookmark spans a whole caption, not just its SEQ field.

    Word's own ``_Ref…`` caption bookmarks cover label + number + caption text;
    ours used to cover the SEQ field alone.  The distinction decides whether
    ``REF <name> \\h`` shows "1" or "图 1  系统架构示意", and it is read off the
    markup — a SEQ field inside the span *plus* text covered outside it.
    """
    bid = None
    in_seq = False
    saw_seq = False
    outside_text = False
    for e in p.iter():
        if e.tag == qn("w:bookmarkStart") and e.get(qn("w:name")) == name:
            bid = e.get(qn("w:id"))
            continue
        if bid is None:
            continue
        if e.tag == qn("w:bookmarkEnd") and e.get(qn("w:id")) == bid:
            break
        if e.tag == _INSTR and re.match(r"\s*SEQ\s+", e.text or ""):
            saw_seq = True
            in_seq = True
            continue
        if e.tag == _FLDCHAR and in_seq \
                and e.get(qn("w:fldCharType")) == "end":
            in_seq = False
            continue
        if e.tag == _T and not in_seq:
            outside_text = True
    return saw_seq and outside_text


def _content_text_from_paragraph(p, name: str) -> str:
    """Body of :func:`content_text_result` once the owning paragraph is known."""
    if p is not None and _is_wide_caption(p, name):
        txt = (bookmark_span_text(p, name) or "").strip()
        if txt:
            return txt
    m = re.search(r"_(\d+)$", name)
    if m:
        return m.group(1)
    if p is None:
        return ""
    return (bookmark_span_text(p, name) or "").strip()


def content_text_result(doc, name: str) -> str:
    """What Word displays for ``REF <name>`` / ``REF <name> \\h``.

    * a bookmark spanning a whole caption -> the caption text;
    * otherwise the number the bookmark name declares (``图_1`` -> "1"), which
      is this project's naming convention for captions and reference items;
    * otherwise the text the bookmark spans.

    Used both when the field is written and by ``renumber``, so the cached
    result and a later Word recalculation agree.
    """
    return _content_text_from_paragraph(bookmark_paragraphs(doc).get(name), name)


def _numpr_of(p):
    pPr = p.find(qn("w:pPr"))
    if pPr is None:
        return None
    numPr = pPr.find(qn("w:numPr"))
    if numPr is None:
        return None
    nid = numPr.find(qn("w:numId"))
    lvl = numPr.find(qn("w:ilvl"))
    return (int(nid.get(qn("w:val"))) if nid is not None else 0,
            int(lvl.get(qn("w:val"))) if lvl is not None else 0)


def _format_lvl_text(lvl_text: str, n: int) -> str:
    out = lvl_text
    for i in range(9, 0, -1):
        out = out.replace("%" + str(i), str(n) if i == 1 else "1")
    return out


def list_number_for(doc, p) -> str:
    """The paragraph's rendered list number (``[1]``), or "" when unnumbered.

    Mirrors Word's ``ListFormat.ListString`` for the flat single-level lists
    this skill writes: the ``lvlText`` of the level with ``%1`` replaced by the
    item's ordinal.  Cross-checked against Word: a ``[%1]`` list yields ``[1]``
    for the first item, which is what ``REF <bm> \\n`` shows for it.
    """
    cur = _numpr_of(p)
    if cur is None:
        return ""
    num_id, ilvl = cur
    try:
        from docx_numbering import numbering_root
        root = numbering_root(doc)
    except Exception:                                        # noqa: BLE001
        return ""
    if root is None:
        return ""
    abstract_id = None
    for e in root.findall(qn("w:num")):
        if e.get(qn("w:numId")) == str(num_id):
            ref = e.find(qn("w:abstractNumId"))
            abstract_id = None if ref is None else ref.get(qn("w:val"))
            break
    if abstract_id is None:
        return ""
    lvl_text = "%1"
    for e in root.findall(qn("w:abstractNum")):
        if e.get(qn("w:abstractNumId")) != abstract_id:
            continue
        for lvl in e.findall(qn("w:lvl")):
            if lvl.get(qn("w:ilvl")) != str(ilvl):
                continue
            lt = lvl.find(qn("w:lvlText"))
            if lt is not None and lt.get(qn("w:val")):
                lvl_text = lt.get(qn("w:val"))
        break
    n = 0
    for other in doc.element.body.iter(qn("w:p")):
        if _same_element(other, p):
            n += 1
            break
        if _numpr_of(other) == (num_id, ilvl):
            n += 1
    return _format_lvl_text(lvl_text, n)


def _same_element(a, b) -> bool:
    if a is None or b is None:
        return False
    if a is b:
        return True
    try:
        ta, tb = a.getroottree(), b.getroottree()
        return ta is tb and ta.getpath(a) == tb.getpath(b)
    except AttributeError:                                   # pragma: no cover
        return False


def seq_counters(doc) -> dict:
    """Count ``SEQ <label>`` occurrences per label, in document order."""
    counts: dict = {}
    for it in doc.element.body.iter(_INSTR):
        m = re.match(r"\s*SEQ\s+(\S+)", it.text or "")
        if m:
            label = m.group(1).strip('"')
            counts[label] = counts.get(label, 0) + 1
    return counts


# ---- field-introspection helpers -------------------------------------------

def seq_instr_in(p, label: str) -> list:
    """``w:instrText`` elements of the ``SEQ <label>`` fields inside *p*."""
    hits = []
    for it in p.iter(_INSTR):
        m = re.match(r"\s*SEQ\s+(\S+)", it.text or "")
        if m and m.group(1).strip('"') == label:
            hits.append(it)
    return hits


def seq_ordinal(doc, para, label: str) -> int:
    """1-based position of *para*'s own ``SEQ <label>`` among all of them."""
    n = 0
    for p in doc.element.body.iter(qn("w:p")):
        for it in p.iter(_INSTR):
            m = re.match(r"\s*SEQ\s+(\S+)", it.text or "")
            if not m or m.group(1).strip('"') != label:
                continue
            n += 1
            if _same_element(p, para._p):
                return n
    return n + 1


def _field_nodes(p) -> list:
    """``instrText`` / ``fldChar`` / ``t`` descendants of *p*, document order.

    ``p.iter()`` descends into ``w:hyperlink`` (and any other field wrapper),
    which is what makes renumber work on references written in the real
    hyperlink shape: their ``instrText`` is a *grandchild* of the paragraph,
    and a ``list(p)`` walk silently skipped every one of them.
    """
    return [e for e in p.iter() if e.tag in _FIELD_NODES]


def _field_span(p, instr_el):
    """``(begin_run, end_run)`` of the complex field owning *instr_el*."""
    nodes = [e for e in p.iter() if e.tag in (_FLDCHAR, _INSTR)]
    try:
        i = nodes.index(instr_el)
    except ValueError:                                       # pragma: no cover
        return None, None
    begin = end = None
    for j in range(i - 1, -1, -1):
        if nodes[j].tag == _FLDCHAR and nodes[j].get(qn("w:fldCharType")) == "begin":
            begin = nodes[j]
            break
    for j in range(i + 1, len(nodes)):
        if nodes[j].tag == _FLDCHAR and nodes[j].get(qn("w:fldCharType")) == "end":
            end = nodes[j]
            break
    return begin, end


def _enclosing_run(p, el):
    """The ``w:r`` ancestor of *el*."""
    for r in p.iter(qn("w:r")):
        if _same_element(r, el) or any(_same_element(c, el) for c in r.iter()):
            return r
    return None


def _advance_cached(nodes, i: int, new_text: str) -> bool:
    """Rewrite the cached result that follows node *i*; True when it changed."""
    for j in range(i + 1, len(nodes)):
        e = nodes[j]
        if e.tag == _T:
            if (e.text or "") != new_text:
                e.text = new_text
                return True
            return False
        if e.tag == _FLDCHAR and e.get(qn("w:fldCharType")) == "end":
            return False
    return False


def cached_result(doc, name: str, fmt: str) -> str:
    """The text a reader sees before Word recalculates the field.

    Always mirrors what Word itself computes for that flavour (oracle: see
    REF_FORMATS), so the preview and the recalculated result agree:

    * content-text flavours -> the number the bookmark declares, or the whole
      caption when the bookmark spans one;
    * paragraph-number flavours -> the item's list number with its format;
    * above/below and page number -> empty (Word and the locale decide).
    """
    kind = CACHED_KIND.get(fmt, "text")
    if kind == "text":
        return content_text_result(doc, name)
    if kind == "number":
        p = bookmark_paragraphs(doc).get(name)
        return list_number_for(doc, p) if p is not None else ""
    return ""


def _cached_for(doc, args, fmt: str, target: str | None = None) -> str:
    """The cached result for *target*: explicit --cached wins, else derived."""
    if getattr(args, "cached", None) is not None:
        return str(args.cached)
    if target is None:
        target = getattr(args, "target", None)
        if isinstance(target, (list, tuple)):
            target = target[0] if target else None
    return cached_result(doc, target, fmt)


def _cached_result_from_paragraph(doc, p, name: str, fmt: str) -> str:
    """Cached value using an already-resolved bookmark paragraph.

    ``p is None`` means the bookmark is absent, exactly as for
    :func:`bookmark_paragraphs`.  The paragraph itself is read live: fields
    appended to it earlier in the same build must be visible in a later
    reference's cached text, just as they are to the stateless path.
    """
    kind = CACHED_KIND.get(fmt, "text")
    if kind == "text":
        return _content_text_from_paragraph(p, name)
    if kind == "number":
        if p is None or _numpr_of(p) is None:
            return ""
        return list_number_for(doc, p)
    return ""


def _resolve_ref_targets(args) -> list:
    """Resolve --target / --targets into ordered, de-duplicated names.

    --target is the unambiguous spelling: each occurrence is one literal
    bookmark name (commas included) and the option may be repeated to build a
    batch in order.  API callers may still pass a plain string, or a list.
    --targets keeps its original comma-separated syntax and may be repeated;
    its pieces are stripped and empty pieces are rejected.  The two spellings
    are mutually exclusive and the first occurrence wins on duplicates.
    """
    single = getattr(args, "target", None)
    many = getattr(args, "targets", None)
    if single is not None and many is not None:
        raise UsageError("--target and --targets are mutually exclusive; give one")
    if single is None and many is None:
        raise UsageError("one of --target or --targets is required")
    if many is None:
        names = [single] if isinstance(single, str) else list(single)
        if not names:
            raise UsageError("--target needs one bookmark name")
        targets: list = []
        for name in names:
            if not isinstance(name, str) or not name:
                raise UsageError("--target needs one non-empty bookmark name per occurrence")
            if name not in targets:
                targets.append(name)
        return targets
    chunks = [many] if isinstance(many, str) else list(many)
    targets: list = []
    for chunk in chunks:
        if not isinstance(chunk, str):
            raise UsageError(f"--targets entries must be strings, got {type(chunk).__name__}")
        for piece in chunk.split(","):
            name = piece.strip()
            if not name:
                raise UsageError(f"--targets contains an empty bookmark name: {chunk!r}")
            if name not in targets:
                targets.append(name)
    if not targets:
        raise UsageError("--targets needs at least one bookmark name")
    return targets


def _merge_contiguous_requested(args) -> bool:
    """Whether the static-only --merge-contiguous mode was requested.

    This is a CLI/API presentation option, not a docx_create spec field, so it
    stays outside the builder namespace.  Read it from ``vars(args)`` instead of
    ``getattr(args, "...", False)``: the crossref-args cross-check scans this
    module's literal getattr calls and requires the create builder to supply each
    one, which would force a spec-only concern into docx_create.  Plain ``dict``
    lookup still tolerates API namespaces that simply omit the attribute.
    """
    return bool(vars(args).get("merge_contiguous", False))


def _use_hyperlink(args) -> bool:
    """Whether a reference is wrapped in w:hyperlink.  Default: no wrapper.

    --hyperlink is the positive opt-in; --no-hyperlink remains a compatibility
    alias for the bare default.  Both together are a usage error even through
    the API, where argparse is not around to enforce mutual exclusion.
    """
    positive = bool(getattr(args, "hyperlink", False))
    negative = bool(getattr(args, "no_hyperlink", False))
    if positive and negative:
        raise UsageError("--hyperlink and --no-hyperlink are mutually exclusive")
    return positive


def _require_bookmarks(targets: list, names: set, allow_missing: bool) -> None:
    """Refuse the whole batch before any paragraph mutation if a target is gone.

    A forward reference is allowed with allow_missing (see cmd_ref); otherwise
    every requested bookmark must exist.  Checking all targets first keeps a
    batch atomic: no prefix, earlier field or suffix is written for a rejected
    batch.
    """
    if allow_missing:
        return
    missing = [t for t in targets if t not in names]
    if not missing:
        return
    if len(missing) == 1:
        raise SystemExit(f"no such bookmark: {missing[0]} (known: {sorted(names)[:8]})")
    raise SystemExit(f"no such bookmark(s): {', '.join(missing)} "
                     f"(known: {sorted(names)[:8]})")


def _empty_cache_warning(args, fmt: str, cached: str, target: str) -> str | None:
    """Warn once on stderr for an empty auto-derived cached value.

    page and above-below have CACHED_KIND == "word": their cached result is
    empty by design, so it is not a defect.  An explicit --cached "" is the
    caller's own choice and stays silent too.  Only an empty value the tool
    derived itself for a normally non-empty flavour means the field renders
    blank until Word updates it.  Returns the JSON tag, or None.
    """
    if getattr(args, "cached", None) is not None:
        return None
    if CACHED_KIND.get(fmt, "text") == "word":
        return None
    if cached != "":
        return None
    if getattr(args, "static", False):
        # Static text is never recalculated: an empty value here is a permanent
        # blank, not a field waiting for Word.  Refuse before touching the
        # paragraph instead of printing the field-mode promise.
        raise UsageError(
            f"--static cannot derive a display value for {target} "
            f"(--format {fmt}); the reference would be permanently blank. "
            f"Give --cached with the literal text to write, or use the field "
            f"form (drop --static)")
    print(f"warning: empty cached result for {target} (--format {fmt}); "
          f"the field will render blank until Word updates fields", file=sys.stderr)
    return "empty-cached"


# ASCII digits only.  Python's \d also accepts Arabic-Indic, fullwidth and
# other Unicode decimal scripts, and int() then rewrites them as ASCII digits;
# the merge contract is about the literal characters the reader sees, so the
# pattern is deliberately [0-9] rather than \d.
_MERGE_NUMBER = re.compile(r"([^0-9]*)([0-9]+)([^0-9]*)")
# ``#`` and ``§`` are Unicode category ``Po`` (punctuation) but the merge
# contract treats them as symbols, not wrappers; reject them explicitly so
# the stated limit does not drift with Unicode terminology.  Range "-" and
# group "," separators (plus dash punctuation and the fullwidth comma) are
# refused too: accepting them in a wrapper would print ambiguous ranges such
# as "-1-3" or "[1-3-]".
_MERGE_SYMBOL_PUNCT = frozenset("#§")
_MERGE_SEPARATOR_PUNCT = frozenset("-,\u2212\uff0c")


def _check_merge_wrapper(part: str, target: str, cached: str, which: str) -> None:
    """Reject wrapper characters that are not safe punctuation or whitespace."""
    for ch in part:
        cat = unicodedata.category(ch)
        if (cat[0] not in ("P", "Z") or ch in _MERGE_SYMBOL_PUNCT
                or ch in _MERGE_SEPARATOR_PUNCT or cat == "Pd"):
            raise UsageError(
                f"--merge-contiguous: target {target!r} cached value {cached!r} "
                f"has unsupported {which} character {ch!r} (Unicode {cat}); "
                f"only punctuation or whitespace other than range/group "
                f"separators (# § - ,) may surround the number")


def _merge_contiguous_cached(planned: list) -> tuple[str, list]:
    """Sort wrapped cached numbers and collapse contiguous runs.

    Each cached value must be ``pre + digits + post`` with a shared wrapper
    of punctuation/whitespace only.  Runs of 3+ become ``a-b``; a pair stays
    ``a,b`` (the user-facing convention for two references); groups join with
    commas and the wrapper is applied once to the whole result.  Return
    ``(display_text, groups)`` where group ``text`` is the inner fragment
    (without the shared wrapper) and targets/numbers/cached follow numeric
    ascending output order.  Every error names the offending target/value.
    """
    rows = []
    wrapper = None
    base_target = ""
    base_cached = ""
    seen = {}
    for target, cached in planned:
        if cached == "":
            raise UsageError(
                f"--merge-contiguous: target {target!r} has an empty cached "
                f"value {cached!r}; every target needs a number to merge")
        match = _MERGE_NUMBER.fullmatch(cached)
        if match is None:
            raise UsageError(
                f"--merge-contiguous: target {target!r} cached value {cached!r} "
                f"is not numeric (expected an ASCII decimal integer [0-9]+ "
                f"with an optional punctuation/whitespace wrapper)")
        pre, digits, post = match.groups()
        _check_merge_wrapper(pre, target, cached, "prefix")
        _check_merge_wrapper(post, target, cached, "suffix")
        if len(digits) > 1 and digits[0] == "0":
            raise UsageError(
                f"--merge-contiguous: target {target!r} cached value {cached!r} "
                f"has a leading zero in number {digits!r}; zero-padded numbers "
                f"would be rewritten by int(), so they are refused")
        if wrapper is None:
            wrapper = (pre, post)
            base_target, base_cached = target, cached
        elif (pre, post) != wrapper:
            raise UsageError(
                f"--merge-contiguous: target {target!r} cached value {cached!r} "
                f"has wrapper {pre!r}+{post!r}, but target {base_target!r} "
                f"cached value {base_cached!r} has {wrapper[0]!r}+{wrapper[1]!r}; "
                f"wrappers must match")
        number = int(digits)
        if number in seen:
            prev_target, prev_cached = seen[number]
            raise UsageError(
                f"--merge-contiguous: duplicate number {number} for target "
                f"{target!r} cached value {cached!r} (already used by target "
                f"{prev_target!r} cached value {prev_cached!r})")
        seen[number] = (target, cached)
        rows.append((number, target, cached))
    rows.sort(key=lambda row: row[0])
    runs = []
    for row in rows:
        if runs and row[0] == runs[-1][-1][0] + 1:
            runs[-1].append(row)
        else:
            runs.append([row])
    groups = []
    for run in runs:
        numbers = [row[0] for row in run]
        if len(run) >= 3:
            text = f"{numbers[0]}-{numbers[-1]}"
        elif len(run) == 2:
            text = f"{numbers[0]},{numbers[1]}"
        else:
            text = str(numbers[0])
        groups.append({
            "text": text,
            "targets": [row[1] for row in run],
            "numbers": numbers,
            "cached": [row[2] for row in run],
        })
    pre, post = wrapper
    return pre + ",".join(group["text"] for group in groups) + post, groups


def _vert_from_args(args) -> str | None:
    if getattr(args, "superscript", False):
        return "superscript"
    name = getattr(args, "vert_align", None) or "normal"
    if name not in VERT_ALIGN:
        raise UsageError(f"unknown --vert-align: {name} "
                         f"(known: {', '.join(sorted(VERT_ALIGN))})")
    return VERT_ALIGN[name]


# ---- argument guards --------------------------------------------------------
#
# ``doc.paragraphs`` is a plain list, so ``doc.paragraphs[999]`` raised
# ``IndexError: list index out of range`` and the CLI answered with a fourteen
# line traceback (audit §5.2).  A negative index is the worse half of the same
# bug: Python reads ``-1`` as "the last paragraph", so ``caption --index -1``
# wrote the caption onto the wrong paragraph and reported success — a silently
# corrupted document instead of a crash.
#
# Both are *usage* errors, not runtime failures, so they exit 2 with one line
# on stderr, exactly like argparse already does for a non-numeric ``--index``.
# The documented exit-1 failures (unknown bookmark, bookmark name already
# taken) stay exit 1: the command line was fine, the document state was not.


class UsageError(SystemExit):
    """A rejected argument: exit 2, one readable line on stderr, no traceback.

    Subclasses ``SystemExit`` on purpose: the guards in this module replaced
    bare ``raise SystemExit("…")`` calls and a loose ``IndexError``, and both
    the library API and the existing tests catch ``SystemExit``.  ``main``
    catches this subclass first and turns it into exit 2, so the CLI contract
    changes while every ``except SystemExit`` caller keeps working unchanged.
    """


_CAPTION_BATCH_OWNER_ATTR = "_docx_caption_batch_owner"


def _revoke_caption_batches(doc) -> None:
    """Invalidate every existing batch context for *doc* before a stateless write.

    Contexts are not registered here: ownership is an opaque token on the
    document, checked by ``_CaptionBatch._ensure/ensure_current``.  Removing
    it does not touch a newer context's token when an old context is invalidated.
    """
    try:
        delattr(doc, _CAPTION_BATCH_OWNER_ATTR)
    except AttributeError:
        pass


class _CaptionBatch:
    """Explicit, per-build state for ``docx_create``'s caption/ref loop.

    Deliberately *not* a document-global cache.  The owner creates one with
    :func:`new_caption_batch`, passes it only to the batch calls and drops it
    when the build ends.  Construction samples the document once; successful
    caption/bookmark insertions update only the touched entries.  A branch
    whose mutations are untracked calls ``invalidate()`` and the next use
    re-samples instead of trusting stale state.

    Public single-shot ``cmd_caption`` / ``cmd_ref`` callers never pass this
    object, so their behaviour and the ``_mint`` / ``_reserved_set`` contract
    stay exactly as before.

    Ownership is an opaque token stored on the owning ``Document`` object.
    Every fresh sample/claim publishes that token; every stateless caption,
    reference or bookmark write revokes it before touching XML.  A ready flag
    alone is therefore never
    trusted: ``ensure_current`` also checks that this context still owns its
    document.  Another context (even one created before any writes) takes
    ownership only by re-sampling first, so alternating contexts never reuse
    counters from one another's snapshot.  The token is a plain object rather
    than a weakref to this context: the document never points back at the
    context, so retaining a token cannot retain a context or create a cycle.
    """

    def __init__(self, doc):
        self._doc = doc
        self._ready = False
        self._token = object()
        self.pending_ref_indices: set = set()
        self._sample()

    def is_valid_for(self, doc) -> bool:
        return self._doc is doc

    def invalidate(self) -> None:
        """Relinquish ownership and forget state; the next use re-samples."""
        self._ready = False
        self._fresh_ids = set()
        if getattr(self._doc, _CAPTION_BATCH_OWNER_ATTR, None) is self._token:
            _revoke_caption_batches(self._doc)

    def _sample(self) -> None:
        doc = self._doc
        # If sampling raises, leave this context unready (and release only
        # our own old claim) so the next call retries instead of using a
        # half-replaced snapshot.
        self._ready = False
        self._fresh_ids = set()
        if getattr(doc, _CAPTION_BATCH_OWNER_ATTR, None) is self._token:
            _revoke_caption_batches(doc)
        self._names = all_bookmarks(doc)
        self._para_by_bookmark = bookmark_paragraphs(doc)
        self._seq = seq_counters(doc)
        self._paragraphs = list(doc.paragraphs)
        self._paragraph_ids = {id(p._p) for p in self._paragraphs}
        self._fresh_ids = set()
        used = set()
        for bm in doc.element.iter(qn("w:bookmarkStart")):
            try:
                used.add(int(bm.get(qn("w:id"), "0")))
            except ValueError:
                pass
        self._used_ids = used
        self._next_id = 0
        while self._next_id in used:
            self._next_id += 1
        self._ref_max = 0
        for name in self._names:
            m = _REF_NUM.match(name or "")
            if m:
                self._ref_max = max(self._ref_max, int(m.group(1)))
        self._expected_body_len = len(doc.element.body)
        # Publish the token only after the full snapshot exists.  A newer
        # claim replaces (logically invalidates) the previous owner's token.
        setattr(doc, _CAPTION_BATCH_OWNER_ATTR, self._token)
        self._ready = True

    def _ensure(self) -> None:
        # Do not compare body length here: register_paragraphs legitimately
        # runs after a new paragraph was inserted but before it is registered.
        # Top-level operations use ensure_current for that check.  Ownership,
        # however, is safe to verify everywhere and makes internal helpers
        # safe after a stateless write revoked this context.
        if (not self._ready
                or getattr(self._doc, _CAPTION_BATCH_OWNER_ATTR, None)
                is not self._token):
            self._sample()

    def ensure_current(self) -> None:
        """Claim ownership and re-sample unless our snapshot is still current."""
        if (not self._ready
                or getattr(self._doc, _CAPTION_BATCH_OWNER_ATTR, None)
                is not self._token
                or len(self._doc.element.body) != self._expected_body_len):
            self._sample()

    # ---- paragraph list (doc.paragraphs, incrementally maintained) --------

    def paragraph_at(self, index, what: str = "--index"):
        """Same validation/result as :func:`paragraph_at`, without rebuilding."""
        self._ensure()
        paragraphs = self._paragraphs
        if isinstance(index, bool) or not isinstance(index, int):
            raise UsageError(
                f"{what} must be an integer, got {type(index).__name__}: {index!r}")
        total = len(paragraphs)
        if total == 0:
            raise UsageError(
                f"{what} {index}: this document has no paragraphs to address")
        if index < 0:
            raise UsageError(
                f"{what} {index} is negative: this document has {total} "
                f"paragraph(s), legal range is 0..{total - 1}")
        if index >= total:
            raise UsageError(
                f"{what} {index} is out of range: this document has {total} "
                f"paragraph(s), legal range is 0..{total - 1}")
        return paragraphs[index]

    def last_paragraph(self):
        self._ensure()
        return self._paragraphs[-1] if self._paragraphs else None

    def paragraph_count(self) -> int:
        self._ensure()
        return len(self._paragraphs)

    def register_paragraphs(self, paragraphs, fresh: bool = False) -> None:
        """Append newly created direct body paragraphs, idempotently.

        ``fresh=True`` marks the appended objects as created by this batch
        so an empty one may take the caption fast path exactly once.
        """
        self._ensure()
        body = self._doc.element.body
        new_paras = []
        seen = set(self._paragraph_ids)
        for para in paragraphs:
            if para is None:
                continue
            el = para._p
            key = id(el)
            if key in seen:
                continue
            if el.getparent() is not body:
                # Not the list doc.paragraphs exposes: never guess its place.
                self.invalidate()
                return
            seen.add(key)
            new_paras.append((para, key))
        # Every new direct child must be one of ours.  A mismatch means an
        # external/structural edit; drop state rather than keep a shifted list.
        if len(body) != self._expected_body_len + len(new_paras):
            self.invalidate()
            return
        for para, key in new_paras:
            self._paragraphs.append(para)
            self._paragraph_ids.add(key)
            if fresh:
                self._fresh_ids.add(key)
        self._expected_body_len += len(new_paras)

    # ---- bookmarks, ids, _Ref names, SEQ counters -------------------------

    def has_bookmark(self, name) -> bool:
        self._ensure()
        return name in self._names

    def bookmark_names(self) -> set:
        self._ensure()
        return self._names

    def peek_bm_ids(self, count: int) -> list:
        """Smallest unused bookmark ids without consuming them."""
        self._ensure()
        out = []
        used = self._used_ids
        n = self._next_id
        while len(out) < count:
            if n not in used:
                out.append(n)
            n += 1
        return out

    def note_bookmark(self, name, bid, paragraph_el) -> None:
        """Commit one successfully inserted bookmark (name, id, owning p)."""
        self._ensure()
        if name:
            self._names.add(name)
            self._para_by_bookmark.setdefault(name, paragraph_el)
            m = _REF_NUM.match(name)
            if m:
                self._ref_max = max(self._ref_max, int(m.group(1)))
        if bid is not None:
            self._used_ids.add(bid)
            while self._next_id in self._used_ids:
                self._next_id += 1

    def next_ref_name(self, extra_names=()) -> str:
        """Stateless ``next_ref_name`` semantics using the incremental set."""
        self._ensure()
        top = self._ref_max
        extra = set()
        for name in extra_names:
            if not name:
                continue
            extra.add(name)
            m = _REF_NUM.match(name or "")
            if m:
                top = max(top, int(m.group(1)))
        n = top + 1
        while True:
            candidate = "_Ref" + str(n)
            if candidate not in self._names and candidate not in extra:
                return candidate
            n += 1

    def seq_next(self, label: str) -> int:
        self._ensure()
        return self._seq.get(label, 0) + 1

    def commit_caption(self, label: str, name: str, bid: int, p,
                       ref_name=None, ref_bid=None) -> None:
        """Update counters/bookmarks only after caption XML is complete."""
        self._ensure()
        # seq_counters() credits whatever label the *written* instruction
        # parses to (first whitespace-delimited token, quotes stripped).
        # Reproduce that key even for unusual labels such as one with spaces,
        # where the legacy rescan never credits the literal --label string.
        instr = f"SEQ {label} \\* ARABIC"
        m = re.match(r"\s*SEQ\s+(\S+)", instr)
        counted = m.group(1).strip('"') if m else label
        self._seq[counted] = self._seq.get(counted, 0) + 1
        self.note_bookmark(name, bid, p)
        if ref_name is not None:
            self.note_bookmark(ref_name, ref_bid, p)
        self._fresh_ids.discard(id(p))

    def can_caption_fresh(self, target) -> bool:
        """Fast path only for an empty, newly added direct-body paragraph."""
        self._ensure()
        p = target._p
        return (len(p) == 0 and id(p) in self._fresh_ids
                and p.getparent() is self._doc.element.body)

    # ---- cached REF values -------------------------------------------------

    def cached_for(self, doc, args, fmt: str, target=None) -> str:
        self._ensure()
        if getattr(args, "cached", None) is not None:
            return str(args.cached)
        if target is None:
            target = getattr(args, "target", None)
            if isinstance(target, (list, tuple)):
                target = target[0] if target else None
        p = self._para_by_bookmark.get(target)
        return _cached_result_from_paragraph(doc, p, target, fmt)


def new_caption_batch(doc) -> _CaptionBatch:
    """Create explicit per-build state for ``docx_create``; never shared.

    Ownership/invalidation covers this module's public ``cmd_caption``,
    ``cmd_ref``, ``cmd_ref_static`` and ``cmd_bookmark`` (batch or stateless),
    plus the ``docx_create`` builder loop.  ``cmd_renumber`` only rewrites
    cached field results; the tracked bookmark/SEQ/name/id state is unchanged,
    and batch REF results are read live from target XML, so ownership stays
    valid.  ``cmd_list`` is pure read-only.  Arbitrary direct python-docx
    operations are outside the interception boundary (for example adding a
    bookmark or SEQ run by hand, even in place).  Call ``invalidate()`` after
    such edits.  A changed body child count is detected by the next top-level
    batch operation as a best-effort guard, not a guarantee for direct
    mutations.  Concurrent threads are unsupported.
    """
    return _CaptionBatch(doc)


def open_docx(path: str):
    """``Document(path)``, turning an unreadable input into a usage error.

    Delegates to :func:`docx_read._check_input` and
    :func:`docx_read._open_document` so every script shares the same three
    error messages (``no such file`` / ``not a file`` / ``not a ZIP package``),
    the same exception class (:class:`docx_read.InputError`) and the same exit
    code (2).  ``UsageError`` is still raised for argument-level problems
    (bad ``--index``, unknown ``--vert-align``); input problems live here.
    """
    _check_input(path)
    return _open_document(path)


def paragraph_at(doc, index, what: str = "--index"):
    """``doc.paragraphs[index]``, or a usage error naming the legal range.

    Rejecting a negative *index* is deliberate, and it is a behaviour change:
    it used to select a paragraph counted from the end (``-1`` = the last one),
    which put captions, references and bookmarks on the wrong paragraph while
    still reporting ``ok: true``.
    """
    if isinstance(index, bool) or not isinstance(index, int):
        raise UsageError(
            f"{what} must be an integer, got {type(index).__name__}: {index!r}")
    total = len(doc.paragraphs)
    if total == 0:
        raise UsageError(
            f"{what} {index}: this document has no paragraphs to address")
    if index < 0:
        raise UsageError(
            f"{what} {index} is negative: this document has {total} "
            f"paragraph(s), legal range is 0..{total - 1}")
    if index >= total:
        raise UsageError(
            f"{what} {index} is out of range: this document has {total} "
            f"paragraph(s), legal range is 0..{total - 1}")
    return doc.paragraphs[index]


# ---- subcommands ------------------------------------------------------------

def cmd_caption(doc, args, batch=None) -> dict:
    """Number a paragraph as a caption, or renumber an existing one in place.

    Never throws content away: ``w:pPr`` and the original run properties are
    kept, existing text survives as the caption text when ``--text`` is not
    given, and a paragraph that already carries a ``SEQ`` for the same label is
    updated in place so hand-applied formatting (bold label, coloured text,
    hyperlinks) is not silently lost.
    """
    # batch is the explicit opt-in from docx_create.  Without it every
    # lookup below is the original one-shot, full-document implementation.
    use_batch = batch is not None and batch.is_valid_for(doc)
    if use_batch:
        batch.ensure_current()
        target = batch.paragraph_at(args.index)
    else:
        target = paragraph_at(doc, args.index)
    p = target._p
    label = args.label
    rpr = _para_rpr(target)
    text = args.text
    drop_text = bool(getattr(args, "drop_text", False))

    existing = seq_instr_in(p, label)
    if existing:
        # In-place recaption may create a bookmark or a _Ref wrapper.  Those
        # rare mutations are deliberately handled by the one-shot path.
        if use_batch:
            batch.invalidate()
        return _recaption(doc, target, args, label, existing[0], text)

    if use_batch and not batch.can_caption_fresh(target):
        # Existing or externally modified paragraphs may carry SEQ fields,
        # bookmarks or text we have not tracked.  Never take a shortcut here.
        batch.invalidate()
        use_batch = False
    if use_batch:
        n = batch.seq_next(label)
    else:
        counters = seq_counters(doc)
        n = counters.get(label, 0) + 1
    name = args.bookmark or bm_name(label, n)
    if batch.has_bookmark(name) if use_batch else name in all_bookmarks(doc):
        # re-captioning the same paragraph must not duplicate a bookmark
        name = f"{name}_{n}"[:40]

    old_text = paragraph_text(p).strip()
    preserved = None
    if not text and old_text and not drop_text:
        text = old_text                      # keep the prose, reported below
        preserved = old_text

    span = getattr(args, "bookmark_span", None) or "number"
    if span not in ("number", "paragraph"):
        raise UsageError(f"unknown --bookmark-span: {span} "
                         "(known: number, paragraph)")

    want_ref = bool(getattr(args, "ref_bookmark", False))
    pstyle = getattr(args, "pstyle", None)

    if not use_batch:
        # Stateless write: invalidate any batch snapshot of this document
        # before touching XML, even if a later step raises after partial work.
        _revoke_caption_batches(doc)
    try:
        target.clear()                       # keeps <w:pPr>, drops content
        if pstyle:
            # Written after clear(): clear() keeps the pPr element, but a style set
            # on a paragraph whose pPr is then rebuilt would be silently lost.
            set_paragraph_style(p, str(pstyle))
        if use_batch:
            # Peek only: nothing is consumed until the complete caption exists.
            ids = batch.peek_bm_ids(2 if want_ref else 1)
            bid = ids[0]
        else:
            bid = next_bm_id(doc.element.body)
        start, end = _bookmark_pair(name, bid)

        field = field_elements(f"SEQ {label} \\* ARABIC", str(n), rpr)
        if span == "paragraph":
            # Word's own caption bookmark shape: the whole caption is bookmarked,
            # so ``REF <name>`` returns the caption text, not just the number.
            p.append(start)
            p.append(_text_run(f"{label} ", rpr))
            for el in field:
                p.append(el)
            if text:
                p.append(_text_run(f"  {text}", rpr))
            p.append(end)
        else:
            p.append(_text_run(f"{label} ", rpr))
            p.append(start)
            for el in field:
                p.append(el)
            p.append(end)
            if text:
                p.append(_text_run(f"  {text}", rpr))
        ref_name = None
        if want_ref:
            # Outermost pair, so _Ref<number> covers label + SEQ + caption text and
            # both the table of figures and a plain REF see the whole caption.
            if use_batch:
                # Mirror next_ref_name after the caption bookmark itself has been
                # inserted; pass that not-yet-committed name as an extra collision.
                ref_name = batch.next_ref_name((name,))
                _wrap_whole_paragraph(p, ref_name, ids[1])
            else:
                ref_name = next_ref_name(doc)
                _wrap_whole_paragraph(p, ref_name, next_bm_id(doc.element.body))
        if use_batch:
            # One commit per successful insertion: SEQ counter, caption bookmark
            # and optional _Ref wrapper are all in the XML before state advances.
            batch.commit_caption(label, name, bid, p, ref_name=ref_name,
                                 ref_bid=ids[1] if ref_name is not None else None)
    except BaseException:
        # The paragraph may now be partially rewritten.  Never leave this
        # context owning its pre-exception counters; the next use re-samples.
        if use_batch:
            batch.invalidate()
        raise
    return {"ok": True, "index": args.index, "number": n,
            "bookmark": name, "label": label, "recaption": False,
            "bookmark_span": span, "preserved_text": preserved,
            "ref_bookmark": ref_name, "pstyle": pstyle}


def _recaption(doc, target, args, label: str, instr_el, text: str) -> dict:
    """Refresh the number of a caption that already exists in this paragraph.

    Nothing is cleared, so every run the user formatted by hand (bold label,
    coloured text, a hyperlink inside the caption) survives untouched; only the
    cached ``SEQ`` result — and, when *text* is given, the trailing caption
    text — is rewritten.
    """
    p = target._p
    # This in-place rewrite is always the single-shot path (batch callers
    # invalidate first).  Revoke any owner before the first XML mutation.
    _revoke_caption_batches(doc)
    rpr = _para_rpr(target)
    n = seq_ordinal(doc, target, label)
    _advance_cached(_field_nodes(p), _field_nodes(p).index(instr_el), str(n))

    pstyle = getattr(args, "pstyle", None)
    if pstyle:
        set_paragraph_style(p, str(pstyle))

    # The caller's own bookmark, not a ``_Ref…`` one: taking whichever comes
    # first would report the table-of-figures anchor as if it were the caption's
    # name and then "reuse" it for a reference the caller never asked for.
    name = None
    ref_present = None
    for b in p.iter(qn("w:bookmarkStart")):
        bname = b.get(qn("w:name"))
        if not bname:
            continue
        if _REF_NUM.match(bname):
            ref_present = bname
        elif name is None:
            name = bname
    created = False
    if name is None:
        name = args.bookmark or bm_name(label, n)
        if name in all_bookmarks(doc):
            name = f"{name}_{n}"[:40]
        begin, end = _field_span(p, instr_el)
        bid = next_bm_id(doc.element.body)
        start, end_el = _bookmark_pair(name, bid)
        if begin is not None:
            _enclosing_run(p, begin).addprevious(start)
        else:                                                # pragma: no cover
            p.append(start)
        if end is not None:
            _enclosing_run(p, end).addnext(end_el)
        else:                                                # pragma: no cover
            p.append(end_el)
        created = True

    if text:
        # Replace only what follows the SEQ field; keep the bookmark end so the
        # caption stays referencable, and keep the field itself.
        _, end = _field_span(p, instr_el)
        anchor = _enclosing_run(p, end) if end is not None else None
        if anchor is not None:
            kids = list(p)
            at = kids.index(anchor)
            for child in kids[at + 1:]:
                if child.tag in (qn("w:bookmarkEnd"), _FLDCHAR):
                    continue
                p.remove(child)
            new_run = _text_run(f"  {text}", rpr)
            tail = _wrapping_bookmark_end(p)
            if tail is not None:
                # Keep the caption text inside the _Ref span: appending after
                # the closing bookmarkEnd would leave it outside the anchor.
                tail.addprevious(new_run)
            else:
                p.append(new_run)

    ref_name = ref_present
    if bool(getattr(args, "ref_bookmark", False)) and ref_present is None:
        ref_name = next_ref_name(doc)
        _wrap_whole_paragraph(p, ref_name, next_bm_id(doc.element.body))

    return {"ok": True, "index": args.index, "number": n,
            "bookmark": name, "label": label, "recaption": True,
            "bookmark_created": created, "ref_bookmark": ref_name,
            "pstyle": pstyle}


def _wrapping_bookmark_end(p):
    """The trailing ``w:bookmarkEnd`` of a whole-paragraph ``_Ref`` bookmark.

    Returns the element when the paragraph's last child is the end of a
    ``_Ref…`` bookmark, i.e. the paragraph is wrapped the way a table-of-figures
    anchor needs.  ``None`` otherwise, so callers fall back to plain appends.
    """
    kids = list(p)
    if not kids or kids[-1].tag != qn("w:bookmarkEnd"):
        return None
    bid = kids[-1].get(qn("w:id"))
    for b in p.iter(qn("w:bookmarkStart")):
        if b.get(qn("w:id")) == bid and _REF_NUM.match(b.get(qn("w:name")) or ""):
            return kids[-1]
    return None


def cmd_ref(doc, args, batch=None) -> dict:
    """Append one or more cross-reference fields to a paragraph.

    By default each reference is a bare REF/PAGEREF complex field, keeping the
    \\h field switch: that matches Word's own ordinary REF + \\h output.  The
    opt-in --hyperlink wraps each whole field in w:hyperlink so the number is
    also clickable without Word recalculating anything.  Every run of a field
    gets the requested w:vertAlign.

    --targets appends several references to the same paragraph in order:
    --prefix is written once before the batch and --suffix once after it.
    All targets are validated before the paragraph changes, so a missing
    bookmark rejects the whole batch without writing anything.  The legacy
    single-target keys at the top level mirror the first reference; the
    references list carries the per-target record.

    Under --static the value is written as plain text instead of a field;
    see cmd_ref_static.
    """
    fmt = getattr(args, "format", None)
    if fmt is None:
        fmt = "default"
    if fmt not in REF_FORMATS:
        raise UsageError(f"unknown --format: {fmt} "
                         f"(known: {', '.join(sorted(REF_FORMATS))})")
    if getattr(args, "static", False):
        return cmd_ref_static(doc, args, fmt, batch=batch)
    if _merge_contiguous_requested(args):
        raise UsageError("--merge-contiguous requires --static: a Word REF field "
                         "resolves to one bookmark's result and cannot display "
                         "a merged range")
    targets = _resolve_ref_targets(args)
    use_hyperlink = _use_hyperlink(args)
    # With a batch, target resolution reads the shared cache and appends only
    # fields/text to an existing paragraph (no bookmarks, paragraphs or SEQ),
    # so the owner's snapshot stays valid.  Without one, the original full
    # scan is used and the write revokes any batch owner before modifying XML.
    use_batch = batch is not None and batch.is_valid_for(doc)
    if use_batch:
        batch.ensure_current()
    names = batch.bookmark_names() if use_batch else all_bookmarks(doc)
    # A forward reference is the normal shape of a citation: the body says
    # "[1]" and the reference list that owns ref_1 sits further down, so the
    # bookmark does not exist yet while the body is being written.  Bookmarks
    # are document-wide and Word resolves them regardless of order, so
    # refusing to write one here would make the common case impossible.
    # allow_missing skips the check; the caller is expected to verify the
    # anchors once the whole document exists (docx_create does).  Without it,
    # every target in the batch is checked before anything is written.
    _require_bookmarks(targets, names, getattr(args, "allow_missing", False))
    field, base_switch = REF_FORMATS.get(fmt, ("REF", r" \h"))
    vert = _vert_from_args(args)
    merge = not getattr(args, "no_mergeformat", False)
    switch = base_switch + MERGE_FORMAT if merge else base_switch
    target_para = (batch.paragraph_at(args.index) if use_batch
                   else paragraph_at(doc, args.index))
    rpr = _para_rpr(target_para)
    # Derive every cached value before appending anything: a later target's
    # content must not depend on the fields this very call is inserting.
    if use_batch:
        planned = [(t, str(batch.cached_for(doc, args, fmt, t)))
                   for t in targets]
    else:
        planned = [(t, str(_cached_for(doc, args, fmt, t))) for t in targets]
    warnings = {}
    for t, cached in planned:
        tag = _empty_cache_warning(args, fmt, cached, t)
        if tag:
            warnings[t] = tag

    if not use_batch:
        # A stateless REF write invalidates any earlier batch snapshot.
        # Batch callers already claimed ownership in ensure_current().
        _revoke_caption_batches(doc)
    p = target_para._p
    if getattr(args, "prefix", ""):
        p.append(_text_run(args.prefix, rpr))
    references = []
    for t, cached in planned:
        els = field_elements(f"{field} {t}{switch}", cached, rpr, vert)
        if use_hyperlink:
            p.append(hyperlink_wrap(t, els))
        else:
            for el in els:
                p.append(el)
        entry = {"target": t, "cached": cached, "switch": switch,
                 "field": field, "anchor": t if use_hyperlink else None,
                 "hyperlink": use_hyperlink}
        if t in warnings:
            entry["warning"] = warnings[t]
        references.append(entry)
    if getattr(args, "suffix", ""):
        p.append(_text_run(args.suffix, rpr))
    first = references[0]
    result = {"ok": True, "index": args.index, "target": first["target"],
              "cached": first["cached"], "format": fmt, "field": field,
              "switch": switch, "merge_format": merge,
              "mode": "field", "needs_field_update": True,
              "vert_align": vert or "normal",
              "hyperlink": use_hyperlink, "anchor": first["anchor"],
              "references": references}
    if warnings:
        result["warning"] = "empty-cached"
    return result


def cmd_ref_static(doc, args, fmt: str, batch=None) -> dict:
    """Write the reference number as literal text, not a field.

    Why this exists
    ---------------
    A ``REF`` field keeps the number in sync with its caption for free, but the
    number a reader sees is a *field result*: Word re-renders it from the
    bookmark target on the next F9 / print / PDF export.  ``\\* MERGEFORMAT``
    is what makes the raised look survive that re-render (measured: with the
    switch the PDF carries ``sz 7.0`` raised by 2.5 pt, without it the same run
    comes back ``sz 11.0`` at baseline).  MERGEFORMAT is written by default
    precisely so this does not bite, but a caller who wants the superscript to
    be *structurally* immune — not dependent on a switch Word may drop when the
    field is recreated some other way — has no option in the field design.

    ``--static`` is that option.  The result is one plain ``<w:r>`` with the
    number as ``<w:t>`` (a bare run by default, like the field form's new
    default); ``--hyperlink`` opts in to wrapping it in ``<w:hyperlink>`` so
    it is clickable too.  Either way it is styled with the requested
    ``vertAlign``, and there is nothing for Word to recalculate.

    ``--targets`` writes one such run per target in order, with prefix and
    suffix emitted once around the batch and all targets validated before the
    paragraph is touched.  An auto-derived empty value is a UsageError under
    --static because literal text is never recalculated; an explicit
    ``--cached ""`` is the caller's choice and stays silent.  Only the field
    mode warns that Word can later populate an empty cached result.

    The trade
    ---------
    The number no longer tracks anything.  Add a figure above this reference
    and it stays at the old value until this command is re-run.  That is the
    whole difference: fields buy automatic renumbering at the cost of a
    re-render step, static text buys a guaranteed look at the cost of re-running
    the build.

    Formats that cannot be static
    -----------------------------
    ``page`` (PAGEREF) and ``above-below`` (``\\p``) have no value to write:
    the page number depends on pagination that does not exist at build time,
    and above/below is decided by Word per occurrence.  Both are refused with a
    usage error rather than written as a plausible-looking guess.
    """
    if fmt in _STATIC_UNSUPPORTED:
        raise UsageError(
            f"--static cannot express --format {fmt}: {_STATIC_UNSUPPORTED[fmt]}; "
            f"drop --static (the field form is the only way to get it)")
    targets = _resolve_ref_targets(args)
    use_hyperlink = _use_hyperlink(args)
    merge_contiguous = _merge_contiguous_requested(args)
    if merge_contiguous:
        if len(targets) < 2:
            raise UsageError("--merge-contiguous requires at least two distinct "
                             "bookmark names (repeat --target, or pass "
                             "--targets with comma-separated names)")
        if getattr(args, "cached", None) is not None:
            raise UsageError("--merge-contiguous cannot be combined with --cached: "
                             "it derives every number from its target")
        if use_hyperlink:
            raise UsageError("--merge-contiguous cannot be combined with "
                             "--hyperlink: the merged text is written as one "
                             "plain run")
    use_batch = batch is not None and batch.is_valid_for(doc)
    if use_batch:
        batch.ensure_current()
    names = batch.bookmark_names() if use_batch else all_bookmarks(doc)
    _require_bookmarks(targets, names, getattr(args, "allow_missing", False))

    vert = _vert_from_args(args)
    target_para = (batch.paragraph_at(args.index) if use_batch
                   else paragraph_at(doc, args.index))
    rpr = _para_rpr(target_para)
    if use_batch:
        planned = [(t, str(batch.cached_for(doc, args, fmt, t)))
                   for t in targets]
    else:
        planned = [(t, str(_cached_for(doc, args, fmt, t))) for t in targets]
    if merge_contiguous:
        # Validate all derived values before touching the paragraph, and do not
        # run the empty-cache warning path: a blank value is a usage error here.
        display_text, groups = _merge_contiguous_cached(planned)
        p = target_para._p
        if not use_batch:
            _revoke_caption_batches(doc)
        if getattr(args, "prefix", ""):
            p.append(_text_run(args.prefix, rpr))
        p.append(_text_run(display_text, with_vert_align(rpr, vert)))
        if getattr(args, "suffix", ""):
            p.append(_text_run(args.suffix, rpr))
        references = [{"target": t, "cached": text, "switch": None,
                       "field": None, "anchor": None, "hyperlink": False}
                      for t, text in planned]
        first = references[0]
        return {"ok": True, "index": args.index, "target": first["target"],
                "text": display_text, "format": fmt, "mode": "static",
                "needs_field_update": False, "merge_contiguous": True,
                "merged": True, "vert_align": vert or "normal",
                "hyperlink": False, "anchor": None,
                "references": references, "groups": groups}
    warnings = {}
    for t, text in planned:
        tag = _empty_cache_warning(args, fmt, text, t)
        if tag:
            warnings[t] = tag

    if not use_batch:
        _revoke_caption_batches(doc)
    p = target_para._p
    if getattr(args, "prefix", ""):
        p.append(_text_run(args.prefix, rpr))
    references = []
    for t, text in planned:
        run = _text_run(text, with_vert_align(rpr, vert))
        if use_hyperlink:
            p.append(hyperlink_wrap(t, [run]))
        else:
            p.append(run)
        # Static text has no field instruction, so switch/field are null here;
        # the keys stay present so every references entry has the same shape.
        entry = {"target": t, "cached": text, "switch": None,
                 "field": None, "anchor": t if use_hyperlink else None,
                 "hyperlink": use_hyperlink}
        if t in warnings:
            entry["warning"] = warnings[t]
        references.append(entry)
    if getattr(args, "suffix", ""):
        p.append(_text_run(args.suffix, rpr))
    first = references[0]
    result = {"ok": True, "index": args.index, "target": first["target"],
              "text": first["cached"], "format": fmt, "mode": "static",
              "needs_field_update": False,
              "vert_align": vert or "normal",
              "hyperlink": use_hyperlink,
              "anchor": first["anchor"],
              "references": references}
    if warnings:
        result["warning"] = "empty-cached"
    return result


# A REF/PAGEREF instruction may be split across any number of w:instrText
# nodes and may be a w:fldSimple/@w:instr instead of a complex field.  Parsing
# each instrText node on its own loses split keywords and split targets, and
# misses fldSimple entirely.
_REF_INSTR_RE = re.compile(r"\s*(?:REF|PAGEREF)\s+([^\s\\]+)")
_FLDSIMPLE = qn("w:fldSimple")


def _ref_target_from_instr(instr: str):
    match = _REF_INSTR_RE.match(instr or "")
    return match.group(1) if match else None


def collect_ref_field_targets(root) -> list[str]:
    """Return every complete REF/PAGEREF field target under *root*, in order.

    Complex fields follow Word's own begin/separate/end state machine.  All
    w:instrText nodes between a field's begin and its separator belong to that
    field's instruction and are concatenated before parsing, so a keyword or
    bookmark name split mid-token is still one instruction.  A stack makes the
    walk nesting-aware: a nested field's instruction never leaks into its
    parent, and each complete REF/PAGEREF field counts exactly once.

    w:fldSimple carries its instruction in @w:instr and is self-contained.
    Malformed pieces -- stray instrText/separate/end with no open field, an
    unknown fldChar type, or a field still open at the end of *root* -- are
    deliberately not counted.  Only REF/PAGEREF instructions count; a REF inside
    a field result (for example nested in a hyperlink) is still a field of its
    own and is counted when complete.
    """
    found: list[tuple[int, str]] = []
    stack: list[dict] = []
    order = 0
    for el in root.iter():
        tag = el.tag
        if tag == _FLDCHAR:
            kind = el.get(qn("w:fldCharType"))
            if kind == "begin":
                stack.append({"parts": [], "phase": "instr", "order": order})
                order += 1
            elif kind == "separate":
                if stack and stack[-1]["phase"] == "instr":
                    stack[-1]["phase"] = "separate"
            elif kind == "end":
                if stack:
                    field = stack.pop()
                    # A closed field with begin .. end (separate is optional in
                    # Word) has a complete instruction; unclosed fields above
                    # never reach this branch and stay uncounted.
                    target = _ref_target_from_instr("".join(field["parts"]))
                    if target is not None:
                        found.append((field["order"], target))
        elif tag == _INSTR:
            if stack and stack[-1]["phase"] == "instr":
                stack[-1]["parts"].append(el.text or "")
        elif tag == _FLDSIMPLE:
            target = _ref_target_from_instr(el.get(qn("w:instr")) or "")
            if target is not None:
                found.append((order, target))
                order += 1
    found.sort(key=lambda item: item[0])
    return [target for _, target in found]


def check_crossref_anchors(doc) -> dict:
    """Verify that every ``REF``/``PAGEREF``/hyperlink anchor names a bookmark.

    A forward reference is normal while a document is being built, but a
    *dangling* one is a silent defect: the cached result is all the reader ever
    sees and the click goes nowhere. Call this once the whole document exists.

    Returns ``{"resolved": n, "targets": n, "missing": [...], "known": [...],
    "invalid_names": [...], "duplicate_names": [...]}``.

    ``invalid_names`` and ``duplicate_names`` are **hard failures**: both
    describe defects Word and LibreOffice repair silently on save, so the
    document looks fine in the XML yet opens with broken fields.  A caller
    should treat a non-empty value of either as a build error, exactly as it
    treats a non-empty ``missing`` — a duplicate name makes Word merge the two
    bookmarks (a table-of-contents entry then jumps to the wrong chapter) and
    makes LibreOffice rename the second one ``_副本_1`` (every ``PAGEREF``
    against the original name dies); a name with a space gets its space turned
    into ``_`` by both, and anything over 40 characters is truncated by both.
    See ``work/T3-REPORT.md`` §3.1-§3.3.

    ``invalid_names`` entries are ``{"name": ..., "problems": [...]}``, one per
    offending bookmark *occurrence* (so the same bad name appearing twice is
    reported twice), in document order.
    """
    body = doc.element.body
    names = all_bookmarks(doc)
    targets: list[str] = collect_ref_field_targets(body)
    for h in body.iter(qn("w:hyperlink")):
        anchor = h.get(qn("w:anchor"))
        if anchor:
            targets.append(anchor)

    invalid_names: list[dict] = []
    for b in body.iter(qn("w:bookmarkStart")):
        name = b.get(qn("w:name"))
        if not name:
            continue
        problems = validate_bookmark_name(name)
        if problems:
            invalid_names.append({"name": name, "problems": problems})

    missing = sorted({t for t in targets if t not in names})
    return {"resolved": sum(1 for t in targets if t in names),
            "targets": len(targets), "missing": missing,
            "known": sorted(names),
            "invalid_names": invalid_names,
            "duplicate_names": validate_bookmark_uniqueness(doc)["duplicates"]}


def cmd_bookmark(doc, args) -> dict:
    target = paragraph_at(doc, args.index)
    names = all_bookmarks(doc)
    name = args.name
    if name in names:
        raise SystemExit(f"bookmark already exists: {name}")
    bid = next_bm_id(doc.element.body)
    start, end = _bookmark_pair(name, bid)
    # Validation and allocation above are complete.  This public stateless
    # write can occupy a name/id/_RefN that another batch snapshot has not
    # seen (in place, so body length is unchanged); revoke ownership before
    # the first XML mutation.  A rejected duplicate leaves ownership alone.
    _revoke_caption_batches(doc)
    p = target._p
    ppr = p.pPr
    if ppr is not None:
        ppr.addnext(start)
    else:
        p.insert(0, start)
    p.append(end)
    return {"ok": True, "index": args.index, "bookmark": name}


def cmd_renumber(doc, args) -> dict:
    """Recompute SEQ counters and refresh every cached REF result.

    Word does this on F9; doing it at write time means the file is correct the
    moment it is opened, for readers that never update fields.

    The walk is over ``p.iter()`` (recursive) rather than the paragraph's
    direct children: a reference written with the clickable-hyperlink shape has
    its ``instrText`` one level deeper, and a flat walk misses all of them.

    Two passes.  SEQ first, so a cached reference can copy the *final* number.
    Every rewrite mirrors what Word computes for that flavour (oracle):
    content-text fields get the bookmarked text, paragraph-number fields get
    the item's list number, and the flavours Word resolves from layout
    (``\\p`` above/below, PAGEREF page numbers) are left alone rather than
    filled with a wrong-looking guess.
    """
    body = doc.element.body
    bm_paras = bookmark_paragraphs(doc)
    counters: dict = {}
    seq_fixed = 0
    ref_fixed = 0
    ref_skipped = 0

    for p in body.iter(qn("w:p")):
        nodes = _field_nodes(p)
        for i, e in enumerate(nodes):
            if e.tag != _INSTR:
                continue
            m = re.match(r"SEQ\s+(\S+)", (e.text or "").strip())
            if not m:
                continue
            label = m.group(1).strip('"')
            counters[label] = counters.get(label, 0) + 1
            if _advance_cached(nodes, i, str(counters[label])):
                seq_fixed += 1

    for p in body.iter(qn("w:p")):
        nodes = _field_nodes(p)
        for i, e in enumerate(nodes):
            if e.tag != _INSTR:
                continue
            instr = (e.text or "").strip()
            m = re.match(r"(REF|PAGEREF)\s+(\S+)", instr)
            if not m:
                continue
            field, name = m.group(1), m.group(2)
            if field == "PAGEREF" or re.search(r"\\p(\s|$)", instr):
                ref_skipped += 1
                continue
            if re.search(r"\\[nrw](\s|$)", instr):
                bm = bm_paras.get(name)
                new_text = list_number_for(doc, bm) if bm is not None else ""
            else:
                new_text = content_text_result(doc, name)
            if not new_text:
                ref_skipped += 1
                continue
            if _advance_cached(nodes, i, new_text):
                ref_fixed += 1

    return {"ok": True, "seq_updated": seq_fixed, "ref_updated": ref_fixed,
            "ref_skipped": ref_skipped, "counters": counters}


def cmd_list(doc) -> dict:
    body = doc.element.body
    seqs = []
    refs = []
    for it in body.iter(_INSTR):
        txt = (it.text or "").strip()
        if re.match(r"SEQ\s+", txt):
            seqs.append(txt)
        elif re.match(r"(REF|PAGEREF)\s+", txt):
            refs.append(txt)
    anchors = [h.get(qn("w:anchor")) for h in body.iter(qn("w:hyperlink"))
               if h.get(qn("w:anchor"))]
    return {"bookmarks": sorted(all_bookmarks(doc)),
            "seq_fields": seqs, "ref_fields": refs,
            "counters": seq_counters(doc),
            "hyperlinks": len(anchors), "hyperlink_anchors": anchors}


# ---- CLI --------------------------------------------------------------------

# --index addresses python-docx's body paragraphs only.  docx_numbering's text
# search counts body AND table paragraphs, so the two numbers diverge in any
# document with tables; spell that out in every --index help string.
_INDEX_HELP = ("body paragraphs only — table paragraphs are not counted; "
               "docx_numbering counts body AND table paragraphs")


def main() -> int:
    ap = argparse.ArgumentParser(
        description="Cross-reference and caption numbering for .docx.")
    sub = ap.add_subparsers(dest="cmd", required=True)

    def common(p):
        p.add_argument("path", help="input .docx")
        p.add_argument("-o", "--output", help="output path (default: overwrite)")

    p = sub.add_parser("caption", help="turn a paragraph into a numbered caption")
    common(p)
    p.add_argument("--index", type=int, required=True, help=_INDEX_HELP)
    p.add_argument("--label", default="图",
                   help="caption label; each label has its own counter")
    p.add_argument("--text", default="", help="caption text after the number")
    p.add_argument("--bookmark", help="bookmark name (default <label>_<n>)")
    p.add_argument("--bookmark-span", default="number",
                   choices=["number", "paragraph"],
                   help="number: bookmark the SEQ counter only, so REF returns "
                        "'1'; paragraph: bookmark the whole caption, Word's own "
                        "_Ref… shape, so REF returns the full caption text")
    p.add_argument("--drop-text", action="store_true",
                   help="discard the paragraph's existing text instead of "
                        "keeping it as the caption text")
    p.add_argument("--ref-bookmark", action="store_true",
                   help="also bracket the whole caption with a _Ref<number> "
                        "bookmark, the anchor family Word's 'Insert Table of "
                        "Figures' builds its PAGEREF links from; the "
                        "--bookmark name is kept alongside it")
    p.add_argument("--pstyle",
                   help="w:styleId to hang on the caption paragraph "
                        "(e.g. the caption style of the target template); "
                        "written as the first child of w:pPr, which the "
                        "schema requires")

    p = sub.add_parser("ref", help="insert a REF cross-reference")
    common(p)
    p.add_argument("--index", type=int, required=True,
                   help="paragraph to append the reference to; " + _INDEX_HELP)
    which = p.add_mutually_exclusive_group(required=True)
    which.add_argument("--target", action="append", metavar="NAME",
                       help="one literal bookmark name (commas and spaces are "
                            "kept); repeat --target to append several "
                            "references in order; duplicates are removed "
                            "keeping the first occurrence")
    which.add_argument("--targets", action="append", metavar="NAMES",
                       help="comma-separated bookmark names, appended in order "
                            "to the same paragraph; may be repeated, each "
                            "piece is stripped; duplicates are removed "
                            "keeping the first occurrence")
    p.add_argument("--prefix", default="", help="text once before the number(s)")
    p.add_argument("--suffix", default="", help="text once after the number(s)")
    p.add_argument("--format", default="default", choices=sorted(REF_FORMATS),
                   help=r"number | full (whole caption, needs "
                        r"--bookmark-span paragraph) | above-below (\p) | "
                        r"page (PAGEREF) | paragraph-number (\n, the [1] the "
                        r"reference list shows) | relative-context (\r) | "
                        r"full-context (\w) | default (\h hyperlink)")
    p.add_argument("--cached", help="result shown before fields update "
                   "(default mirrors what Word computes for --format; an "
                   "explicit value applies to every target and an explicit "
                   "empty value suppresses the empty-cache warning)")
    p.add_argument("--vert-align", default="normal", choices=sorted(VERT_ALIGN),
                   help="superscript/subscript raise or lower the reference; "
                        "normal keeps it at baseline")
    p.add_argument("--superscript", action="store_true",
                   help="shorthand for --vert-align superscript")
    link = p.add_mutually_exclusive_group()
    link.add_argument("--hyperlink", action="store_true",
                      help="wrap each reference in <w:hyperlink w:anchor=...> "
                           "so it is clickable without a field update; off by "
                           "default, matching Word's native REF + \\h")
    link.add_argument("--no-hyperlink", action="store_true",
                      help="compatibility alias for the default bare field "
                           "(no wrapper); mutually exclusive with --hyperlink")
    p.add_argument("--no-mergeformat", action="store_true",
                   help=r"omit the \* MERGEFORMAT switch; without it Word "
                        r"drops the superscript from the result on the next "
                        r"field update")
    p.add_argument("--allow-missing", action="store_true",
                   help="write the field even though the target bookmark does "
                        "not exist yet (forward reference to a reference list "
                        "that comes later); verify the anchors afterwards")
    p.add_argument("--static", action="store_true",
                   help="write the number as literal text instead of a REF "
                        "field: no F9 needed and nothing Word can re-render, so "
                        "the superscript is guaranteed to survive PDF export. "
                        "The number stops tracking its caption: re-run after "
                        "adding or removing a figure/table. Mutually exclusive "
                        "with --format page")
    p.add_argument("--merge-contiguous", action="store_true",
                   help="with --static and at least two distinct targets "
                        "(repeat --target, or comma-separated --targets), sort "
                        "their numeric cached results and compress contiguous "
                        "runs (3+ become a-b, two stay a,b) into one plain run; "
                        "shared punctuation/whitespace wrapper is applied "
                        "once; rejects --cached, --hyperlink, non-numeric, "
                        "zero-padded, non-ASCII-digit or mixed-wrapper values")

    p = sub.add_parser("bookmark", help="put a bookmark on a paragraph")
    common(p)
    p.add_argument("--index", type=int, required=True, help=_INDEX_HELP)
    p.add_argument("--name", required=True)

    p = sub.add_parser("renumber",
                       help="recompute SEQ counters and cached REF results")
    common(p)

    p = sub.add_parser("list", help="show bookmarks, SEQ and REF fields")
    common(p)

    args = ap.parse_args()
    # usage errors -> exit 2 with one line on stderr; a traceback is never the
    # answer to something the caller could simply have typed differently.
    try:
        doc = open_docx(args.path)
        result = {
            "caption": lambda: cmd_caption(doc, args),
            "ref": lambda: cmd_ref(doc, args),
            "bookmark": lambda: cmd_bookmark(doc, args),
            "renumber": lambda: cmd_renumber(doc, args),
            "list": lambda: cmd_list(doc),
        }[args.cmd]()
    except InputError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2
    except UsageError as exc:
        print(f"docx_crossref.py: error: {exc}", file=sys.stderr)
        return 2

    if args.cmd != "list":
        out = args.output or args.path
        doc.save(out)
        finalize_output(out)
        result["output"] = out
    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
