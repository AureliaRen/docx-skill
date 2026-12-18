# MIT License. Part of the Hermes docx skill.
"""Text linearization helpers for OMML and legacy equation OLE objects.

This module is deliberately pure lxml/stdlib: reading math needs no Word,
LibreOffice, XSLT or new dependency.  The output is a deterministic, readable
linear notation -- not a round-trippable OMML serializer and not a promise of
compilable LaTeX.

Linear syntax
-------------
Formula boundaries
    inline  m:oMath      -> U+27E6 ... U+27E7       (white square brackets)
    display m:oMathPara  -> U+27E6 U+27E6 ... U+27E7 U+27E7 (double brackets)
    The brackets make a formula distinguishable from adjacent prose.  They are
    not escaped inside run text or inside a formula; this is a readable linear
    dump, not a lossless interchange format.

Math structure
    m:r / m:t            -> verbatim run text (concatenated in XML order)
    m:f                  -> \\frac{num}{den}
                            (bar/skw/lin/noBar all keep numerator and
                            denominator explicit; the bar style is not encoded)
    m:sSup               -> {base}^{sup}
    m:sSub               -> {base}_{sub}
    m:sSubSup            -> {base}_{sub}^{sup}
    m:sPre               -> {}_{sub}^{sup}{base}
    m:rad                -> \\sqrt{body} or \\sqrt[degree]{body}
                            (degHide on, an absent degree or a blank degree
                            gives the square root form)
    m:d                  -> \\left<open><e1><sep><e2>...\\right<close>
                            open/close default to ( and ), separator defaults
                            to |; explicit m:val="" means an invisible delimiter
                            and is written as "." (LaTeX's null delimiter).
                            Braces/angles/bars map to \\{ \\} \\langle \\rangle etc.
    m:nary               -> <operator>_{lower}^{upper}{operand}
                            big operators map to \\sum \\prod \\int ...;
                            hidden or blank limits are omitted.  limLoc
                            (subSup vs undOvr) is visual and not encoded.
    m:func               -> <fName>(<argument>)
    m:limLow / m:limUpp  -> {base}_{limit} / {base}^{limit}
    m:acc                -> \\dot{..} \\ddot{..} \\hat{..} \\vec{..} \\bar{..}
                            \\tilde{..} \\acute{..} \\grave{..} \\check{..}
                            \\breve{..}, or \\acc{<char>}{body} for an unknown
                            accent character
    m:bar                -> \\overline{body} or \\underline{body}
    m:groupChr           -> \\overbrace{body} / \\underbrace{body}, or
                            \\groupChr[<pos>]{<char>}{body} for another char
    m:m                  -> \\matrix{cell & cell \\\\ cell & cell}
                            (& separates columns, two backslashes separate rows)
    m:eqArr              -> \\eqarray{row \\\\ row}
    m:box                -> \\box{body}       (transparent grouping box)
    m:borderBox          -> \\boxed{body}     (visible frame; border style lost)
    m:phant              -> \\phantom{body}   (layout-only content kept visible
                            to a text reader, never dropped)
    unknown OMML         -> recursively emit child content.  Unknown or foreign
                            extension wrappers inside formula content are
                            transparent for m:t text, so those runs are kept
                            and malformed/empty nodes do not raise.  A known
                            structure first renders its standard fields as
                            above, then appends its direct unconsumed non-
                            property children in authored order (extension
                            text follows the structured rendering requested
                            by that parent).  OMML property elements (local
                            names ending in Pr in the math namespace) are
                            metadata and are never content: their attributes
                            (including m:val) are not emitted as math text.
                            Plain text directly inside a non-math element is
                            outside this m:t guarantee; only math text runs
                            are collected through foreign wrappers.
    mc:AlternateContent  -> when one appears in math content (directly in
                            m:r, through a foreign child of a run, inside a
                            structure field, or as unconsumed extension
                            content) exactly one branch is rendered:
                            the first mc:Choice in authored order whose
                            rendered math text is non-blank, otherwise
                            mc:Fallback.  If every branch is blank the first
                            mc:Choice is kept conservatively.  This same
                            readability rule selects paragraph branches.  The
                            mc:Choice/@Requires attribute is not evaluated as
                            MCE feature negotiation; this is a deterministic
                            text reader, not a full MCE processor.
                            When an alternate occupies a direct named field
                            (num/den/e/sub/sup/deg/lim/fName, a matrix row or
                            cell, etc.), the selected branch is expanded into
                            those slots before the handler runs. Slots render
                            in place, not as appended extension text. Unknown
                            wrappers around alternates and inside the selected
                            branch are transparent while looking for slots;
                            properties stay metadata and extra content remains
                            unconsumed extension text. Math property metadata
                            (*Pr) is read directly for the default layout
                            hints: an AlternateContent wrapping or sitting
                            inside such a property is not resolved into a
                            different style. Math-only selection does not
                            filter w:del/w:moveFrom directly embedded in OMML
                            structures; whether such embedding is valid Word
                            markup is not asserted here. This covers the
                            described structure slots and formula content, not
                            arbitrary MCE nesting in every OOXML vocabulary.

Legacy MathType / Equation Editor OLE
-------------------------------------
Old MathType objects (ProgID families Equation.*, MathType*, DSMT4*) are binary
OLE objects.  This module does not decode them and never claims to recover their
mathematics.  Where such an object occurs in a visible paragraph a stable marker
is inserted: [legacy equation: MathType OLE].  It is an explicit "unresolved
legacy formula here" placeholder, not formula content.  Other embedded objects
(Excel/Word/Package/Visio/...) are left alone, as python-docx left them.

Paragraph rendering
-------------------
render_paragraph_text(p_el, fallback_text) only walks differently when the
paragraph actually carries OMML or a formula-class OLE object.  Otherwise it
returns fallback_text unchanged, so non-math documents keep byte-for-byte output
and do not pay a second traversal.  In a math-bearing paragraph text runs,
visible w:t/w:tab/w:br/w:cr/w:noBreakHyphen/w:ptab content, inline/display OMML
and legacy placeholders are merged in authored XML order.  Only one branch of
mc:AlternateContent is read: the first mc:Choice with its own visible text,
native math or formula OLE wins, otherwise mc:Fallback; later Choice branches
are considered when earlier ones are blank.  The selection and paragraph
renderer use the same visibility walk, which excludes tracked deletions,
moveFrom and content nested in drawings/pictures.  A selected branch with
visible authored text is emitted even when that text is not itself a formula.
Tracked deletions and nested text boxes are not merged into the host paragraph.
    For the run inventory, select_visible_branch applies exactly this mixed-walk
    probe before _iter_visible_runs descends one branch.  Within a w:r that
    contains AlternateContent, render_run_text rebuilds that run's selected
    visible text with the same walk (including plain text and whitespace
    children); a w:r without AlternateContent keeps python-docx Run.text
    verbatim.  The run's XML element and formatting stay in place and order.
    Text-box discovery uses
select_textbox_branch with the same Choice/order rule over a box-content probe:
it looks through drawing/pict wrappers to the boxes being read, prunes tracked
deletions/moveFrom, and treats non-blank native OMML as a content signal.

Markdown tables
---------------
For Markdown, linearized formulas and legacy placeholders are ordinary plain
text to the existing renderer.  Inside a pipe table, docx_read._md_cell
escapes the whole cell: each backslash becomes two backslashes, each pipe has
a preceding backslash, and a newline becomes <br>.  Thus a macro written with
one backslash in paragraph/JSON text has two in raw Markdown table source.
This intentionally keeps table syntax valid as plain-text escaping; raw
Markdown table cells are not a byte-identical mirror of JSON or a promise of
unescaped LaTeX source.  Paragraph formulas are outside that cell escaper.
"""
from __future__ import annotations

import contextvars
from contextlib import contextmanager

from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
O_NS = "urn:schemas-microsoft-com:office:office"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
M_PREFIX = "{" + M_NS + "}"
W_PREFIX = "{" + W_NS + "}"


def _m(local: str) -> str:
    return "{%s}%s" % (M_NS, local)


def _w(local: str) -> str:
    return "{%s}%s" % (W_NS, local)


# Formula boundaries: U+27E6/U+27E7 (white square brackets).  Source files stay
# ASCII; Python turns these escapes into the real Unicode characters at import.
INLINE_OPEN = "\u27e6"
INLINE_CLOSE = "\u27e7"
DISPLAY_OPEN = "\u27e6\u27e6"
DISPLAY_CLOSE = "\u27e7\u27e7"

# One stable marker for every recognised legacy equation OLE ProgID.
LEGACY_EQUATION_PLACEHOLDER = "[legacy equation: MathType OLE]"

M_OMATH = _m("oMath")
M_OMATHPARA = _m("oMathPara")
M_R = _m("r")
M_T = _m("t")
M_E = _m("e")
M_NUM = _m("num")
M_DEN = _m("den")
M_SUB = _m("sub")
M_SUP = _m("sup")
M_DEG = _m("deg")
M_LIM = _m("lim")
M_FNAME = _m("fName")
M_MR = _m("mr")
M_FPR = _m("fPr")
M_RADPR = _m("radPr")
M_DPR = _m("dPr")
M_NARYPR = _m("naryPr")
M_ACCPR = _m("accPr")
M_BARPR = _m("barPr")
M_GROUPCHRPR = _m("groupChrPr")

W_R = _w("r")
W_T = _w("t")
W_TAB = _w("tab")
W_PTAB = _w("ptab")
W_BR = _w("br")
W_CR = _w("cr")
W_NOBREAKHYPHEN = _w("noBreakHyphen")
W_TYPE = _w("type")
W_OBJECT = _w("object")
W_SDT = _w("sdt")
W_SDT_CONTENT = _w("sdtContent")
W_DEL = _w("del")
W_MOVEFROM = _w("moveFrom")
O_OLEOBJECT = "{%s}OLEObject" % O_NS
MC_ALT = "{%s}AlternateContent" % MC_NS
MC_CHOICE = "{%s}Choice" % MC_NS
MC_FALLBACK = "{%s}Fallback" % MC_NS

# Visible inline containers whose children belong to this paragraph.  Tracking
# deletions (w:del / w:moveFrom) and drawings/text boxes are deliberately absent.
_W_CONTAINERS = frozenset(_w(n) for n in (
    "r", "hyperlink", "fldSimple", "ins", "moveTo", "smartTag",
    "customXml", "dir", "bdo"))
# Tracked deletions are not visible text; the whole wrapper is pruned, so a
# w:t written inside a deleted/moved-from run cannot count as content either.
_W_HIDDEN = frozenset((W_DEL, W_MOVEFROM))


# ------------------------------------------------------------ MCE branch rule
class _MathRenderContext:
    """Per-invocation memo tables for pure math rendering.

    The context lives only for one outermost read/render call and is restored
    by a ContextVar token in ``finally``.  Nodes, selected branches, expanded
    children and rendered pieces therefore can never leak between documents,
    threads, or a later read after the XML has been edited.
    """

    __slots__ = ("nodes", "selections", "expansions", "effective")

    def __init__(self):
        self.nodes = {}
        self.selections = {}
        self.expansions = {}
        self.effective = {}


_MATH_RENDER_CTX = contextvars.ContextVar(
    "docx_math_text_render_ctx", default=None)


@contextmanager
def _math_render_scope():
    """Reuse an active render context, or own a fresh one for this call."""
    current = _MATH_RENDER_CTX.get()
    if current is not None:
        yield current
        return
    own = _MathRenderContext()
    token = _MATH_RENDER_CTX.set(own)
    try:
        yield own
    finally:
        _MATH_RENDER_CTX.reset(token)


def _memo_get(table, node):
    """Return a cached (value, True) while keeping the node proxy alive."""
    hit = table.get(id(node))
    if hit is not None and hit[0] is node:
        return hit[1], True
    return None, False


def _memo_put(table, node, value):
    # Storing the node reference keeps its id reserved until this short-lived
    # context is discarded, so ids cannot be recycled inside the table.
    table[id(node)] = (node, value)
    return value


def _alternate_candidates(alt):
    """Return (Choices in authored order, first Fallback or None)."""
    choices = []
    fallback = None
    for child in alt.iterchildren():
        tag = child.tag
        if not isinstance(tag, str):
            continue
        if tag == MC_CHOICE:
            choices.append(child)
        elif tag == MC_FALLBACK and fallback is None:
            fallback = child
    return choices, fallback


def _select_alternate_branch(alt, probe):
    """Pick one mc:AlternateContent branch by deterministic readability.

    probe(candidate) returns ``(payload, readable)``.  Choices are tried in
    authored order, then the first Fallback.  The first readable candidate
    wins.  When none is readable, the first Choice is kept conservatively when
    one exists; otherwise Fallback is the only candidate.  Returns
    ``(branch, payload, readable)`` or ``(None, None, False)`` for an empty
    AlternateContent.

    mc:Choice/@Requires is deliberately not interpreted as MCE feature
    negotiation: this reader has no supported-namespace profile, so it neither
    claims full MCE behaviour nor drops a branch because of an unknown token.
    Authored order plus readability is the whole rule, shared by formula
    content, paragraph rendering and the text-box/run readers.
    """
    choices, fallback = _alternate_candidates(alt)
    first = None
    for choice in choices:
        payload, readable = probe(choice)
        if readable:
            return choice, payload, True
        if first is None:
            first = (choice, payload)
    if fallback is not None:
        payload, readable = probe(fallback)
        if readable:
            return fallback, payload, True
        if first is not None:
            return first[0], first[1], False
        return fallback, payload, False
    if first is not None:
        return first[0], first[1], False
    return None, None, False


# ---------------------------------------------------------------- OMML content
# Math elements that are content/structure leaves while expanding a selected
# AlternateContent branch. Unknown math and foreign wrappers are transparent
# there, so a slot nested in such a wrapper still reaches its parent handler.
_M_ATOMIC_NAMES = frozenset((
    "r", "t", "oMath", "oMathPara",
    "e", "num", "den", "sub", "sup", "deg", "lim", "fName", "mr",
    "f", "sSup", "sSub", "sSubSup", "sPre", "rad", "d", "nary",
    "func", "limLow", "limUpp", "acc", "bar", "groupChr", "m",
    "eqArr", "box", "borderBox", "phant",
))


def _select_math_branch(alt):
    ctx = _MATH_RENDER_CTX.get()
    if ctx is None:
        try:
            with _math_render_scope():
                return _select_math_branch(alt)
        except RecursionError:
            with _math_render_scope():
                return _drive_math(("select", alt))
    cached, hit = _memo_get(ctx.selections, alt)
    if hit:
        return cached

    def probe(candidate):
        text = _render_children(candidate)
        return text, bool(text.strip())

    result = _select_alternate_branch(alt, probe)
    return _memo_put(ctx.selections, alt, result)


def _expand_math_pieces(container):
    """Flatten a selected branch's wrappers, keeping math content atomic."""
    ctx = _MATH_RENDER_CTX.get()
    if ctx is None:
        try:
            with _math_render_scope():
                return _expand_math_pieces(container)
        except RecursionError:
            with _math_render_scope():
                return _drive_math(("expand", container))
    cached, hit = _memo_get(ctx.expansions, container)
    if hit:
        return cached
    pieces = []
    for child in container:
        tag = child.tag
        if not isinstance(tag, str):
            continue
        if tag == MC_ALT:
            pieces.extend(_alternate_math_pieces(child))
            continue
        if tag.startswith(M_PREFIX):
            local = tag[len(M_PREFIX):]
            if local.endswith("Pr") or local in _M_ATOMIC_NAMES:
                pieces.append(child)
            else:
                pieces.extend(_expand_math_pieces(child))
            continue
        pieces.extend(_expand_math_pieces(child))
    return _memo_put(ctx.expansions, container, pieces)


def _alternate_math_pieces(alt):
    branch, _text, _readable = _select_math_branch(alt)
    return [] if branch is None else _expand_math_pieces(branch)


def _effective_math_children(el):
    """Direct content with alternates and wrappers around them resolved.

    Known math structure and content atoms stay intact, so a nested whole
    structure is content for the enclosing field rather than a source of
    hoisted fields. Wrapper branches selected here are expanded through
    transparent wrappers; ordinary no-MCE children keep their existing
    treatment as direct content or extension text.
    """
    ctx = _MATH_RENDER_CTX.get()
    if ctx is None:
        try:
            with _math_render_scope():
                return _effective_math_children(el)
        except RecursionError:
            with _math_render_scope():
                return _drive_math(("effective", el))
    cached, hit = _memo_get(ctx.effective, el)
    if hit:
        return cached
    pieces = []
    for child in el:
        tag = child.tag
        if not isinstance(tag, str):
            continue
        if tag == MC_ALT:
            pieces.extend(_alternate_math_pieces(child))
            continue
        if tag.startswith(M_PREFIX):
            local = tag[len(M_PREFIX):]
            if local.endswith("Pr") or local in _M_ATOMIC_NAMES:
                pieces.append(child)
                continue
        if any(True for _ in child.iter(MC_ALT)):
            pieces.extend(_expand_math_pieces(child))
        else:
            pieces.append(child)
    return _memo_put(ctx.effective, el, pieces)


def _render_alternate_math(alt) -> str:
    """Render exactly one readable mc:AlternateContent branch inside math.

    Only math text is considered readable here (the candidate is rendered with
    the formula renderer, so non-math w:t prose does not count).  The shared
    selection rule applies at every depth: first Choice in authored order with
    non-blank rendered math, otherwise Fallback, otherwise the first Choice.
    """
    _, text, _readable = _select_math_branch(alt)
    return text or ""


def _render_run(el) -> str:
    """m:r -> m:t in document order, verbatim; math properties excluded."""
    if _MATH_RENDER_CTX.get() is None:
        try:
            with _math_render_scope():
                return _render_run(el)
        except RecursionError:
            with _math_render_scope():
                return _drive_math(("run", el))
    if el.tag == MC_ALT:
        # A run's foreign children recurse through this same function, so an
        # AlternateContent nested there selects one math branch, not both.
        return _render_alternate_math(el)
    pieces = []
    for child in el:
        tag = child.tag
        if not isinstance(tag, str):
            continue
        if tag == M_T:
            pieces.append(child.text or "")
            continue
        if tag.startswith(M_PREFIX) and tag[len(M_PREFIX):].endswith("Pr"):
            continue
        # Unknown math and foreign extension wrappers inside a run remain
        # transparent, so extension text is kept in authored order.  Ordinary
        # w:t text is not collected here.
        pieces.append(_render_run(child))
    return "".join(pieces)


def _render_children(el) -> str:
    if _MATH_RENDER_CTX.get() is None:
        try:
            with _math_render_scope():
                return _render_children(el)
        except RecursionError:
            with _math_render_scope():
                return _drive_math(("children", el))
    return "".join(_render_node(c) for c in el if isinstance(c.tag, str))


def _render_unconsumed(el, consumed: dict, children=None) -> str:
    """Render direct children a known handler did not use as structure.

    consumed maps a math local name to how many leading occurrences the
    handler read (None means every direct occurrence).  Math property regions
    are metadata even when the property name is unknown.  Everything else is
    content: an unknown math element recurses normally, and a foreign wrapper
    is transparent for nested math text.  In valid structured OMML the
    consumed counts cover every content child, so this returns an empty
    string and existing rendering is unchanged.
    """
    if _MATH_RENDER_CTX.get() is None:
        try:
            with _math_render_scope():
                return _render_unconsumed(el, consumed, children)
        except RecursionError:
            with _math_render_scope():
                return _drive_math(
                    ("unconsumed", el, consumed, children))
    children = _effective_math_children(el) if children is None else children
    remaining = dict(consumed)
    pieces = []
    for child in children:
        tag = child.tag
        if not isinstance(tag, str):
            continue
        if tag.startswith(M_PREFIX):
            local = tag[len(M_PREFIX):]
            if local.endswith("Pr"):
                continue
            quota = remaining.get(local, 0)
            if quota is None:
                continue
            if quota > 0:
                remaining[local] = quota - 1
                continue
        pieces.append(_render_node(child))
    return "".join(pieces)


def _render_named(el, local: str):
    wanted = _m(local)
    for child in _effective_math_children(el):
        if child.tag == wanted:
            return _render_node(child)
    return None


def _val(pr, local: str):
    """m:val of a property child, or None when child/attribute is absent."""
    if pr is None:
        return None
    child = pr.find(_m(local))
    if child is None:
        return None
    return child.get(_m("val"))


def _on(pr, local: str, default: bool = False) -> bool:
    """Parse an OMML OnOff property: absent -> default, val off/0/false -> off."""
    if pr is None:
        return default
    child = pr.find(_m(local))
    if child is None:
        return default
    val = child.get(_m("val"))
    if val is None:
        return True
    return val.strip().lower() not in ("0", "false", "off")


def _render_fraction(el) -> str:
    num = _render_named(el, "num") or ""
    den = _render_named(el, "den") or ""
    return r"\frac{" + num + "}{" + den + "}"


def _render_ssup(el) -> str:
    base = _render_named(el, "e") or ""
    sup = _render_named(el, "sup") or ""
    return "{" + base + "}^{" + sup + "}"


def _render_ssub(el) -> str:
    base = _render_named(el, "e") or ""
    sub = _render_named(el, "sub") or ""
    return "{" + base + "}_{" + sub + "}"


def _render_ssubsup(el) -> str:
    base = _render_named(el, "e") or ""
    sub = _render_named(el, "sub") or ""
    sup = _render_named(el, "sup") or ""
    return "{" + base + "}_{" + sub + "}^{" + sup + "}"


def _render_spre(el) -> str:
    sub = _render_named(el, "sub") or ""
    sup = _render_named(el, "sup") or ""
    base = _render_named(el, "e") or ""
    return "{}_{" + sub + "}^{" + sup + "}{" + base + "}"


def _render_rad(el) -> str:
    pr = el.find(M_RADPR)
    hidden = _on(pr, "degHide")
    deg = _render_named(el, "deg") or ""
    body = _render_named(el, "e") or ""
    if not hidden and deg.strip():
        return r"\sqrt[" + deg + "]{" + body + "}"
    return r"\sqrt{" + body + "}"


_DELIM_COMMANDS = {
    "{": r"\{",
    "}": r"\}",
    "\u27e8": r"\langle",
    "\u27e9": r"\rangle",
    "\u2016": r"\|",
    "\u2225": r"\|",
    "\u2308": r"\lceil",
    "\u2309": r"\rceil",
    "\u230a": r"\lfloor",
    "\u230b": r"\rfloor",
    "\u2329": r"\langle",
    "\u232a": r"\rangle",
}


def _delimiter_char(ch: str) -> str:
    if ch == "":
        return "."
    return _DELIM_COMMANDS.get(ch, ch)


def _render_delimiter(el) -> str:
    pr = el.find(M_DPR)
    beg = _val(pr, "begChr")
    end = _val(pr, "endChr")
    sep = _val(pr, "sepChr")
    if beg is None:
        beg = "("
    if end is None:
        end = ")"
    if sep is None:
        sep = "|"
    parts = [_render_node(c) for c in _effective_math_children(el)
             if c.tag == M_E]
    return (r"\left" + _delimiter_char(beg) + sep.join(parts)
            + r"\right" + _delimiter_char(end))


_BIG_OPS = {
    "\u2211": r"\sum",
    "\u220f": r"\prod",
    "\u2210": r"\coprod",
    "\u222b": r"\int",
    "\u222c": r"\iint",
    "\u222d": r"\iiint",
    "\u222e": r"\oint",
    "\u222f": r"\oiint",
    "\u2230": r"\oiiint",
    "\u22c0": r"\bigwedge",
    "\u22c1": r"\bigvee",
    "\u22c2": r"\bigcap",
    "\u22c3": r"\bigcup",
    "\u2a00": r"\bigodot",
    "\u2a01": r"\bigoplus",
    "\u2a02": r"\bigotimes",
}


def _render_nary(el) -> str:
    pr = el.find(M_NARYPR)
    ch = _val(pr, "chr")
    if ch is None or ch == "":
        ch = "\u222b"
    op = _BIG_OPS.get(ch, ch)
    sub_hidden = _on(pr, "subHide")
    sup_hidden = _on(pr, "supHide")
    lower = _render_named(el, "sub") or ""
    upper = _render_named(el, "sup") or ""
    body = _render_named(el, "e") or ""
    out = [op]
    if not sub_hidden and lower.strip():
        out.append("_{" + lower + "}")
    if not sup_hidden and upper.strip():
        out.append("^{" + upper + "}")
    out.append("{" + body + "}")
    return "".join(out)


def _render_func(el) -> str:
    name = _render_named(el, "fName") or ""
    arg = _render_named(el, "e") or ""
    return name + "(" + arg + ")"


def _render_limlow(el) -> str:
    base = _render_named(el, "e") or ""
    lim = _render_named(el, "lim") or ""
    return "{" + base + "}_{" + lim + "}"


def _render_limupp(el) -> str:
    base = _render_named(el, "e") or ""
    lim = _render_named(el, "lim") or ""
    return "{" + base + "}^{" + lim + "}"


_ACCENT_COMMANDS = {
    "\u0302": r"\hat",
    "\u0307": r"\dot",
    "\u0308": r"\ddot",
    "\u20d7": r"\vec",
    "\u2192": r"\vec",
    "\u0304": r"\bar",
    "\u0305": r"\bar",
    "\u00af": r"\bar",
    "\u203e": r"\bar",
    "\u0303": r"\tilde",
    "\u0301": r"\acute",
    "\u0300": r"\grave",
    "\u030c": r"\check",
    "\u0306": r"\breve",
}


def _render_acc(el) -> str:
    pr = el.find(M_ACCPR)
    ch = _val(pr, "chr")
    if ch is None:
        ch = "\u0302"
    body = _render_named(el, "e") or ""
    cmd = _ACCENT_COMMANDS.get(ch)
    if cmd:
        return cmd + "{" + body + "}"
    return r"\acc{" + ch + "}{" + body + "}"


def _render_bar(el) -> str:
    pr = el.find(M_BARPR)
    pos = _val(pr, "pos")
    cmd = r"\underline" if pos == "bot" else r"\overline"
    return cmd + "{" + (_render_named(el, "e") or "") + "}"


def _render_groupchr(el) -> str:
    pr = el.find(M_GROUPCHRPR)
    ch = _val(pr, "chr")
    pos = _val(pr, "pos")
    if ch is None:
        ch = "\u23df"
    body = _render_named(el, "e") or ""
    if ch == "\u23de":
        return r"\overbrace{" + body + "}"
    if ch == "\u23df":
        return r"\underbrace{" + body + "}"
    bracket = "[" + pos + "]" if pos else ""
    return (r"\groupChr" + bracket + "{" + ch + "}{" + body + "}")


def _render_matrix(el) -> str:
    rows = []
    for child in _effective_math_children(el):
        if child.tag != M_MR:
            continue
        cells = [_render_node(c) for c in _effective_math_children(child)
                 if c.tag == M_E]
        # A cell's unknown extension content belongs to that row (after its
        # recognized cells), not to a new column or to the next matrix row.
        rows.append(" & ".join(cells)
                    + _render_unconsumed(child, {"e": None}))
    return r"\matrix{" + r" \\ ".join(rows) + "}"


def _render_eqarr(el) -> str:
    rows = [_render_node(c) for c in _effective_math_children(el)
            if c.tag == M_E]
    return r"\eqarray{" + r" \\ ".join(rows) + "}"


def _render_box(el) -> str:
    return r"\box{" + (_render_named(el, "e") or "") + "}"


def _render_borderbox(el) -> str:
    return r"\boxed{" + (_render_named(el, "e") or "") + "}"


def _render_phant(el) -> str:
    return r"\phantom{" + (_render_named(el, "e") or "") + "}"


_HANDLERS = {
    "f": _render_fraction,
    "sSup": _render_ssup,
    "sSub": _render_ssub,
    "sSubSup": _render_ssubsup,
    "sPre": _render_spre,
    "rad": _render_rad,
    "d": _render_delimiter,
    "nary": _render_nary,
    "func": _render_func,
    "limLow": _render_limlow,
    "limUpp": _render_limupp,
    "acc": _render_acc,
    "bar": _render_bar,
    "groupChr": _render_groupchr,
    "m": _render_matrix,
    "eqArr": _render_eqarr,
    "box": _render_box,
    "borderBox": _render_borderbox,
    "phant": _render_phant,
}


# Direct math fields consumed by each structural renderer.  The counts mirror
# the .find(name) / filtered iteration in the handlers above; any further
# child (including a duplicate field or an unknown extension) is unconsumed.
_HANDLER_CONSUMED = {
    "f": {"num": 1, "den": 1},
    "sSup": {"e": 1, "sup": 1},
    "sSub": {"e": 1, "sub": 1},
    "sSubSup": {"e": 1, "sub": 1, "sup": 1},
    "sPre": {"sub": 1, "sup": 1, "e": 1},
    "rad": {"deg": 1, "e": 1},
    "d": {"e": None},
    "nary": {"sub": 1, "sup": 1, "e": 1},
    "func": {"fName": 1, "e": 1},
    "limLow": {"e": 1, "lim": 1},
    "limUpp": {"e": 1, "lim": 1},
    "acc": {"e": 1},
    "bar": {"e": 1},
    "groupChr": {"e": 1},
    "m": {"mr": None},
    "eqArr": {"e": None},
    "box": {"e": 1},
    "borderBox": {"e": 1},
    "phant": {"e": 1},
}


def _render_node(el) -> str:
    """Render any OMML node to its content (no formula boundary brackets)."""
    if el is None or not isinstance(el.tag, str):
        return ""
    ctx = _MATH_RENDER_CTX.get()
    if ctx is None:
        try:
            with _math_render_scope():
                return _render_node(el)
        except RecursionError:
            with _math_render_scope():
                return _drive_math(("node", el))
    cached, hit = _memo_get(ctx.nodes, el)
    if hit:
        return cached
    tag = el.tag
    if tag == MC_ALT:
        rendered = _render_alternate_math(el)
    elif tag == M_R:
        rendered = _render_run(el)
    elif tag == M_T:
        rendered = el.text or ""
    elif not tag.startswith(M_PREFIX):
        # Foreign extension/markup wrappers are transparent for math content;
        # ordinary non-math text inside them is deliberately not harvested.
        rendered = _render_children(el)
    else:
        local = tag.rsplit("}", 1)[1]
        # Properties (fPr, dPr, ctrlPr, mathPr, ...) are layout metadata, never
        # text.
        if local.endswith("Pr"):
            rendered = ""
        else:
            handler = _HANDLERS.get(local)
            if handler is not None:
                # Selection/child expansion and every piece rendered by the
                # probe are memoized for this invocation.  Unconsumed content
                # reuses the handler's effective children rather than making
                # a second selection/expansion pass.
                rendered = handler(el) + _render_unconsumed(
                    el, _HANDLER_CONSUMED[local])
            else:
                # Includes oMath, oMathPara in nested content and every
                # m:e/num/den/sub/sup/unknown extension element: recursively
                # keep content, preserving m:t through foreign wrappers.
                # Property nodes were excluded above.
                rendered = _render_children(el)
    return _memo_put(ctx.nodes, el, rendered)


def _render_omathpara(el) -> str:
    if _MATH_RENDER_CTX.get() is None:
        try:
            with _math_render_scope():
                return _render_omathpara(el)
        except RecursionError:
            with _math_render_scope():
                return _drive_math(("omathpara", el))
    children = _effective_math_children(el)
    pieces = [_render_node(c) for c in children if c.tag == M_OMATH]
    if not pieces:
        return _render_children(el)
    return (r" \\ ".join(pieces)
            + _render_unconsumed(el, {"oMath": None}, children))


def omml_content(el) -> str:
    """Public content renderer: no formula boundary markers are added."""
    if el is None:
        return ""
    try:
        with _math_render_scope():
            if isinstance(el.tag, str) and el.tag == M_OMATHPARA:
                return _render_omathpara(el)
            return _render_node(el)
    except RecursionError:
        # A direct walk is cheap for ordinary trees and preserves the mature
        # helper call policy.  Only exhausted interpreter recursion switches to
        # the same rules on an explicit coroutine stack; no limit is changed.
        if isinstance(el.tag, str) and el.tag == M_OMATHPARA:
            with _math_render_scope():
                return _drive_math(("omathpara", el))
        with _math_render_scope():
            return _drive_math(("node", el))


def linearize_omml(el) -> str:
    """Linearize one m:oMath (inline) or m:oMathPara (display) with brackets."""
    if el is None or not isinstance(el.tag, str):
        return ""
    try:
        with _math_render_scope():
            if el.tag == M_OMATHPARA:
                return DISPLAY_OPEN + _render_omathpara(el) + DISPLAY_CLOSE
            if el.tag == M_OMATH:
                return INLINE_OPEN + _render_node(el) + INLINE_CLOSE
            return _render_node(el)
    except RecursionError:
        with _math_render_scope():
            if el.tag == M_OMATHPARA:
                inner = _drive_math(("omathpara", el))
                return DISPLAY_OPEN + inner + DISPLAY_CLOSE
            if el.tag == M_OMATH:
                return INLINE_OPEN + _drive_math(("node", el)) + INLINE_CLOSE
            return _drive_math(("node", el))


# ------------------------------------------------------- legacy equation OLE
def is_legacy_equation_progid(progid) -> bool:
    """True only for formula-editor OLE ProgID families, never ordinary objects.

    Recognised (case-insensitive): Equation, Equation.*, DSMT4*, MathType* and
    vendor-qualified *.MathType* ProgIDs.  Real samples use Equation.3 and
    Equation.DSMT4.  Excel.Sheet.*, Word.Document.*, Package, Acrobat/Visio/
    Graph objects, embedded objects merely containing 'MathType' in an
    unrelated name, and empty/unknown ProgIDs return False.
    """
    if not isinstance(progid, str):
        return False
    p = progid.strip().lower()
    if not p:
        return False
    if p == "equation" or p.startswith("equation."):
        return True
    if p == "dsmt4" or p.startswith("dsmt4."):
        return True
    if p == "mathtype" or p.startswith("mathtype."):
        return True
    if p.endswith(".mathtype") or ".mathtype." in p:
        return True
    return False


def _object_is_legacy_equation(obj) -> bool:
    for ole in obj.iter(O_OLEOBJECT):
        if is_legacy_equation_progid(ole.get("ProgID")):
            return True
    return False


# ---------------------------------------------------------- mixed paragraph walk
def _math_visibility_content(el) -> str:
    """Unbracketed math content used by every candidate visibility probe."""
    if el.tag == M_OMATHPARA:
        return _render_omathpara(el)
    return _render_node(el)


def _mixed_math_piece(el):
    """Return the bracketed math fragment only when its content is readable."""
    content = _math_visibility_content(el)
    if not content.strip():
        return "", False
    if el.tag == M_OMATHPARA:
        return DISPLAY_OPEN + content + DISPLAY_CLOSE, True
    return INLINE_OPEN + content + INLINE_CLOSE, True


def _preferred_math_branch(alt):
    """Return (text, has_visible_content) for the one readable mc branch.

    Choices are considered in authored order, then Fallback.  A candidate's
    content is decided by the same mixed walk that renders the paragraph, so
    tracked deletions, moveFrom and nested drawing/picture text boxes cannot
    masquerade as host-visible content.  The rendered result is returned to
    the caller rather than walking the chosen branch twice.  Recursion follows
    XML descendants only (a finite tree), including nested AlternateContent.
    If every branch is blank, retain the old first-Choice preference when one
    exists; otherwise Fallback is the only candidate.
    """
    def probe(candidate):
        text, visible, _resolved = _render_children_mixed(candidate)
        return text, bool(visible)

    _, text, readable = _select_alternate_branch(alt, probe)
    return text or "", readable


def _text_piece(child):
    """python-docx Run.text equivalent for one run-content child, or None."""
    tag = child.tag
    if tag == W_T:
        return child.text or ""
    if tag == W_TAB or tag == W_PTAB:
        return "\t"
    if tag == W_CR:
        return "\n"
    if tag == W_BR:
        typ = child.get(W_TYPE) or "textWrapping"
        return "\n" if typ == "textWrapping" else ""
    if tag == W_NOBREAKHYPHEN:
        return "-"
    return None


def _render_children_mixed(node):
    """Return (text, visible, resolved_alt) for one paragraph subtree.

    Whitespace is retained in text once a candidate is chosen, but contributes
    no visibility signal. Native math with only whitespace contributes no
    brackets or signal. resolved_alt records that the mixed walk actually met
    AlternateContent, including an all-blank one whose retained whitespace
    must not be replaced by the caller's paragraph fallback.
    """
    if _MATH_RENDER_CTX.get() is None:
        # One memo scope covers the outer paragraph/run walk, selection probes
        # and the final math rendering/piece render.  It is reset on return.
        try:
            with _math_render_scope():
                return _render_children_mixed(node)
        except RecursionError:
            with _math_render_scope():
                return _drive_math(("mixed", node))
    parts = []
    visible = False
    resolved = False
    for child in node:
        tag = child.tag
        if not isinstance(tag, str):
            continue
        piece = _text_piece(child)
        if piece is not None:
            parts.append(piece)
            if piece.strip():
                visible = True
            continue
        if tag in _W_CONTAINERS:
            text, hit, child_resolved = _render_children_mixed(child)
            parts.append(text)
            visible = visible or hit
            resolved = resolved or child_resolved
        elif tag == W_SDT:
            content = child.find(W_SDT_CONTENT)
            if content is not None:
                text, hit, child_resolved = _render_children_mixed(content)
                parts.append(text)
                visible = visible or hit
                resolved = resolved or child_resolved
        elif tag == MC_ALT:
            # Selection already rendered the winning branch with this same
            # walk.  Visible plain text in a selected branch also requires
            # returning the composed paragraph: caller fallback may not know
            # about AlternateContent at all.
            text, branch_visible = _preferred_math_branch(child)
            parts.append(text)
            resolved = True
            visible = visible or branch_visible
        elif tag == M_OMATH or tag == M_OMATHPARA:
            text, hit = _mixed_math_piece(child)
            if hit:
                parts.append(text)
                visible = True
        elif tag == W_OBJECT:
            if _object_is_legacy_equation(child):
                parts.append(LEGACY_EQUATION_PLACEHOLDER)
                visible = True
        elif tag == O_OLEOBJECT:
            if is_legacy_equation_progid(child.get("ProgID")):
                parts.append(LEGACY_EQUATION_PLACEHOLDER)
                visible = True
    return "".join(parts), visible, resolved


def select_visible_branch(alt):
    """Return the one branch visible to the mixed paragraph/run walk.

    Shared with ``render_paragraph_text``: the probe is the very same mixed
    renderer, so tracked deletions and moveFrom are pruned, native OMML / legacy
    equation placeholders count as content, and text inside a nested drawing or
    VML picture is not mistaken for the host paragraph's own visible content.
    Choice order and fallback follow ``_select_alternate_branch``.
    """
    def probe(candidate):
        text, visible, _resolved = _render_children_mixed(candidate)
        return text, bool(visible)

    branch, _, _ = _select_alternate_branch(alt, probe)
    return branch


def _has_visible_box_content(node) -> bool:
    """Does a text-box MCE candidate carry readable visible content?

    Box discovery starts inside a drawing/picture wrapper, so unlike the host
    paragraph walk it looks through such wrappers to find ``w:txbxContent``.
    Leaf visibility follows the mixed walk: ordinary run text uses
    ``_text_piece`` and the non-blank criterion; a whole tracked deletion or
    moveFrom is pruned; native OMML counts when its unbracketed content is
    non-blank; only a recognised legacy equation object is a content marker.
    Nested AlternateContent uses the same deterministic selection.  The walk is
    scheduled iteratively so arbitrarily nested wrappers/choices do not consume
    the Python call stack; no XML is dropped when that explicit stack grows.
    """
    return bool(_drive_math(("box_visible", node)))


def _select_box_alternate(alt):
    return _drive_math(("select_box_alternate", alt))


def select_textbox_branch(alt):
    """Return the one branch whose text-box content is visible/readable.

    Same Choice/fallback rule as formula and paragraph selection.  This probe
    is for box discovery (the candidate is itself a drawing/VML wrapper); the
    paragraph/run inventory uses ``select_visible_branch`` so nested box text
    does not count as its host paragraph's text.
    """
    branch, _ = _select_box_alternate(alt)
    return branch


def _has_native_math_signal(node) -> bool:
    """True if native OMML occurs at or below *node* in any wrapper."""
    return (any(True for _ in node.iter(M_OMATH))
            or any(True for _ in node.iter(M_OMATHPARA)))


def _has_math_or_legacy_signal(p_el) -> bool:
    if _has_native_math_signal(p_el):
        return True
    for ole in p_el.iter(O_OLEOBJECT):
        if is_legacy_equation_progid(ole.get("ProgID")):
            return True
    return False


def _has_alternate_content_signal(p_el) -> bool:
    """True when the paragraph contains an mc:AlternateContent to resolve."""
    return any(True for _ in p_el.iter(MC_ALT))


def render_paragraph_text(p_el, fallback_text: str = "") -> str:
    """Merge a paragraph's own visible text, OMML and legacy placeholders.

    fallback_text is what the caller's legacy paragraph accessor returned
    (python-docx Paragraph.text).  It is returned unchanged for plain paragraphs
    without OMML/formula OLE or mc:AlternateContent, preserving old output and
    old semantics for hyperlinks, wrappers, ordinary embedded objects and plain
    documents.  AlternateContent is a walk signal by itself: python-docx skips
    both plain w:r/w:t branches, so a paragraph whose only special content is a
    Choice/Fallback pair must enter the same mixed walk used by run inventory;
    otherwise a selected plain-text branch is lost from the paragraph APIs.
    """
    if p_el is None or not (_has_math_or_legacy_signal(p_el)
                            or _has_alternate_content_signal(p_el)):
        return fallback_text
    text, used, resolved = _render_children_mixed(p_el)
    if used or resolved:
        return text
    return fallback_text


def render_run_text(r_el, fallback_text: str = "") -> str:
    """Rebuild the selected visible text owned by one ``w:r``.

    A run with neither ``mc:AlternateContent`` nor native OMML (``m:oMath`` /
    ``m:oMathPara`` at any depth in a run wrapper) keeps python-docx
    ``Run.text`` (passed as *fallback_text*) unchanged.  Alternate runs compose
    ordinary text/tab/break children and their selected branch with the same
    mixed walk used for paragraphs.  Native math runs also enter that walk,
    including through inline wrappers, and follow its bracketed convention.
    This changes only reported text: the original run element, its formatting
    and its order in the paragraph stay untouched.  Drawing/field/object
    children are not turned into paragraph text by this signal.
    """
    if r_el is None:
        return fallback_text
    if not (_has_alternate_content_signal(r_el)
            or _has_native_math_signal(r_el)):
        return fallback_text
    text, _visible, _resolved = _render_children_mixed(r_el)
    return text


def _iter_op(request):
    """Generator operations suspended by the non-recursive math scheduler."""
    op = request[0]
    ctx = _MATH_RENDER_CTX.get()
    if op == "node":
        el = request[1]
        if el is None or not isinstance(el.tag, str):
            return ""
        cached, hit = _memo_get(ctx.nodes, el)
        if hit:
            return cached
        tag = el.tag
        if tag == MC_ALT:
            branch, text, _readable = yield ("select_math", el)
            rendered = text or ""
        elif tag == M_R:
            rendered = yield ("run", el)
        elif tag == M_T:
            rendered = el.text or ""
        elif not tag.startswith(M_PREFIX):
            rendered = yield ("children", el)
        else:
            local = tag.rsplit("}", 1)[1]
            if local.endswith("Pr"):
                rendered = ""
            elif local in _HANDLERS:
                head = yield ("handler", el, local)
                tail = yield ("unconsumed", el,
                              _HANDLER_CONSUMED[local], None)
                rendered = head + tail
            else:
                rendered = yield ("children", el)
        return _memo_put(ctx.nodes, el, rendered)

    if op == "children":
        el = request[1]
        out = []
        for child in el:
            if isinstance(child.tag, str):
                out.append((yield ("node", child)))
        return "".join(out)

    if op == "run":
        el = request[1]
        if el.tag == MC_ALT:
            branch, text, _readable = yield ("select_math", el)
            return text or ""
        out = []
        for child in el:
            tag = child.tag
            if not isinstance(tag, str):
                continue
            if tag == M_T:
                out.append(child.text or "")
                continue
            if tag.startswith(M_PREFIX) and \
                    tag[len(M_PREFIX):].endswith("Pr"):
                continue
            out.append((yield ("run", child)))
        return "".join(out)

    if op == "select_math":
        alt = request[1]
        cached, hit = _memo_get(ctx.selections, alt)
        if hit:
            return cached
        selected = yield ("select", "math", alt)
        return _memo_put(ctx.selections, alt, selected)

    if op == "select":
        kind = request[1]
        alt = request[2]
        choices, fallback = _alternate_candidates(alt)
        first = None
        for choice in choices:
            if kind == "math":
                payload = yield ("children", choice)
                readable = bool(payload.strip())
            elif kind == "mixed":
                payload, visible, _resolved = yield ("mixed", choice)
                readable = bool(visible)
            else:
                payload = yield ("box_visible", choice)
                readable = bool(payload)
            if readable:
                return choice, payload, True
            if first is None:
                first = (choice, payload)
        if fallback is not None:
            if kind == "math":
                payload = yield ("children", fallback)
                readable = bool(payload.strip())
            elif kind == "mixed":
                payload, visible, _resolved = yield ("mixed", fallback)
                readable = bool(visible)
            else:
                payload = yield ("box_visible", fallback)
                readable = bool(payload)
            if readable:
                return fallback, payload, True
            if first is not None:
                return first[0], first[1], False
            return fallback, payload, False
        if first is not None:
            return first[0], first[1], False
        return None, None, False

    if op == "expand":
        container = request[1]
        cached, hit = _memo_get(ctx.expansions, container)
        if hit:
            return cached
        pieces = []
        for child in container:
            tag = child.tag
            if not isinstance(tag, str):
                continue
            if tag == MC_ALT:
                branch, _text, _readable = yield ("select_math", child)
                if branch is not None:
                    extra = yield ("expand", branch)
                    pieces.extend(extra)
                continue
            if tag.startswith(M_PREFIX):
                local = tag[len(M_PREFIX):]
                if local.endswith("Pr") or local in _M_ATOMIC_NAMES:
                    pieces.append(child)
                else:
                    extra = yield ("expand", child)
                    pieces.extend(extra)
                continue
            extra = yield ("expand", child)
            pieces.extend(extra)
        return _memo_put(ctx.expansions, container, pieces)

    if op == "effective":
        el = request[1]
        cached, hit = _memo_get(ctx.effective, el)
        if hit:
            return cached
        pieces = []
        for child in el:
            tag = child.tag
            if not isinstance(tag, str):
                continue
            if tag == MC_ALT:
                branch, _text, _readable = yield ("select_math", child)
                if branch is not None:
                    extra = yield ("expand", branch)
                    pieces.extend(extra)
                continue
            if tag.startswith(M_PREFIX):
                local = tag[len(M_PREFIX):]
                if local.endswith("Pr") or local in _M_ATOMIC_NAMES:
                    pieces.append(child)
                    continue
            if any(True for _ in child.iter(MC_ALT)):
                extra = yield ("expand", child)
                pieces.extend(extra)
            else:
                pieces.append(child)
        return _memo_put(ctx.effective, el, pieces)

    if op == "unconsumed":
        el, consumed, children = request[1], request[2], request[3]
        if children is None:
            children = yield ("effective", el)
        remaining = dict(consumed)
        pieces = []
        for child in children:
            tag = child.tag
            if not isinstance(tag, str):
                continue
            if tag.startswith(M_PREFIX):
                local = tag[len(M_PREFIX):]
                if local.endswith("Pr"):
                    continue
                quota = remaining.get(local, 0)
                if quota is None:
                    continue
                if quota > 0:
                    remaining[local] = quota - 1
                    continue
            pieces.append((yield ("node", child)))
        return "".join(pieces)

    if op == "named":
        el, slot = request[1], request[2]
        wanted = _m(slot)
        children = yield ("effective", el)
        for child in children:
            if child.tag == wanted:
                return (yield ("node", child))
        return None

    if op == "omathpara":
        el = request[1]
        children = yield ("effective", el)
        pieces = []
        for child in children:
            if child.tag == M_OMATH:
                pieces.append((yield ("node", child)))
        if not pieces:
            return (yield ("children", el))
        tail = yield ("unconsumed", el, {"oMath": None}, children)
        return r" \\ ".join(pieces) + tail

    if op == "handler":
        el, local = request[1], request[2]
        if local == "f":
            num = (yield ("named", el, "num")) or ""
            den = (yield ("named", el, "den")) or ""
            return r"\frac{" + num + "}{" + den + "}"
        if local == "sSup":
            base = (yield ("named", el, "e")) or ""
            sup = (yield ("named", el, "sup")) or ""
            return "{" + base + "}^{" + sup + "}"
        if local == "sSub":
            base = (yield ("named", el, "e")) or ""
            sub = (yield ("named", el, "sub")) or ""
            return "{" + base + "}_{" + sub + "}"
        if local == "sSubSup":
            base = (yield ("named", el, "e")) or ""
            sub = (yield ("named", el, "sub")) or ""
            sup = (yield ("named", el, "sup")) or ""
            return "{" + base + "}_{" + sub + "}^{" + sup + "}"
        if local == "sPre":
            sub = (yield ("named", el, "sub")) or ""
            sup = (yield ("named", el, "sup")) or ""
            base = (yield ("named", el, "e")) or ""
            return "{}_{" + sub + "}^{" + sup + "}{" + base + "}"
        if local == "rad":
            pr = el.find(M_RADPR)
            hidden = _on(pr, "degHide")
            deg = (yield ("named", el, "deg")) or ""
            body = (yield ("named", el, "e")) or ""
            if not hidden and deg.strip():
                return r"\sqrt[" + deg + "]{" + body + "}"
            return r"\sqrt{" + body + "}"
        if local == "d":
            pr = el.find(M_DPR)
            beg = _val(pr, "begChr")
            end = _val(pr, "endChr")
            sep = _val(pr, "sepChr")
            if beg is None:
                beg = "("
            if end is None:
                end = ")"
            if sep is None:
                sep = "|"
            children = yield ("effective", el)
            parts = []
            for child in children:
                if child.tag == M_E:
                    parts.append((yield ("node", child)))
            return (r"\left" + _delimiter_char(beg) + sep.join(parts)
                    + r"\right" + _delimiter_char(end))
        if local == "nary":
            pr = el.find(M_NARYPR)
            ch = _val(pr, "chr")
            if ch is None or ch == "":
                ch = "∫"
            op_text = _BIG_OPS.get(ch, ch)
            sub_hidden = _on(pr, "subHide")
            sup_hidden = _on(pr, "supHide")
            lower = (yield ("named", el, "sub")) or ""
            upper = (yield ("named", el, "sup")) or ""
            body = (yield ("named", el, "e")) or ""
            out = [op_text]
            if not sub_hidden and lower.strip():
                out.append("_{" + lower + "}")
            if not sup_hidden and upper.strip():
                out.append("^{" + upper + "}")
            out.append("{" + body + "}")
            return "".join(out)
        if local == "func":
            name = (yield ("named", el, "fName")) or ""
            arg = (yield ("named", el, "e")) or ""
            return name + "(" + arg + ")"
        if local == "limLow":
            base = (yield ("named", el, "e")) or ""
            lim = (yield ("named", el, "lim")) or ""
            return "{" + base + "}_{" + lim + "}"
        if local == "limUpp":
            base = (yield ("named", el, "e")) or ""
            lim = (yield ("named", el, "lim")) or ""
            return "{" + base + "}^{" + lim + "}"
        if local == "acc":
            pr = el.find(M_ACCPR)
            ch = _val(pr, "chr")
            if ch is None:
                ch = "\u0302"
            body = (yield ("named", el, "e")) or ""
            cmd = _ACCENT_COMMANDS.get(ch)
            if cmd:
                return cmd + "{" + body + "}"
            return r"\acc{" + ch + "}{" + body + "}"
        if local == "bar":
            pr = el.find(M_BARPR)
            pos = _val(pr, "pos")
            cmd = r"\underline" if pos == "bot" else r"\overline"
            body = (yield ("named", el, "e")) or ""
            return cmd + "{" + body + "}"
        if local == "groupChr":
            pr = el.find(M_GROUPCHRPR)
            ch = _val(pr, "chr")
            pos = _val(pr, "pos")
            if ch is None:
                ch = "\u23df"
            body = (yield ("named", el, "e")) or ""
            if ch == "\u23de":
                return r"\overbrace{" + body + "}"
            if ch == "\u23df":
                return r"\underbrace{" + body + "}"
            bracket = "[" + pos + "]" if pos else ""
            return (r"\groupChr" + bracket + "{" + ch + "}{"
                    + body + "}")
        if local == "m":
            children = yield ("effective", el)
            rows = []
            for child in children:
                if child.tag != M_MR:
                    continue
                cells = []
                row_children = yield ("effective", child)
                for item in row_children:
                    if item.tag == M_E:
                        cells.append((yield ("node", item)))
                tail = yield ("unconsumed", child, {"e": None}, None)
                rows.append(" & ".join(cells) + tail)
            return r"\matrix{" + r" \\ ".join(rows) + "}"
        if local == "eqArr":
            children = yield ("effective", el)
            rows = []
            for child in children:
                if child.tag == M_E:
                    rows.append((yield ("node", child)))
            return r"\eqarray{" + r" \\ ".join(rows) + "}"
        # box / borderBox / phant all consume their first direct e field.
        body = (yield ("named", el, "e")) or ""
        if local == "box":
            return r"\box{" + body + "}"
        if local == "borderBox":
            return r"\boxed{" + body + "}"
        return r"\phantom{" + body + "}"

    if op == "math_content":
        el = request[1]
        if el.tag == M_OMATHPARA:
            return (yield ("omathpara", el))
        return (yield ("node", el))

    if op == "mixed_piece":
        el = request[1]
        content = yield ("math_content", el)
        if not content.strip():
            return "", False
        if el.tag == M_OMATHPARA:
            return DISPLAY_OPEN + content + DISPLAY_CLOSE, True
        return INLINE_OPEN + content + INLINE_CLOSE, True

    if op == "mixed":
        node = request[1]
        parts = []
        visible = False
        resolved = False
        for child in node:
            tag = child.tag
            if not isinstance(tag, str):
                continue
            piece = _text_piece(child)
            if piece is not None:
                parts.append(piece)
                if piece.strip():
                    visible = True
                continue
            if tag in _W_CONTAINERS:
                text, hit, child_resolved = yield ("mixed", child)
                parts.append(text)
                visible = visible or hit
                resolved = resolved or child_resolved
            elif tag == W_SDT:
                content = child.find(W_SDT_CONTENT)
                if content is not None:
                    text, hit, child_resolved = yield ("mixed", content)
                    parts.append(text)
                    visible = visible or hit
                    resolved = resolved or child_resolved
            elif tag == MC_ALT:
                text, branch_visible = yield ("select_preferred", child)
                parts.append(text)
                resolved = True
                visible = visible or branch_visible
            elif tag == M_OMATH or tag == M_OMATHPARA:
                text, hit = yield ("mixed_piece", child)
                if hit:
                    parts.append(text)
                    visible = True
            elif tag == W_OBJECT:
                if _object_is_legacy_equation(child):
                    parts.append(LEGACY_EQUATION_PLACEHOLDER)
                    visible = True
            elif tag == O_OLEOBJECT:
                if is_legacy_equation_progid(child.get("ProgID")):
                    parts.append(LEGACY_EQUATION_PLACEHOLDER)
                    visible = True
        return "".join(parts), visible, resolved

    if op == "select_preferred":
        alt = request[1]
        _branch, text, readable = yield ("select", "mixed", alt)
        return text or "", readable

    if op == "select_visible_branch":
        alt = request[1]
        branch, _text, _readable = yield ("select", "mixed", alt)
        return branch

    if op == "select_box_alternate":
        alt = request[1]
        branch, _visible, readable = yield ("select", "box", alt)
        return branch, readable

    if op == "box_visible":
        node = request[1]
        for child in node.iterchildren():
            tag = child.tag
            if not isinstance(tag, str) or tag in _W_HIDDEN:
                continue
            piece = _text_piece(child)
            if piece is not None:
                if piece.strip():
                    return True
                continue
            if tag == MC_ALT:
                _branch, readable = yield ("select_box_alternate", child)
                if readable:
                    return True
                continue
            if tag.startswith(M_PREFIX):
                local = tag[len(M_PREFIX):]
                if local.endswith("Pr"):
                    continue
                content = yield ("math_content", child)
                if content.strip():
                    return True
                continue
            if tag == W_OBJECT:
                if _object_is_legacy_equation(child):
                    return True
                continue
            if tag == O_OLEOBJECT:
                if is_legacy_equation_progid(child.get("ProgID")):
                    return True
                continue
            if tag.startswith(W_PREFIX) and \
                    tag[len(W_PREFIX):].endswith("Pr"):
                continue
            if (yield ("box_visible", child)):
                return True
        return False

    raise ValueError("unknown math scheduler operation: %s" % (op,))


def _drive_math(request):
    """Evaluate one text-rendering request on an explicit suspended stack.

    Ordinary trees keep the direct helpers above.  After RecursionError (or
    for text-box probing) the same rules run here without Python recursion.
    The ContextVar memo scope is owned/reset by the public entry point.
    """
    if _MATH_RENDER_CTX.get() is None:
        with _math_render_scope():
            return _drive_math(request)
    stack = []
    gen = _iter_op(request)
    send_value = None
    while True:
        try:
            child_request = gen.send(send_value)
        except StopIteration as done:
            result = done.value
            if not stack:
                return result
            gen = stack.pop()
            send_value = result
        else:
            stack.append(gen)
            gen = _iter_op(child_request)
            send_value = None
