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

from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
O_NS = "urn:schemas-microsoft-com:office:office"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
M_PREFIX = "{" + M_NS + "}"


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
O_OLEOBJECT = "{%s}OLEObject" % O_NS
MC_ALT = "{%s}AlternateContent" % MC_NS
MC_CHOICE = "{%s}Choice" % MC_NS
MC_FALLBACK = "{%s}Fallback" % MC_NS

# Visible inline containers whose children belong to this paragraph.  Tracking
# deletions (w:del / w:moveFrom) and drawings/text boxes are deliberately absent.
_W_CONTAINERS = frozenset(_w(n) for n in (
    "r", "hyperlink", "fldSimple", "ins", "moveTo", "smartTag",
    "customXml", "dir", "bdo"))


# ---------------------------------------------------------------- OMML content
def _render_run(el) -> str:
    """m:r -> m:t in document order, verbatim; math properties excluded."""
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
    return "".join(_render_node(c) for c in el if isinstance(c.tag, str))


def _render_unconsumed(el, consumed: dict) -> str:
    """Render direct children a known handler did not use as structure.

    consumed maps a math local name to how many leading occurrences the
    handler read (None means every direct occurrence).  Math property regions
    are metadata even when the property name is unknown.  Everything else is
    content: an unknown math element recurses normally, and a foreign wrapper
    is transparent for nested math text.  In valid structured OMML the
    consumed counts cover every content child, so this returns an empty
    string and existing rendering is unchanged.
    """
    remaining = dict(consumed)
    pieces = []
    for child in el:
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
    child = el.find(_m(local))
    return None if child is None else _render_node(child)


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
    parts = [_render_node(c) for c in el if c.tag == M_E]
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
    for child in el:
        if child.tag != M_MR:
            continue
        cells = [_render_node(c) for c in child if c.tag == M_E]
        # A cell's unknown extension content belongs to that row (after its
        # recognized cells), not to a new column or to the next matrix row.
        rows.append(" & ".join(cells)
                    + _render_unconsumed(child, {"e": None}))
    return r"\matrix{" + r" \\ ".join(rows) + "}"


def _render_eqarr(el) -> str:
    rows = [_render_node(c) for c in el if c.tag == M_E]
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
    tag = el.tag
    if tag == M_R:
        return _render_run(el)
    if tag == M_T:
        return el.text or ""
    if not tag.startswith(M_PREFIX):
        # Foreign extension/markup wrappers are transparent for math content;
        # ordinary non-math text inside them is deliberately not harvested.
        return _render_children(el)
    local = tag.rsplit("}", 1)[1]
    # Properties (fPr, dPr, ctrlPr, mathPr, ...) are layout metadata, never text.
    if local.endswith("Pr"):
        return ""
    handler = _HANDLERS.get(local)
    if handler is not None:
        return handler(el) + _render_unconsumed(el, _HANDLER_CONSUMED[local])
    # Includes oMath, oMathPara in nested content and every m:e/num/den/sub/sup/
    # unknown extension element: recursively keep content, preserving m:t
    # through foreign wrappers.  Property nodes were excluded above.
    return _render_children(el)


def _render_omathpara(el) -> str:
    pieces = [_render_node(c) for c in el if c.tag == M_OMATH]
    if not pieces:
        return _render_children(el)
    return (r" \\ ".join(pieces)
            + _render_unconsumed(el, {"oMath": None}))


def omml_content(el) -> str:
    """Public content renderer: no formula boundary markers are added."""
    if el is None:
        return ""
    if isinstance(el.tag, str) and el.tag == M_OMATHPARA:
        return _render_omathpara(el)
    return _render_node(el)


def linearize_omml(el) -> str:
    """Linearize one m:oMath (inline) or m:oMathPara (display) with brackets."""
    if el is None or not isinstance(el.tag, str):
        return ""
    if el.tag == M_OMATHPARA:
        return DISPLAY_OPEN + _render_omathpara(el) + DISPLAY_CLOSE
    if el.tag == M_OMATH:
        return INLINE_OPEN + _render_node(el) + INLINE_CLOSE
    return _render_node(el)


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
    choices = []
    fallback = None
    for child in alt.iterchildren():
        if not isinstance(child.tag, str):
            continue
        if child.tag == MC_CHOICE:
            choices.append(child)
        elif child.tag == MC_FALLBACK and fallback is None:
            fallback = child
    first_blank = None
    for choice in choices:
        text, hit = _render_children_mixed(choice)
        if hit or text.strip():
            return text, True
        if first_blank is None:
            first_blank = text
    if fallback is not None:
        text, hit = _render_children_mixed(fallback)
        if hit or text.strip():
            return text, True
        if first_blank is not None:
            return first_blank, False
        return text, False
    if first_blank is not None:
        return first_blank, False
    return "", False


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
    """Return (text, used_signal) for one visible paragraph subtree."""
    parts = []
    used = False
    for child in node:
        tag = child.tag
        if not isinstance(tag, str):
            continue
        piece = _text_piece(child)
        if piece is not None:
            parts.append(piece)
            continue
        if tag in _W_CONTAINERS:
            text, hit = _render_children_mixed(child)
            parts.append(text)
            used = used or hit
        elif tag == W_SDT:
            content = child.find(W_SDT_CONTENT)
            if content is not None:
                text, hit = _render_children_mixed(content)
                parts.append(text)
                used = used or hit
        elif tag == MC_ALT:
            # Selection already rendered the winning branch with this same
            # walk.  Visible plain text in a selected branch also requires
            # returning the composed paragraph: caller fallback may not know
            # about AlternateContent at all.
            text, visible = _preferred_math_branch(child)
            parts.append(text)
            used = used or visible
        elif tag == M_OMATH or tag == M_OMATHPARA:
            parts.append(linearize_omml(child))
            used = True
        elif tag == W_OBJECT:
            if _object_is_legacy_equation(child):
                parts.append(LEGACY_EQUATION_PLACEHOLDER)
                used = True
        elif tag == O_OLEOBJECT:
            if is_legacy_equation_progid(child.get("ProgID")):
                parts.append(LEGACY_EQUATION_PLACEHOLDER)
                used = True
    return "".join(parts), used


def _has_math_or_legacy_signal(p_el) -> bool:
    if p_el.find(".//" + M_OMATH) is not None:
        return True
    if p_el.find(".//" + M_OMATHPARA) is not None:
        return True
    for ole in p_el.iter(O_OLEOBJECT):
        if is_legacy_equation_progid(ole.get("ProgID")):
            return True
    return False


def render_paragraph_text(p_el, fallback_text: str = "") -> str:
    """Merge a paragraph's own visible text, OMML and legacy placeholders.

    fallback_text is what the caller's legacy paragraph accessor returned
    (python-docx Paragraph.text).  It is returned unchanged for every paragraph
    without visible OMML/formula OLE, preserving old output and old semantics
    for hyperlinks, wrappers, ordinary embedded objects and plain documents.
    """
    if p_el is None or not _has_math_or_legacy_signal(p_el):
        return fallback_text
    text, used = _render_children_mixed(p_el)
    if used:
        return text
    return fallback_text
