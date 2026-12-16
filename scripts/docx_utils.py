"""Shared OOXML helpers for docx-editing scripts.  One-liner imports everywhere."""
from __future__ import annotations

import os
import random
import re
import shutil
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from xml.etree import ElementTree as ET

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
# Element qualified-name form ({uri}tag) of the *same* namespace: ``W``
# above stays the bare URI (it feeds ``wtag`` and the xmlns registration);
# this is the braced spelling, so both live here and no script re-types
# either one.
W_BRACED = "{" + W + "}"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# Additional namespaces used by drawing/image/relationship scripts
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# Full namespace set for root element fix (ElementTree loses non-w namespaces)
NS = {k: v for k, v in {
    "w": W, "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "r": R,
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "wp14": "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    "wp": WP, "a": A, "pic": PIC,
    "wpc": "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    "o": "urn:schemas-microsoft-com:office:office",
    "m": M, "v": "urn:schemas-microsoft-com:vml",
    "w10": "urn:schemas-microsoft-com:office:word",
    "wpg": "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    "wpi": "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
    "wne": "http://schemas.microsoft.com/office/word/2006/wordml",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "wpsCustomData": "http://www.wps.cn/officeDocument/2013/wpsCustomData",
}.items()}

ROOT_START = (
    '<?xml version="1.0" encoding="UTF-8"?><w:document '
    + ' '.join(f'xmlns:{k}="{v}"' for k, v in NS.items())
    + ' mc:Ignorable="w14 w15 wp14">'
)


# ---- tag helpers -----------------------------------------------------------

def wtag(name: str) -> str:
    """``{W}name``"""
    return f"{{{W}}}{name}"


def mtag(name: str) -> str:
    """``{M}name``"""
    return f"{{{M}}}{name}"


# ---- shared regex ----------------------------------------------------------

LATEX_RESIDUE_RE = re.compile(r"^\\[A-Za-z]+\*?$")


# ---- ElementTree boilerplate -----------------------------------------------

def regw():
    ET.register_namespace("w", W)


def regm():
    ET.register_namespace("m", M)


def register_all() -> None:
    """Register all known OOXML namespace prefixes with ElementTree.

    Call this before parsing or writing any XML in scripts that touch
    drawing (wp/a/pic), relationships (r), math (m), or other non-w
    namespaces.  Prevents ElementTree from generating ``ns1:``, ``ns2:``
    prefixes that break namespace-dependent tools.
    """
    for prefix, uri in NS.items():
        ET.register_namespace(prefix, uri)


def parse(path: str | Path) -> ET.ElementTree:
    return ET.parse(str(path))


# ---- renderer detection ----------------------------------------------------
#
# ``docProps/app.xml`` records the application that **last saved** the package,
# not the one that will render it: Word writes ``Microsoft Office Word``, WPS
# writes ``WPS Office_<version>_<GUID>``, LibreOffice writes
# ``LibreOffice/<version>$<platform> ...``, and python-docx - this chain's only
# writer - copies the template's ``Microsoft Macintosh Word`` through
# untouched, so a freshly built document looks like it came from Word for Mac.
# Every Word/WPS/LO save rewrites the field; python-docx never does, so the
# value goes stale in the *right* direction (a document edited here keeps the
# last real renderer's name).
#
# That makes it usable as "who last touched this", and worthless as "who will
# open it correctly" - see ``docx_validate``'s ``renderer-not-word``, which
# only warns.  The prefixes below are matched case-insensitively and only at
# the start; anything else (Aspose, a hand-edited value, an empty element) is
# ``unknown``, because guessing a family from an unrecognized string would be
# a claim this function cannot back.
_RENDERER_PREFIXES = (
    ("microsoft office word", "word"),
    ("microsoft macintosh word", "word"),   # python-docx template value
    ("wps office", "wps"),
    ("libreoffice", "libreoffice"),
)


def _unknown_renderer() -> dict:
    return {"kind": "unknown", "application": "", "app_version": None}


def renderer_of(path: str | Path) -> dict:
    """Which application last saved *path*, per ``docProps/app.xml``.

    Returns ``{"kind": "word|wps|libreoffice|unknown", "application": str,
    "app_version": str | None}``.  ``application`` is the text found in
    ``<Application>`` (stripped; ``""`` when the element is empty or the part
    is absent); ``app_version`` is ``<AppVersion>`` when present, else
    ``None`` - WPS 12.1 does not write that element at all.

    Never raises.  A missing part, an unreadable archive, a part that is not
    well-formed XML and an empty ``<Application/>`` all answer ``unknown``:
    this feeds a health check, and "I cannot tell" has to stay a sentence in
    the report rather than a traceback that takes the whole report with it.
    """
    try:
        with zipfile.ZipFile(str(path)) as zf:
            raw = zf.read("docProps/app.xml")
    except Exception:  # noqa: BLE001 - a health check must not raise
        return _unknown_renderer()

    try:
        root = ET.fromstring(raw)
    except ET.ParseError:
        return _unknown_renderer()

    application = ""
    app_version = None
    for el in root.iter():
        if not isinstance(el.tag, str):
            continue
        local = el.tag.rsplit("}", 1)[-1]
        if local == "Application" and not application:
            application = (el.text or "").strip()
        elif local == "AppVersion" and app_version is None:
            app_version = (el.text or "").strip() or None

    kind = "unknown"
    if application:
        low = application.lower()
        for prefix, name in _RENDERER_PREFIXES:
            if low.startswith(prefix):
                kind = name
                break
    return {"kind": kind, "application": application, "app_version": app_version}


# ---- metadata fingerprints -------------------------------------------------
#
# python-docx writes the template's identity into every package it saves:
#
#   docProps/core.xml    creator "python-docx", description "generated by
#                        python-docx", empty lastModifiedBy, revision 1, the
#                        2013-12-23T23:15:00Z template stamps, and an empty
#                        <dc:title/>;
#   docProps/app.xml     Application "Microsoft Macintosh Word" and AppVersion
#                        "14.0000" (Word for Mac 2010);
#   thumbnail.jpeg       the template thumbnail (8324 bytes), pulled in by
#                        _rels/.rels Id=rId2, Type .../metadata/thumbnail;
#   [Content_Types].xml  a Default for the jpeg extension that only that
#                        thumbnail uses.
#
# The fingerprint is the *combination*: a hand-written document can carry a
# 2013 stamp legitimately, but no real Word save combines all four families.
#
# docProps/app.xml must never be deleted - python-docx opens the document
# through it and raises KeyError when the part is absent.  It is rewritten in
# place, never dropped.
#
# scrub_metadata defaults, measured against Word 16 itself (P37-B): a real
# Word save writes Application "Microsoft Office Word" and AppVersion
# "16.0000"; it does not invent an author, so an absent author leaves creator
# and lastModifiedBy empty rather than writing "python-docx" back; and it
# stamps created/modified with the current UTC time in W3CDTF form.
CORE_PART = "docProps/core.xml"
APP_PART = "docProps/app.xml"
THUMB_PART = "docProps/thumbnail.jpeg"
RELS_PART = "_rels/.rels"

CORE_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC_NS = "http://purl.org/dc/elements/1.1/"
DCTERMS_NS = "http://purl.org/dc/terms/"
XSI_NS = "http://www.w3.org/2001/XMLSchema-instance"
EXT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"

THUMB_REL_SUFFIX = "/metadata/thumbnail"
TEMPLATE_STAMP = "2013-12-23T23:15:00Z"
ISO_SECONDS = re.compile(r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z$")

# Fixed order: a report is diffable only when the list does not reshuffle
# between runs.
METADATA_MARKER_ORDER = (
    "creator-python-docx",
    "description-python-docx",
    "app-mac-word",
    "appversion-14",
    "timestamp-2013",
    "thumbnail",
    "title-empty",
    "appcounts-zero",
)

METADATA_FIELDS = (
    "creator",
    "last_modified_by",
    "description",
    "title",
    "application",
    "app_version",
    "created",
    "modified",
    "revision",
)

# ---- app.xml zero counts (the fifth metadata fingerprint) -------------------
#
# python-docx's template app.xml claims Words / Characters / Lines /
# Paragraphs / CharactersWithSpaces are all 0 even for a document full of text.
# The distinction that makes this a fingerprint: *absent* means "not known",
# while 0 means "measured, and the document is empty" - a claim that is simply
# false about a file with body text, and one only the template leaves behind
# (P37-B measured a Word 16 save of a comparable document at Words 16 /
# Characters 97 / Paragraphs 1).
#
# scrub_metadata deletes those elements instead of counting anything itself:
# CJK word counting is not verified here, and an invented number would be a
# worse lie than a missing one.  Absent elements are left in place for the same
# reason they are not a lie: no claim, no fingerprint.
APP_COUNT_FIELDS = ("Words", "Characters", "Lines", "Paragraphs",
                    "CharactersWithSpaces")
DOCUMENT_PART = "word/document.xml"
_WT_TEXT_RE = re.compile(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", re.S)

# ---- structure fingerprints (the template "birth certificate") --------------
#
# Beyond core.xml / app.xml, a python-docx save carries three content-independent
# leftovers (P37-B, docs/reports/P37-B-WORD-VERIFY.md):
#
#   word/stylesWithEffects.xml   438,131 B - Word 16 never writes this part and
#                                a Word re-save deletes it; word/styles.xml
#                                travels with it, 8.33x its Word-16 size;
#   customXml/item1.xml + itemProps1.xml + _rels/item1.xml.rels - a new Word
#                                package has none of them, and a Word re-save
#                                will *not* clean them up for you;
#   the template rsid constants and a <w:zoom w:val="bestFit"/> that carries no
#                                w:percent.  The missing attribute is the
#                                fingerprint, not bestFit: Word writes bestFit
#                                together with a percent of its own whenever the
#                                view is "fit to page" (P40-A Word probe,
#                                docs/reports/P40-A-ZOOM-PROBE.md - 180 Word-saved
#                                samples, none of them without w:percent).
#
# structure_fingerprints reports them; detemplate_structure removes them.  Both
# are content-blind by design: nothing here reads the text a reader sees.
STRUCTURE_MARKERS = ("styles-with-effects", "custom-xml", "template-rsid",
                     "zoom-bestfit")
TEMPLATE_RSIDS = ("00034616", "0006063C", "00FC693F", "00B47730")

STYLES_WITH_EFFECTS = "word/stylesWithEffects.xml"
SETTINGS_PART = "word/settings.xml"
DOC_RELS = "word/_rels/document.xml.rels"
CONTENT_TYPES = "[Content_Types].xml"

#: Parts whose rsid values must stay consistent: the body, settings (rsidRoot +
#: the <w:rsid> list) and every header/footer part.
RSID_PART_RE = re.compile(r"^word/(?:document|settings|header\d*|footer\d*)\.xml$")

_REL_RE = re.compile(r"<Relationship\b[^>]*?/>", re.S)
_OVERRIDE_RE = re.compile(r"<Override\b[^>]*?/>", re.S)
_RSID_ATTR_RE = re.compile(r'(\bw:rsid[A-Za-z]*\s*=\s*)(["\'])([0-9A-Fa-f]{8})\2')
_RSID_ELEM_RE = re.compile(
    r'(<w:rsid(?:Root)?\b[^>]*?\bw:val\s*=\s*)(["\'])([0-9A-Fa-f]{8})\2'
)
_ZOOM_RE = re.compile(r"<w:zoom\b([^>]*?)(/?)>", re.S)
_REF_ATTRS = r"(?:id|embed|link|pict|dm|lo|qs|cs)"


def _meta_q(ns: str, local: str) -> str:
    return "{" + ns + "}" + local


def _meta_localname(el) -> str:
    return etree.QName(el).localname


def _meta_child(root, ns: str, local: str):
    """Direct child in *ns* named *local*, or None. Comments are skipped."""
    tag = _meta_q(ns, local)
    for el in root:
        if isinstance(el.tag, str) and el.tag == tag:
            return el
    return None


def _meta_text(el):
    if el is None:
        return None
    return (el.text or "").strip()


def _meta_parse(data: bytes, part: str):
    try:
        return etree.fromstring(data)
    except etree.XMLSyntaxError as exc:
        raise ValueError(part + " is not well-formed XML: " + str(exc)) from None


def _meta_serialize(root) -> bytes:
    return etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )


def _meta_blank_report() -> dict:
    out = {name: None for name in METADATA_FIELDS}
    out["thumbnail"] = False
    out["markers"] = []
    return out


def _meta_body_text(blobs: dict) -> str:
    """Concatenated <w:t> text of word/document.xml ("" when the part is absent).

    Used by the app.xml count check: a count of 0 is only a lie when there is
    something on the page.  String-level on purpose - the part is never
    re-serialised for a read-only question, so a fingerprint report cannot
    accidentally alter the file it is reporting on.
    """
    data = blobs.get(DOCUMENT_PART)
    if not data:
        return ""
    return "".join(_WT_TEXT_RE.findall(data.decode("utf-8", "surrogateescape")))


def _meta_zero_app_counts(root) -> list:
    """The app.xml count elements that claim 0 while a real document has text.

    Returns the local names of the *present* count elements when every present
    one reads 0 (or is empty) - the template shape.  One non-zero value means a
    real writer measured the document, so nothing is returned and nothing is
    touched; no count element at all means "not known", which is not a claim and
    therefore not a fingerprint.
    """
    zero = []
    for local in APP_COUNT_FIELDS:
        el = _meta_child(root, EXT_NS, local)
        if el is None:
            continue
        if (_meta_text(el) or "") not in ("", "0"):
            return []
        zero.append(local)
    return zero


def _metadata_report_from_blobs(blobs: dict, has_thumbnail: bool) -> dict:
    """Fingerprint report for already-read package parts (pure; never raises).

    Shared by metadata_fingerprints (parts read from disk) and the fused
    finalize pipeline (parts it already holds in memory), so the two cannot
    drift apart in what a marker means.
    """
    report = _meta_blank_report()
    report["thumbnail"] = bool(has_thumbnail)
    core_raw = blobs.get(CORE_PART)
    app_raw = blobs.get(APP_PART)
    document_raw = blobs.get(DOCUMENT_PART)

    title_el = None
    if core_raw is not None:
        try:
            core = etree.fromstring(core_raw)
        except etree.XMLSyntaxError:
            core = None
        if core is not None:
            report["creator"] = _meta_text(_meta_child(core, DC_NS, "creator"))
            report["last_modified_by"] = _meta_text(
                _meta_child(core, CORE_NS, "lastModifiedBy"))
            report["description"] = _meta_text(
                _meta_child(core, DC_NS, "description"))
            title_el = _meta_child(core, DC_NS, "title")
            report["title"] = _meta_text(title_el)
            report["created"] = _meta_text(
                _meta_child(core, DCTERMS_NS, "created"))
            report["modified"] = _meta_text(
                _meta_child(core, DCTERMS_NS, "modified"))
            report["revision"] = _meta_text(
                _meta_child(core, CORE_NS, "revision"))

    app_root = None
    if app_raw is not None:
        try:
            app_root = etree.fromstring(app_raw)
        except etree.XMLSyntaxError:
            app_root = None
        if app_root is not None:
            report["application"] = _meta_text(
                _meta_child(app_root, EXT_NS, "Application"))
            report["app_version"] = _meta_text(
                _meta_child(app_root, EXT_NS, "AppVersion"))

    markers = []
    if report["creator"] == "python-docx":
        markers.append("creator-python-docx")
    description = report["description"] or ""
    if "python-docx" in description.lower():
        markers.append("description-python-docx")
    application = report["application"] or ""
    if application.startswith("Microsoft Macintosh Word"):
        markers.append("app-mac-word")
    app_version = report["app_version"] or ""
    if app_version.startswith("14."):
        markers.append("appversion-14")
    if TEMPLATE_STAMP in (report["created"], report["modified"]):
        markers.append("timestamp-2013")
    if report["thumbnail"]:
        markers.append("thumbnail")
    if (title_el is not None and not len(title_el)
            and not (title_el.text or "").strip()):
        markers.append("title-empty")
    if (app_root is not None
            and _meta_body_text({DOCUMENT_PART: document_raw}).strip()
            and _meta_zero_app_counts(app_root)):
        markers.append("appcounts-zero")

    report["markers"] = [m for m in METADATA_MARKER_ORDER if m in markers]
    return report


def metadata_fingerprints(path: str | Path) -> dict:
    """Read the python-docx metadata fingerprint fields of *path*.

    Returns a dict with the nine METADATA_FIELDS (str or None), thumbnail
    (bool) and markers (list, fixed order).  Never raises: an unreadable file,
    a non-zip, or a package missing core.xml / app.xml answers None for the
    fields it cannot read and omits the corresponding markers.  That keeps the
    caller's health report a report instead of a traceback - same rule as
    renderer_of above.
    """
    report = _meta_blank_report()
    try:
        with zipfile.ZipFile(str(path)) as zf:
            names = set(zf.namelist())
            parts = {name: zf.read(name)
                     for name in (CORE_PART, APP_PART, DOCUMENT_PART)
                     if name in names}
            has_thumbnail = THUMB_PART in names
    except Exception:  # noqa: BLE001 - a health check must not raise
        return report
    return _metadata_report_from_blobs(parts, has_thumbnail)


def structure_fingerprints(path: str | Path) -> dict:
    """Read the *structural* python-docx fingerprints of *path* (never raises).

    Same read-only contract as metadata_fingerprints: an unreadable file, a
    non-zip or a package without the parts in question answers empty fields
    instead of raising, because this feeds a health report.

    Returns {"styles_with_effects": bool, "styles_with_effects_bytes": int,
    "custom_xml_parts": [name, ...], "template_rsids": [rsid, ...],
    "rsid_root": str | None, "zoom_best_fit": bool,
    "markers": [STRUCTURE_MARKERS in fixed order, present only]}.
    """
    result = {
        "styles_with_effects": False,
        "styles_with_effects_bytes": 0,
        "custom_xml_parts": [],
        "template_rsids": [],
        "rsid_root": None,
        "zoom_best_fit": False,
        "markers": [],
    }
    try:
        with zipfile.ZipFile(str(path)) as z:
            names = z.namelist()
            blobs = {n: z.read(n) for n in names}
    except Exception:  # noqa: BLE001 - unreadable is a field value, not a crash
        return result

    if STYLES_WITH_EFFECTS in blobs:
        result["styles_with_effects"] = True
        result["styles_with_effects_bytes"] = len(blobs[STYLES_WITH_EFFECTS])

    result["custom_xml_parts"] = sorted(n for n in names
                                        if n.startswith("customXml/"))

    marshal = [n for n in names if RSID_PART_RE.match(n)]
    joined = "\n".join(_pkg_text(blobs[n]) for n in marshal)
    found = set(_rsid_values(joined))
    result["template_rsids"] = [v for v in TEMPLATE_RSIDS if v in found]

    settings_text = _pkg_text(blobs[SETTINGS_PART]) if SETTINGS_PART in blobs else ""
    m = re.search(
        r'<w:rsidRoot\b[^>]*?\bw:val\s*=\s*["\']([0-9A-Fa-f]{8})["\']',
        settings_text)
    if m is None:
        m = re.search(r'\bw:rsidRoot\s*=\s*["\']([0-9A-Fa-f]{8})["\']',
                      settings_text)
    result["rsid_root"] = m.group(1).upper() if m else None

    result["zoom_best_fit"] = _zoom_is_best_fit(settings_text)

    if result["styles_with_effects"]:
        result["markers"].append("styles-with-effects")
    if result["custom_xml_parts"]:
        result["markers"].append("custom-xml")
    if result["template_rsids"]:
        result["markers"].append("template-rsid")
    if result["zoom_best_fit"]:
        result["markers"].append("zoom-bestfit")
    return result


def _meta_utc_now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _meta_check_iso(value: str, field: str) -> str:
    value = value.strip()
    if not ISO_SECONDS.match(value):
        raise ValueError(
            field + " must look like YYYY-MM-DDTHH:MM:SSZ (got " + repr(value) + ")"
        )
    return value


def _meta_scrub_core(data: bytes, *, author, title, created, modified, revision):
    root = _meta_parse(data, CORE_PART)
    if _meta_localname(root) != "coreProperties":
        raise ValueError(CORE_PART + " root is not cp:coreProperties")
    written = {}

    # creator / lastModifiedBy: one optional author for both.  No author means
    # empty elements, never an invented name and never the literal
    # "python-docx" the template shipped with.
    for local, field in (("creator", "creator"),
                         ("lastModifiedBy", "last_modified_by")):
        ns = DC_NS if local == "creator" else CORE_NS
        el = _meta_child(root, ns, local)
        if author is not None:
            if el is None:
                el = etree.SubElement(root, _meta_q(ns, local))
            el.text = author
            written[field] = author
        elif el is not None:
            el.text = None
            written[field] = ""

    description = _meta_child(root, DC_NS, "description")
    if description is not None:
        description.text = None
        written["description"] = ""

    title_el = _meta_child(root, DC_NS, "title")
    if title is not None:
        if title_el is None:
            title_el = etree.SubElement(root, _meta_q(DC_NS, "title"))
        title_el.text = title
        written["title"] = title
    elif (title_el is not None and not len(title_el)
          and not (title_el.text or "").strip()):
        # An empty <dc:title/> is itself a template leftover for the checker.
        # No title was requested, so drop the empty element rather than leave
        # a marker behind - the element is optional in the core-properties
        # schema, and a non-empty title is never touched here.
        root.remove(title_el)

    for local, value in (("created", created), ("modified", modified)):
        el = _meta_child(root, DCTERMS_NS, local)
        if el is None:
            el = etree.SubElement(root, _meta_q(DCTERMS_NS, local))
        el.text = value
        el.set(_meta_q(XSI_NS, "type"), "dcterms:W3CDTF")
        written[local] = value

    if revision is not None:
        el = _meta_child(root, CORE_NS, "revision")
        if el is None:
            el = etree.SubElement(root, _meta_q(CORE_NS, "revision"))
        el.text = str(revision)
        written["revision"] = str(revision)

    return _meta_serialize(root), written


def _meta_scrub_app(data: bytes, *, application, app_version, company,
                    drop_zero_counts: bool = False):
    root = _meta_parse(data, APP_PART)
    if _meta_localname(root) != "Properties":
        raise ValueError(APP_PART + " root is not Properties")
    written = {}

    for local, value, field in (
        ("Application", application, "application"),
        ("AppVersion", app_version, "app_version"),
    ):
        el = _meta_child(root, EXT_NS, local)
        if el is None:
            el = etree.SubElement(root, _meta_q(EXT_NS, local))
        el.text = str(value)
        written[field] = str(value)

    if company is not None:
        el = _meta_child(root, EXT_NS, "Company")
        if el is None:
            el = etree.SubElement(root, _meta_q(EXT_NS, "Company"))
        el.text = company
        written["company"] = company

    if drop_zero_counts:
        # The caller already established that the body has text; these elements
        # then say "empty" about a document that is not, so they go.  Deleting
        # is the honest option: absent reads as unknown, and counting here
        # would mean guessing Word's CJK word rules.
        zero = _meta_zero_app_counts(root)
        if zero:
            for local in zero:
                el = _meta_child(root, EXT_NS, local)
                if el is not None:
                    root.remove(el)
            written["app_counts_removed"] = zero

    return _meta_serialize(root), written


def _meta_drop_thumbnail_rel(data: bytes):
    """Remove the thumbnail relationship; None when there was none to remove."""
    root = _meta_parse(data, RELS_PART)
    changed = False
    for rel in list(root):
        if not isinstance(rel.tag, str):
            continue
        if _meta_localname(rel) != "Relationship":
            continue
        rel_type = (rel.get("Type") or "").rstrip("/")
        if rel_type.endswith(THUMB_REL_SUFFIX):
            root.remove(rel)
            changed = True
    if not changed:
        return None
    return _meta_serialize(root)


# ---- package-level string surgery (structure fingerprints) -----------------
#
# These edit parts as strings rather than as lxml trees, which is what lets
# detemplate_structure promise that every part it did not touch comes out
# byte-identical: re-serialising a whole part would reorder attributes and
# requote them even where nothing changed.  _meta_drop_thumbnail_rel above does
# the same job on a tree and stays that way - that part is rewritten wholesale
# anyway and the P37-A tests pin its output.

def _pkg_text(blob: bytes) -> str:
    """Bytes -> str losslessly (the parts edited here are UTF-8 XML)."""
    return blob.decode("utf-8", "surrogateescape")


def _pkg_blob(text: str) -> bytes:
    return text.encode("utf-8", "surrogateescape")


def _pkg_attr(tag: str, name: str) -> str:
    """Read one attribute out of a serialized element (either quote style)."""
    m = re.search(r'\b%s\s*=\s*"([^"]*)"' % re.escape(name), tag)
    if m is None:
        m = re.search(r"\b%s\s*=\s*'([^']*)'" % re.escape(name), tag)
    return m.group(1) if m else ""


def _pkg_rels_entries(xml: str) -> list:
    out = []
    for m in _REL_RE.finditer(xml):
        tag = m.group(0)
        out.append((tag, _pkg_attr(tag, "Id"), _pkg_attr(tag, "Type"),
                    _pkg_attr(tag, "Target")))
    return out


def _pkg_drop_rel_ids(xml: str, ids) -> str:
    if not ids:
        return xml

    def repl(m):
        return "" if _pkg_attr(m.group(0), "Id") in ids else m.group(0)

    return _REL_RE.sub(repl, xml)


def _pkg_drop_override(xml: str, part: str) -> str:
    wanted = "/" + part.lstrip("/")

    def repl(m):
        return "" if _pkg_attr(m.group(0), "PartName") == wanted else m.group(0)

    return _OVERRIDE_RE.sub(repl, xml)


def _pkg_is_referenced(texts, rid: str) -> bool:
    pat = re.compile(r'\br:%s\s*=\s*["\']%s["\']'
                     % (_REF_ATTRS, re.escape(rid)))
    return any(pat.search(t) for t in texts)


def _rsid_values(text: str) -> list:
    vals = [m.group(3).upper() for m in _RSID_ATTR_RE.finditer(text)]
    vals += [m.group(3).upper() for m in _RSID_ELEM_RE.finditer(text)]
    return vals


def _zoom_is_best_fit(settings_text) -> bool:
    """True when a <w:zoom> says bestFit but omits the required w:percent.

    Only the missing attribute is the python-docx fingerprint.  A
    ``<w:zoom w:val="bestFit" w:percent="N"/>`` element is what Word 16 itself
    writes while the view is "fit to page" (P40-A Word probe,
    docs/reports/P40-A-ZOOM-PROBE.md), so that combination is not reported.
    """
    if not settings_text:
        return False
    for m in _ZOOM_RE.finditer(settings_text):
        attrs = m.group(1)
        if not re.search(r'\bw:val\s*=\s*["\']bestFit["\']', attrs):
            continue
        if re.search(r'\bw:percent\s*=\s*["\']\d+["\']', attrs):
            continue  # Word writes bestFit + percent itself: not a fingerprint
        return True
    return False


def _meta_read_package(path: Path):
    with zipfile.ZipFile(str(path)) as zf:
        infos = zf.infolist()
        blobs = {info.filename: zf.read(info.filename) for info in infos}
        return infos, blobs, zf.comment


def _meta_write_package(dest: Path, infos, blobs, comment) -> None:
    tmp_path = None
    try:
        fd, tmp_name = tempfile.mkstemp(
            prefix=dest.name + ".", suffix=".tmp", dir=str(dest.parent)
        )
        os.close(fd)
        tmp_path = Path(tmp_name)
        with zipfile.ZipFile(str(tmp_path), "w") as zout:
            zout.comment = comment
            for info in infos:
                if info.filename not in blobs:
                    continue
                # Reusing the original ZipInfo keeps date_time, compress_type
                # and entry order exactly as they were.
                zout.writestr(info, blobs[info.filename])
        os.replace(str(tmp_path), str(dest))
        tmp_path = None
    except (OSError, zipfile.BadZipFile, ValueError) as exc:
        raise ValueError("could not write " + str(dest) + ": " + str(exc)) from None
    finally:
        if tmp_path is not None:
            try:
                tmp_path.unlink()
            except OSError:
                pass


def _scrub_blobs(src: Path, blobs: dict, *, author=None, last_modified_by=None,
                 title=None, application: str = "Microsoft Office Word",
                 app_version: str = "16.0000", created=None, modified=None,
                 revision=None, company=None, drop_thumbnail: bool = True,
                 drop_zero_app_counts: bool = True):
    """Return (scrubbed_copy, written) for parts already held in memory.

    Pure with respect to *blobs*: the input mapping is never mutated, so a
    caller (the fused finalize pipeline) can still persist the pre-scrub
    state if the scrub refuses.  The report and validation mirror
    scrub_metadata, which is this same helper plus package I/O.
    """
    missing = [part for part in (CORE_PART, APP_PART) if part not in blobs]
    if missing:
        raise ValueError(str(src) + " has no " + ", ".join(missing) + " to scrub")

    now = _meta_utc_now()
    created_value = now if created is None else _meta_check_iso(created, "created")
    modified_value = now if modified is None else _meta_check_iso(modified, "modified")
    if last_modified_by is None and author is not None:
        last_modified_by = author

    out = dict(blobs)
    core_bytes, core_set = _meta_scrub_core(
        out[CORE_PART],
        author=author,
        title=title,
        created=created_value,
        modified=modified_value,
        revision=revision,
    )
    out[CORE_PART] = core_bytes
    written = dict(core_set)
    if last_modified_by is not None and last_modified_by != author:
        # Re-run only the lastModifiedBy element: the helper above writes one
        # author to both fields, and an explicit override must win.
        root = _meta_parse(out[CORE_PART], CORE_PART)
        el = _meta_child(root, CORE_NS, "lastModifiedBy")
        if el is None:
            el = etree.SubElement(root, _meta_q(CORE_NS, "lastModifiedBy"))
        el.text = last_modified_by
        out[CORE_PART] = _meta_serialize(root)
        written["last_modified_by"] = last_modified_by

    app_bytes, app_set = _meta_scrub_app(
        out[APP_PART],
        application=application,
        app_version=app_version,
        company=company,
        drop_zero_counts=(drop_zero_app_counts
                          and bool(_meta_body_text(out).strip())),
    )
    out[APP_PART] = app_bytes
    written.update(app_set)

    if drop_thumbnail:
        out.pop(THUMB_PART, None)
        rels = out.get(RELS_PART)
        if rels is not None:
            rewritten = _meta_drop_thumbnail_rel(rels)
            if rewritten is not None:
                out[RELS_PART] = rewritten

    return out, written


def scrub_metadata(
    path: str | Path,
    out: str | Path | None = None,
    *,
    author: str | None = None,
    last_modified_by: str | None = None,
    title: str | None = None,
    application: str = "Microsoft Office Word",
    app_version: str = "16.0000",
    created: str | None = None,
    modified: str | None = None,
    revision=None,
    company: str | None = None,
    drop_thumbnail: bool = True,
    drop_zero_app_counts: bool = True,
) -> dict:
    """Clear the python-docx fingerprints in *path*.

    out is None for an in-place rewrite (temp file in the same directory, then
    os.replace); otherwise *path* is left untouched.  Returns
    {"path": str, "removed": [marker, ...], "set": {field: value}} where
    removed is "markers present before, absent after".

    Defaults: application "Microsoft Office Word" / app_version "16.0000"
    (what Word 16 itself writes, P37-B); no author leaves creator and
    lastModifiedBy empty; created / modified default to the current UTC time
    in W3CDTF form.  last_modified_by defaults to *author* when author is
    given, and an explicit last_modified_by always wins.

    drop_zero_app_counts: python-docx's app.xml says Words / Characters /
    Lines / Paragraphs / CharactersWithSpaces are 0 for every document it
    writes, including one full of text.  Those elements are deleted (not
    recomputed - see APP_COUNT_FIELDS) whenever the body actually has text.
    A genuinely empty document keeps its zeros: there the count is true.
    """
    src = Path(path)
    if not src.is_file():
        raise ValueError(str(src) + " does not exist or is not a file")
    try:
        infos, blobs, comment = _meta_read_package(src)
    except (OSError, zipfile.BadZipFile) as exc:
        raise ValueError(
            str(src) + " is not a readable .docx (zip) package: " + str(exc)
        ) from None

    missing = [part for part in (CORE_PART, APP_PART) if part not in blobs]
    if missing:
        raise ValueError(str(src) + " has no " + ", ".join(missing) + " to scrub")

    before = metadata_fingerprints(src)
    scrubbed_blobs, written = _scrub_blobs(
        src, blobs,
        author=author,
        last_modified_by=last_modified_by,
        title=title,
        application=application,
        app_version=app_version,
        created=created,
        modified=modified,
        revision=revision,
        company=company,
        drop_thumbnail=drop_thumbnail,
        drop_zero_app_counts=drop_zero_app_counts,
    )

    dest = Path(out) if out is not None else src
    if not dest.parent.exists():
        raise ValueError("output directory does not exist: " + str(dest.parent))
    _meta_write_package(dest, infos, scrubbed_blobs, comment)

    after = metadata_fingerprints(dest)
    removed = [m for m in before["markers"] if m not in after["markers"]]
    return {"path": str(dest), "removed": removed, "set": written}


# ---- detemplate: remove the structural birth certificate --------------------
#
# Every step below edits one part and records what it did, so the report can say
# which parts went and which were rewritten.  "Kept" decisions are reported as
# changed tokens (custom-xml-kept:data) instead of silently doing nothing: a
# caller who asked for a detemplate needs to know when a safety guard fired.

def _detemplate_styles_with_effects(blobs: dict, removed: list,
                                    changed: list) -> None:
    if STYLES_WITH_EFFECTS not in blobs:
        return

    rels_text = _pkg_text(blobs[DOC_RELS]) if DOC_RELS in blobs else ""
    ids = {
        rid
        for _tag, rid, typ, target in _pkg_rels_entries(rels_text)
        if typ.endswith("/stylesWithEffects")
        or target.endswith("stylesWithEffects.xml")
    }
    if not ids and "stylesWithEffects" in rels_text:
        raise ValueError(
            "the relationship to " + STYLES_WITH_EFFECTS + " is not a plain "
            "<Relationship> element; refusing to delete the part and leave a "
            "dangling reference"
        )
    refs = [_pkg_text(blobs[n]) for n in (DOCUMENT_PART, SETTINGS_PART)
            if n in blobs]
    for rid in sorted(ids):
        if _pkg_is_referenced(refs, rid):
            raise ValueError(
                DOCUMENT_PART + " still references relationship " + rid
                + " pointing at " + STYLES_WITH_EFFECTS
                + "; refusing to delete a part that is in use"
            )

    del blobs[STYLES_WITH_EFFECTS]
    removed.append(STYLES_WITH_EFFECTS)

    if ids and DOC_RELS in blobs:
        before = _pkg_text(blobs[DOC_RELS])
        patched = _pkg_drop_rel_ids(before, ids)
        if patched != before:
            blobs[DOC_RELS] = _pkg_blob(patched)
            if DOC_RELS not in changed:
                changed.append(DOC_RELS)
    if CONTENT_TYPES in blobs:
        before = _pkg_text(blobs[CONTENT_TYPES])
        patched = _pkg_drop_override(before, STYLES_WITH_EFFECTS)
        if patched != before:
            blobs[CONTENT_TYPES] = _pkg_blob(patched)
            if CONTENT_TYPES not in changed:
                changed.append(CONTENT_TYPES)


def _custom_xml_payload_in_use(blobs: dict, parts: list) -> str:
    """Return "referenced" / "data" / "" for a customXml store that holds live data.

    A relationship id is not the only way a store stays in use: content controls
    bind by GUID (w:dataBinding / w:storeItemID) and the bibliography store keeps
    its entries as <b:Source> elements.  Deleting either would erase user data
    while every r:id still looked clean.
    """
    item_ids = set()
    for name in parts:
        if "itemProps" in name:
            item_ids.update(
                re.findall(
                    r'ds:itemID\s*=\s*["\'](\{[0-9A-Fa-f-]+\})["\']',
                    _pkg_text(blobs[name]),
                )
            )
    if item_ids:
        for name in blobs:
            if name.startswith("customXml/") or not name.endswith(".xml"):
                continue
            body = _pkg_text(blobs[name])
            if any(item_id in body for item_id in item_ids):
                return "referenced"
    for name in parts:
        if name.endswith(".xml") and not name.endswith(".rels"):
            if re.search(r"<b:Source\b", _pkg_text(blobs[name])):
                return "data"
    return ""


def _detemplate_custom_xml(blobs: dict, removed: list, changed: list) -> None:
    parts = [n for n in blobs if n.startswith("customXml/")]
    if not parts:
        return

    rels_text = _pkg_text(blobs[DOC_RELS]) if DOC_RELS in blobs else ""
    ids = {
        rid
        for _tag, rid, typ, target in _pkg_rels_entries(rels_text)
        if typ.endswith("/customXml") or "customXml/" in target
    }
    refs = [_pkg_text(blobs[n]) for n in (DOCUMENT_PART, SETTINGS_PART)
            if n in blobs]
    if any(_pkg_is_referenced(refs, rid) for rid in sorted(ids)):
        changed.append("custom-xml-kept:referenced")
        return
    in_use = _custom_xml_payload_in_use(blobs, parts)
    if in_use:
        changed.append("custom-xml-kept:" + in_use)
        return
    if not ids:
        # No relationship parsed out, yet some .rels part mentions customXml:
        # deleting the parts would leave a target that no longer exists.
        orphaned = [
            n for n in blobs
            if n.endswith(".rels") and "customXml" in _pkg_text(blobs[n])
        ]
        if orphaned:
            changed.append("custom-xml-kept:unresolved-rels")
            return

    if ids and DOC_RELS in blobs:
        before = _pkg_text(blobs[DOC_RELS])
        patched = _pkg_drop_rel_ids(before, ids)
        if patched != before:
            blobs[DOC_RELS] = _pkg_blob(patched)
            if DOC_RELS not in changed:
                changed.append(DOC_RELS)

    for name in parts:
        del blobs[name]
        removed.append(name)
        if CONTENT_TYPES in blobs:
            before = _pkg_text(blobs[CONTENT_TYPES])
            patched = _pkg_drop_override(before, name)
            if patched != before:
                blobs[CONTENT_TYPES] = _pkg_blob(patched)
                if CONTENT_TYPES not in changed:
                    changed.append(CONTENT_TYPES)


def _detemplate_rsids(blobs: dict, changed: list, seed, do_it: bool) -> int:
    targets = [n for n in blobs if RSID_PART_RE.match(n)]
    texts = {n: _pkg_text(blobs[n]) for n in targets}
    values = sorted({v for t in texts.values() for v in _rsid_values(t)})
    if not do_it or not values:
        return 0

    # Default (unseeded) mode only fires while the template constants survive;
    # otherwise a second run would mint a fresh batch of values every time.
    if seed is None and not (set(values) & set(TEMPLATE_RSIDS)):
        return 0

    rng = random.Random(seed)
    pool = set()
    while len(pool) < len(values):
        pool.add("%08X" % rng.getrandbits(32))
    # Sorted-pool assignment is what makes a seeded re-run a no-op: the first
    # run turns the value set into the pool itself, and pooling again with the
    # same seed reproduces the same sorted list.
    mapping = dict(zip(values, sorted(pool)))

    def swap(m):
        return m.group(1) + m.group(2) + mapping[m.group(3).upper()] + m.group(2)

    for name, before in texts.items():
        after = _RSID_ATTR_RE.sub(swap, before)
        after = _RSID_ELEM_RE.sub(swap, after)
        if after != before:
            blobs[name] = _pkg_blob(after)
            if name not in changed:
                changed.append(name)
    return len(mapping)


def _detemplate_zoom(blobs: dict, changed: list, do_it: bool) -> None:
    if not do_it or SETTINGS_PART not in blobs:
        return
    before = _pkg_text(blobs[SETTINGS_PART])
    touched = 0

    def repl(m):
        nonlocal touched
        attrs = m.group(1)
        if not re.search(r'\bw:val\s*=\s*["\']bestFit["\']', attrs):
            return m.group(0)  # w:val="120" or a bare <w:zoom/>: not ours
        # A percent already present means Word wrote this element itself while
        # the view was "fit to page": <w:zoom w:val="bestFit" w:percent="N"/>
        # is a legal Word 16 spelling (P40-A Word probe,
        # docs/reports/P40-A-ZOOM-PROBE.md), not a python-docx fingerprint, so
        # the element is returned byte-identical.  Only the percent-less form -
        # what python-docx emits, and what fix_zoom would then top up - gets
        # rewritten, to the spelling Word writes when PageFit is None.
        percent = re.search(r'\bw:percent\s*=\s*["\'](\d+)["\']', attrs)
        if percent:
            return m.group(0)   # Word writes bestFit + percent; leave it alone
        touched += 1
        return '<w:zoom w:percent="100"/>'

    after = _ZOOM_RE.sub(repl, before)
    if touched and after != before:
        blobs[SETTINGS_PART] = _pkg_blob(after)
        if SETTINGS_PART not in changed:
            changed.append(SETTINGS_PART)


def _detemplate_apply(blobs: dict, *, drop_styles_with_effects: bool = True,
                      drop_custom_xml: bool = True,
                      normalize_rsids: bool = True,
                      fix_zoom: bool = True, seed=None):
    """Apply the structural cleanup to an in-memory *blobs* mapping.

    Returns (removed, changed, rsids_mapped).  Mutates *blobs* only; every
    refusal (ValueError) is raised before the caller writes anything.  Shared
    by detemplate_structure (which owns the file I/O) and the fused finalize
    pipeline so both apply exactly the same order of edits.
    """
    removed = []
    changed = []
    if drop_styles_with_effects:
        _detemplate_styles_with_effects(blobs, removed, changed)
    if drop_custom_xml:
        _detemplate_custom_xml(blobs, removed, changed)
    mapped = _detemplate_rsids(blobs, changed, seed, normalize_rsids)
    _detemplate_zoom(blobs, changed, fix_zoom)
    return removed, changed, mapped


def detemplate_structure(path: str | Path, out: str | Path | None = None, *,
                         drop_styles_with_effects: bool = True,
                         drop_custom_xml: bool = True,
                         normalize_rsids: bool = True,
                         fix_zoom: bool = True,
                         seed=None) -> dict:
    """Rewrite *path* without the structural python-docx fingerprints.

    out is None for an in-place rewrite (temp file, then os.replace); otherwise
    *path* is left untouched.  Returns {"path", "removed", "changed",
    "rsids_mapped"}.

    What it does, and what it refuses to do:

    * deletes word/stylesWithEffects.xml (and its relationship + content-type
      Override) - but only after checking that no r:id/r:embed/r:link still
      points at it, and it raises ValueError rather than leaving a dangling
      relationship;
    * deletes the customXml store and its itemProps / .rels - unless the store
      is referenced by an r:id, bound by a content control (w:storeItemID) or
      holds real <b:Source> bibliography entries, in which case it is kept and
      the report says why ("custom-xml-kept:data" / ":referenced" /
      ":unresolved-rels");
    * remaps the template rsid constants to pseudo-random values, consistently
      across document.xml / settings.xml / headers and footers, keeping the
      number of attributes and elements the same;
    * rewrites a <w:zoom w:val="bestFit"/> that lacks the schema-required
      w:percent as <w:zoom w:percent="100"/>.  An element that already carries a
      percent is left byte-identical, w:val included: Word 16 writes
      <w:zoom w:val="bestFit" w:percent="N"/> itself whenever the view is
      "fit to page" (P40-A Word probe, docs/reports/P40-A-ZOOM-PROBE.md), so
      the mix is a legitimate Word spelling and only the missing attribute is
      python-docx's.

    Everything it does not edit comes out byte-identical, and zip entry order /
    compression method are preserved (the original ZipInfo is reused).  seed
    makes a re-run a no-op: a seeded second pass reports nothing removed and
    nothing changed, and the bytes are identical.

    Failures raise ValueError (one line) and leave no partial output file.
    """
    src = Path(path)
    dst = Path(out) if out is not None else src

    try:
        infos, blobs, comment = _meta_read_package(src)
    except (OSError, zipfile.BadZipFile, ValueError) as exc:
        raise ValueError(str(src) + " is not a readable .docx package: "
                         + str(exc)) from None

    removed, changed, mapped = _detemplate_apply(
        blobs,
        drop_styles_with_effects=drop_styles_with_effects,
        drop_custom_xml=drop_custom_xml,
        normalize_rsids=normalize_rsids,
        fix_zoom=fix_zoom,
        seed=seed,
    )

    if not removed and not changed:
        if dst != src:
            try:
                shutil.copyfile(src, dst)
            except OSError as exc:
                raise ValueError("could not write " + str(dst) + ": "
                                 + str(exc)) from None
        return {"path": str(dst), "removed": [], "changed": [],
                "rsids_mapped": 0}

    if not dst.parent.exists():
        raise ValueError("output directory does not exist: " + str(dst.parent))
    _meta_write_package(dst, infos, blobs, comment)

    return {"path": str(dst), "removed": removed, "changed": changed,
            "rsids_mapped": mapped}


#: P37-C wrote the two entry points as analyze / detemplate; the shared-module
#: names are the explicit ones, the aliases keep that draft's call sites working.
analyze = structure_fingerprints
detemplate = detemplate_structure


_META_SCRUB_OFF = ("off", "0", "no", "false")


def _meta_switch_on(name: str) -> bool:
    """False only for the explicit off spellings; unset means on."""
    return os.environ.get(name, "").strip().lower() not in _META_SCRUB_OFF


def _meta_error_line(exc: BaseException) -> str:
    """One line for a report: the message with whitespace collapsed."""
    return " ".join(str(exc).split()) or exc.__class__.__name__


# The two public stages finalize_output used to call back to back.  Kept as
# module-level references so the fused path can tell "the real functions" from
# a monkeypatched/replaced one (see finalize_output).
_DETEMPLATE_STAGE = detemplate_structure
_SCRUB_STAGE = scrub_metadata


def _finalize_fused(src: Path, *, created: str | None,
                    modified: str | None) -> dict:
    """One-read/one-write equivalent of detemplate_structure + scrub_metadata.

    finalize_output's detemplate=True path used to run two whole-package RMW
    passes: detemplate read -> edit -> temp-write -> os.replace, then scrub
    read -> edit -> temp-write -> os.replace (plus its fingerprint reports).
    Here the package is read once into memory, detemplate edits a private copy
    (exactly the _detemplate_apply the public function uses), and scrub then
    edits a copy of that post-detemplate state via _scrub_blobs - so scrub
    still sees the final structure - and the result is written with the same
    _meta_write_package (original ZipInfo order/compression/comment, same
    directory temp file, os.replace) exactly once.

    Observable contract preserved from the two-pass chain:
    * return dict shape and keys: scrub report + "scrubbed" + "detemplate";
    * stage order and independence: a refused detemplate leaves the original
      parts for scrub, and a refused/failed scrub still reports detemplate's
      result; if detemplate had changed parts and scrub rejects the package
      before its write, the detemplate-only state is persisted (as the legacy
      chain had already written it before scrub ran).  If the one combined
      write fails, nothing is replaced: scrub reports the write error, and a
      detemplate that actually needed to persist changes reports that same
      error instead of claiming success for bytes not on disk;
    * only the real public functions enable fusion; replacing either with a
      wrapper keeps the legacy sequential calls so instrumentation and its
      failure injection still work.
    * A transient write failure on the single combined write is atomic (old
      package unchanged), unlike the old two-write chain where the first
      replace could land and the second fail; persistent write failure keeps
      the legacy two-error report and leaves the old package unchanged.
    """
    try:
        infos, blobs, comment = _meta_read_package(src)
    except Exception as exc:  # noqa: BLE001 - finalize reports, never raises
        if isinstance(exc, (OSError, zipfile.BadZipFile, ValueError)):
            det_error = _meta_error_line(ValueError(
                str(src) + " is not a readable .docx package: " + str(exc)))
        else:
            det_error = _meta_error_line(exc)
        if not src.is_file():
            scrub_error = _meta_error_line(ValueError(
                str(src) + " does not exist or is not a file"))
        elif isinstance(exc, (OSError, zipfile.BadZipFile)):
            scrub_error = _meta_error_line(ValueError(
                str(src) + " is not a readable .docx (zip) package: "
                + str(exc)))
        else:
            scrub_error = _meta_error_line(exc)
        return {"scrubbed": False, "error": scrub_error,
                "detemplate": {"error": det_error}}

    extra = {}
    det_changed = False
    try:
        trial = dict(blobs)
        removed, changed, mapped = _detemplate_apply(trial)
    except Exception as exc:  # noqa: BLE001 - reported in "detemplate"
        extra["detemplate"] = {"error": _meta_error_line(exc)}
        current = blobs
    else:
        current = trial
        det_changed = bool(removed or changed)
        extra["detemplate"] = {"removed": removed, "changed": changed,
                               "rsids_mapped": mapped}

    try:
        before = _metadata_report_from_blobs(current, THUMB_PART in current)
        scrubbed_blobs, written = _scrub_blobs(
            src, current, created=created, modified=modified)
    except Exception as exc:  # noqa: BLE001 - reported in "error"
        if det_changed:
            # The legacy detemplate had already replaced the file before
            # scrub ran; keep that state if this write succeeds.
            try:
                _meta_write_package(src, infos, current, comment)
            except Exception as wexc:  # noqa: BLE001
                extra["detemplate"] = {"error": _meta_error_line(wexc)}
        result = {"scrubbed": False, "error": _meta_error_line(exc)}
        result.update(extra)
        return result

    try:
        _meta_write_package(src, infos, scrubbed_blobs, comment)
    except Exception as exc:  # noqa: BLE001 - reported in "error"
        write_error = _meta_error_line(exc)
        if det_changed:
            # The combined write was the first replace.  _meta_write_package
            # cleaned its temp and left the original untouched, so no
            # detemplate bytes landed either: report the same write error for
            # that stage rather than a success for state not on disk.
            extra["detemplate"] = {"error": write_error}
        result = {"scrubbed": False, "error": write_error}
        result.update(extra)
        return result

    after = metadata_fingerprints(src)
    removed_markers = [m for m in before["markers"]
                       if m not in after["markers"]]
    result = {"path": str(src), "removed": removed_markers, "set": written,
              "scrubbed": True}
    result.update(extra)
    return result


def finalize_output(path: str | Path, *, created: str | None = None,
                    modified: str | None = None,
                    detemplate: bool = False) -> dict:
    """Scrub writer fingerprints from a .docx this skill just wrote.

    Every writer here ends in doc.save(...) (or its own zip rewrite), and
    every one of them carries python-docx's template metadata: creator
    "python-docx", "Microsoft Macintosh Word" in app.xml, the 2013 template
    timestamps, an empty <dc:title/>, the thumbnail and Words/Characters/...
    counts of 0 next to real text.  finalize_output is the single call each of
    them makes afterwards, so a delivered file no longer advertises the chain
    that produced it while no script has to re-decide what "clean" means.  It
    is a thin wrapper over scrub_metadata (in place, defaults untouched).

    detemplate=True additionally calls detemplate_structure, which removes the
    *structural* fingerprints (word/stylesWithEffects.xml, the customXml store,
    the template rsid constants, a <w:zoom w:val="bestFit"/> without
    w:percent).  Only docx_create asks for it: the editing CLIs must not
    restructure a document a human is already working on, and removing a part
    from someone else's file is a different decision from building a fresh one.
    Order is detemplate, then scrub - the two touch disjoint parts, but the
    scrub must be last so the fingerprints it reports on describe the file as
    it will ship.  When both passes are enabled (and neither public stage has
    been replaced by a wrapper), the order is executed as one in-memory
    pipeline with a single package read and a single atomic write - see
    _finalize_fused.  detemplate=False and the env downgrades keep the
    single-stage paths unchanged.

    Environment variables:

    * DOCX_META_SCRUB - off / 0 / no / false (case insensitive, surrounding
      whitespace ignored) disables the metadata pass.  When nothing else was
      asked for, the call returns {"scrubbed": False, "skipped": "env"}
      **without touching a byte**.  Unset or any other value means enabled.
    * DOCX_DETEMPLATE - the same off spellings, for the structural pass.  It
      only downgrades a detemplate=True request; it never adds one.
    * DOCX_META_NOW - YYYY-MM-DDTHH:MM:SSZ.  A well-formed value is used for
      created / modified, which makes the output reproducible (tests and byte
      comparisons need that); an explicit keyword argument still wins.  A
      malformed value is ignored and the current UTC time is used instead - a
      typo must not fail a write.

    Returns the scrub_metadata dict plus "scrubbed": True.  When detemplate was
    requested the return also carries "detemplate": {"removed", "changed",
    "rsids_mapped"} (or {"error": ...}) - an added key, never a changed one.

    Exceptions are swallowed **on purpose**: by the time this runs the document
    on disk is already the deliverable, so the cleanup is an improvement, not
    the product.  The failure is still visible to the caller in the returned
    "error" / "detemplate" -> "error" string, but it must never flip a
    successful write into a failed run (exit code / JSON ok) - and keeping the
    try/except here is also what stops the same lines being copied to fifteen
    save points.  The two passes fail independently: a detemplate that refuses
    still allows the metadata scrub to run.
    """
    scrub_on = _meta_switch_on("DOCX_META_SCRUB")
    det_on = detemplate and _meta_switch_on("DOCX_DETEMPLATE")
    if not scrub_on and not det_on:
        return {"scrubbed": False, "skipped": "env"}

    if (det_on and scrub_on
            and detemplate_structure is _DETEMPLATE_STAGE
            and scrub_metadata is _SCRUB_STAGE):
        pinned = (os.environ.get("DOCX_META_NOW") or "").strip()
        if pinned and ISO_SECONDS.match(pinned):
            if created is None:
                created = pinned
            if modified is None:
                modified = pinned
        try:
            src = Path(path)
        except Exception as exc:  # noqa: BLE001 - see the docstring above
            line = _meta_error_line(exc)
            return {"scrubbed": False, "error": line,
                    "detemplate": {"error": line}}
        return _finalize_fused(src, created=created, modified=modified)

    extra = {}
    if det_on:
        try:
            det = detemplate_structure(path)
        except Exception as exc:  # noqa: BLE001 - see the docstring above
            extra["detemplate"] = {"error": _meta_error_line(exc)}
        else:
            extra["detemplate"] = {"removed": det["removed"],
                                   "changed": det["changed"],
                                   "rsids_mapped": det["rsids_mapped"]}

    if not scrub_on:
        result = {"scrubbed": False, "skipped": "env"}
        result.update(extra)
        return result

    pinned = (os.environ.get("DOCX_META_NOW") or "").strip()
    if pinned and ISO_SECONDS.match(pinned):
        if created is None:
            created = pinned
        if modified is None:
            modified = pinned

    try:
        result = scrub_metadata(path, created=created, modified=modified)
    except Exception as exc:  # noqa: BLE001 - see the docstring above
        result = {"scrubbed": False, "error": _meta_error_line(exc)}
        result.update(extra)
        return result
    result = dict(result)
    result["scrubbed"] = True
    result.update(extra)
    return result


def write(tree: ET.ElementTree, path: str | Path) -> None:
    """Serialize *tree* with correct OOXML prefixes and a valid root tag.

    ElementTree drops declarations for namespaces no element happens to use,
    while leaving attributes such as ``mc:Ignorable="w14 wp14"`` intact. Word
    rejects a part whose ``mc:Ignorable`` names an undeclared prefix, so every
    touched part is repaired after serialization.
    """
    register_all()
    tree.write(str(path), xml_declaration=True, encoding="UTF-8")
    fix_root_any(Path(path))


def fix_root_any(path: Path) -> None:
    """Repair the root element of any OOXML part (document, styles, header...).

    ``fix_root`` only knows how to rewrite ``<w:document>``; this generalisation
    works for ``<w:styles>``, ``<w:ftr>``, ``<w:hdr>`` and friends, which the
    template/comment/revision scripts also serialize.  It restores every
    declaration in ``NS``, keeps any extra ones the part already had, and
    rewrites ``mc:Ignorable`` to list only prefixes that are now declared.
    """
    raw = path.read_text(encoding="utf-8")
    start = raw.find("<", raw.find("?>") + 2 if "?>" in raw else 0)
    if start == -1:
        return
    end = raw.find(">", start)
    if end == -1:
        return
    root_tag = raw[start:end + 1]
    if root_tag.endswith("/>") or "xmlns" in root_tag and "<w:" not in root_tag:
        pass
    existing_ns = dict(_XMLNS_RE.findall(root_tag))

    merged = dict(existing_ns)
    for prefix, uri in NS.items():
        merged[prefix] = uri

    ignorable = " ".join(k for k in merged if k not in ("w", "r", "mc"))

    # Drop every xmlns declaration we are about to re-emit, then append the
    # full set, so nothing is declared twice.
    stripped = _XMLNS_RE.sub("", root_tag)
    stripped = _re.sub(r'\s+', " ", stripped)
    stripped = _re.sub(r'\s+mc:Ignorable="[^"]*"', "", stripped)
    stripped = _re.sub(r'\s+>', ">", stripped)
    head = stripped[:-1].rstrip()
    if head.endswith("/"):
        head = head[:-1].rstrip()
    new_root = (head + " "
                + " ".join(f'xmlns:{k}="{v}"' for k, v in merged.items())
                + f' mc:Ignorable="{ignorable}">')

    body = raw[end + 1:]
    path.write_text(new_root + body, encoding="utf-8")


# ---- shared utilities ------------------------------------------------------

def insert_near(body: ET.Element, marker: str | None, position: str,
                *paras: ET.Element) -> bool:
    """Insert *paras* near the paragraph whose text contains *marker*.

    Searches inside ``<w:body>`` and all ``<w:tc>`` elements. Falls back to
    inserting before ``<w:sectPr>``.

    Returns True when the marker was found and the paragraphs landed next to it,
    False when the fallback was used. Callers that were told to anchor on a
    marker should treat False as an error rather than silently accepting a
    formula that ended up at the end of the document.
    """
    if marker:
        containers = [body] + list(body.iter(wtag("tc")))
        for container in containers:
            children = list(container)
            for i, c in enumerate(children):
                if c.tag != wtag("p"):
                    continue
                if marker in "".join(t.text or "" for t in c.iter(wtag("t"))):
                    at = i + 1 if position == "after" else i
                    for j, p in enumerate(paras):
                        container.insert(at + j, p)
                    return True
    # fallback
    children = list(body)
    idx = next((i for i, c in enumerate(children) if c.tag == wtag("sectPr")), len(children))
    for j, p in enumerate(paras):
        body.insert(idx + j, p)
    return False


def next_bm_id(root: ET.Element) -> int:
    """Smallest unused bookmark id."""
    used = set()
    for bm in root.iter(wtag("bookmarkStart")):
        try:
            used.add(int(bm.get(wtag("id"), "0")))
        except ValueError:
            pass
    n = 0
    while n in used:
        n += 1
    return n


# ---- schema-ordered child insertion ----------------------------------------

# OOXML complex types are xsd:sequence — children MUST appear in this exact
# order or the whole document fails XSD validation ("element not expected").
# Source: schemas/ISO-IEC29500-4_2016/wml.xsd, verified 2026-10-27.
TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual",
               "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc",
               "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout",
               "tblCellMar", "tblLook", "tblCaption", "tblDescription"]

TRPR_ORDER = ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore",
              "wAfter", "cantSplit", "trHeight", "tblHeader", "tblCellSpacing",
              "jc", "hidden"]

TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders",
              "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign",
              "hideMark", "headers"]

PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
             "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
             "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
             "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
             "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
             "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
             "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
             "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"]

_ORDER_MAP = {
    "tblPr": TBLPR_ORDER, "trPr": TRPR_ORDER, "tcPr": TCPR_ORDER,
    "pPr": PPR_ORDER,
}


def insert_ordered(parent: ET.Element, child: ET.Element,
                   order: list[str] | str | None = None) -> ET.Element:
    """Insert *child* into *parent* at the position the OOXML schema requires.

    ``order`` may be an explicit list, a parent tag name (looked up in
    ``_ORDER_MAP``), or None (inferred from *parent*'s local tag).

    Replaces an existing same-name child instead of adding a duplicate —
    xsd:sequence allows each child at most once in these complex types, and a
    duplicate surfaces as "element not expected" during validation.

    Returns the element actually present in the tree (existing or new).
    """
    if order is None or isinstance(order, str):
        parent_tag = (order if isinstance(order, str)
                      else parent.tag.split("}")[-1])
        order = _ORDER_MAP.get(parent_tag)
    if not order:
        parent.append(child)
        return child

    name = child.tag.split("}")[-1]
    if name not in order:
        parent.append(child)
        return child

    existing = parent.find(child.tag)
    if existing is not None:
        # keep the schema-unique element but let the caller's attributes win
        for k, v in child.attrib.items():
            existing.set(k, v)
        return existing

    want = order.index(name)
    insert_at = len(parent)
    for i, sibling in enumerate(parent):
        stag = sibling.tag.split("}")[-1]
        if stag in order and order.index(stag) > want:
            insert_at = i
            break
    parent.insert(insert_at, child)
    return child


def set_w_val(parent: ET.Element, name: str, val: str,
              order: list[str] | str | None = None) -> ET.Element:
    """Create-or-update ``<w:name w:val="val"/>`` inside *parent*, schema-ordered."""
    el = parent.find(wtag(name))
    if el is None:
        el = ET.Element(wtag(name))
        insert_ordered(parent, el, order)
    el.set(wtag("val"), str(val))
    return el


def fix_child_order(parent: ET.Element, order: list[str] | str | None = None) -> int:
    """Re-sort an existing element's children into schema order.

    Returns the number of children moved.  Use this on elements written by
    hand-appended XML (python-docx's ``append`` puts things at the end).
    """
    if order is None or isinstance(order, str):
        parent_tag = (order if isinstance(order, str)
                      else parent.tag.split("}")[-1])
        order = _ORDER_MAP.get(parent_tag)
    if not order:
        return 0
    kids = list(parent)
    ranked = [k for k in kids if k.tag.split("}")[-1] in order]
    if len(ranked) < 2:
        return 0
    wanted = sorted(ranked, key=lambda k: order.index(k.tag.split("}")[-1]))
    if wanted == ranked:
        return 0
    # position of the first ordered child currently in the tree
    kids_now = list(parent)
    start = min(i for i, k in enumerate(kids_now) if k in ranked)
    for k in ranked:
        parent.remove(k)
    # re-insert the block starting at the same index (ElementTree is index-based)
    for offset, k in enumerate(wanted):
        parent.insert(start + offset, k)
    return len(wanted)


def cm_to_dxa(cm: float) -> int:
    """Centimetres → twentieths of a point (w:w / w:dw unit)."""
    return int(round(cm / 2.54 * 1440))


# ---- run / paragraph builders ----------------------------------------------

def mkrun(text: str, *,
          font: str | dict | None = None,
          size: int | None = None,
          bold: bool = False,
          color: str | None = None,
          vert: str | None = None) -> ET.Element:
    """Create ``<w:r><w:rPr>…</w:rPr><w:t>text</w:t></w:r>``."""
    r = ET.Element(wtag("r"))
    rpr = ET.Element(wtag("rPr"))
    if font:
        rf = ET.Element(wtag("rFonts"))
        if isinstance(font, str):
            for a in ("ascii", "hAnsi", "eastAsia", "cs"):
                rf.set(wtag(a), font)
        else:
            for a, v in font.items():
                rf.set(wtag(a), v)
        rpr.append(rf)
    if size:
        for tagn in ("sz", "szCs"):
            e = ET.Element(wtag(tagn))
            e.set(wtag("val"), str(size))
            rpr.append(e)
    if bold:
        for tagn in ("b", "bCs"):
            rpr.append(ET.Element(wtag(tagn)))
    if color:
        c = ET.Element(wtag("color"))
        c.set(wtag("val"), color.lstrip("#"))
        rpr.append(c)
    if vert:
        v = ET.Element(wtag("vertAlign"))
        v.set(wtag("val"), vert)
        rpr.append(v)
    if len(rpr) > 0:
        r.append(rpr)
    t = ET.Element(wtag("t"))
    t.text = text
    if text and (text[0] == " " or text[-1] == " "):
        t.set(XML_SPACE, "preserve")
    r.append(t)
    return r


def mkpara(*children: ET.Element,
           align: str | None = None,
           spacing: dict | None = None,
           indent: dict | None = None) -> ET.Element:
    """Create ``<w:p>`` with optional ``<w:pPr>``."""
    p = ET.Element(wtag("p"))
    ppr = ET.Element(wtag("pPr"))
    if align:
        jc = ET.Element(wtag("jc"))
        jc.set(wtag("val"), align)
        ppr.append(jc)
    if spacing:
        sp = ET.Element(wtag("spacing"))
        for k, v in spacing.items():
            sp.set(wtag(k), str(v))
        ppr.append(sp)
    if indent:
        ind = ET.Element(wtag("ind"))
        for k, v in indent.items():
            ind.set(wtag(k), str(v))
        ppr.append(ind)
    if len(ppr) > 0:
        p.insert(0, ppr)
    for c in children:
        p.append(c)
    return p


def mkbookmark(name: str, bid: int) -> tuple[ET.Element, ET.Element]:
    """Return ``(bookmarkStart, bookmarkEnd)`` pair."""
    s = ET.Element(wtag("bookmarkStart"))
    s.set(wtag("id"), str(bid))
    s.set(wtag("name"), name)
    e = ET.Element(wtag("bookmarkEnd"))
    e.set(wtag("id"), str(bid))
    return s, e


# ---- namespace fix ---------------------------------------------------------

# Pre-compiled regex for fix_root (avoids re-parsing on every call)
import re as _re  # noqa: E402
_XMLNS_RE = _re.compile(r'xmlns:(\w+)="([^"]*)"')
_NSN_COLON_RE = _re.compile(r'\b(ns\d+):')


def _check_ns_in_body(body: str) -> bool:
    """Fast check: does *body* contain any ``nsN:`` auto-generated prefix?"""
    # Look for "ns" followed by digit(s) followed by ":" — a quick substring
    # scan is 10-50× cheaper than a full regex findall.
    idx = body.find("ns")
    while idx != -1:
        j = idx + 2
        while j < len(body) and body[j].isdigit():
            j += 1
        if j > idx + 2 and j < len(body) and body[j] == ":":
            return True
        idx = body.find("ns", j)
    return False


def fix_root(path: Path) -> None:
    """Ensure the root element declares all known namespaces and ``mc:Ignorable``.

    ``write()`` already calls ``register_all()``, so ElementTree uses correct
    prefixes.  However it may still drop declarations for namespaces that
    aren't used in the tree.  This function restores the full set from ``NS``,
    preserving any extra declarations found in the current root (e.g. WPS
    custom namespaces).  Call this after ``write()`` on ``document.xml``.

    Performance: the expensive body-wide regex scan for auto-generated
    ``nsN:`` prefixes is only run when a fast substring check first detects
    their presence (which is rare when ``register_all()`` is called before
    ``write()``).
    """
    raw = path.read_text(encoding="utf-8")
    start = raw.find("<w:document")
    end = raw.find(">", start)
    if start == -1 or end == -1:
        return

    # --- 1. Fix root tag: merge existing + NS declarations ------------------
    existing_ns = dict(_XMLNS_RE.findall(raw[start:end]))

    merged = {}
    for prefix, uri in existing_ns.items():
        merged[prefix] = uri
    for prefix, uri in NS.items():
        merged[prefix] = uri   # our known URIs take precedence

    ignorable = " ".join(k for k in merged if k != "w")

    new_root = (
        '<?xml version="1.0" encoding="UTF-8"?><w:document '
        + ' '.join(f'xmlns:{k}="{v}"' for k, v in merged.items())
        + f' mc:Ignorable="{ignorable}">'
    )

    body = raw[end + 1:]

    # --- 2. Fix auto-generated nsN: prefixes in child elements ---------------
    # Fast-path: substring scan before expensive regex
    if _check_ns_in_body(body):
        uri_to_prefix = {uri: prefix for prefix, uri in merged.items()}
        # Collect unique nsN: prefixes that need fixing
        prefixes_to_fix = set()
        for m in _NSN_COLON_RE.finditer(body):
            old_prefix = m.group(1)
            old_uri = existing_ns.get(old_prefix)
            if old_uri and old_uri in uri_to_prefix:
                prefixes_to_fix.add(old_prefix)
        # Apply replacements — only in XML tag/attribute context to avoid
        # corrupting text content that happens to contain nsN: literally.
        # Patterns: <ns1:tag, </ns1:tag,  ns1:attr=
        _TAG_PREFIX_RE = _re.compile(r'(</?)(ns\d+)(:\w+)')
        _ATTR_PREFIX_RE = _re.compile(r'\s(ns\d+)(:\w+=)')
        for old_prefix in prefixes_to_fix:
            new_prefix = uri_to_prefix[existing_ns[old_prefix]]
            body = _TAG_PREFIX_RE.sub(
                rf'\g<1>{new_prefix}\g<3>', body)
            body = _ATTR_PREFIX_RE.sub(
                rf' {new_prefix}\g<2>', body)

    path.write_text(new_root + body, encoding="utf-8")


# ---- character classification -----------------------------------------------

def is_cjk(ch: str) -> bool:
    """Return True if *ch* is a CJK (Chinese/Japanese/Korean) character."""
    cp = ord(ch)
    return (0x4E00 <= cp <= 0x9FFF or 0x3400 <= cp <= 0x4DBF or   # CJK Unified
            0x3040 <= cp <= 0x309F or 0x30A0 <= cp <= 0x30FF or   # Hiragana/Katakana
            0xAC00 <= cp <= 0xD7AF or 0xF900 <= cp <= 0xFAFF or   # Hangul / Compat
            0x20000 <= cp <= 0x2A6DF or 0x2F800 <= cp <= 0x2FA1F)  # Ext B / Compat Suppl


# ---- default fonts ---------------------------------------------------------

FONT_TNR = {"ascii": "Times New Roman", "hAnsi": "Times New Roman",
            "eastAsia": "微软雅黑", "cs": "Times New Roman"}

FONT_HEITI = {"ascii": "Times New Roman", "hAnsi": "Times New Roman",
              "eastAsia": "黑体", "cs": "Times New Roman"}

FONT_SONG = {"ascii": "Times New Roman", "hAnsi": "Times New Roman",
             "eastAsia": "宋体", "cs": "Times New Roman"}


if __name__ == "__main__":
    print("docx_utils is a library module, import it:")
    print("    from docx_utils import wtag, parse, write, insert_ordered, FONT_TNR")
    raise SystemExit(0)
