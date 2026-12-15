# -*- coding: utf-8 -*-
"""P47 regressions for ``fix_zoom``: namespace-aware XML, no duplicate attributes.

Defect (P47 audit, validate #1): the old regex patch only recognised a
double-quoted literal ``w:percent``.  Legal single-quoted or whitespace-padded
spellings were reported as missing and got a *second* attribute appended (XML
not well-formed, yet the CLI exited 0), while an equivalent prefix bound to the
same WordprocessingML namespace was not seen at all and kept missing the
required ``w:percent``.

These tests pin both sides of the contract:

* an existing ``{W}percent`` attribute in any spelling -> untouched;
* a missing one on ``{W}zoom`` -> added exactly once; output reopens in
  python-docx;
* elements / attributes outside the WordprocessingML namespace -> ignored;
* malformed settings XML -> ValueError / CLI exit 1, nothing written.
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree

import docx  # python-docx: the reopen check uses the real library

from _helpers import rewrite_part, run_cli

SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
sys.path.insert(0, str(SCRIPTS))

import docx_utils  # noqa: E402
from fix_zoom import fix_docx, fix_settings_xml  # noqa: E402

W_URI = docx_utils.W
W = docx_utils.W_BRACED
ZOOM_TAG = W + "zoom"
PERCENT_ATTR = W + "percent"
VAL_ATTR = W + "val"


def _settings_w(body: str) -> str:
    return f'<w:settings xmlns:w="{W_URI}">{body}</w:settings>'


def _settings_x(body: str) -> str:
    return f'<x:settings xmlns:x="{W_URI}">{body}</x:settings>'


def _parse(xml: str):
    return etree.fromstring(
        xml.encode("utf-8"),
        etree.XMLParser(resolve_entities=False, no_network=True),
    )


# Every row is (already-has-percent XML, missing-percent XML, original value).
# Covers quote style, whitespace around '=', self-closing vs paired tags and
# prefixes bound to the same namespace URI (including different prefixes on
# the element and on its attributes, and a default namespace).
_CASES = [
    pytest.param(
        _settings_w('<w:zoom w:val="bestFit" w:percent="120"/>'),
        _settings_w('<w:zoom w:val="bestFit"/>'),
        "120",
        id="double-quoted-self-closing",
    ),
    pytest.param(
        _settings_w('<w:zoom w:val="bestFit" w:percent="120"></w:zoom>'),
        _settings_w('<w:zoom w:val="bestFit"></w:zoom>'),
        "120",
        id="double-quoted-paired",
    ),
    pytest.param(
        _settings_w("<w:zoom w:val='bestFit' w:percent='120'/>"),
        _settings_w("<w:zoom w:val='bestFit'/>"),
        "120",
        id="single-quoted-self-closing",
    ),
    pytest.param(
        _settings_w("<w:zoom w:val='bestFit' w:percent='120'></w:zoom>"),
        _settings_w("<w:zoom w:val='bestFit'></w:zoom>"),
        "120",
        id="single-quoted-paired",
    ),
    pytest.param(
        _settings_w('<w:zoom w:val = "bestFit" w:percent = "120" />'),
        _settings_w('<w:zoom w:val = "bestFit" />'),
        "120",
        id="spaced-equals-double-self-closing",
    ),
    pytest.param(
        _settings_w("<w:zoom w:val = 'bestFit' w:percent = '120' />"),
        _settings_w("<w:zoom w:val = 'bestFit' />"),
        "120",
        id="spaced-equals-single-self-closing",
    ),
    pytest.param(
        _settings_w('<w:zoom w:val = "bestFit" w:percent = "120"></w:zoom>'),
        _settings_w('<w:zoom w:val = "bestFit"></w:zoom>'),
        "120",
        id="spaced-equals-double-paired",
    ),
    pytest.param(
        _settings_w("<w:zoom w:val = 'bestFit' w:percent = '120'></w:zoom>"),
        _settings_w("<w:zoom w:val = 'bestFit'></w:zoom>"),
        "120",
        id="spaced-equals-single-paired",
    ),
    pytest.param(
        _settings_w('<w:zoom\n    w:val="bestFit"\n    w:percent=\'120\'\n></w:zoom>'),
        _settings_w('<w:zoom\n    w:val="bestFit"\n></w:zoom>'),
        "120",
        id="multiline-attrs-paired",
    ),
    pytest.param(
        _settings_x('<x:zoom x:val="bestFit" x:percent="120"/>'),
        _settings_x('<x:zoom x:val="bestFit"/>'),
        "120",
        id="alt-prefix-double-self-closing",
    ),
    pytest.param(
        _settings_x("<x:zoom x:val='bestFit' x:percent='120'></x:zoom>"),
        _settings_x("<x:zoom x:val='bestFit'></x:zoom>"),
        "120",
        id="alt-prefix-single-paired",
    ),
    pytest.param(
        _settings_x('<x:zoom x:val = "bestFit" x:percent = \'120\' />'),
        _settings_x('<x:zoom x:val = "bestFit" />'),
        "120",
        id="alt-prefix-spaced-equals-self-closing",
    ),
    pytest.param(
        f'<x:settings xmlns:x="{W_URI}" xmlns:y="{W_URI}">'
        '<x:zoom y:val="bestFit" y:percent="120"/></x:settings>',
        f'<x:settings xmlns:x="{W_URI}" xmlns:y="{W_URI}">'
        '<x:zoom y:val="bestFit"/></x:settings>',
        "120",
        id="alt-prefix-on-attributes",
    ),
    pytest.param(
        f'<settings xmlns="{W_URI}" xmlns:w="{W_URI}">'
        '<zoom w:val="bestFit" w:percent="120"/></settings>',
        f'<settings xmlns="{W_URI}"><zoom val="bestFit"/></settings>',
        "120",
        id="default-namespace-element",
    ),
]


@pytest.mark.parametrize("present,missing,original", _CASES)
def test_existing_percent_is_untouched_whatever_the_spelling(present, missing, original):
    out, touched = fix_settings_xml(present, 100)
    assert touched == 0
    assert out == present
    zooms = list(_parse(out).iter(ZOOM_TAG))
    assert len(zooms) == 1
    assert zooms[0].attrib.get(PERCENT_ATTR) == original
    assert out.count("percent") == 1


@pytest.mark.parametrize("present,missing,original", _CASES)
def test_missing_percent_is_added_exactly_once(present, missing, original):
    out, touched = fix_settings_xml(missing, 100)
    assert touched == 1
    assert out != missing
    zooms = list(_parse(out).iter(ZOOM_TAG))
    assert len(zooms) == 1
    zoom = zooms[0]
    assert zoom.attrib.get(PERCENT_ATTR) == "100"
    assert "bestFit" in zoom.attrib.values()
    assert out.count("percent") == 1
    # Idempotent: a second pass changes nothing and returns the first out verbatim.
    again, second = fix_settings_xml(out, 100)
    assert (again, second) == (out, 0)


def test_custom_percent_value_is_written():
    out, touched = fix_settings_xml(_settings_w('<w:zoom w:val="bestFit"/>'), 85)
    assert touched == 1
    zoom = next(_parse(out).iter(ZOOM_TAG))
    assert zoom.attrib.get(PERCENT_ATTR) == "85"
    assert zoom.attrib.get(VAL_ATTR) == "bestFit"


def test_bestfit_with_percent_mixed_state_is_word_spelling_and_not_normalised():
    # P40: Word 16 writes bestFit + percent itself; fix_zoom adds nothing and
    # keeps the original value (138 here, not the default 100).
    xml = _settings_w('<w:zoom w:val="bestFit" w:percent="138"/>')
    out, touched = fix_settings_xml(xml, 100)
    assert (out, touched) == (xml, 0)
    assert 'w:percent="138"' in out


def test_foreign_namespace_zoom_is_not_treated_as_wordml_zoom():
    xml = (f'<w:settings xmlns:w="{W_URI}" xmlns:o="urn:example:other">'
           '<w:zoom w:val="bestFit" w:percent="120"/>'
           '<o:zoom o:val="bestFit"/>'
           '</w:settings>')
    out, touched = fix_settings_xml(xml, 100)
    assert (out, touched) == (xml, 0)
    xml_only_other = '<x:settings xmlns:x="urn:example:other">'
    xml_only_other += '<x:zoom x:val="bestFit"/></x:settings>'
    assert fix_settings_xml(xml_only_other, 100) == (xml_only_other, 0)


def test_unqualified_lookalike_percent_does_not_satisfy_wordml_namespace():
    xml = _settings_w('<w:zoom w:val="bestFit" percent="120"/>')
    out, touched = fix_settings_xml(xml, 100)
    assert touched == 1
    zoom = next(_parse(out).iter(ZOOM_TAG))
    assert zoom.attrib[PERCENT_ATTR] == "100"
    assert zoom.attrib["percent"] == "120"   # the unrelated attribute stays
    assert zoom.attrib[VAL_ATTR] == "bestFit"


def test_comment_text_is_not_mistaken_for_a_zoom_element():
    comment_only = _settings_w('<!-- <w:zoom w:val="bestFit"/> -->')
    assert fix_settings_xml(comment_only, 100) == (comment_only, 0)
    xml = _settings_w('<!-- <w:zoom/> --><w:zoom w:val="bestFit"/>')
    out, touched = fix_settings_xml(xml, 100)
    assert touched == 1
    root = _parse(out)
    zooms = list(root.iter(ZOOM_TAG))
    assert len(zooms) == 1
    assert zooms[0].attrib.get(PERCENT_ATTR) == "100"
    assert any(c.tag is etree.Comment and "<w:zoom/>" in (c.text or "")
               for c in root.iter())


def test_only_zoom_elements_missing_percent_are_counted():
    xml = _settings_w('<w:zoom w:val="bestFit" w:percent=\'120\'/>'
                      '<w:zoom w:val="bestFit"/>')
    out, touched = fix_settings_xml(xml, 100)
    assert touched == 1
    zooms = list(_parse(out).iter(ZOOM_TAG))
    assert [z.attrib.get(PERCENT_ATTR) for z in zooms] == ["120", "100"]


def test_legacy_unbound_w_fragment_is_bound_to_the_wordml_namespace():
    # Old callers/tests pass a bare snippet with the conventional w: prefix
    # undeclared.  It is pinned to the real namespace URI, never matched as text.
    out, touched = fix_settings_xml('<w:zoom w:val="bestFit"/>', 100)
    assert touched == 1
    zoom = _parse(out)   # must now be namespace-well-formed XML
    assert zoom.tag == ZOOM_TAG
    assert zoom.attrib.get(PERCENT_ATTR) == "100"
    assert zoom.attrib.get(VAL_ATTR) == "bestFit"


@pytest.mark.parametrize("bad", [
    "",
    f'<w:settings xmlns:w="{W_URI}"><w:zoom w:val="bestFit"></w:settings>',
    f'<w:settings xmlns:w="{W_URI}"><w:zoom w:val="bestFit"/></w:settings><extra/>',
], ids=["empty", "mismatched-end-tag", "junk-after-root"])
def test_malformed_settings_xml_raises_value_error(bad):
    with pytest.raises(ValueError, match="not well-formed XML"):
        fix_settings_xml(bad, 100)


# ---------------------------------------------------------------------------
# Whole-package behaviour: patch -> package -> reopen with python-docx
# ---------------------------------------------------------------------------
@pytest.fixture(scope="module")
def base_docx(tmp_path_factory):
    path = tmp_path_factory.mktemp("p47_fix_zoom_base") / "base.docx"
    document = docx.Document()
    document.add_paragraph("P47 fix_zoom fixture")
    document.save(str(path))
    return path


def _docx_with_settings(base: Path, out: Path, settings_xml: str) -> Path:
    rewrite_part(base, out, "word/settings.xml",
                 lambda _original: settings_xml.encode("utf-8"))
    return out


def _settings_from_docx(path: Path) -> str:
    with zipfile.ZipFile(str(path)) as zf:
        return zf.read("word/settings.xml").decode("utf-8")


@pytest.mark.parametrize("present,missing,original", _CASES)
def test_fix_docx_keeps_an_existing_percent_and_reopens(
        base_docx, tmp_path, present, missing, original):
    src = _docx_with_settings(base_docx, tmp_path / "in.docx", present)
    dst = tmp_path / "out.docx"
    assert fix_docx(src, dst, 100) == 0
    assert docx.Document(str(dst)).paragraphs[0].text == "P47 fix_zoom fixture"
    settings = _settings_from_docx(dst)
    zooms = list(_parse(settings).iter(ZOOM_TAG))
    assert len(zooms) == 1
    assert zooms[0].attrib.get(PERCENT_ATTR) == original
    assert settings.count("percent") == 1


@pytest.mark.parametrize("present,missing,original", _CASES)
def test_fix_docx_adds_missing_percent_once_and_output_reopens(
        base_docx, tmp_path, present, missing, original):
    src = _docx_with_settings(base_docx, tmp_path / "in.docx", missing)
    dst = tmp_path / "out.docx"
    assert fix_docx(src, dst, 100) == 0
    assert docx.Document(str(dst)).paragraphs[0].text == "P47 fix_zoom fixture"
    settings = _settings_from_docx(dst)
    zooms = list(_parse(settings).iter(ZOOM_TAG))
    assert len(zooms) == 1
    zoom = zooms[0]
    assert zoom.attrib.get(PERCENT_ATTR) == "100"
    assert "bestFit" in zoom.attrib.values()
    assert settings.count("percent") == 1
    # The rewritten package is plain readable XML for a second patcher too.
    with zipfile.ZipFile(str(dst)) as zf:
        assert zf.testzip() is None


def test_fix_docx_in_place_on_alt_prefix(base_docx, tmp_path):
    xml = _settings_x('<x:zoom x:val="bestFit"/>')
    pkg = _docx_with_settings(base_docx, tmp_path / "inplace.docx", xml)
    assert fix_docx(pkg) == 0
    assert docx.Document(str(pkg)).paragraphs[0].text == "P47 fix_zoom fixture"
    zoom = next(_parse(_settings_from_docx(pkg)).iter(ZOOM_TAG))
    assert zoom.attrib.get(PERCENT_ATTR) == "100"


# ---------------------------------------------------------------------------
# CLI: exit codes, messages and nothing-written on malformed settings.xml
# ---------------------------------------------------------------------------
def test_cli_single_quote_percent_present_is_nothing_to_do(base_docx, tmp_path):
    xml = _settings_w("<w:zoom w:val='bestFit' w:percent='120'/>")
    src = _docx_with_settings(base_docx, tmp_path / "single.docx", xml)
    dst = tmp_path / "single.out.docx"
    proc = run_cli("fix_zoom.py", str(src), "-o", str(dst), text=True)
    assert proc.returncode == 0, proc.stderr
    assert "zoom element already valid" in proc.stdout
    assert "patched" not in proc.stdout
    assert proc.stderr == ""
    assert docx.Document(str(dst)).paragraphs[0].text == "P47 fix_zoom fixture"
    settings = _settings_from_docx(dst)
    assert settings == xml   # untouched: no second attribute appended
    zoom = next(_parse(settings).iter(ZOOM_TAG))
    assert zoom.attrib.get(PERCENT_ATTR) == "120"
    assert settings.count("percent") == 1


def test_cli_alt_prefix_missing_percent_is_patched(base_docx, tmp_path):
    xml = _settings_x('<x:zoom x:val="bestFit"/>')
    src = _docx_with_settings(base_docx, tmp_path / "alt.docx", xml)
    dst = tmp_path / "alt.out.docx"
    proc = run_cli("fix_zoom.py", str(src), "-o", str(dst), text=True)
    assert proc.returncode == 0, proc.stderr
    assert "patched 1" in proc.stdout and 'w:percent="100"' in proc.stdout
    assert "already valid" not in proc.stdout
    assert proc.stderr == ""
    assert docx.Document(str(dst)).paragraphs[0].text == "P47 fix_zoom fixture"
    settings = _settings_from_docx(dst)
    zoom = next(_parse(settings).iter(ZOOM_TAG))
    assert zoom.attrib.get(PERCENT_ATTR) == "100"
    assert zoom.attrib.get(VAL_ATTR) == "bestFit"
    assert settings.count("percent") == 1


def test_cli_honours_percent_option(base_docx, tmp_path):
    src = _docx_with_settings(base_docx, tmp_path / "pct.docx",
                              _settings_w('<w:zoom w:val="bestFit"/>'))
    dst = tmp_path / "pct.out.docx"
    proc = run_cli("fix_zoom.py", str(src), "-o", str(dst),
                   "--percent", "125", text=True)
    assert proc.returncode == 0, proc.stderr
    zoom = next(_parse(_settings_from_docx(dst)).iter(ZOOM_TAG))
    assert zoom.attrib.get(PERCENT_ATTR) == "125"
    assert docx.Document(str(dst)) is not None


@pytest.mark.parametrize("use_output", [False, True], ids=["in-place", "output-copy"])
def test_cli_malformed_settings_exits_1_and_writes_nothing(
        base_docx, tmp_path, use_output):
    bad = f'<w:settings xmlns:w="{W_URI}"><w:zoom w:val="bestFit"></w:settings>'
    src = _docx_with_settings(base_docx, tmp_path / "broken.docx", bad)
    before = src.read_bytes()
    dst = tmp_path / "broken.out.docx"
    args = [str(src)] + (["-o", str(dst)] if use_output else [])
    proc = run_cli("fix_zoom.py", *args, text=True)
    assert proc.returncode == 1
    assert "patched" not in proc.stdout
    assert "already valid" not in proc.stdout
    assert "not well-formed XML" in proc.stderr
    assert src.read_bytes() == before
    if use_output:
        assert not dst.exists()


def test_fix_docx_programmatic_malformed_returns_1_and_writes_nothing(
        base_docx, tmp_path, capsys):
    bad = f'<w:settings xmlns:w="{W_URI}"><w:zoom w:val="bestFit"></w:settings>'
    src = _docx_with_settings(base_docx, tmp_path / "broken.docx", bad)
    before = src.read_bytes()
    dst = tmp_path / "broken.out.docx"
    assert fix_docx(src, dst, 100) == 1
    assert not dst.exists()
    assert src.read_bytes() == before
    captured = capsys.readouterr()
    assert "not well-formed XML" in captured.err
    assert "patched" not in captured.out and "already valid" not in captured.out
