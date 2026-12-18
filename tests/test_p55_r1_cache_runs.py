# -*- coding: utf-8 -*-
"""Scoped math-render work and run-inline AlternateContent text."""
from __future__ import annotations

import json
import os
import subprocess
import sys
import time
from pathlib import Path
from xml.sax.saxutils import escape

import pytest
from docx import Document
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / 'scripts'
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

import docx_math_text as MT  # noqa: E402
import docx_read as R  # noqa: E402

IN = MT.INLINE_OPEN
OUT = MT.INLINE_CLOSE
NS_DECL = ('xmlns:m="%s" xmlns:w="%s" xmlns:mc="%s" '
           'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
           'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
           'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
           'xmlns:v="urn:schemas-microsoft-com:vml"'
           % (MT.M_NS, MT.W_NS, MT.MC_NS))
R_SCRIPT = SCRIPTS / 'docx_read.py'


def _in(text):
    return IN + text + OUT


def _r(text):
    return ('<m:r><m:t xml:space="preserve">%s</m:t></m:r>'
            % escape(str(text)))


def _alt(choices, fallback=None):
    parts = ['<mc:AlternateContent>']
    for requires, inner in choices:
        parts.append('<mc:Choice Requires="%s">%s</mc:Choice>' % (requires, inner))
    if fallback is not None:
        parts.append('<mc:Fallback>' + fallback + '</mc:Fallback>')
    parts.append('</mc:AlternateContent>')
    return ''.join(parts)


def _omath(inner):
    return etree.fromstring(('<m:oMath %s>%s</m:oMath>' % (NS_DECL, inner)).encode('utf-8'))


def _wr(text, preserve=True):
    space = ' xml:space="preserve"' if preserve else ''
    return '<w:r><w:t%s>%s</w:t></w:r>' % (space, escape(text))


def _persist_body(tmp_path, body_xml, name):
    doc = Document()
    body = doc.element.body
    for child in list(body):
        if child.tag != R.qn('w:sectPr'):
            body.remove(child)
    frag = etree.fromstring(('<w:body %s>%s</w:body>' % (NS_DECL, body_xml)).encode('utf-8'))
    sect = body.find(R.qn('w:sectPr'))
    for child in list(frag):
        if sect is not None:
            sect.addprevious(child)
        else:
            body.append(child)
    path = tmp_path / name
    doc.save(str(path))
    return path, Document(str(path))


def _cli_runs(path):
    env = dict(os.environ, PYTHONIOENCODING='utf-8', PYTHONUTF8='1',
               PYTHONDONTWRITEBYTECODE='1')
    cp = subprocess.run([sys.executable, '-B', '-X', 'utf8', str(R_SCRIPT),
                         str(path), '--runs'], capture_output=True, text=True,
                        encoding='utf-8', env=env, check=False)
    assert cp.returncode == 0, (cp.returncode, cp.stderr, cp.stdout)
    return json.loads(cp.stdout)


def _inline_alt_run(prefix='', suffix=''):
    alt = _alt([('w14', '<w:t>C</w:t>')], '<w:t>D</w:t>')
    return ('<w:r><w:rPr><w:b/><w:i/><w:color w:val="112233"/>'
            '<w:sz w:val="32"/></w:rPr><w:t>' + prefix + '</w:t>'
            + alt + '<w:t>' + suffix + '</w:t></w:r>')


def _deep_fraction_alt_chain(depth):
    fraction = ('<m:f><m:num>' + _r('Z') + '</m:num><m:den>' + _r('d') + '</m:den></m:f>')
    for _ in range(depth):
        fraction = ('<m:f>' + _alt([('w55', '<m:num>' + fraction + '</m:num>')],
                    '<m:num>' + _r('BAD') + '</m:num>')
                    + '<m:den>' + _r('d') + '</m:den></m:f>')
    expected = r'\frac{Z}{d}'
    for _ in range(depth):
        expected = r'\frac{' + expected + '}{d}'
    return fraction, expected


@pytest.mark.parametrize('depth', [1, 2, 5, 10, 20, 40, 60])
def test_nested_math_alt_depth_grows_linearly_and_stays_correct(depth):
    inner, expected = _deep_fraction_alt_chain(depth)
    root = _omath(inner)
    started = time.perf_counter()
    actual = MT.linearize_omml(root)
    elapsed = time.perf_counter() - started
    assert actual == _in(expected)
    assert actual.count('BAD') == 0
    if depth >= 20:
        assert elapsed < 4.0, (depth, elapsed)
    assert MT.omml_content(root) == expected


def test_nested_math_alt_work_counts_do_not_expand_exponentially(monkeypatch):
    names = ('_render_node', '_select_alternate_branch',
             '_effective_math_children', '_expand_math_pieces',
             '_render_unconsumed')
    originals = {name: getattr(MT, name) for name in names}
    observed = {}
    for depth in (1, 10, 20, 40):
        counts = {name: 0 for name in names}

        def counted(name):
            def wrapper(*args, **kwargs):
                counts[name] += 1
                return originals[name](*args, **kwargs)
            return wrapper

        for name in names:
            monkeypatch.setattr(MT, name, counted(name))
        inner, expected = _deep_fraction_alt_chain(depth)
        root = _omath(inner)
        started = time.perf_counter()
        actual = MT.linearize_omml(root)
        elapsed = time.perf_counter() - started
        assert actual == _in(expected)
        if depth >= 20:
            assert elapsed < 4.0, (depth, elapsed)
        observed[depth] = dict(counts, seconds=elapsed)

    for name in names:
        monkeypatch.setattr(MT, name, originals[name])
    for depth, counts in observed.items():
        assert counts['_select_alternate_branch'] == depth, (depth, counts)
        assert counts['_render_node'] <= 5 * depth + 10, (depth, counts)
        assert counts['_effective_math_children'] <= 3 * depth + 4, (depth, counts)
        assert counts['_expand_math_pieces'] == depth, (depth, counts)
        assert counts['_render_unconsumed'] == depth + 1, (depth, counts)


def test_math_render_cache_is_ephemeral_and_resets_after_error(monkeypatch):
    xml = ('<m:f>' + _alt([('w55', '<m:num>' + _r('FIRST') + '</m:num>')],
                          '<m:num>' + _r('BAD') + '</m:num>')
           + '<m:den>' + _r('D') + '</m:den></m:f>')
    root = _omath(xml)
    assert MT.linearize_omml(root) == _in(r'\frac{FIRST}{D}')
    first_text = next(root.iter(MT.M_T))
    first_text.text = 'SECOND'
    assert MT.linearize_omml(root) == _in(r'\frac{SECOND}{D}')

    original = MT._HANDLERS['f']

    def explode(_el):
        raise RuntimeError('probe')

    monkeypatch.setitem(MT._HANDLERS, 'f', explode)
    with pytest.raises(RuntimeError, match='probe'):
        MT.linearize_omml(root)
    monkeypatch.setitem(MT._HANDLERS, 'f', original)
    assert MT._MATH_RENDER_CTX.get() is None
    assert MT.linearize_omml(root) == _in(r'\frac{SECOND}{D}')


def test_run_embedded_plain_alt_agrees_in_text_runs_and_cli(tmp_path):
    xml = '<w:p>' + _wr('A') + _inline_alt_run('B', 'E') + _wr('F') + '</w:p>'
    path, doc = _persist_body(tmp_path, xml, 'run-inner-plain.docx')
    assert R.extract_text(doc)['body'] == ['ABCEF']
    assert R._paragraph_text(doc.paragraphs[0]) == 'ABCEF'
    rec = R.extract_runs(doc)['paragraphs'][0]
    assert rec['text'] == 'ABCEF'
    assert [r['text'] for r in rec['runs']] == ['A', 'BCE', 'F']
    para = doc.paragraphs[0]
    before = etree.tostring(para._p)
    assert len(para.runs) == 3
    middle = para.runs[1]
    assert (middle.bold, middle.italic, middle.font.size.pt) == (True, True, 16.0)
    assert str(middle.font.color.rgb) == '112233'
    cli = _cli_runs(path)
    assert cli['paragraphs'][0]['text'] == 'ABCEF'
    assert [r['text'] for r in cli['paragraphs'][0]['runs']] == ['A', 'BCE', 'F']
    assert cli['paragraphs'][0]['runs'][1]['bold'] is True
    assert cli['paragraphs'][0]['runs'][1]['italic'] is True
    assert cli['paragraphs'][0]['runs'][1]['size_pt'] == 16.0
    assert cli['paragraphs'][0]['runs'][1]['color'] == '112233'
    assert etree.tostring(para._p) == before
    assert [run.text for run in para.runs] == ['A', 'BE', 'F']


def test_run_embedded_whitespace_choice_falls_back_in_every_reader(tmp_path):
    alt = _alt([('w14', '<w:tab/>')], '<w:t>FALL</w:t>')
    xml = '<w:p>' + _wr('A') + '<w:r>' + alt + '</w:r>' + _wr('Z') + '</w:p>'
    path, doc = _persist_body(tmp_path, xml, 'run-inner-tab.docx')
    expected = 'AFALLZ'
    assert R.extract_text(doc)['body'] == [expected]
    assert R._paragraph_text(doc.paragraphs[0]) == expected
    rec = R.extract_runs(doc)['paragraphs'][0]
    assert rec['text'] == expected
    assert [r['text'] for r in rec['runs']] == ['A', 'FALL', 'Z']
    cli = _cli_runs(path)
    assert cli['paragraphs'][0]['text'] == expected
    assert [r['text'] for r in cli['paragraphs'][0]['runs']] == ['A', 'FALL', 'Z']


def test_run_embedded_multiple_hidden_nested_alts_and_controls(tmp_path):
    second = _alt([('w51', '<w:t xml:space="preserve">   </w:t>'),
                   ('w52', '<w:t>SECOND</w:t>')], '<w:t>FB</w:t>')
    deleted = ('<w:del w:id="1" w:author="p55"><w:r><w:delText>HID'
               '</w:delText></w:r></w:del>')
    del_alt = _alt([('w53', deleted)], '<w:t>DEL_FB</w:t>')
    moved = ('<w:moveFrom w:id="2" w:author="p55"><w:r><w:t>MOVED'
             '</w:t></w:r></w:moveFrom>')
    move_alt = _alt([('w54', moved)], '<w:t>MOVE_FB</w:t>')
    inner = _alt([('w56', '<w:tab/>')], '<w:t>INNER_FB</w:t>')
    outer = _alt([('w55', '<w:t>O</w:t>' + inner + '<w:t>P</w:t>')],
                 '<w:t>OUTER_BAD</w:t>')
    run = ('<w:r><w:t>B</w:t>' + second + '<w:t xml:space="preserve"> </w:t>'
           + del_alt + move_alt + outer + '<w:tab/><w:t>T</w:t><w:br/>'
           '<w:t>N</w:t><w:noBreakHyphen/><w:t>H</w:t><w:cr/><w:t>R</w:t>'
           '</w:r>')
    xml = '<w:p>' + _wr('A') + run + _wr('Z') + '</w:p>'
    path, doc = _persist_body(tmp_path, xml, 'run-inner-complex.docx')
    middle = 'BSECOND DEL_FBMOVE_FBOINNER_FBP\tT\nN-H\nR'
    expected = 'A' + middle + 'Z'
    assert R.extract_text(doc)['body'] == [expected]
    assert R._paragraph_text(doc.paragraphs[0]) == expected
    for payload in (R.extract_runs(doc), _cli_runs(path)):
        rec = payload['paragraphs'][0]
        assert rec['text'] == expected
        assert [r['text'] for r in rec['runs']] == ['A', middle, 'Z']


def test_runs_without_alternate_keep_python_docx_run_text_verbatim(tmp_path):
    controls = ('<w:r><w:t>B</w:t><w:tab/><w:t>T</w:t><w:br/><w:t>N</w:t>'
                '<w:cr/><w:t>R</w:t><w:noBreakHyphen/></w:r>')
    field = ('<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>'
             ' HYPERLINK example </w:instrText><w:fldChar '
             'w:fldCharType="end"/></w:r>')
    xml = '<w:p>' + _wr('Plain') + controls + field + _wr('Tail') + '</w:p>'
    path, doc = _persist_body(tmp_path, xml, 'run-no-alt.docx')
    native = doc.paragraphs[0].runs
    rec = R.extract_runs(doc)['paragraphs'][0]
    assert len(rec['runs']) == len(native) == 4
    for item, run in zip(rec['runs'], native):
        assert item['text'] == run.text
        assert MT.render_run_text(run._r, run.text) == run.text
    assert [r['text'] for r in rec['runs']] == [run.text for run in native]
    assert [r['text'] for r in _cli_runs(path)['paragraphs'][0]['runs']] == [
        run.text for run in native]
    assert rec['text'] == doc.paragraphs[0].text


def test_run_inline_alt_consistency_across_body_table_textbox_and_cli(tmp_path):
    plain_run = _inline_alt_run('B', 'E')
    tab_alt = _alt([('w14', '<w:tab/>')], '<w:t>FALL</w:t>')
    tab_run = '<w:r><w:t>P</w:t>' + tab_alt + '</w:r>'
    body_p = '<w:p>' + _wr('A') + plain_run + _wr('F') + '</w:p>'
    table = ('<w:tbl><w:tr><w:tc><w:p>' + _wr('T') + plain_run + _wr('U')
             + '</w:p></w:tc></w:tr></w:tbl>')
    tx = ('<w:txbxContent><w:p>' + _wr('X') + tab_run + _wr('Q')
          + '</w:p></w:txbxContent>')
    box = ('<mc:AlternateContent><mc:Choice Requires="wps"><wps:txbx>'
           + tx + '</wps:txbx></mc:Choice></mc:AlternateContent>')
    host = ('<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData '
            'uri="urn:p55:box">' + box + '</a:graphicData></a:graphic>'
            '</wp:inline></w:drawing></w:r></w:p>')
    path, doc = _persist_body(tmp_path, body_p + table + host,
                              'run-inner-all-entries.docx')
    text = R.extract_text(doc)
    assert text['body'][0] == 'ABCEF'
    assert text['tables'] == [[['TBCEU']]]
    assert text['textboxes'] == ['XPFALLQ']
    assert R.textbox_texts(doc.element.body, doc) == ['XPFALLQ']
    block = R.textbox_blocks(doc.element.body, doc)[0]
    assert block['paragraphs'] == ['XPFALLQ']

    inventory = R.extract_runs(doc)
    records = inventory['paragraphs']
    body_rec = next(r for r in records if r['textbox'] is None
                    and not r['table_path'] and r['text'])
    table_rec = next(r for r in records if r['table_path'])
    box_rec = next(r for r in records if r['textbox'] is not None)
    assert body_rec['text'] == 'ABCEF'
    assert [r['text'] for r in body_rec['runs']] == ['A', 'BCE', 'F']
    assert table_rec['text'] == 'TBCEU'
    assert [r['text'] for r in table_rec['runs']] == ['T', 'BCE', 'U']
    assert box_rec['text'] == 'XPFALLQ'
    assert [r['text'] for r in box_rec['runs']] == ['X', 'PFALL', 'Q']
    assert _cli_runs(path) == inventory
