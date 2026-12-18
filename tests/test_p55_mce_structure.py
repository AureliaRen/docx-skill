# -*- coding: utf-8 -*-
"""MCE structural-slot placement and readable-whitespace convergence."""
from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path
from xml.sax.saxutils import escape

import pytest
from docx import Document
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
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
           'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:p55:foreign"'
           % (MT.M_NS, MT.W_NS, MT.MC_NS))
R_SCRIPT = SCRIPTS / "docx_read.py"


def _in(text):
    return IN + text + OUT


def _r(text):
    return ('<m:r><m:t xml:space="preserve">%s</m:t></m:r>'
            % escape(str(text)))


def _slot(tag, text):
    return '<m:%s>%s</m:%s>' % (tag, _r(text), tag)


def _alt(choices, fallback=None):
    parts = ['<mc:AlternateContent>']
    for requires, inner in choices:
        parts.append('<mc:Choice Requires="%s">%s</mc:Choice>'
                     % (requires, inner))
    if fallback is not None:
        parts.append('<mc:Fallback>' + fallback + '</mc:Fallback>')
    parts.append('</mc:AlternateContent>')
    return ''.join(parts)


def _omath(inner):
    return etree.fromstring(('<m:oMath %s>%s</m:oMath>'
                             % (NS_DECL, inner)).encode('utf-8'))


def _math(inner):
    return MT.linearize_omml(_omath(inner))


def _roundtrip_math(tmp_path, inner, name='math.docx'):
    doc = Document()
    para = doc.add_paragraph()
    para._p.append(_omath(inner))
    path = tmp_path / name
    doc.save(str(path))
    reopened = Document(str(path))
    math = reopened.paragraphs[0]._p.find(MT.M_OMATH)
    assert math is not None
    return reopened, math


@pytest.mark.parametrize('probe', [
    ('f.num', '<m:f>{SLOT}<m:den>' + _slot('x', 'b') + '</m:den></m:f>',
     True, r'\frac{a}{b}', r'\frac{f}{b}', False),
    ('f.den', '<m:f><m:num>' + _slot('x', 'a') + '</m:num>{SLOT}</m:f>',
     True, r'\frac{a}{b}', r'\frac{a}{f}', False),
    ('sSup.e', '<m:sSup>{SLOT}<m:sup>' + _slot('x', '2')
     + '</m:sup></m:sSup>', True, '{x}^{2}', '{y}^{2}', False),
    ('sSup.sup', '<m:sSup><m:e>' + _slot('x', 'x') + '</m:e>{SLOT}</m:sSup>',
     True, '{x}^{2}', '{x}^{n}', False),
    ('sSub.e', '<m:sSub>{SLOT}<m:sub>' + _slot('x', 'i')
     + '</m:sub></m:sSub>', True, '{x}_{i}', '{y}_{i}', False),
    ('sSub.sub', '<m:sSub><m:e>' + _slot('x', 'x') + '</m:e>{SLOT}</m:sSub>',
     True, '{x}_{i}', '{x}_{j}', False),
    ('sSubSup.e', '<m:sSubSup>{SLOT}<m:sub>' + _slot('x', 'i')
     + '</m:sub><m:sup>' + _slot('x', '2') + '</m:sup></m:sSubSup>',
     True, '{x}_{i}^{2}', '{y}_{i}^{2}', False),
    ('sSubSup.sub', '<m:sSubSup><m:e>' + _slot('x', 'x') + '</m:e>{SLOT}'
     '<m:sup>' + _slot('x', '2') + '</m:sup></m:sSubSup>',
     True, '{x}_{i}^{2}', '{x}_{j}^{2}', False),
    ('sSubSup.sup', '<m:sSubSup><m:e>' + _slot('x', 'x') + '</m:e><m:sub>'
     + _slot('x', 'i') + '</m:sub>{SLOT}</m:sSubSup>',
     True, '{x}_{i}^{2}', '{x}_{i}^{3}', False),
    ('sPre.sub', '<m:sPre>{SLOT}<m:sup>' + _slot('x', '2')
     + '</m:sup><m:e>' + _slot('x', 'x') + '</m:e></m:sPre>',
     True, '{}_{i}^{2}{x}', '{}_{j}^{2}{x}', False),
    ('sPre.sup', '<m:sPre><m:sub>' + _slot('x', 'i') + '</m:sub>{SLOT}'
     '<m:e>' + _slot('x', 'x') + '</m:e></m:sPre>',
     True, '{}_{i}^{2}{x}', '{}_{i}^{3}{x}', False),
    ('sPre.e', '<m:sPre><m:sub>' + _slot('x', 'i') + '</m:sub><m:sup>'
     + _slot('x', '2') + '</m:sup>{SLOT}</m:sPre>',
     True, '{}_{i}^{2}{x}', '{}_{i}^{2}{y}', False),
    ('rad.deg', '<m:rad><m:radPr><m:degHide m:val="0"/></m:radPr>{SLOT}'
     '<m:e>' + _slot('x', 'x') + '</m:e></m:rad>',
     True, r'\sqrt[3]{x}', r'\sqrt[f]{x}', False),
    ('rad.e', '<m:rad><m:radPr><m:degHide m:val="0"/></m:radPr><m:deg>'
     + _slot('x', '3') + '</m:deg>{SLOT}</m:rad>',
     True, r'\sqrt[3]{x}', r'\sqrt[3]{y}', False),
    ('d.e', '<m:d><m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/>'
     '</m:dPr>{SLOT}' + _slot('e', 'b') + '</m:d>',
     True, r'\left(a|b\right)', r'\left(f|b\right)', False),
    ('d.multiple-e', '<m:d><m:dPr><m:begChr m:val="["/>'
     '<m:endChr m:val="]"/></m:dPr>{SLOT}</m:d>',
     False, r'\left[a|b\right]', r'\left[f|g\right]', True),
    ('nary.sub', '<m:nary><m:naryPr><m:chr m:val="\u2211"/></m:naryPr>'
     '{SLOT}<m:sup>' + _slot('x', 'n') + '</m:sup><m:e>'
     + _slot('x', 'x') + '</m:e></m:nary>',
     True, r'\sum_{i}^{n}{x}', r'\sum_{j}^{n}{x}', False),
    ('nary.sup', '<m:nary><m:naryPr><m:chr m:val="\u2211"/></m:naryPr>'
     '<m:sub>' + _slot('x', 'i') + '</m:sub>{SLOT}<m:e>'
     + _slot('x', 'x') + '</m:e></m:nary>',
     True, r'\sum_{i}^{n}{x}', r'\sum_{i}^{m}{x}', False),
    ('nary.e', '<m:nary><m:naryPr><m:chr m:val="\u2211"/></m:naryPr>'
     '<m:sub>' + _slot('x', 'i') + '</m:sub><m:sup>' + _slot('x', 'n')
     + '</m:sup>{SLOT}</m:nary>',
     True, r'\sum_{i}^{n}{x}', r'\sum_{i}^{n}{y}', False),
    ('func.fName', '<m:func>{SLOT}<m:e>' + _slot('x', 'x')
     + '</m:e></m:func>', True, 'sin(x)', 'cos(x)', False),
    ('func.e', '<m:func><m:fName>' + _slot('x', 'sin') + '</m:fName>{SLOT}'
     '</m:func>', True, 'sin(x)', 'sin(y)', False),
    ('limLow.e', '<m:limLow>{SLOT}<m:lim>' + _slot('x', 'n')
     + '</m:lim></m:limLow>', True, '{x}_{n}', '{y}_{n}', False),
    ('limLow.lim', '<m:limLow><m:e>' + _slot('x', 'x')
     + '</m:e>{SLOT}</m:limLow>', True, '{x}_{n}', '{x}_{k}', False),
    ('limUpp.e', '<m:limUpp>{SLOT}<m:lim>' + _slot('x', 'n')
     + '</m:lim></m:limUpp>', True, '{x}^{n}', '{y}^{n}', False),
    ('limUpp.lim', '<m:limUpp><m:e>' + _slot('x', 'x')
     + '</m:e>{SLOT}</m:limUpp>', True, '{x}^{n}', '{x}^{k}', False),
    ('acc.e', '<m:acc><m:accPr><m:chr m:val="&#x20D7;"/></m:accPr>'
     '{SLOT}</m:acc>', True, r'\vec{x}', r'\vec{y}', False),
    ('bar.e', '<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr>'
     '{SLOT}</m:bar>', True, r'\underline{x}', r'\underline{y}', False),
    ('groupChr.e', '<m:groupChr><m:groupChrPr><m:chr m:val="&#x23DE;"/>'
     '<m:pos m:val="top"/></m:groupChrPr>{SLOT}</m:groupChr>',
     True, r'\overbrace{x}', r'\overbrace{y}', False),
    ('matrix.cell-e', '<m:m><m:mr>{SLOT}<m:e>' + _slot('x', 'b')
     + '</m:e></m:mr></m:m>', True, r'\matrix{a & b}',
     r'\matrix{f & b}', False),
    ('matrix.row-mr', '<m:m>{SLOT}<m:mr><m:e>' + _slot('x', 'c')
     + '</m:e><m:e>' + _slot('x', 'd') + '</m:e></m:mr></m:m>',
     False, r'\matrix{a & b \\ c & d}',
     r'\matrix{f & g \\ c & d}', True),
    ('eqArr.e', '<m:eqArr>{SLOT}<m:e>' + _slot('x', 'b')
     + '</m:e></m:eqArr>', True, r'\eqarray{a \\ b}',
     r'\eqarray{f \\ b}', False),
    ('box.e', '<m:box>{SLOT}</m:box>', True, r'\box{a}', r'\box{f}',
     False),
    ('borderBox.e', '<m:borderBox>{SLOT}</m:borderBox>', True,
     r'\boxed{a}', r'\boxed{f}', False),
    ('phant.e', '<m:phant>{SLOT}</m:phant>', True, r'\phantom{a}',
     r'\phantom{f}', False),
], ids=lambda p: p[0])
def test_each_named_slot_choice_and_blank_falls_back(tmp_path, probe):
    name, template, wrap_slot, exp_choice, exp_fallback, custom = probe
    if custom and name == 'd.multiple-e':
        choice_slot = _slot('e', 'a') + _slot('e', 'b')
        blank_slot = _slot('e', '   ')
        fallback_slot = _slot('e', 'f') + _slot('e', 'g')
    elif name == 'matrix.row-mr':
        choice_slot = ('<m:mr><m:e>' + _r('a') + '</m:e><m:e>' + _r('b')
                       + '</m:e></m:mr>')
        blank_slot = ('<m:mr><m:e>' + _r('   ') + '</m:e></m:mr>')
        fallback_slot = ('<m:mr><m:e>' + _r('f') + '</m:e><m:e>' + _r('g')
                         + '</m:e></m:mr>')
    else:
        tag = {'f.num': 'num', 'f.den': 'den', 'sSup.e': 'e',
               'sSup.sup': 'sup', 'sSub.e': 'e', 'sSub.sub': 'sub',
               'sSubSup.e': 'e', 'sSubSup.sub': 'sub',
               'sSubSup.sup': 'sup', 'sPre.sub': 'sub',
               'sPre.sup': 'sup', 'sPre.e': 'e', 'rad.deg': 'deg',
               'rad.e': 'e', 'd.e': 'e', 'nary.sub': 'sub',
               'nary.sup': 'sup', 'nary.e': 'e', 'func.fName': 'fName',
               'func.e': 'e', 'limLow.e': 'e', 'limLow.lim': 'lim',
               'limUpp.e': 'e', 'limUpp.lim': 'lim', 'acc.e': 'e',
               'bar.e': 'e', 'groupChr.e': 'e', 'matrix.cell-e': 'e',
               'eqArr.e': 'e', 'box.e': 'e', 'borderBox.e': 'e',
               'phant.e': 'e'}[name]
        chosen = {'f.num': 'a', 'f.den': 'b', 'sSup.e': 'x',
                  'sSup.sup': '2', 'sSub.e': 'x', 'sSub.sub': 'i',
                  'sSubSup.e': 'x', 'sSubSup.sub': 'i',
                  'sSubSup.sup': '2', 'sPre.sub': 'i',
                  'sPre.sup': '2', 'sPre.e': 'x', 'rad.deg': '3',
                  'rad.e': 'x', 'd.e': 'a', 'nary.sub': 'i',
                  'nary.sup': 'n', 'nary.e': 'x',
                  'func.fName': 'sin', 'func.e': 'x',
                  'limLow.e': 'x', 'limLow.lim': 'n',
                  'limUpp.e': 'x', 'limUpp.lim': 'n', 'acc.e': 'x',
                  'bar.e': 'x', 'groupChr.e': 'x',
                  'matrix.cell-e': 'a', 'eqArr.e': 'a',
                  'box.e': 'a', 'borderBox.e': 'a',
                  'phant.e': 'a'}[name]
        fallen = {'f.num': 'f', 'f.den': 'f', 'sSup.e': 'y',
                  'sSup.sup': 'n', 'sSub.e': 'y', 'sSub.sub': 'j',
                  'sSubSup.e': 'y', 'sSubSup.sub': 'j',
                  'sSubSup.sup': '3', 'sPre.sub': 'j',
                  'sPre.sup': '3', 'sPre.e': 'y', 'rad.deg': 'f',
                  'rad.e': 'y', 'd.e': 'f', 'nary.sub': 'j',
                  'nary.sup': 'm', 'nary.e': 'y',
                  'func.fName': 'cos', 'func.e': 'y',
                  'limLow.e': 'y', 'limLow.lim': 'k',
                  'limUpp.e': 'y', 'limUpp.lim': 'k', 'acc.e': 'y',
                  'bar.e': 'y', 'groupChr.e': 'y',
                  'matrix.cell-e': 'f', 'eqArr.e': 'f',
                  'box.e': 'f', 'borderBox.e': 'f',
                  'phant.e': 'f'}[name]
        choice_slot = _slot(tag, chosen)
        blank_slot = _slot(tag, '   ')
        fallback_slot = _slot(tag, fallen)
    chosen_xml = template.replace(
        '{SLOT}', _alt([('w55', choice_slot)], fallback_slot))
    doc, math = _roundtrip_math(tmp_path, chosen_xml, 'choice.docx')
    assert MT.linearize_omml(math) == _in(exp_choice)
    assert R.extract_text(doc)['body'] == [_in(exp_choice)]
    fallback_xml = template.replace(
        '{SLOT}', _alt([('w55', blank_slot)], fallback_slot))
    doc, math = _roundtrip_math(tmp_path, fallback_xml, 'fallback.docx')
    assert MT.linearize_omml(math) == _in(exp_fallback)
    assert R.extract_text(doc)['body'] == [_in(exp_fallback)]
    only_fb = template.replace('{SLOT}', _alt([], fallback_slot))
    doc, math = _roundtrip_math(tmp_path, only_fb, 'only-fb.docx')
    assert MT.linearize_omml(math) == _in(exp_fallback)
    assert R.extract_text(doc)['body'] == [_in(exp_fallback)]
    second = _alt([('w54', blank_slot), ('w55', choice_slot)], fallback_slot)
    second_xml = template.replace('{SLOT}', second)
    doc, math = _roundtrip_math(tmp_path, second_xml, 'second-choice.docx')
    assert MT.linearize_omml(math) == _in(exp_choice)
    assert R.extract_text(doc)['body'] == [_in(exp_choice)]


@pytest.mark.parametrize('probe', [
    ('f.num', '<m:f>{SLOT}<m:den>' + _slot('x', 'b') + '</m:den></m:f>',
     True, '', '', False),
    ('d.e', '<m:d>{SLOT}' + _slot('x', 'b') + '</m:d>', True, '', '', False),
    ('nary.sub', '<m:nary>{SLOT}<m:e>' + _slot('x', 'x') + '</m:e></m:nary>',
     True, '', '', False),
    ('matrix.cell', '<m:m><m:mr>{SLOT}</m:mr></m:m>', True, '', '', False),
], ids=lambda p: p[0])
def test_all_blank_slot_keeps_first_choice(tmp_path, probe):
    name, template = probe[:2]
    # The low-level linearizer keeps its historic empty brackets.
    empty = _omath('')
    assert MT.linearize_omml(empty) == _in('')
    assert MT.omml_content(empty) == ''
    # Two authored Choices differ only in whitespace width.
    first = ('<mc:AlternateContent><mc:Choice Requires="w55">'
             + _slot('x', ' ') + '</mc:Choice><mc:Choice Requires="w56">'
             + _slot('x', '  ') + '</mc:Choice></mc:AlternateContent>')
    plain = template.replace('{SLOT}', _slot('x', ' '))
    alt_xml = template.replace('{SLOT}', first)
    _doc1, plain_math = _roundtrip_math(tmp_path, plain, 'plain.docx')
    doc2, alt_math = _roundtrip_math(tmp_path, alt_xml, 'alt.docx')
    assert MT.linearize_omml(alt_math) == MT.linearize_omml(plain_math)
    assert R.extract_text(doc2)['body'] == [MT.linearize_omml(plain_math)]


# ------------------------------------------------ branch and nesting semantics
def test_multiple_choices_skip_empty_and_nonmath_slots(tmp_path):
    empty = _slot('num', '')
    prose = '<w:r><w:t>NOT_MATH</w:t></w:r>'
    third = _slot('num', 'THIRD')
    fallback = _slot('num', 'FB')
    inner = ('<m:f>{SLOT}<m:den>' + _slot('x', 'd') + '</m:den></m:f>')
    triple = _alt([('w51', empty), ('w52', prose), ('w53', third)], fallback)
    xml = inner.replace('{SLOT}', triple)
    doc, math = _roundtrip_math(tmp_path, xml)
    assert MT.linearize_omml(math) == _in(r'\frac{THIRD}{d}')
    assert 'NOT_MATH' not in MT.linearize_omml(math)
    assert R.extract_text(doc)['body'] == [_in(r'\frac{THIRD}{d}')]


def test_whitespace_choice_and_requires_follow_math_readability(tmp_path):
    xml = ('<m:f>{SLOT}<m:den>' + _slot('x', 'd') + '</m:den></m:f>').replace(
        '{SLOT}', _alt([('futureNS', _slot('num', '   '))],
                       _slot('num', 'F51')))
    _doc, math = _roundtrip_math(tmp_path, xml)
    assert MT.linearize_omml(math) == _in(r'\frac{F51}{d}')
    req = _alt([('unknownFuture', _slot('num', 'R'))], _slot('num', 'F'))
    xml2 = ('<m:f>{SLOT}<m:den>' + _slot('x', 'd') + '</m:den></m:f>').replace(
        '{SLOT}', req)
    _doc2, math2 = _roundtrip_math(tmp_path, xml2, 'req.docx')
    assert MT.linearize_omml(math2) == _in(r'\frac{R}{d}')


def test_nested_alt_foreign_wrapper_extra_and_property_attribution(tmp_path):
    inner = _alt([('w51', _slot('num', 'INNER'))], _slot('num', 'BAD'))
    wrapped = '<x:outer><m:futureExt>' + inner + '</m:futureExt></x:outer>'
    outer = _alt([('w52', wrapped + '<m:t>EXTRA</m:t>'
                   + '<m:fPr><m:type m:val="lin"/></m:fPr>')],
                 _slot('num', 'OUTER_BAD'))
    xml = ('<m:f><m:fPr><m:type m:val="bar"/></m:fPr>{SLOT}'
           '<m:den>' + _slot('x', 'd') + '</m:den></m:f>').replace(
        '{SLOT}', outer)
    doc, math = _roundtrip_math(tmp_path, xml)
    assert MT.linearize_omml(math) == _in(r'\frac{INNER}{d}EXTRA')
    text = MT.linearize_omml(math)
    for excluded in ('INNER_BAD', 'OUTER_BAD', '\u2018bar', 'lin', 'type'):
        assert excluded not in text
    assert R.extract_text(doc)['body'] == [_in(r'\frac{INNER}{d}EXTRA')]


def test_nested_alt_inside_foreign_child_of_run_still_selects_once(tmp_path):
    inner = _alt([('w55', '<m:t>IN</m:t>')], '<m:t>IN_BAD</m:t>')
    outer = _alt([('w56', '<x:wrap><m:t>P</m:t>' + inner
                   + '<m:t>Q</m:t></x:wrap>')], '<m:t>OUT_BAD</m:t>')
    doc, math = _roundtrip_math(tmp_path, _r('Z') + outer + _r('W'))
    assert MT.linearize_omml(math) == _in('ZPINQW')
    assert R.extract_text(doc)['body'] == [_in('ZPINQW')]


def test_one_alternate_can_fill_multiple_slots_and_unknown_wrappers(tmp_path):
    branch = ('<x:pair><m:num>' + _r('n') + '</m:num></x:pair>'
              '<m:futureWrap><m:den>' + _r('d') + '</m:den></m:futureWrap>')
    fb = ('<m:num>' + _r('badn') + '</m:num><m:den>' + _r('badd')
          + '</m:den>')
    xml = '<m:f>' + _alt([('w55', branch)], fb) + '</m:f>'
    _doc, math = _roundtrip_math(tmp_path, xml)
    assert MT.linearize_omml(math) == _in(r'\frac{n}{d}')


def test_whole_structure_alternate_is_content_not_a_wrapped_slot(tmp_path):
    # An entire m:f wrapped in alt is content, not a field to hoist.
    big1 = ('<m:f><m:num>' + _r('A') + '</m:num><m:den>' + _r('B')
            + '</m:den></m:f>')
    big2 = ('<m:f><m:num>' + _r('X') + '</m:num><m:den>' + _r('Y')
            + '</m:den></m:f>')
    whole = _alt([('w55', big1)], big2)
    _doc2, math2 = _roundtrip_math(tmp_path, whole, 'whole.docx')
    assert MT.linearize_omml(math2) == _in(r'\frac{A}{B}')
    # The same whole structure as the chosen value of a named numerator.
    xml = ('<m:f><m:num>' + whole + '</m:num><m:den>' + _r('D')
           + '</m:den></m:f>')
    _doc, math = _roundtrip_math(tmp_path, xml, 'nested-content.docx')
    assert MT.linearize_omml(math) == _in(r'\frac{\frac{A}{B}}{D}')
    # And inside an ordinary transparent math content field m:e.
    expr = '<m:box><m:e>' + whole + '</m:e></m:box>'
    _doc3, math3 = _roundtrip_math(tmp_path, expr, 'content.docx')
    assert MT.linearize_omml(math3) == _in(r'\box{\frac{A}{B}}')


def test_display_math_alternate_can_supply_omath_children(tmp_path):
    alt = _alt([('w55', '<m:oMath>' + _r('D1') + '</m:oMath>')],
               '<m:oMath>' + _r('BAD') + '</m:oMath>')
    root = etree.fromstring(('<m:oMathPara %s>%s</m:oMathPara>'
                             % (NS_DECL, alt)).encode('utf-8'))
    doc = Document()
    doc.add_paragraph()._p.append(root)
    path = tmp_path / 'display.docx'
    doc.save(str(path))
    reopened = Document(str(path))
    para_math = reopened.paragraphs[0]._p.find(MT.M_OMATHPARA)
    assert para_math is not None
    assert MT.linearize_omml(para_math) == MT.DISPLAY_OPEN + 'D1' + MT.DISPLAY_CLOSE
    assert R.extract_text(reopened)['body'] == [
        MT.DISPLAY_OPEN + 'D1' + MT.DISPLAY_CLOSE]


def test_matrix_row_branch_with_nested_cell_alt_and_extra(tmp_path):
    cell_alt = _alt([('w51', '<m:e>' + _r('A') + '</m:e>')],
                    '<m:e>' + _r('BAD') + '</m:e>')
    row = ('<m:mr>' + cell_alt + '<m:e>' + _r('B') + '</m:e>')
    row += '<m:t>ROW_EXTRA</m:t></m:mr>'
    xml = ('<m:m>' + _alt([('w52', row)],
                          ('<m:mr><m:e>' + _r('BAD') + '</m:e></m:mr>'))
           + '<m:mr><m:e>' + _r('C') + '</m:e><m:e>' + _r('D')
           + '</m:e></m:mr></m:m>')
    _doc, math = _roundtrip_math(tmp_path, xml)
    assert MT.linearize_omml(math) == _in(
        r'\matrix{A & BROW_EXTRA \\ C & D}')


def test_ordinary_unknown_extension_without_alt_keeps_legacy_extension_order(
        tmp_path):
    wrapped = '<x:old><m:num>' + _r('GHOST') + '</m:num></x:old>'
    xml = ('<m:f>' + wrapped + _slot('num', 'a') + _slot('den', 'b')
           + '<m:future><m:t>TAIL</m:t></m:future></m:f>')
    doc, math = _roundtrip_math(tmp_path, xml)
    expected = r'\frac{a}{b}GHOSTTAIL'
    assert MT.linearize_omml(math) == _in(expected)
    assert R.extract_text(doc)['body'] == [_in(expected)]


def test_alt_field_under_unknown_transparent_wrappers_lands_in_slot(tmp_path):
    alt = _alt([('w55', _slot('num', 'A'))], _slot('num', 'BAD'))
    wrapped = '<x:hull><m:futureWrap>' + alt + '</m:futureWrap></x:hull>'
    xml = '<m:f>' + wrapped + '<m:den>' + _slot('x', 'B') + '</m:den></m:f>'
    doc, math = _roundtrip_math(tmp_path, xml)
    assert MT.linearize_omml(math) == _in(r'\frac{A}{B}')
    assert R.extract_text(doc)['body'] == [_in(r'\frac{A}{B}')]


def test_nested_alt_inside_selected_field_chooses_once(tmp_path):
    nested = _alt([('w56', _slot('num', 'NEST'))], _slot('num', 'BAD'))
    outer = _alt([('w55', '<x:wrap><m:future>' + nested
                   + '</m:future></x:wrap>')], _slot('num', 'OUTER_BAD'))
    xml = '<m:f>' + outer + _slot('den', 'D') + '</m:f>'
    doc, math = _roundtrip_math(tmp_path, xml)
    assert MT.linearize_omml(math) == _in(r'\frac{NEST}{D}')
    assert R.extract_text(doc)['body'] == [_in(r'\frac{NEST}{D}')]


def test_sibling_alts_supply_separate_fields_in_authored_positions(tmp_path):
    num = _alt([('w55', _slot('num', 'N'))], _slot('num', 'BAD_N'))
    den = _alt([('w55', _slot('den', 'D'))], _slot('den', 'BAD_D'))
    xml = '<m:f>' + den + num + '</m:f>'
    doc, math = _roundtrip_math(tmp_path, xml)
    assert MT.linearize_omml(math) == _in(r'\frac{N}{D}')
    assert R.extract_text(doc)['body'] == [_in(r'\frac{N}{D}')]


def test_property_only_math_choice_is_not_readable_text(tmp_path):
    prop_only = '<m:fPr><m:type m:val="lin"/></m:fPr>'
    alt = _alt([('w55', prop_only)], _slot('num', 'FB'))
    xml = '<m:f>' + alt + _slot('den', 'D') + '</m:f>'
    doc, math = _roundtrip_math(tmp_path, xml)
    assert MT.linearize_omml(math) == _in(r'\frac{FB}{D}')
    assert 'lin' not in MT.linearize_omml(math)
    assert R.extract_text(doc)['body'] == [_in(r'\frac{FB}{D}')]


def test_repeated_extra_after_consumed_field_is_kept_only_once(tmp_path):
    branch = (_slot('num', 'N') + '<m:t>X1</m:t>' + _slot('num', 'EXTRA')
              + '<m:t>X2</m:t>')
    alt = _alt([('w55', branch)], _slot('num', 'BAD'))
    xml = '<m:f>' + alt + _slot('den', 'D') + '</m:f>'
    doc, math = _roundtrip_math(tmp_path, xml)
    assert MT.linearize_omml(math) == _in(r'\frac{N}{D}X1EXTRAX2')
    assert R.extract_text(doc)['body'] == [_in(r'\frac{N}{D}X1EXTRAX2')]


# ------------------------------------------------ whitespace / mixed visibility
def _cleared_body(doc):
    body = doc.element.body
    for child in list(body):
        if child.tag != R.qn('w:sectPr'):
            body.remove(child)
    return body


def _persist_body(tmp_path, body_xml, name):
    doc = Document()
    body = _cleared_body(doc)
    frag = etree.fromstring(('<w:body %s>%s</w:body>'
                             % (NS_DECL, body_xml)).encode('utf-8'))
    sect = body.find(R.qn('w:sectPr'))
    for child in list(frag):
        if sect is not None:
            sect.addprevious(child)
        else:
            body.append(child)
    path = tmp_path / name
    doc.save(str(path))
    return path, Document(str(path))


def _wr(text, preserve=True):
    space = ' xml:space="preserve"' if preserve else ''
    return '<w:r><w:t%s>%s</w:t></w:r>' % (space, escape(text))


def _run_texts(p_el):
    from docx.text.paragraph import Paragraph
    from docx.text.run import Run
    para = Paragraph(p_el, Document())
    return [R.describe_run(Run(r, para))['text']
            for r in R._iter_visible_runs(p_el)]


def _cli_runs(path):
    env = dict(os.environ, PYTHONIOENCODING='utf-8', PYTHONUTF8='1',
               PYTHONDONTWRITEBYTECODE='1')
    cp = subprocess.run([sys.executable, '-B', '-X', 'utf8',
                         str(R_SCRIPT), str(path), '--runs'],
                        capture_output=True, text=True, encoding='utf-8',
                        env=env, check=False)
    assert cp.returncode == 0, (cp.returncode, cp.stderr, cp.stdout)
    return json.loads(cp.stdout)


def _box_alt(choices, fallback=None):
    parts = ['<mc:AlternateContent>']
    for requires, inner in choices:
        parts.append('<mc:Choice Requires="%s"><wps:txbx>%s</wps:txbx>'
                     '</mc:Choice>' % (requires, inner))
    if fallback is not None:
        parts.append('<mc:Fallback><w:pict><v:shape><v:textbox>'
                     + fallback + '</v:textbox></v:shape></w:pict>'
                     '</mc:Fallback>')
    parts.append('</mc:AlternateContent>')
    return ''.join(parts)


def _txbx(inner):
    return '<w:txbxContent><w:p>' + inner + '</w:p></w:txbxContent>'


def _host_box(alt_xml):
    return ('<w:p><w:r><w:drawing><wp:inline><a:graphic>'
            '<a:graphicData uri="urn:p55:box">' + alt_xml
            + '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')


def _plain_math(spaces='   '):
    return ('<m:oMath><m:r><m:t xml:space="preserve">' + spaces
            + '</m:t></m:r></m:oMath>')


def test_direct_blank_math_is_not_rendered_as_visible_brackets(tmp_path):
    for spaces in ('', '   '):
        xml = '<w:p>' + _slot('w:x', '') + '</w:p>'
        xml = '<w:p>' + _wr('HEAD ') + _plain_math(spaces) + _wr(' TAIL') + '</w:p>'
        path, doc = _persist_body(tmp_path, xml, 'blank-math.docx')
        expected = 'HEAD  TAIL'
        assert R.extract_text(doc)['body'] == [expected]
        assert R._paragraph_text(doc.paragraphs[0]) == expected
        rec = R.extract_runs(doc)['paragraphs'][0]
        assert rec['text'] == expected
        assert [r['text'] for r in rec['runs']] == ['HEAD ', ' TAIL']
        cli = _cli_runs(path)
        assert cli['paragraphs'][0]['text'] == expected
    empty_doc, empty_math = _roundtrip_math(tmp_path, '')
    assert MT.linearize_omml(empty_math) == _in('')
    assert R.extract_text(empty_doc)['body'] == ['']


def test_blank_math_choice_falls_to_plain_fallback_in_text_runs_cli(tmp_path):
    blank = _plain_math('   ')
    alt = _alt([('w14', blank)], _wr('FB_RUN'))
    xml = '<w:p>' + _wr('HEAD ') + alt + _wr(' TAIL') + '</w:p>'
    path, doc = _persist_body(tmp_path, xml, 'blank-choice.docx')
    expected = 'HEAD FB_RUN TAIL'
    assert R.extract_text(doc)['body'] == [expected]
    assert MT.select_visible_branch(doc.paragraphs[0]._p.find(MT.MC_ALT)).tag == MT.MC_FALLBACK
    rec = R.extract_runs(doc)['paragraphs'][0]
    assert rec['text'] == expected
    assert [r['text'] for r in rec['runs']] == ['HEAD ', 'FB_RUN', ' TAIL']
    cli = _cli_runs(path)
    assert cli['paragraphs'][0]['text'] == expected
    assert [r['text'] for r in cli['paragraphs'][0]['runs']] == [
        'HEAD ', 'FB_RUN', ' TAIL']


def test_nonblank_native_math_choice_still_beats_plain_fallback(tmp_path):
    alt = _alt([('w14', _plain_math('MATH_ONLY'))], _wr('FB_PLAIN'))
    xml = '<w:p>' + _wr('HEAD ') + alt + _wr(' TAIL') + '</w:p>'
    _path, doc = _persist_body(tmp_path, xml, 'nonblank-math.docx')
    expected = 'HEAD ' + _in('MATH_ONLY') + ' TAIL'
    assert R.extract_text(doc)['body'] == [expected]
    rec = R.extract_runs(doc)['paragraphs'][0]
    assert rec['text'] == 'HEAD  TAIL'
    assert [r['text'] for r in rec['runs']] == ['HEAD ', ' TAIL']


@pytest.mark.parametrize('choices,fallback,expected', [
    ([('w55', _wr('   '))], None, '   '),
    ([('w55', _wr('   ')), ('w56', _wr('     '))], None, '   '),
    ([('w55', _wr('   '))], _wr('FALLBACK_VISIBLE'), 'FALLBACK_VISIBLE'),
    ([('w55', '<w:r><w:tab/></w:r>')], '<w:r><w:br/></w:r>', '\t'),
    ([('w55', '<w:r><w:tab/></w:r>')], _wr('S'), 'S'),
], ids=['single-choice-spaces', 'all-blank-first-wins',
        'blank-choice-visible-fallback', 'tab-beats-invisible-break',
        'tab-skipped-for-visible-fallback'])
def test_plain_whitespace_alt_text_runs_cli_agree(tmp_path, choices,
                                                  fallback, expected):
    alt = _alt(choices, fallback)
    xml = '<w:p>' + alt + '</w:p>'
    path, doc = _persist_body(tmp_path, xml, 'ws-alt.docx')
    assert R.extract_text(doc)['body'] == [expected]
    assert R._paragraph_text(doc.paragraphs[0]) == expected
    rec = R.extract_runs(doc)['paragraphs'][0]
    assert rec['text'] == expected
    assert ''.join(r['text'] for r in rec['runs']) == expected
    cli = _cli_runs(path)
    assert cli['paragraphs'][0]['text'] == expected
    assert ''.join(r['text'] for r in cli['paragraphs'][0]['runs']) == expected


def test_plain_whitespace_alt_with_neighbors_keeps_selected_exact_text(tmp_path):
    alt = _alt([('w55', _wr('   '))], None)
    xml = '<w:p>' + _wr('HEAD') + alt + _wr('TAIL') + '</w:p>'
    path, doc = _persist_body(tmp_path, xml, 'ws-neighbors.docx')
    expected = 'HEAD   TAIL'
    assert R.extract_text(doc)['body'] == [expected]
    rec = R.extract_runs(doc)['paragraphs'][0]
    assert rec['text'] == expected
    assert _cli_runs(path)['paragraphs'][0]['text'] == expected


def test_textbox_blank_math_is_not_a_visible_content_signal(tmp_path):
    choice = _box_alt([('wps', _txbx(_wr('HEAD ') + _plain_math('   ')
                                     + _wr(' TAIL')))], None)
    path, doc = _persist_body(tmp_path, _host_box(choice), 'blank-box.docx')
    boxes = R.iter_textboxes(doc.element.body)
    assert len(boxes) == 1
    expected = 'HEAD  TAIL'
    assert R.textbox_texts(doc.element.body, doc) == [expected]
    block = R.textbox_blocks(doc.element.body, doc)[0]
    assert block['paragraphs'] == [expected]
    rec = [x for x in R.extract_runs(doc)['paragraphs']
           if x['textbox'] is not None]
    assert len(rec) == 1 and rec[0]['text'] == expected
    assert _cli_runs(path)['paragraphs'][-1]['text'] == expected


def test_textbox_blank_math_choice_falls_back_to_visible_vml_box(tmp_path):
    alt = _box_alt([('w14', _txbx(_plain_math('   ')))],
                   _txbx(_wr('FB_VISIBLE')))
    _path, doc = _persist_body(tmp_path, _host_box(alt), 'fb-box.docx')
    boxes = R.iter_textboxes(doc.element.body)
    assert len(boxes) == 1 and R._box_flavor(boxes[0]) == 'vml'
    assert R.textbox_texts(doc.element.body, doc) == ['FB_VISIBLE']
    block = R.textbox_blocks(doc.element.body, doc)[0]
    assert block['flavor'] == 'vml'
    assert block['paragraphs'] == ['FB_VISIBLE']
    rec = [x for x in R.extract_runs(doc)['paragraphs']
           if x['textbox'] is not None]
    assert len(rec) == 1 and rec[0]['text'] == 'FB_VISIBLE'


def test_textbox_all_blank_math_choice_conservatively_keeps_first(tmp_path):
    alt = _box_alt([('w14', _txbx(_plain_math('  ')))],
                   _txbx(_plain_math('     ')))
    _path, doc = _persist_body(tmp_path, _host_box(alt), 'blank-first.docx')
    boxes = R.iter_textboxes(doc.element.body)
    assert len(boxes) == 1
    assert R._box_flavor(boxes[0]) == 'drawing-inline'
    assert R.textbox_texts(doc.element.body, doc) == ['']
    block = R.textbox_blocks(doc.element.body, doc)[0]
    assert block['flavor'] == 'drawing-inline'
    assert block['paragraphs'] == ['']


def test_plain_and_formula_mixed_paragraph_keeps_nonblank_math_behavior(tmp_path):
    xml = '<w:p>' + _wr('H') + _plain_math('M') + _wr('T') + '</w:p>'
    path, doc = _persist_body(tmp_path, xml, 'mixed.docx')
    expected = 'H' + _in('M') + 'T'
    assert R.extract_text(doc)['body'] == [expected]
    rec = R.extract_runs(doc)['paragraphs'][0]
    assert rec['text'] == 'HT'
    assert _cli_runs(path)['paragraphs'][0]['text'] == 'HT'


def test_movefrom_and_legacy_behavior_remains(tmp_path):
    hidden = ('<w:moveFrom w:id="1" w:author="p55"><w:r>'
              '<w:t>HIDDEN</w:t></w:r></w:moveFrom>')
    alt = _alt([('w55', hidden)], _wr('FB'))
    legacy = ('<w:r><w:object><o:OLEObject ProgID="Equation.3" '
              'xmlns:o="urn:schemas-microsoft-com:office:office"/>'
              '</w:object></w:r>')
    alt2 = _alt([('w55', legacy)], _wr('NOT_USED'))
    xml = '<w:p>' + alt + alt2 + '</w:p>'
    _path, doc = _persist_body(tmp_path, xml, 'legacy.docx')
    expected = 'FB' + MT.LEGACY_EQUATION_PLACEHOLDER
    assert R.extract_text(doc)['body'] == [expected]
    rec = R.extract_runs(doc)['paragraphs'][0]
    assert rec['text'] == 'FB'
