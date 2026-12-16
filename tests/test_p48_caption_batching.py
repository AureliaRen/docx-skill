# -*- coding: utf-8 -*-
"""P48 explicit per-build caption/cross-reference batching.

The batch object is opt-in (docx_create.main makes one per build).  These
tests pin three properties: (1) no full-document rescan on ordinary captions
and references; (2) the resulting XML matches the untouched one-shot path,
including numbering, bookmark ids/names, fields and cached text; (3) rare or
external edits invalidate/re-sample instead of trusting stale state.
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest
from lxml import etree

SCRIPTS = Path(__file__).resolve().parents[1] / 'scripts'
sys.path.insert(0, str(SCRIPTS))

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

import docx_create as dc  # noqa: E402
import docx_crossref as dx  # noqa: E402
import docx_validate as dv  # noqa: E402


def _caption_args(index, block, default_label='图'):
    return dc._caption_args(index, dc._with_caption_defaults(block, doc=object()),
                            default_label=default_label)


def _ref_args(block, index, prefix=''):
    block = dict(block, target=block.get('target', ''))
    return dc._crossref_field_args(block, index, prefix)


def _build(blocks, batched=True, seed=None):
    doc = Document()
    if seed is not None:
        seed(doc)
    ctx = dx.new_caption_batch(doc) if batched else None
    failures, pending = [], []
    for i, block in enumerate(blocks):
        kwargs = dict(blocks=blocks, index=i, formula_failures=failures,
                      pending_static_refs=pending)
        if ctx is not None:
            kwargs['batch_context'] = ctx
        dc.add_block(doc, block, **kwargs)
    if ctx is None:
        refs = dc._flush_pending_static_refs(doc, pending)
    else:
        refs = dc._flush_pending_static_refs(doc, pending, batch_context=ctx)
    assert not failures and not pending
    return doc, ctx, refs


def _body_xml(doc):
    return etree.tostring(doc.element.body, encoding='unicode')


def _owns_document(doc, ctx):
    return getattr(doc, dx._CAPTION_BATCH_OWNER_ATTR, None) is ctx._token


def _assert_unique_anchors(doc):
    names = [b.get(qn('w:name')) for b in
             doc.element.body.iter(qn('w:bookmarkStart'))]
    ids = [b.get(qn('w:id')) for b in
           doc.element.body.iter(qn('w:bookmarkStart'))]
    assert len(names) == len(set(names))
    assert len(ids) == len(set(ids))
    anchors = dx.check_crossref_anchors(doc)
    assert not anchors['duplicate_names'] and not anchors['missing']
    assert not anchors['invalid_names']


def _seed_bookmarks(doc):
    p = doc.add_paragraph('已有锚点')
    dc._bookmark_para(p, '_Ref7')
    p = doc.add_paragraph('另一个锚点')
    dc._bookmark_para(p, '_Ref12')


MIXED_BLOCKS = [
    {'type': 'heading', 'text': '第一章', 'level': 1, 'bookmark': 'anchor_h1'},
    {'type': 'paragraph', 'text': '前置正文', 'bookmark': '_Ref15'},
    {'type': 'bullet_list', 'items': ['甲', '乙']},
    {'type': 'numbered_list', 'items': ['第一', '第二'],
     'bookmark_prefix': 'num_'},
    {'type': 'caption', 'label': '图', 'text': '第一张', 'bookmark': 'fig_same'},
    {'type': 'paragraph', 'text': '静态和字段引用：', 'bookmark': 'anchor_refs'},
    {'type': 'crossref', 'target': 'fig_same', 'static': True, 'prefix': '静态 '},
    {'type': 'crossref', 'target': 'fig_same_2', 'prefix': '字段 '},
    {'type': 'caption', 'label': '图', 'text': '第二张', 'bookmark': 'fig_same'},
    {'type': 'caption', 'label': '图', 'text': '不建引用', 'ref_bookmark': False},
    {'type': 'caption', 'label': '图 A', 'text': '带空格标签',
     'bookmark': 'weird_space', 'ref_bookmark': False},
    {'type': 'table_caption', 'text': '表题注', 'bookmark': 'tbl_cap'},
    {'type': 'table', 'header': ['A', 'B'], 'rows': [['1', '2']]},
    {'type': 'table', 'header': ['C', 'D'], 'rows': [['3', '4']],
     'caption': '表内题注', 'caption_bookmark': 'inline_cap'},
    {'type': 'paragraph', 'text': '整段引用：', 'bookmark': 'anchor_para'},
    {'type': 'crossref', 'target': '_Ref16', 'prefix': '整段 ', 'suffix': '。'},
    {'type': 'crossref', 'target': 'inline_cap', 'format': 'above-below'},
    {'type': 'crossref', 'target': 'tbl_cap', 'static': True,
     'prefix': '静态表[', 'suffix': ']'},
    {'type': 'page_break'},
    {'type': 'toc', 'instr': 'TOC \\o "1-3" \\h \\z \\u'},
    {'type': 'caption', 'label': '图', 'text': '跨节前', 'ref_bookmark': True},
    {'type': 'section_break', 'start_type': 'new_page'},
    {'type': 'caption', 'label': '图', 'text': '跨节后', 'bookmark': 'post_fig'},
    {'type': 'paragraph', 'text': '后节引用：', 'bookmark': 'anchor_after'},
    {'type': 'crossref', 'target': 'post_fig', 'static': True, 'prefix': '后 '},
    {'type': 'crossref', 'target': '_Ref20', 'prefix': '字段后 '},
]


def test_mixed_builder_batch_matches_stateless_xml_and_validates(tmp_path):
    stateless, _, refs_plain = _build(MIXED_BLOCKS, batched=False,
                                      seed=_seed_bookmarks)
    batched, ctx, refs_batch = _build(MIXED_BLOCKS, batched=True,
                                      seed=_seed_bookmarks)
    assert refs_batch == refs_plain
    assert _body_xml(batched) == _body_xml(stateless)
    assert ctx._ready
    names = [b.get(qn('w:name')) for b in
             batched.element.body.iter(qn('w:bookmarkStart'))]
    # Seed ids/names, block bookmarks and captions all share one sequence.
    assert len(names) == len(set(names))
    assert {'fig_same', 'fig_same_2', '图_3', 'weird_space', 'tbl_cap',
            'inline_cap', 'post_fig', 'num_1', 'num_2'} <= set(names)
    assert {'_Ref16', '_Ref17', '_Ref18', '_Ref19', '_Ref20', '_Ref21'} <= set(names)
    # The pre-existing high numbers win over small consecutive ones.
    assert '_Ref1' not in names and '_Ref8' not in names
    # The odd label with a space is counted under its first token '图'.
    seq = dx.seq_counters(batched)
    assert seq['图'] == 6 and seq['表'] == 2
    ids = [int(b.get(qn('w:id'))) for b in
           batched.element.body.iter(qn('w:bookmarkStart'))]
    assert len(ids) == len(set(ids))
    anchors = dx.check_crossref_anchors(batched)
    assert not anchors['missing'] and not anchors['invalid_names']
    assert not anchors['duplicate_names']
    out = tmp_path / 'mixed.docx'
    batched.save(str(out))
    report = dv.validate(str(out))
    assert report['ok'], report['issues']


def test_plain_batch_does_not_rescan_full_document(monkeypatch):
    doc = Document()
    ctx = dx.new_caption_batch(doc)

    def forbidden(*args, **kwargs):
        raise AssertionError('full-document helper called on the batch path')

    for name in ('all_bookmarks', 'bookmark_paragraphs', 'seq_counters',
                 'next_ref_name', 'next_bm_id', 'paragraph_at',
                 'content_text_result', 'cached_result', '_cached_for',
                 'list_number_for'):
        monkeypatch.setattr(dx, name, forbidden)
    failures, pending = [], []
    n = 8
    blocks = []
    for i in range(n):
        blocks.extend([
            {'type': 'caption', 'label': '图', 'text': '探针 %d' % i},
            {'type': 'paragraph', 'text': '正文 %d' % i},
            {'type': 'crossref', 'target': '图_%d' % (i + 1), 'prefix': '见'},
            {'type': 'crossref', 'target': '图_%d' % (i + 1), 'static': True},
        ])
    for i, block in enumerate(blocks):
        dc.add_block(doc, block, blocks=blocks, index=i,
                     formula_failures=failures, pending_static_refs=pending,
                     batch_context=ctx)
    refs = dc._flush_pending_static_refs(doc, pending, batch_context=ctx)
    assert len(refs) == n and not failures and not pending
    assert len(doc.paragraphs) == 2 * n
    assert len(list(doc.element.body.iter(qn('w:bookmarkStart')))) == 2 * n
    assert ctx._ready and ctx._ref_max == n and _owns_document(doc, ctx)


def test_reserved_mint_names_stay_stateless_and_captions_ignore_reservation():
    doc = Document()
    assert dx.minted_ref_names(doc, 2) == ['_Ref1', '_Ref2']
    # Stateless next_ref_name ignores reservations, as before.
    assert dx.next_ref_name(doc) == '_Ref1'
    ctx = dx.new_caption_batch(doc)
    blocks = [{'type': 'caption', 'label': '图', 'text': '一'}]
    dc.add_block(doc, blocks[0], blocks=blocks, index=0, batch_context=ctx)
    assert dx.next_ref_name(doc) == '_Ref2'
    doc2 = Document()
    ctx2 = dx.new_caption_batch(doc2)
    for i, block in enumerate([blocks[0], {'type': 'caption', 'label': '图', 'text': '二'}]):
        dc.add_block(doc2, block, index=i, batch_context=ctx2)
    names = [b.get(qn('w:name')) for b in doc2.element.body.iter(qn('w:bookmarkStart'))]
    assert set(names) == {'图_1', '_Ref1', '图_2', '_Ref2'} and len(names) == 4


def test_explicit_batch_caption_divergent_options_match_stateless():
    specs = [
        dict(label='图', text='整段锚', bookmark_span='paragraph',
             ref_bookmark=False, bookmark='whole_fig'),
        dict(label='"图Q"', text='引号标签', bookmark='quote_fig',
             ref_bookmark=True),
        dict(label='图', text='默认', bookmark=None, ref_bookmark=True),
        dict(label='表', text='带样式', bookmark='styled', ref_bookmark=True,
             pstyle='Caption'),
    ]
    def run(batched):
        doc = Document()
        ctx = dx.new_caption_batch(doc) if batched else None
        blocks = [{'type': 'caption', **spec} for spec in specs]
        for i, block in enumerate(blocks):
            kw = {'blocks': blocks, 'index': i}
            if ctx is not None:
                kw['batch_context'] = ctx
            dc.add_block(doc, block, **kw)
        return doc
    assert _body_xml(run(True)) == _body_xml(run(False))


def test_recaption_invalidates_then_next_build_step_resamples():
    doc = Document()
    ctx = dx.new_caption_batch(doc)
    first = {'type': 'caption', 'label': '图', 'text': '旧题注'}
    dc.add_block(doc, first, index=0, batch_context=ctx)
    result = dx.cmd_caption(
        doc, _caption_args(0, {'label': '图', 'text': '新题注',
                                'bookmark': None}, default_label='图'),
        batch=ctx)
    assert result['recaption'] is True and result['number'] == 1
    assert not ctx._ready
    second = {'type': 'caption', 'label': '图', 'text': '下一张'}
    dc.add_block(doc, second, index=1, batch_context=ctx)
    assert doc.paragraphs[1].text.startswith('图 2')
    # Compare with the same operations on the stateless path.
    plain = Document()
    dc.add_block(plain, first, index=0)
    dx.cmd_caption(plain, _caption_args(0, {'label': '图', 'text': '新题注',
                                            'bookmark': None}, default_label='图'))
    dc.add_block(plain, second, index=1)
    assert _body_xml(doc) == _body_xml(plain)


def test_nonfresh_target_falls_back_and_next_step_recovers():
    doc = Document()
    target = doc.add_paragraph('')
    ctx = dx.new_caption_batch(doc)
    args = _caption_args(0, {'label': '图', 'text': '已有空段',
                             'bookmark': None}, default_label='图')
    res = dx.cmd_caption(doc, args, batch=ctx)
    assert res['ok'] and not res['recaption'] and res['bookmark'] == '图_1'
    assert not ctx._ready
    blocks = [{'type': 'caption', 'label': '图', 'text': '批内新段'}]
    dc.add_block(doc, blocks[0], blocks=blocks, index=0, batch_context=ctx)
    assert doc.paragraphs[1].text.startswith('图 2')
    # same output as the stateless route
    plain = Document()
    plain.add_paragraph('')
    dx.cmd_caption(plain, args)
    dc.add_block(plain, blocks[0], blocks=blocks, index=0)
    assert _body_xml(doc) == _body_xml(plain)


def test_external_paragraph_insert_resamples_before_resolving_index():
    doc = Document()
    ctx = dx.new_caption_batch(doc)
    first = {'type': 'caption', 'label': '图', 'text': '第一张'}
    dc.add_block(doc, first, index=0, batch_context=ctx)
    doc.add_paragraph('')  # stateless edit: batch has not seen this object
    args = _caption_args(1, {'label': '图', 'text': '外部空段',
                             'bookmark': None}, default_label='图')
    res = dx.cmd_caption(doc, args, batch=ctx)
    assert res['ok'] and res['number'] == 2 and res['bookmark'] == '图_2'
    assert doc.paragraphs[1].text.startswith('图 2')
    # The fallback used a fresh sample and left state invalidated; next create
    # block still produces the right third caption and unique _Ref names.
    third = {'type': 'caption', 'label': '图', 'text': '第三张'}
    dc.add_block(doc, third, index=2, batch_context=ctx)
    assert doc.paragraphs[2].text.startswith('图 3')
    names = [b.get(qn('w:name')) for b in doc.element.body.iter(qn('w:bookmarkStart'))]
    assert set(names) == {'图_1', '_Ref1', '图_2', '_Ref2', '图_3', '_Ref3'}
    assert len(names) == 6


def test_register_paragraph_only_accepts_expected_body_growth():
    doc = Document()
    ctx = dx.new_caption_batch(doc)
    p = doc.add_paragraph('x')
    doc.add_paragraph('untracked')
    ctx.register_paragraphs([p], fresh=True)
    assert not ctx._ready
    ctx.ensure_current()
    assert ctx.paragraph_count() == 2 and ctx._ready
    assert not ctx.can_caption_fresh(ctx.paragraph_at(0))


def test_audit_stateless_caption_then_batch_resamples_and_matches_plain(tmp_path):
    """Audit blocker: an in-place write does not change body child count."""
    def make_doc():
        doc = Document()
        doc.add_paragraph('')            # existing blank, not created by batch
        return doc

    doc = make_doc()
    ctx = dx.new_caption_batch(doc)
    assert _owns_document(doc, ctx)
    dx.cmd_caption(doc, _caption_args(0, {'label': '图', 'text': '非批先写',
                                          'bookmark': None}))
    # The ready flag may still be True; ownership is the authority.
    assert not _owns_document(doc, ctx)
    block = {'type': 'caption', 'label': '图', 'text': '批式后写'}
    dc.add_block(doc, block, blocks=[block], index=0, batch_context=ctx)
    assert _owns_document(doc, ctx)
    assert [p.text for p in doc.paragraphs] == ['图 1  非批先写', '图 2  批式后写']
    assert dx.seq_counters(doc) == {'图': 2}
    _assert_unique_anchors(doc)

    plain = make_doc()
    dx.cmd_caption(plain, _caption_args(0, {'label': '图', 'text': '非批先写',
                                            'bookmark': None}))
    dc.add_block(plain, block, blocks=[block], index=0)
    assert _body_xml(doc) == _body_xml(plain)
    out = tmp_path / 'audit-counterexample-fixed.docx'
    doc.save(str(out))
    assert dv.validate(str(out))['ok']


def test_reverse_batch_stateless_batch_invalidates_and_matches_plain(tmp_path):
    def make_doc():
        doc = Document()
        doc.add_paragraph('')
        return doc

    doc = make_doc()
    ctx = dx.new_caption_batch(doc)
    first = {'type': 'caption', 'label': '图', 'text': '批式先写'}
    third = {'type': 'caption', 'label': '图', 'text': '批式再写'}
    dc.add_block(doc, first, blocks=[first], index=0, batch_context=ctx)
    assert _owns_document(doc, ctx)
    dx.cmd_caption(doc, _caption_args(0, {'label': '图', 'text': '非批后写',
                                          'bookmark': None}))
    assert not _owns_document(doc, ctx)
    dc.add_block(doc, third, blocks=[third], index=2, batch_context=ctx)
    assert _owns_document(doc, ctx)
    assert [p.text for p in doc.paragraphs] == [
        '图 2  非批后写', '图 1  批式先写', '图 3  批式再写']
    assert dx.seq_counters(doc) == {'图': 3}
    _assert_unique_anchors(doc)

    plain = make_doc()
    dc.add_block(plain, first, blocks=[first], index=0)
    dx.cmd_caption(plain, _caption_args(0, {'label': '图', 'text': '非批后写',
                                            'bookmark': None}))
    dc.add_block(plain, third, blocks=[third], index=2)
    assert _body_xml(doc) == _body_xml(plain)
    out = tmp_path / 'reverse-counterexample-fixed.docx'
    doc.save(str(out))
    assert dv.validate(str(out))['ok']


def test_two_precreated_contexts_alternate_without_reusing_stale_counters(tmp_path):
    doc = Document()
    ctx_a = dx.new_caption_batch(doc)
    ctx_b = dx.new_caption_batch(doc)       # both snapshots predate all writes
    assert _owns_document(doc, ctx_b) and not _owns_document(doc, ctx_a)
    turns = [('A1', ctx_a), ('B1', ctx_b), ('A2', ctx_a), ('B2', ctx_b)]
    plain = Document()
    for i, (text, ctx) in enumerate(turns):
        block = {'type': 'caption', 'label': '图', 'text': text}
        dc.add_block(doc, block, blocks=[block], index=i, batch_context=ctx)
        assert _owns_document(doc, ctx)
        other = ctx_b if ctx is ctx_a else ctx_a
        assert not _owns_document(doc, other)
        dc.add_block(plain, block, blocks=[block], index=i)
    assert [p.text for p in doc.paragraphs] == [
        '图 1  A1', '图 2  B1', '图 3  A2', '图 4  B2']
    assert dx.seq_counters(doc) == {'图': 4}
    assert _body_xml(doc) == _body_xml(plain)
    _assert_unique_anchors(doc)
    out = tmp_path / 'two-contexts-fixed.docx'
    doc.save(str(out))
    assert dv.validate(str(out))['ok']


@pytest.mark.parametrize('static', [False, True], ids=['field', 'static-text'])
def test_stateless_ref_writes_revoke_owner_and_next_batch_resamples(monkeypatch, static):
    doc = Document()
    p = doc.add_paragraph('锚点')
    dc._bookmark_para(p, 'anchor')
    ctx = dx.new_caption_batch(doc)
    first = {'type': 'caption', 'label': '图', 'text': '先批式'}
    dc.add_block(doc, first, blocks=[first], index=0, batch_context=ctx)
    assert _owns_document(doc, ctx)
    ref_args = dc._crossref_field_args({'target': 'anchor', 'static': static}, 0, '')
    dx.cmd_ref(doc, ref_args)                # deliberately no batch argument
    assert not _owns_document(doc, ctx)
    sample_calls = []
    original_sample = ctx._sample
    def counting_sample():
        sample_calls.append(1)
        return original_sample()
    monkeypatch.setattr(ctx, '_sample', counting_sample)
    second = {'type': 'caption', 'label': '图', 'text': '引用后批式'}
    dc.add_block(doc, second, blocks=[second], index=1, batch_context=ctx)
    assert len(sample_calls) == 1 and _owns_document(doc, ctx)
    assert [p.text for p in doc.paragraphs][-2:] == ['图 1  先批式', '图 2  引用后批式']
    assert dx.seq_counters(doc) == {'图': 2}
    _assert_unique_anchors(doc)


def test_stateless_recaption_revokes_owner_and_batch_matches_plain(monkeypatch):
    old = {'label': '图', 'text': '旧题', 'bookmark': None}
    new = {'label': '图', 'text': '改题', 'bookmark': None}
    added = {'type': 'caption', 'label': '图', 'text': '批式新增'}
    last = {'type': 'caption', 'label': '图', 'text': '恢复后再加'}
    plain = Document()
    plain.add_paragraph('')
    dx.cmd_caption(plain, _caption_args(0, old))
    dc.add_block(plain, added, blocks=[added], index=0)
    recaption_plain = dx.cmd_caption(plain, _caption_args(0, new))
    dc.add_block(plain, last, blocks=[last], index=1)

    doc = Document()
    doc.add_paragraph('')
    dx.cmd_caption(doc, _caption_args(0, old))
    ctx = dx.new_caption_batch(doc)
    dc.add_block(doc, added, blocks=[added], index=0, batch_context=ctx)
    assert _owns_document(doc, ctx)
    recaption_batch = dx.cmd_caption(doc, _caption_args(0, new))
    assert recaption_batch['recaption'] and recaption_batch == recaption_plain
    assert not _owns_document(doc, ctx)
    sample_calls = []
    original_sample = ctx._sample
    def counting_sample():
        sample_calls.append(1)
        return original_sample()
    monkeypatch.setattr(ctx, '_sample', counting_sample)
    dc.add_block(doc, last, blocks=[last], index=1, batch_context=ctx)
    assert len(sample_calls) == 1 and _owns_document(doc, ctx)
    assert [p.text for p in doc.paragraphs] == [
        '图 1  改题', '图 2  批式新增', '图 3  恢复后再加']
    assert _body_xml(doc) == _body_xml(plain)
    _assert_unique_anchors(doc)


def test_batch_caption_exception_after_mutation_invalidates_for_retry(monkeypatch):
    doc = Document()
    ctx = dx.new_caption_batch(doc)
    original = dx._bookmark_pair
    def explode(*args, **kwargs):
        raise RuntimeError('injected after clear')
    monkeypatch.setattr(dx, '_bookmark_pair', explode)
    block = {'type': 'caption', 'label': '图', 'text': '中途失败'}
    with pytest.raises(RuntimeError, match='injected after clear'):
        dc.add_block(doc, block, blocks=[block], index=0, batch_context=ctx)
    assert not ctx._ready and not _owns_document(doc, ctx)
    monkeypatch.setattr(dx, '_bookmark_pair', original)
    retry = {'type': 'caption', 'label': '图', 'text': '恢复后的第一张'}
    dc.add_block(doc, retry, blocks=[retry], index=1, batch_context=ctx)
    assert ctx._ready and _owns_document(doc, ctx)
    assert [p.text for p in doc.paragraphs] == ['', '图 1  恢复后的第一张']
    assert dx.seq_counters(doc) == {'图': 1}
    _assert_unique_anchors(doc)


@pytest.mark.parametrize('external_name,expected_caption,expected_ref', [
    ('图_1', '图_1_1', '_Ref1'),
    ('_Ref1', '图_1', '_Ref2'),
], ids=['occupies-caption-name', 'occupies-ref-name'])
def test_stateless_bookmark_revokes_owner_and_collision_matches_plain(
        external_name, expected_caption, expected_ref):
    def make_doc():
        doc = Document()
        doc.add_paragraph('外部已有段落')
        return doc

    doc = make_doc()
    ctx = dx.new_caption_batch(doc)
    assert _owns_document(doc, ctx)
    args = dc._Ns(index=0, name=external_name)
    assert dx.cmd_bookmark(doc, args)['bookmark'] == external_name
    assert not _owns_document(doc, ctx)
    block = {'type': 'caption', 'label': '图', 'text': '批式新增'}
    dc.add_block(doc, block, blocks=[block], index=1, batch_context=ctx)
    assert ctx._ready and _owns_document(doc, ctx)
    names = [b.get(qn('w:name')) for b in
             doc.element.body.iter(qn('w:bookmarkStart'))]
    assert set(names) == {external_name, expected_caption, expected_ref}
    assert len(names) == 3
    assert dx.seq_counters(doc) == {'图': 1}
    _assert_unique_anchors(doc)
    # A rejected duplicate is not a write: original error remains and the
    # current batch keeps ownership with XML untouched.
    before = _body_xml(doc)
    with pytest.raises(SystemExit, match='bookmark already exists: ' + external_name):
        dx.cmd_bookmark(doc, dc._Ns(index=0, name=external_name))
    assert _owns_document(doc, ctx) and _body_xml(doc) == before

    plain = make_doc()
    dx.cmd_bookmark(plain, dc._Ns(index=0, name=external_name))
    dc.add_block(plain, block, blocks=[block], index=1)
    assert _body_xml(doc) == _body_xml(plain)


def test_renumber_keeps_owner_and_batch_reads_refreshed_values_live():
    def run(batched):
        doc = Document()
        ctx = dx.new_caption_batch(doc) if batched else None
        def add(block, index):
            kw = {'batch_context': ctx} if ctx is not None else {}
            dc.add_block(doc, block, blocks=[block], index=index, **kw)
        add({'type': 'caption', 'label': '图', 'text': '甲'}, 0)
        add({'type': 'paragraph', 'text': '引用：'}, 1)
        add({'type': 'crossref', 'target': '图_1', 'prefix': '见'}, 1)
        # Make both cached results stale, then let cmd_renumber refresh them.
        for paragraph, prefix, stale in ((doc.paragraphs[0], 'SEQ ', '99'),
                                         (doc.paragraphs[1], 'REF ', '77')):
            nodes = dx._field_nodes(paragraph._p)
            i = next(j for j, e in enumerate(nodes) if e.tag == dx._INSTR
                     and (e.text or '').strip().startswith(prefix))
            cached = next(e for e in nodes[i + 1:] if e.tag == dx._T)
            cached.text = stale
        result = dx.cmd_renumber(doc, dc._Ns())
        assert result['seq_updated'] == 1 and result['ref_updated'] == 1
        if ctx is not None:
            assert ctx._ready and _owns_document(doc, ctx)
        add({'type': 'caption', 'label': '图', 'text': '乙'}, 2)
        add({'type': 'crossref', 'target': '图_2', 'prefix': '再引'}, 2)
        if ctx is not None:
            assert ctx._ready and _owns_document(doc, ctx)
        return doc

    doc = run(True)
    plain = run(False)
    assert [p.text for p in doc.paragraphs][-1] == '图 2  乙再引2'
    assert _body_xml(doc) == _body_xml(plain)
    assert dx.seq_counters(doc) == {'图': 2}
    _assert_unique_anchors(doc)
