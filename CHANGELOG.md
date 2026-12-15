# Changelog

All notable changes to this project are documented here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.3.13] - 2026-12-16

### Fixed

- **The P47 docs-sync gate test now succeeds in an installed copy without
  `.github/`.** `test_readme_current_ci_gate_matches_ci_yml` reads
  `.github/workflows/ci.yml`, which is intentionally excluded from both
  installed skill directories. In an installed copy the test now skips with
  the explicit reason `.github/workflows/ci.yml is not shipped in installed
  copies`; repository and CI checkouts still parse the workflow and enforce
  the same constants and README wording. This fixes the sole failure in the
  v1.3.12 installed-copy self-test (4099 passed / 339 skipped / 1 failed on
  both copies); the fixed installed self-test reads 4099 passed / 340 skipped
  / 0 failed. No runtime script, shipped doc, or test count changes.

## [1.3.12] - 2026-12-15

### Added

- **`docx_crossref ref` inserts several cross-references in one call.**
  `--target` is repeatable and each occurrence is one literal bookmark name
  (commas and spaces preserved); the older `--targets` spelling splits on
  commas, strips whitespace and rejects empty pieces, and may also be repeated.
  The two spellings are mutually exclusive and one is required. Names stay in
  the given order and duplicates are removed keeping the first occurrence. Every target is validated before the paragraph is touched: any
  missing bookmark exits `1` and leaves the file unchanged (`--allow-missing`
  skips the check for forward references). `--prefix` and `--suffix` are
  written once at batch level, each target gets its own field or static run,
  and an explicit `--cached` applies to every target. The JSON report adds
  `references[]` with `target`, `cached`, `switch`, `field`, `anchor`,
  `hyperlink` (and `warning: "empty-cached"` when applicable); the legacy
  single-target top-level keys mirror the first target. `docx_create`'s
  `crossref` block still supports a single `target` only.
- **`docx_crossref ref --static --targets ... --merge-contiguous` compresses
  contiguous numeric citations.** The option needs `--static` plus at least two
  distinct targets via repeated `--target` or `--targets`; `--cached` and
  `--hyperlink` are rejected. (P47 also corrected the out-of-date claim that
  `--target` was refused — both spellings share the resolver.) Each target's
  auto-derived cached value must be zero or more Unicode P-punctuation or
  Z-whitespace wrapper characters, then an ASCII decimal integer `[0-9]+`, then
  the matching wrapper; all wrappers must be identical. `#`, `§`, hyphen/comma,
  fullwidth comma, U+2212 and every `Pd` dash punctuation are refused, as are
  non-ASCII digits, multi-digit leading zeros, empty, non-numeric or duplicate
  numbers. In particular `"图 1"`, `"Fig. 1"`, `#1` and `§1` are refused, while
  `[ 8 ]` and `（8）` are valid. Numbers are sorted
  ascending; runs of three or more collapse to `a-b`, a pair stays `a,b`,
  singletons stay `a`, groups join with commas, and the shared wrapper is
  applied once around the result (`[8]` through `[10]` → `[8-10]`,
  `[11][12]` → `[11,12]`, `[1][2][3][5][6][7]` → `[1-3,5-7]`,
  `[8][9][10][12]` → `[8-10,12]`, unordered `[10][8][9]` → `[8-10]`).
  The paragraph gets prefix (when given), one merged plain run with the
  requested `vert_align`, and suffix (when given); no field is written. Field
  mode cannot merge because one `REF` field resolves to one bookmark's full
  result. JSON reports `merge_contiguous: true`, `merged: true`, `text`,
  `groups` (`text`/`targets`/`numbers`/`cached` in output order),
  `references` in request order and `mode: "static"`.
- **`docx_numbering define` writes level run properties and takes font
  options.** Every `lvl` now carries
  `<w:rPr><w:rFonts w:hint="default"/></w:rPr>` after `pPr` in schema order,
  matching Word's own shape. `--font NAME` sets `ascii`, `hAnsi`,
  `eastAsia` and `cs`; `--east-asia-font NAME` overrides only
  `eastAsia` and wins over `--font` on that slot. The JSON report adds
  `rPr`, `font`, `east_asia_font` and `rFonts`.
- **`docx_edit insert-many` inserts an ordered batch of paragraphs before one
  body anchor.** Usage: `insert-many in.docx --index N (--texts JSON | --texts-file
  UTF-8_FILE) [--style S] [-o out]`. The two payload sources are mutually
  exclusive and one is required; the payload must be valid JSON, a non-empty
  array, every element a string. Payload, index and style are validated before
  the document is modified: bad input exits `2` with one `error:` line on
  stderr and writes nothing, and an unknown style fails as it does in
  `insert` (python-docx `KeyError`, not a usage error). The index follows
  `insert`: 0-based body paragraphs only, `[0, N-1]` on a non-empty body
  (`index == N` is not an append), only `0` on an empty body. Paragraphs
  keep array order before the original anchor; JSON returns `inserted`,
  `inserted_at` (measured body positions) and `texts`.
- **`docx_validate` reports two cross-reference anchor warnings.**
  `dangling-ref` aggregates every `REF` / `PAGEREF` field or
  `w:hyperlink/@w:anchor` whose bookmark does not exist in the body, with
  `count`, `targets` and per-target field/hyperlink occurrence counts;
  `orphan-ref-bookmark` aggregates `_Ref` plus optional digits bookmarks that
  no such field or anchor references, with `count` and `targets`. The scan
  covers body `w:instrText` (including instructions nested in
  `w:hyperlink`) and hyperlink anchors, ignores `_Toc*`, ordinary bookmarks
  and `_Reference`, and does not touch relationship ids (still
  `unresolved-reference`). Both are warnings: `ok` and the exit code do not
  change.
- **`pdf_export.ps1 -UpdateFields` refreshes fields and saves the source
  document before exporting.** The default remains a read-only open: no field
  update, no `Save()`, original `.docx` bytes unchanged (stale TOC / REF /
  SEQ caches therefore travel into the PDF). With `-UpdateFields` the script
  opens writable, fails early if Word still reports `$doc.ReadOnly`, runs
  `$doc.Fields.Update()`, walks `StoryRanges` and each `NextStoryRange`
  chain to update headers, footers and other stories, calls `$doc.Save()`
  in place on the original `.docx` (Word may rewrite the OOXML serialization
  and metadata and changes mtime; keep a backup), then exports the PDF. A
  failure while updating or saving skips the export; if saving succeeded and
  export later fails, the saved document stays updated. `finally` still
  closes, quits and releases the COM objects.

### Changed

- **`docx_crossref` and `docx_create` validate types and cross-reference
  targets more strictly.** In a spec, `hyperlink`, `static`, `no_mergeformat`,
  `superscript` and `own_paragraph` must be real JSON booleans (no string or
  number truthiness), `format` and `vert_align` must be legal enum strings;
  violations are spec errors, exit `2`, `ok: false`, zero files. Explicit empty
  or wrongly cased CLI `--format` is a usage error. Static references in a
  `docx_create` batch are deferred until all blocks exist so forward captions
  resolve in source order and are included in final resolved/dangling results;
  an auto-derived blank static value exits `2` with `ok: false` and no save,
  while an explicit cached missing target fails final validation with exit `1`
  and no output. Field mode and direct calls stay immediate.
- **`docx_create` keeps numeric header/footer text and honours paragraph
  `bottom_border: false`.** Numeric `header` / `footer` values `0`, `0.0` and
  negatives are emitted as text; `null` or absence still omits the part. On a
  paragraph, `bottom_border: false` removes direct `pBdr` and, when a base
  style still supplies a bottom border, writes an explicit schema-ordered
  `w:pBdr/w:bottom w:val="nil"`; inherited `nil`/`none` or ordinary borderless
  paragraphs gain nothing, and `true` is unchanged.
- **`docx_common.replace_in_paragraph` / `docx_edit replace` use one
  left-to-right non-overlapping snapshot scan.** Hits spanning runs are
  attributed to their original runs, each run's edits apply right-to-left so
  offsets stay stable, replacement inherits the hit-start run's formatting,
  and the returned count remains the number of occurrences in the original
  snapshot. Only direct `para.runs` are covered.
- **`docx_read --runs` now derives runs, text and `mixed_format` from one
  XML-order pass over visible runs.** It includes hyperlink/fldSimple/ins/
  moveTo/inline sdt and other transparent wrappers, excludes del/moveFrom and
  field instruction `instrText`, keeps complex-field control runs as empty-text
  fields and retains their results. `text` equals the joined run texts; `--text`,
  `--blocks` and `--md` are unchanged.
- **`table_width sync` now validates widths instead of copying the first
  `tcW`.** Rows are expanded by `gridSpan` and must supply positive integer
  dxa widths for every column; rows are joined with prefix-sum constraints and
  contradictory or insufficient widths are reported. Only when no row has dxa
  tcW does it fall back to `tblGrid` with exactly n positive integers. Width
  arguments must be finite positive values yielding positive dxa integers and
  are validated before opening the package (exit `2`, unchanged XML). A bad
  table is skipped with a reason while good tables are still written (exit 0);
  if all tables are skipped nothing is written and the exit is `1`.
- **`fix_fonts` now traverses every run owned by a paragraph.** `_owned_runs`
  covers hyperlink/ins/sdt/smartTag/fldSimple and similar wrappers while
  skipping nested paragraphs and text boxes; counts include those runs and
  plain direct-run documents keep their behaviour.
- **`fix_zoom` now uses lxml namespace-aware parsing instead of regular
  expressions.** Alternate prefixes, quotes, whitespace and self-closing or
  paired tags work; existing expanded `percent` values (including
  `bestFit` + `percent` mixed states) stay untouched, foreign namespaces are
  ignored, malformed settings raise and the CLI exits `1` without writes, and
  unchanged XML is returned byte-for-byte.
- **`merge_docs` checks relationships before writing and copies referenced
  external hyperlinks.** Missing/duplicate/dangling relationship ids, missing
  or external image parts, non-external hyperlinks and unsupported body-
  referenced relationship types are rejected before progress output or disk
  writes with exit `1` and an unchanged existing output. Referenced external
  hyperlink relationships get fresh unique ids and are reported as
  `hyperlinks: 新增 N 个`; unreferenced source hyperlinks are not copied.
- **Formula batch conversion and linear parsing were tightened.** `docx_mathify`
  requires a non-newline whitespace boundary and a complete stripped formula
  before treating trailing `(N)` as an equation number; `--number-align`
  pre-scans numbered align/gather rows so forward `\eqref`/`\ref` resolve,
  and outside-environment prefixes/suffixes land in the first row's left column
  and last row's right column while splices preserve source spacing. Output,
  report, TeX and in-place backup path collisions exit `2` before any write.
  `linear_to_latex` now includes ASCII `-` and U+2212 as binary operators,
  binds unary signs only to the adjacent factor, and wraps the complete atom
  (bare Greek commands and whole groups) with combining vector/dot/bar/hat
  accents while preserving unknown or detached marks.
- **`docx_preview --pdf` refuses the input document or any alias as output.**
  Relative/absolute spelling, case variants, symlinks, junctions and hardlinks
  are checked before finding converters and again before moving the resulting
  PDF: exit `2`, one stderr line, empty stdout, zero writes. Normal different
  output paths are unaffected.

- **`docx_crossref ref` now writes a bare `REF ... \h` field by default, and
  `docx_create`'s crossref `hyperlink` key defaults to `false`.** The bare
  five-run complex field is the shape Word itself writes for an ordinary
  cross-reference; `\h` is a field switch, not a `<w:hyperlink>` element.
  `--hyperlink` is the explicit opt-in that wraps each field in
  `<w:hyperlink w:anchor="...">` to provide a clickable shell independent of
  a field update (measured through Word COM: the bare default leaves
  `Document.Hyperlinks.Count` at `0`, the wrapper reports each reference
  with its bookmark as `SubAddress`). `--no-hyperlink` remains a
  compatibility alias for the bare default and is mutually exclusive with
  `--hyperlink`. `--static` is bare by default too: one `<w:r>` by default,
  wrapped only with `--hyperlink`. In a spec, explicit `"hyperlink": true`
  is required to wrap; an omitted key or explicit `false` produces the bare
  form, and the negative `no_hyperlink` alias is set only when the spec
  spells out `"hyperlink": false` (the silent no-op measured when the spec's
  positive key was ignored is what fixed this). `tests/test_create_crossref_args.py`
  still pins the `getattr` names against `docx_crossref.py`.

### Fixed

- **`docx_template apply` marker splitting preserves complete formatting.**
  Every fragment deep-copies the source `w:rPr`; only marker fragments replace
  `w:vertAlign`, inserted in schema order via `RPR_ORDER` after removing stale
  values. `w:t` attributes such as `xml:space` are copied to fragments, with
  `preserve` added only when the fragment has an edge space. Runs with breaks,
  tabs, drawings or other non-plain-text children are skipped and not counted;
  the repaired count still counts markers actually written. Formula text is
  never damaged by a formatting loss in the split run.
- **`docx_edit insert-many` validates XML 1.0 characters before writing.**
  `--texts` / `--texts-file` strings are checked per code point before index,
  style or paragraph work; disallowed C0 controls, surrogates, U+FFFE and
  U+FFFF raise the dedicated usage error with an ASCII single line naming code
  point and offset, exit `2`, empty stdout and no save. Unexpected exceptions
  during the batch remove newly inserted body children. Other subcommands keep
  their existing input handling.
- **`docx_toc` re-inserts a rebuilt TOC at the true body block-level sibling
  anchor.** Before deleting the old TOC it records `element.getprevious()`,
  which may be a paragraph, a table, or `None` when the TOC is first; it no
  longer uses the previous paragraph as anchor. A recorded insertion index is
  measured after insertion as the zero-based `doc.paragraphs` identity index
  (tables are not counted), and inserting after a leading table or at the very
  beginning preserves position.
- **`docx_crossref` and `docx_validate` scan complete fields with one shared
  parser.** `collect_ref_field_targets` follows `w:fldChar` frames as a stack,
  appends only the top frame's `instrText`, ends instructions at `separate`,
  and parses the full concatenated instruction at `end`; nested and multi-run
  fields stay independent, `w:fldSimple/@w:instr` is included, and only
  complete closed fields count. Stray or unclosed fields are ignored.
  Merge-contiguous numeric grammar uses ASCII `[0-9]+` with wrapper and
  leading-zero rules above.

- **An empty auto-derived cached result from `docx_crossref ref` now warns
  instead of passing silently.** When `--cached` is not given explicitly and
  the derived value is empty for a format that normally has one, **field-mode**
  `ref` prints one `warning:` line on stderr and adds `"warning":
  "empty-cached"` to its JSON; with `--targets` the top-level `warning` is
  present when any target warned, and each affected `references[i]` also
  carries it. `page` and `above-below` have `CACHED_KIND == "word"`, so an
  empty cached value is by design and does not warn; an explicit `--cached ""`
  stays silent. (P47 tightened **static** mode: an auto-derived blank raises a
  usage error instead, exit `2`, zero writes, while explicit `--cached ""`
  stays allowed and silent.)
- **`docx_numbering apply` / `detach` / `restart` now warn when `--index`
  meets a table.** The two tools count different paragraphs:
  `docx_crossref caption` / `ref` / `bookmark` count `doc.paragraphs`
  (body only), `docx_numbering` counts body plus table paragraphs
  (`iter_paragraphs`). When tables exist and `--index` is given, those
  three numbering subcommands print one `warning:` line on stderr giving
  `total = body + table` and the body-only count used by `docx_crossref`;
  JSON and the exit code are unchanged. The `--index` help of `docx_crossref
  caption` / `ref` / `bookmark` now states body only.

### Documentation

- **Test-suite counts in the public docs now read 132 `test_*.py` modules and
  134 `.py` files** (132 test modules plus `_helpers.py` and `_omml.py`) in
  `README.md`, `README.zh-CN.md`, `SKILL.md`, `SKILL.zh-CN.md` and
  `THIRD-PARTY-NOTICES.md`; `docx_edit` is listed with all eleven
  subcommands including `meta` and both README script tables name `insert-many`.
  The current CI gate paragraph and docs-sync guard in both READMEs now match
  `.github/workflows/ci.yml`; dated historical runner rows were left intact,
  and numbering's index definition was aligned with the real body-first then
  table-cell traversal. Current collected count is 4439 from
  `pytest --collect-only` after adding the docs-sync guard tests. At release
  the real PR #18 four-leg reading raised the gate and both READMEs to
  `passed >= 3431` and `skipped <= collected / 3`: ubuntu-latest measured
  3431 passed / 1004 skipped / 0 failed (4435 collected) on both pythons,
  windows-latest 3451 passed / 988 skipped / 0 failed (4439 collected).
- **`SKILL.md` and `SKILL.zh-CN.md` are aligned with the behaviour above.**
  Quick reference and chapters document `--targets`, `--merge-contiguous`,
  the empty-cached warning, the bare-REF default and `--hyperlink` opt-in,
  `docx_crossref`'s bibliography callout (`--format relative-context` /
  `paragraph-number` for list numbers `[1]`), the `--index` basis warning,
  `define` fonts, `insert-many`, the `dangling-ref` /
  `orphan-ref-bookmark` warnings, and `pdf_export.ps1 -UpdateFields`
  including its in-place save and backup caveat.

## [1.3.11] - 2026-12-10

### Added

- **`docx_validate` reports a header, footer, footnote or endnote that draws
  Chinese text in a different CJK face from the body**, as a
  `font-eastern-asia-mismatch` **warning**. `fix_fonts` writes one face into
  every part it scans, so a difference is a reliable sign that one of them was
  written by something else — or before that coverage existed. The baseline is
  the **modal** `w:rFonts/@w:eastAsia` among body `w:r` elements; a part is
  reported only when **every** run in it disagrees with that baseline, so the
  ordinary heading-雅黑-over-body-宋体 dispatch inside one part never fires.
  `w:r` elements nested inside `m:oMath` are excluded from the count: Word's
  `mc:AlternateContent` fallback writes the pre-OMML form as ordinary `w:r`,
  and an equation run's face is the math font, not a body face — letting those
  into the mode drags the baseline to Times New Roman. Severity is warning and
  `ok` / the exit code do not move, on the same reasoning as
  `omml_empty_slot`: every glyph renders, only the look is wrong.
- **`docx_validate` reports a bare `_` or `^` left in body text** as a
  `bare-script-marker` **warning**. `docx_create`'s `text` field is copied into
  the run verbatim and never goes through `docx_mathify`, whose plain-script
  tier would have produced `w:vertAlign`; so a paragraph whose source said
  `(m0-qt)^(-f/q)` keeps a literal caret and `I_xi_z` keeps a literal
  underscore — Word draws two ordinary characters where a superscript and a
  subscript were meant, and no other check in that file noticed. Three
  questions must all answer yes before a marker counts: it has a base in front
  of it (not whitespace, not an opening `( [ {`, not another underscore — which
  keeps a regex `^abc` and a dunder `__init__` out), the token is not a URL,
  and an underscore is not inside an identifier (two or more ASCII
  alphanumerics on each side). `U_0`, `R_1` and `x_1` stay in the report,
  because a one-character side is exactly what a real subscript looks like;
  runs that were skipped as identifiers are counted and named at the end of
  `detail` rather than dropped silently. Severity is **warning**: the package
  opens and every glyph renders, so `ok` and the exit code do not move. The
  repair is deliberately not here — turning `_` into a subscript automatically
  would mangle `snake_case` and every code fragment — so the message points at
  a `latex` block or a `runs` entry with `superscript` / `subscript`. Measured
  over 1807 documents: 228 carry a finding, 241 body runs, 71 identifier-shaped
  runs exempted, no false positive.
- **A `runs[]` entry in a `docx_create` spec takes `color` and `highlight`.**
  `{"text": "红字", "color": "C4483C", "highlight": "yellow"}` writes
  `w:color` and `w:highlight` on the run. Both values are validated through
  `docx_edit.normalize_color` / `normalize_highlight` — the single source for
  what a colour or a marker name is — so a spec and `docx_edit char-format`
  accept and refuse exactly the same spellings (`"color": "F00"` is refused
  here as it is there; a three-digit shorthand is not expanded). The elements
  reach `w:rPr` at their schema position through `RPR_ORDER`, since
  `CT_RPr` is a sequence and an out-of-order run property is silently dropped
  by Word.

### Fixed

- **A table cell or a header/footer value that is not plain text is refused
  instead of written as its Python repr.** `{"rows": [[{"text": "x",
  "bold": true}]]}` used to build a document whose cell contained the literal
  `{'text': 'x', 'bold': True}`, with exit `0` and nothing on stderr; so did
  `{"header": {"image": "x.png"}}` in a page header. Cells and headers take a
  string or a number, and any other shape now exits `2` with one `error:`
  line naming the position — the same failure mode as the `{"hyperlink":
  false}` silent no-op, where the spec validator checked the *key* and never the
  *value*. Rich text belongs in a `paragraph` block's `runs`; a formula inside
  a table cell is still unsupported and the message says so.
  `docx_section.set_hdrftr_text` keeps its `str(text)` behaviour unchanged —
  the refusal lives in the spec validator, which is the layer that promises
  plain text.
- **`fix_fonts.py` now actually rewrites equation fonts, and reports how many
  equations it saw.** The counter printed `公式 N` and the number was wrong in
  two independent ways. First, it walked `p.findall(w:r)`, so it only ever saw
  `w:r` children of a paragraph — but the runs inside `m:oMath` are `m:r` in the
  math namespace, and a document has **zero** `w:r` inside `m:oMath` (measured:
  2 `oMath`, 11 `m:r`, 0 `w:r`). The maths branch therefore never ran: a
  document whose equation runs were `Cambria Math` came out unchanged while the
  tool claimed it had unified the fonts. Second, membership was decided by an
  `id()` set built over every descendant of every `m:oMath`; CPython reuses
  addresses after a proxy is collected, so ordinary `w:r` elements collided with
  stale ids and were counted as equation runs — which is why the number drifted
  between 0, 1 and 2 across runs of the same file. The mechanism is now gone:
  equation runs are a separate pass over `m:r`, and the element is its own
  ownership test. `w:rPr` is inserted **before `m:t`** (not at index 0 — `m:r`
  follows `m:rPr? → w:rPr? → m:t`, a different sequence from `w:r`), the
  `eastAsia` rule is unchanged (only filled in when missing), and the closing
  line reads `公式 N 处（M 个 run）` so the equation count and the run count are
  both visible. `w:rPr` nested inside `m:rPr` — Word for Mac writes a second
  `w:rFonts` there, present in 145 of 1812 documents scanned — is rewritten by
  the same rule; Word does not render from it, but leaving `Cambria Math` there
  makes "the equation fonts are unified" false at the string level forever.
- **`fix_fonts` now unifies the fonts in headers, footers, footnotes and
  endnotes, not just the body.** It read `word/document.xml` and
  `word/styles.xml` and nothing else, so a document whose header drew 楷体 over
  a 宋体 body came back reporting `正文 4 标题 1` with the header **byte for
  byte untouched**, exit `0`, and a clean stderr — the tool promised to unify
  the document's fonts and silently did half the job. Formulas inside a header
  were missed the same way, since the equation pass hung off the same single
  part. All four layers (styles, runs, manual headings, equation runs) now run
  over `document.xml`, `header*.xml`, `footer*.xml`, `footnotes.xml` and
  `endnotes.xml`, picked by member-name regex — the same rule
  `docx_validate._OMML_PARTS` already uses, so the repository keeps one answer
  to "which parts do I look at". Counts are accumulated **across** parts, so
  `公式 N 处（M 个 run）` is the document's total rather than the body's, and
  the closing line gains `页眉页脚 N 处（header1, footer1）` only when such a
  part was scanned — a body-only document prints exactly what it printed
  before. The failure semantics split on purpose: an unreadable body still
  raises, while an unreadable header is skipped with one stderr line and a
  `跳过 N 个部件` note, because an editing tool must not fail a document every
  other check passed. Every part the regex does not match is written back byte
  for byte.
- **A zero-width `\hspace` / `\hskip` / `\kern` is refused instead of being
  drawn 3pt wide.** One NBSP is the narrowest unit this chain can emit, so
  `\hspace{0pt}` used to go through `_width_to_nbsp_twips`'s
  `target_pt <= 0` branch and come out as one NBSP with `w:spacing="0"` —
  measured **3.000pt** at Times New Roman 12pt, a 3pt gap where the author
  asked for none. A zero or negative width now falls through the same
  `invalid_count` path as an unknown unit and is refused by the layer-1
  guard. The message for the spacing family now names the width as the
  reason rather than saying the command has no OMML counterpart, because a
  positive simple dimension does convert.

### Documentation

- `references/editing-traps.md` gained a section on `bottom_border`: adjacent
  bordered paragraphs merge into one rule (measured: four consecutive bordered
  paragraphs draw **one** line; bordered/borderless alternation draws one per
  row at a stable pitch), `sides` with all four edges gives a boxed note that
  merges across neighbouring paragraphs, and a wrapped paragraph puts its rule
  under the **last** line. Measured on LibreOffice at 110 dpi; Word was not
  opened, and the section says so.
- The four `editing-traps.md` summaries (`README`, `README.zh-CN`, `SKILL`,
  `SKILL.zh-CN`) listed six traps and had never been updated when the seventh
  was added; they now name it.
- `docx_edit meta --detemplate`'s help named the zoom fingerprint as
  `<w:zoom w:val="bestFit"/>`, which reads as "any bestFit zoom". What the
  code actually matches is a bestFit zoom **without** `w:percent` — a bestFit
  that already carries one is Word's own writing and is left byte-identical
  (v1.3.10). The help now says that, and names the attribute.
- `references/font-scheme.md` described the equation-run pass by the mechanism
  that never worked — "the math runs are collected by `id()` into `math_ids`
  before the rewrite loop", with a code block showing the `id()` set. The
  conclusion it drew was right (rewrite `ascii`/`hAnsi`/`cs`, leave `eastAsia`
  alone) but the mechanism was not, and its closing-line sample quoted the old
  single-number format. Both are rewritten, and a boxed note records why the
  `id()` approach cannot work so nobody copies it back.
  `references/formula-guide.md` carried the same stale half-sentence and now
  anchors on `grep -n 'def fix_math_run'`. `SKILL.md` / `SKILL.zh-CN.md` said
  the tool "unifies three layers"; equation runs are a fourth, separate pass,
  which both now say — alongside a section on `bare-script-marker`.
- The `tests/` file counts in `README`, `README.zh-CN`, `SKILL`,
  `SKILL.zh-CN` and `THIRD-PARTY-NOTICES` said 110 `test_*.py` modules / 112
  files; this release adds `test_validate_font_mismatch.py`, so they now say
  111 / 113. Counted with `git ls-tree -r HEAD --name-only` rather than by
  eye — the previous figure was already correct at the time it was written and
  went stale only because a new module landed.

## [1.3.10] - 2026-12-07

### Fixed

- **The `zoom-bestfit` marker now means "`bestFit` without `w:percent`", not
  "`bestFit`" (P40-C).** 1.3.9 claimed `<w:zoom w:val="bestFit" w:percent="N"/>`
  is "a spelling no Word ever writes". That is wrong. A Word 16 probe
  (`docs/reports/P40-A-ZOOM-PROBE.md`, 116 Word round-trips) shows Word itself
  saving that hybrid whenever the view is "fit to page" — `wdPageFitBestFit` +
  save gives `<w:zoom w:val="bestFit" w:percent="138"/>`, `fullPage` /
  `textFit` the same, and with a 650x487 window bestFit lands on 100 and Word
  writes `<w:zoom w:val="bestFit" w:percent="100"/>`, byte-identical
  (SHA256) to what `fix_settings_xml` produces. Of 180 samples Word really
  wrote, **0** lacked `w:percent`; only `PageFit=None` writes the bare
  `<w:zoom w:percent="N"/>`. Consequences:
  * `docx_utils._zoom_is_best_fit` reports True only for a `<w:zoom
    w:val="bestFit"/>` that carries no `w:percent` — so a `docx_create`
    package, which runs through `fix_zoom` and therefore holds the hybrid, no
    longer carries a `zoom-bestfit` marker;
  * `docx_utils._detemplate_zoom` returns an already-percented element
    byte-identical instead of normalising it to `<w:zoom w:percent="N"/>`;
    only the percent-less form is rewritten (to `<w:zoom w:percent="100"/>`);
  * the `detemplate_structure` docstring, `SKILL.md`, `SKILL.zh-CN.md` and
    `references/editing-traps.md` say "the percent-less `bestFit` zoom"
    instead of "a spelling Word never writes".
  **`fix_zoom` itself is unchanged**: `fix_settings_xml` always kept `w:val`, and
  that was right all along — its hybrid output is a legal Word spelling.

## [1.3.9] - 2026-12-06

### Added

- **`pdf_scrub.py` removes the provenance `pdf_export.ps1` leaves on its PDF
  (P39).** The export calls `ExportAsFixedFormat($pdf, 17)` — the two-argument
  form, which behaves as `IncludeDocProps=false`, so `/Author` `/Title`
  `/Subject` `/Keywords` never reach the PDF and nothing `python-docx` wrote into
  `docProps/core.xml` follows the document out. What is written every time is
  provenance of a different kind: `/Creator` and `/Producer` (both
  `Microsoft® Word 适用于 Microsoft 365`, repeated in the XMP packet as
  `pdf:Producer` and `xmp:CreatorTool`), `/CreationDate` and `/ModDate` in local
  time with the offset spelled out, and a fresh `/ID` plus `xmpMM:DocumentID` /
  `InstanceID` per export. `pdf_scrub.py report.pdf [--check] [--json] [-o OUT]`
  clears the Info dictionary, deletes the XMP packet and re-saves with
  `garbage=3, deflate=True`; `--check` is read-only and exits `3` while any
  fingerprint is left. Two implementation details are load-bearing: MuPDF writes
  `/Info<</Producer(MuPDF x.y.z)>>` into the catalog on `save()`, so the catalog
  key is nulled before saving and the `% Written by MuPDF` comment is blanked in
  the output bytes afterwards — otherwise one producer stamp replaces another;
  and the search runs over raw UTF-8, raw UTF-16BE and decoded `<FEFF…>` hex
  strings, because Word stores `/Creator` and `/Producer` as hex strings that a
  UTF-8-only scan never matches. The script is **never** on a default path: no
  module imports it, no environment variable switches it on, and neither
  `pdf_export.ps1` nor `docx_preview.py` calls it — a test asserts that absence.
  It needs PyMuPDF, which stays out of `requirements.txt` (only `pypdfium2` is
  there); a missing `fitz` is exit `1` with one `error:` line.
- **The file counts in all six manuals were recounted against the tree**
  (`README.md`, `README.zh-CN.md`, `SKILL.md`, `SKILL.zh-CN.md`,
  `THIRD-PARTY-NOTICES.md` and this file). `scripts/` is **29 `.py` + 1 `.ps1`
  = 30 files** (28 CLIs, one pure library — `_bootstrap.py`), **21** of which
  expose an argparse surface; `tests/` is
  **109 `.py`** (107 `test_*.py` plus the `_helpers.py` and `_omml.py` helpers).
  The previous text said 28/29 files, 27 CLIs, 20 argparse surfaces and 84 test
  files, of which 83 were `test_*.py` — it had also never listed `_helpers.py`.
  `ci.yml` needed no change: its CLI/library split is derived mechanically, so
  `pdf_scrub.py` is picked up on the next run.

### Notes

- The new `--check` exit `3` follows the toolkit's existing four-bucket scheme
  (`2` usage, `1` a real file this machine cannot process, `3` a result that is a
  partial success). Scrubbing rewrites the whole file and is not reversible; the
  export is never modified in place unless no `-o` is given.

### Fixed

- **`README.md` still said "20 of the 27 CLIs expose an argparse surface" in the
  Use section while the same file's own table, eighty lines later, said 28 CLIs
  and 21 with argparse.** The sentence was written at `d20df81` (2026-11-23,
  P17-P22), when the tree held 27 CLIs of which 20 carried an argparse surface,
  so it was right then and went stale as the counts moved. The P39 recount
  corrected the table but not this sentence, so the two halves of one page
  disagreed. It now reads **21 of the 28 CLIs** and matches the tree (28 CLIs,
  21 argparse surfaces). A scan of every tracked `.md` for the same seven
  quantities returns no other stale value.
- **The three older count blocks in this file were checked against the tree at
  their own tags and left alone**, because they are historically right and only
  look wrong from today. The `1.3.1` entry says "28 `.py` + 1 `.ps1` = 29
  files" and "84 `.py` (83 `test_*.py`)" — both match `v1.3.1`; the `1.3.0`
  entry says "83 `.py` (82 `test_*.py`)" — that matches `v1.3.0`; and the P12
  entry says "`scripts/` 27 -> 28 (27 `.py` + 1 `.ps1`, 26
  CLIs of which 19 carry an argparse surface)" matches `ce4fb64` exactly: 26
  `.py` + 1 `.ps1` = 27 files before, 27 `.py` + 1 `.ps1` = 28 after, 26 CLIs and
  19 argparse surfaces on the new side. The "27 -> 28" is the file total and the
  "27 `.py`" is the post-change `.py` count; the two 27s are a coincidence, not a
  contradiction. Do not "fix" these to today's numbers - a changelog that
  rewrites its own history stops being a record.

## [1.3.8] - 2026-12-05

### Added

- **`docx_edit.py` gains a `meta` subcommand, so both fingerprint families are
  reachable from the CLI (P38-B).** `meta PATH --check` is read-only: it prints
  `metadata_fingerprints()` and `structure_fingerprints()` as two blocks, one
  field per line, or as JSON with `--json`, and exits `3` while any marker is
  left (`0` when both lists are empty). Without `--check` it scrubs —
  `--author` / `--title` / `--application` / `--app-version` / `--created` /
  `--modified` write those fields, `--detemplate` also drops the structural
  leftovers, `--keep-thumbnail` keeps the template thumbnail. `--detemplate` runs
  **before** the scrub, matching `finalize_output`'s order, so the reported
  `removed` markers describe the file that actually ships; with `-o` both steps
  write the same output and the source stays byte-identical. Ten arguments that
  would write are refused alongside `--check` rather than silently ignored
  (usage error, exit `2`). The subcommand edits `zip` parts directly and never
  opens a `python-docx` object, so a damaged package still gets a fingerprint
  report instead of an `InputError`; only a missing path or a non-ZIP file is a
  usage error. A missing `--author` empties `creator` / `lastModifiedBy` rather
  than inventing a name: Word's own `creator` is empty and its
  `lastModifiedBy` is whichever account was logged in, so a made-up name reads
  like a real signature — worse than the blank it replaces. The exit pass
  `finalize_output` is deliberately **not** called here: an explicit request must
  not be turned into a no-op by `DOCX_META_SCRUB=off`.
- **A delivered file no longer names the chain that wrote it (P37-A…P37-E).** Two
  fingerprint families are cleaned on the way out and reported before delivery.
  *Metadata* (`docx_utils.scrub_metadata`): creator `python-docx`, the
  "generated by python-docx" description, `Microsoft Macintosh Word` /
  `AppVersion 14.0000` in `app.xml`, the 2013-12-23T23:15:00Z template stamps,
  the template thumbnail (part **and** its relationship in `_rels/.rels`), the
  empty `<dc:title/>`, and — new here — `Words` / `Characters` / `Lines` /
  `Paragraphs` / `CharactersWithSpaces` reading `0` next to real body text.
  Those five elements are **deleted, never recomputed**: absent reads as
  "unknown", `0` reads as "measured, and this document is empty", which is a
  false claim about a file with text, and Word's CJK counting rules are not
  verified in this repo (a Word 16 save of a comparable document measured
  Words 16 / Characters 97 / Paragraphs 1). A genuinely empty document keeps its
  zeros.
  *Structure* (`docx_utils.detemplate_structure`, P37-E):
  `word/stylesWithEffects.xml` (438,131 B) with its relationship and
  content-type Override, the `customXml/item1.xml` + `itemProps1.xml` +
  `_rels/item1.xml.rels` store, the four template rsid constants
  (`00034616` / `0006063C` / `00FC693F` / `00B47730`, remapped bijectively
  across `document.xml` / `settings.xml` / headers / footers), and
  `<w:zoom w:val="bestFit"/>` — including the `w:val="bestFit"
  w:percent="100"` hybrid that `fix_zoom` leaves behind, which no Word ever
  writes. On the P37-C sample: 17 parts / 827,420 B → 13 parts / 387,858 B, every
  untouched part byte-identical, zip order and compression preserved, text and
  tables identical, and Word 16 (`SaveAs2` to PDF, then a re-save) reports the
  same paragraph / table / word / page counts before and after.
- **`docx_utils.finalize_output()` is the one exit door (P37-D / P37-E).** Every
  writer calls it right after its own save — the ten `doc.save()` sites
  (`docx_comments`, `docx_create`, `docx_crossref`, `docx_edit`,
  `docx_mathify`, `docx_numbering`, `docx_revisions`, `docx_section`,
  `docx_template` fill, `docx_toc`) and the four zip-rebuilding writers
  (`fix_fonts`, `fix_zoom`, `merge_docs`, `docx_template` apply / node).
  `docx_create` additionally passes `detemplate=True`; the editing CLIs
  deliberately do not — removing a part from a file somebody is already editing
  is a different decision from finishing a document this skill just built.
  `docx_edit` still writes nothing at all when there is nothing to do (SHA256
  **and** mtime unchanged), and `docx_pack` / `insert_formula` /
  `docx_preview` stay untouched, the first because its byte-exact round trip is
  a contract.
- **`docx_validate` warns `metadata-fingerprint` (P37-D).** One warning, next
  to `renderer-not-word`, listing every marker present and naming both repairs
  (`docx_utils.scrub_metadata()` or a re-save through Word/WPS). It never
  touches `ok` or the exit code, and an unreadable package gets no second
  complaint.

### Changed

- **Three environment variables control the exit pass.**
  `DOCX_META_SCRUB=off` (also `0` / `no` / `false`, case-insensitive)
  skips the metadata pass and writes **not one byte** — useful when a byte
  comparison is the thing under test. `DOCX_DETEMPLATE=off` skips the structural
  pass and never turns one on by itself. `DOCX_META_NOW=YYYY-MM-DDTHH:MM:SSZ`
  pins `created` / `modified`, which is what makes an output reproducible; a
  malformed value is ignored rather than failing the write. Failures of the exit
  pass are **swallowed and reported** (`{"scrubbed": false, "error": ...}`): by
  then the document on disk is already the deliverable, so a cleanup problem must
  never flip a successful write into a failed run, and the two passes fail
  independently.

## [1.3.7] - 2026-12-03

### Changed

- **`\!` now maps to a thin space instead of disappearing (P35-A).** The command is
  rewritten to one control space, so the payload is byte-identical to `\,` — one NBSP,
  ≈3.0pt at Times New Roman 12pt (two independent constructions measured 2.976pt from PDF
  character boxes and 3.000pt from a panel build). `keep_spacing()` counts each occurrence
  in `stats["negspace_as_thin_space"]`. The claim is deliberately narrow: the marker is
  preserved, direction not inverted, information not lost — not that the characters are
  pulled closer, which P34-1 / P34-1B showed is unattainable (OMML has no
  negative-spacing primitive; Word clamps a space to zero width, and `w:spacing` inside
  `m:ctrlPr` makes Word report the file as corrupt). `--raw-spacing` still keeps a literal
  `\!` and does not count it.
- **Both conversion chains agree on `\!` (P35-A).** `keep_spacing()` (OMML path) and
  `docx_mathify._PLAIN_CMD` (plain-text degradation path) now emit the same NBSP;
  `tests/test_negspace_entry_parity.py` pins the two entries against each other, the same
  shape as the `\qquad` parity test.
- **`docx_footer` reads the whole `cmap`, and `.ttc` collections open (P35-C).**
  `_load_hmtx()` no longer walks a fixed character set: it covers every code point the font
  maps — Times New Roman 3678, SimHei 28522, SimSun 28849, NSimSun 28849 (identical to
  SimSun advance by advance), Microsoft YaHei 29905, against 76 in the old fixed set.
  `.ttc` files (`simsun.ttc`, `msyh.ttc`) used to raise `TTLibFileIsCollectionError`, which
  the old code swallowed into a `None` result — the fonts Chinese documents actually use
  never produced metrics. They are now opened through `TTCollection`, and the face is
  chosen by the document's `w:rFonts` family name (name IDs 1 / 4 / 16, lower-cased,
  localised names included), falling back to face 0 and recording the choice in
  `_HMTX_FACE_INFO`. Unmapped characters still fall back to the estimation model, and
  `width_source` keeps its three states (`file` / `docx` / `model`). The blast radius is
  the footer width estimate; document content is untouched.
- **`W_BRACED` is the single home for the braced namespace (P35-B).** `docx_utils`
  exported the bare `W`; it now also exports `W_BRACED = "{" + W + "}"`, and
  `fix_zoom.py` / `linear_to_latex.py` alias-import it (`from docx_utils import W_BRACED as
  W`), so not one call site changed. `tests/test_namespace_single_source.py` (12 cases)
  pins the shape and refuses a script that re-types the literal.
- **Five spacing spellings now land one NBSP on both chains (P36-A).** ``\medspace``
  and ``\thickspace`` used to reach ``latex2mathml``, which does not know them, so the
  whole formula raised with the command printed into ``m:t``; the three negative spellings
  ``\negthinspace`` / ``\negmedspace`` / ``\negthickspace`` did the same. ``keep_spacing()``
  now rewrites all five to the control space: ``\medspace`` lands exactly what ``\:``
  lands and ``\thickspace`` exactly what ``\;`` lands (one NBSP each — one product per
  width, so an alias cannot diverge from its canonical spelling), while the three
  ``\neg*`` names land exactly what ``\!`` lands and count in
  ``stats["negspace_as_thin_space"]``. ``--raw-spacing`` still keeps them literal, like
  ``\qquad``.
- **A letter command written straight against its operand is split at the alias (P36-A).**
  ``a\medspaceb`` is undefined TeX, but the OMML path always cut ``\medspace`` out of it
  (its regex matches the name), while ``docx_mathify.walk()`` read the whole ``\medspaceb``
  as one unknown name and fell back to OMML — one input, two routes. ``walk()`` now
  attempts a narrow prefix split for these five aliases only; ``\zzzb`` and ``\newwordb``
  still return ``None``, so the tolerance did not widen into a general rule.

### Fixed

- **Three `hmtx` widths the full-cmap table exposed (P35-C).** The old fixed character set
  never reached these glyphs, so the model stood in for them: Times New Roman's em dash was
  modelled at 0.3em and is 1.0em, Microsoft YaHei's `0` at 0.5em and is 0.5864em, SimSun's
  space at 0.25em and is 0.5em. Footer width estimates move for documents that lean on
  those characters.
- **`\hspace` accuracy is now stated as a Word number (P35-D).** The ≤0.1pt claim rests on
  `w:spacing`, which only Word honours. LibreOffice ignores it outright — −60 and −120
  twips render the identical 3.434pt gap — and substitutes LiberationSerif-Italic for the
  math font; WPS 12.1.0.29161 ignores it too (no-spacing case 2.977pt against Word's
  2.976pt, i.e. only the base NBSP width agrees). `references/formula-guide.md` now says so
  next to the claim instead of leaving it renderer-agnostic.
- **A bare ``~`` no longer splits the two chains (P36-A).** The OMML path passed it
  through to ``latex2mathml``, where a literal NBSP is swallowed and the gap vanishes,
  while the plain-text degradation path printed a literal ``~`` into the deliverable.
  ``keep_spacing()`` now rewrites it to a control space outside ``\text{}`` / ``\textrm{}``
  and to a literal NBSP inside those groups (a control space there prints its own
  backslash into ``mtext``); ``docx_mathify.walk()`` now emits ``_PLAIN_CMD[r"~"]``
  instead of leaving that entry unreachable, so both chains emit the same NBSP.
  ``tests/test_spacing_aliases.py`` pins the parity, and ``\~{n}`` (the tilde accent)
  is untouched.

### Breaking

- **The `\!` counter key is renamed to `stats["negspace_as_thin_space"]`.** The P32-era
  spelling is retired rather than aliased, so any caller that reads the stats dict, sums
  the counter or asserts on the old name has to be updated. The retired spelling is
  recorded in the git history and in `docs/reports/P35-E2-REFS-CHANGELOG.md`; it is kept
  out of this file so a grep for the current key stays unambiguous.

### Docs

- **P33-5's four open probes are answered (P35-D).** (a) The widening knee tracks the point
  size: TNR 10.5pt → −60 twips (gap 0.022pt), 12pt → −60 (−0.024pt), 14pt → −80
  (−0.029pt); past the knee the gap locks. (b) Stacking is strictly linear — each `\,` or
  `\!` contributes 3.000pt, so `\!\,` adds 6.000pt over the baseline (absolute gap
  5.976pt in the 12pt panel). (c) Word 16.0 / build 16.0.20625 — these readings cover that
  build only. (d) LibreOffice and WPS behave as recorded under Fixed. They document the
  historical NBSP + negative-`w:spacing` mechanism; since P35-A the product no longer uses
  negative spacing at all.
- **`references/formula-guide.md`** states the new `\!` contract, the Word-only scope of
  `w:spacing` and replaces the P32-C wording; `references/table-geometry.md`,
  `references/merge-and-export.md` and `references/font-scheme.md` now import `W_BRACED` in
  their examples instead of printing the namespace literal.

## [1.3.6] - 2026-12-03

### Added

- **`tests/_helpers.py`: one home for the five test helpers (P34).** Ten test
  modules each carried their own `run_cli`, JSON reader, zip-part rewriter, PNG
  fixture builder and one-line-stderr asserter. They now import one module
  (`tests/_helpers.py`) instead: five files in the first pass
  (`test_docx_skill` / `test_merge` / `test_validate_structure` /
  `test_docx_footer` / `test_validate_enums`), five in the second
  (`test_docx_validate` / `test_section_pagenum_zh` / `test_docx_section` /
  `test_fix_zoom` / `test_docx_edit_subcommands`). `subprocess.run(` in `tests/`
  fell from 58 to 48, no assertion was relaxed, and the collected count is
  unchanged.
- **\hspace family width-preserving expansion (P32-D).** Legal forms of
  ``\hspace{W}``, ``\hspace*{W}``, ``\enspace``, ``\hskip W``, and ``\kern W``
  are now automatically converted to NBSP + ``w:spacing`` with ≤0.1pt precision.
  The pre-rewrite (``expand_explicit_spaces``) runs before the layer-1 guard so
  legal forms are consumed before reaching ``LATEX_ONLY_COMMANDS``; illegal forms
  (``\mspace``, ``\rule``, ``\hskip`` with ``plus``/``minus`` stretch, unsupported
  units like ``mu``) continue to be rejected with actionable suggestions. Width
  decomposition uses a per-font NBSP lookup table measured from PDF glyph boxes
  (Times New Roman **3.00pt**, Cambria Math 2.40pt at 12pt) and quantises the
  remainder to twips (1 twip = 0.05pt); because ``w:spacing`` applies **per
  character**, the remainder is divided across the k NBSPs rather than applied
  once per run. Non-TNR/CM fonts fall back to the TNR width and are recorded in
  ``explicit_space_font_fallback``. Stats keys: ``explicit_space_expanded``,
  ``explicit_space_twips_invalid``, ``explicit_space_applied``,
  ``explicit_space_unmatched``.
- **Stateless, size-aware explicit-space expansion (P33).** `expand_explicit_spaces()`
  and `apply_hspace_spacing()` no longer depend on a module-level queue: the queue is
  created inside `latex_to_omml_lxml()` and threaded through both calls, so two
  threads or two nested conversions can no longer interleave twips. The NBSP lookup
  table is a 12pt basis and the width now scales with `font_size_pt`; pass it to
  `latex_to_omml_lxml(..., font_size_pt=...)`, and omitting it reproduces the previous
  bytes exactly. The decomposition also evaluates `k` and `k + 1` NBSP counts and
  keeps whichever carries the smaller total error, which fixes `\hspace{3mm}`
  (was −0.103pt, now 0.004pt).
- **`MATH_FONT_EASTASIA` (P33).** New environment variable for the East Asian slot
  only: unset keeps the old behaviour (all four `w:rFonts` attributes take
  `MATH_FONT`), a font name puts that font in `w:eastAsia`, and an empty string
  leaves `w:eastAsia` unwritten so Word inherits the document theme.
- **`docx_footer` can measure real glyph widths (P33).** `check` resolves a font —
  explicit `--font-file` first, then the document's default `w:rFonts`, then the
  built-in width model — and reads `hmtx` advance widths through `fontTools`. Every
  JSON record carries `width_source` (`file` / `docx` / `model`).
- **`table_width check` infers the page width (P33).** Omitting `--page-width` now
  reads `w:pgSz/@w:w − w:pgMar/@left − @right` from the document's `sectPr`; an
  explicit flag still wins, and JSON reports `page_width_source`
  (`explicit` / `document` / `null`).

### Changed

- **Namespace, tag-helper and constant duplication collapsed into their canonical
  homes (P34).** Ten scripts (`docx_comments`, `docx_revisions`, `merge_docs`,
  `fix_fonts`, `docx_edit`, `docx_footer`, `docx_validate`, `math_omml`,
  `docx_create`, `docx_section`) each redefined `W`, `M`, `q(tag)` / `_w(tag)`,
  an alignment table and/or the LaTeX-residue regex. They now alias the single
  copies in `docx_utils` (`W`, `M`, `wtag`, `LATEX_RESIDUE_RE`) and
  `docx_common` (`ALIGNMENTS`) — `from docx_utils import wtag as q`, so all 91
  call sites stayed byte-identical. Local definitions survive only where the
  value genuinely differs: `fix_zoom.py:55` and `linear_to_latex.py:23` hold the
  braced form, and `docx_footer` keeps its own `_wp` wrapper.
- **`docx_crossref` and `docx_pack` route input validation through `docx_read`
  (P34).** They were the last two of four stragglers; 16 of 18 entry scripts now
  share `_check_input` / `_open_document`. The three failure messages (`no such
  file: …`, `not a file: …`, `not a ZIP package: …`) are produced by that one
  function, so they are byte-identical everywhere, and the exit-2 / single-stderr-
  line contract comes from the same `except InputError` arm instead of a
  hand-maintained duplicate.
- **`table_width check` says where the page width came from (P34).** The human
  report now prints `page width: 14.65 cm (from document sectPr)` or
  `(from --page-width)`; the JSON `page_width_source` field was already there.
  `--page-width` help also states that omitting it triggers `sectPr` detection.
- **`\!` stays dropped, and the evidence that no tightening mechanism exists is
  in the repo (P34).** `docs/reports/P34-1-NEGSPACE-PROOF.md` measures the NBSP +
  negative-`w:spacing` route: the gap stops shrinking at ≈ −60 twips (TNR 12pt)
  and converges to −0.024pt, i.e. plain deletion, because Word clamps a space to
  zero width and refuses to overlap glyphs.
  `docs/reports/P34-1B-NEGSPACE-MECHANISMS.md` then closes the remaining doors:
  `w:spacing` on an `m:r` that holds real characters does nothing, `w:kern` does
  nothing, MathML `lspace`/`rspace` is stripped by `MML2OMML.XSL`, and smuggling
  `w:spacing` through `m:ctrlPr` is an ECMA-376 §22.1.2.77 schema violation that
  makes Word report the file as corrupt. `keep_spacing()` is unchanged; SKILL and
  `references/formula-guide.md` now explain the choice instead of leaving it as
  an unexplained drop.
- **Negative thin space ``\!`` is now dropped instead of rewritten to a positive NBSP.**
  Negative `w:spacing` can collapse the NBSP to zero width, but zero width is the floor — the rendered gap then equals plain `xy`, i.e. identical to dropping, so the drop stays (P34-1 proof in `docs/reports/P34-1-NEGSPACE-PROOF.md`).
  OMML has no negative-spacing primitive; the previous ``keep_spacing()`` rewrite
  turned ``\!`` (which pulls characters closer together) into a non-breaking space
  (which pushes them apart), silently inverting the author's intent. The command is
  now deleted from the LaTeX source before conversion, and each occurrence increments
  the negative-space counter in ``stats`` (renamed under [Unreleased]; the P32-era key
  name is retired). Positive spacing commands (``\qquad``, ``\quad``,
  ``\,``, ``\;``, ``\:``, control space) are unaffected. The batch entry
  (``docx_mathify._PLAIN_CMD``) dropped it the same way; since P35-A that chain lands
  a non-breaking space instead, so the two chains agree again — see [Unreleased].
  ``--raw-spacing`` still suppresses this rewrite (the `\hspace` expansion is
  the documented exception — see below).
- **`MathEnvError` collapses its message to one line at construction (P33).** The
  exit-code 2 tier promises exactly one stderr line (`D-024`), but that contract was
  upheld by hand-written one-line literals at two raise sites. The constructor now
  folds every newline and run of whitespace into single spaces, so a future message
  cannot break it. `LatexSyntaxError` and `OMMLStructureError` (exit 1) are untouched
  — that tier may span lines.
- **`--raw-spacing` does not suppress the `\hspace` expansion (P33).** The
  pre-rewrite runs before the flag is consulted, deliberately: leaving
  `\hspace{1em}` untouched hands it to `latex2mathml`, which emits `<mspace>` for
  which `MML2OMML.XSL` has no template, blanking the whole formula — in 1.3.5 the
  same input was refused by the layer-1 guard. `\qquad`, `\quad`, `\,`, `\;`,
  `\:` and `\!` are still kept literal under the flag.

### Fixed

- **`docx_footer check` can measure real glyph widths on every platform (P34).**
  `_find_system_font()` used to look in `C:\Windows\Fonts` only, so the
  `fontTools`/`hmtx` path silently degraded to the built-in width model everywhere
  else — the three tests that exercise it skipped on Linux and failed on the
  Windows runners merely because `fonttools` was not in `requirements.txt`. The
  lookup now also searches `/usr/share/fonts`, `/usr/local/share/fonts` and
  `~/.fonts` on Linux (recursive, bounded at 4000 entries / depth 4) and
  `/System/Library/Fonts`, `/Library/Fonts`, `~/Library/Fonts` on macOS, still
  never raising; `fonttools>=4.40.0` is now a declared requirement so CI runs the
  path instead of skipping it; and the tests resolve whichever candidate font the
  platform actually has (`Times New Roman`, `Calibri`, `DejaVu Sans`,
  `Liberation Serif`) instead of hard-coding `times.ttf`.
- **All 65 live-doc line anchors re-derived (P34).** Three rounds of edits — P32's
  `\hspace` pre-pass, P33's queue/`MathEnvError` work and P34's dedupe of ten
  scripts — moved nearly every line in `math_omml.py`, so 52 of the 65 anchors in
  `SKILL.md`, `SKILL.zh-CN.md` and the four `references/*.md` files pointed at the
  wrong line (one pointed past the end of `docx_utils.py` outright). They were
  re-derived from the code and several prose lines gained the identifier they were
  describing, so `work/p31-lead/verify_anchor_v3.py` now reports **0 suspicious /
  0 blank / 0 out-of-range** for all six files.
- **`MATH_FONT_EASTASIA` was silently dropped when `MATH_FONT` resolved to empty
  (P34).** `apply_math_font()` returned early as soon as `math_font()` yielded
  `None`, so the East-Asian slot was never written even though the variable was
  set. The early return now only skips the three non-East-Asian attributes.
- **`\genfrac` is named in the guard (P33).** `latex2mathml` cannot parse it, so the
  failure used to surface as a generic conversion error. It now has its own
  `LATEX_ONLY_COMMANDS` entry pointing at `\cfrac` / `\dfrac` / `\frac`;
  `\cfrac`, `\dfrac` and `\tfrac` were probed and already map to `m:frac` with the
  right `m:type` (bar / noBar / skw), so they stay supported and documented.
- **`pycodestyle` debt cleared repo-wide (P33).** 92 violations across 28 files —
  37 in `tests/` (22 files) and 55 in `scripts/` (6 files), spanning `E702`, `E128`,
  `E501`, `E302`, `E402` and `E741` — formatting only, no semantics
  changed; three `# noqa: E402` are pinned on `sys.path` first-hop imports where
  reordering would break the stdio hardening in `_bootstrap`.
  `python -m pycodestyle --max-line-length=120 --select=E302,E402,E702,E128,E501,E741 tests scripts`
  now exits 0.

## [1.3.5] - 2026-12-01

Documentation and hygiene only: no script changes behaviour, and the test suite
reads exactly as it did in 1.3.4.

### Fixed

- **The note above `MIN_PASSED` named the wrong tests.** It said all six cases
  that skip without Office live in the `\qquad` parity file. Two of them are in
  `tests/test_create_formula_failures_schema.py` (`:377`, `:391`); the other
  four are in `tests/test_qquad_entry_parity.py` (`:130` parametrised, `:146`,
  `:162`). The floor and its arithmetic are untouched: `MIN_PASSED = 2412`,
  +69 locally, +63 on the weakest leg, the six skipped cases being the difference.
- **Two reference passages described a call that does not exist.**
  `references/font-scheme.md` said `docx_create._set_style_fonts` places
  `w:rFonts` with `rpr.insert_element_before(rf, "w:b", …)`. The call is
  `rpr.insert_element_before(rf, *successors("rFonts"))`
  (`scripts/docx_create.py:298`), where `successors` (`scripts/docx_crossref.py:170`,
  imported at `docx_create.py:193`) derives every later sibling from `RPR_ORDER`.
  The same file repeated the wrong signature in its "rFonts must come first"
  section. `references/formula-guide.md` pointed at a `fix_fonts.py:13-14`
  docstring range that no longer holds the explanation; it now names the comment
  block to grep for instead of a line number.
- **Sixteen line-number anchors in the live docs pointed at blank or wrong
  lines.** Three in `SKILL.md`, three in `SKILL.zh-CN.md` and ten in
  `references/formula-guide.md`; the corrected targets are
  `math_omml.py:1043` (layer 1), `:1089` (layer 2), `:608` (`BIG_OPERATORS`),
  `:1085` (`split_runs_for_upright` call site), `:859`
  (`assert_no_unsupported_commands`), `:963` (`assert_no_latex_residue`), `:906`
  (`find_latex_residue`), `:625` (`LATEX_ONLY_COMMANDS`), `:701` (`CONTEXT_RULES`),
  `:745` / `:756` / `:768` (the three context rules). The code gained three
  blank lines this release, so an anchor below line 390 that is not on this list
  is stale by up to three lines.
- **Three PEP 8 gaps and one dead helper.** `scripts/math_omml.py` needed a blank
  line between each of three pairs of top-level functions (1284 → 1287 lines;
  the token stream and `ast.dump` are unchanged, so this is whitespace only).
  `tests/_omml.py` carried an unused `_evaluate()` wrapper. One test docstring
  described the old two-level truncation as if it were still current; it now
  reads as history.

## [1.3.4] - 2026-12-01

### Added

- **`docx_validate` scans headers, footers, footnotes and endnotes for OMML problems.**
  The three math checks - `omml_empty_slot`, `omml_empty_omath` and
  `omml_latex_residue` - used to read `word/document.xml` only, so a formula
  dropped into a header or a footnote was never inspected. They now cover
  `document.xml`, `header*.xml`, `footer*.xml`, `footnotes.xml` and `endnotes.xml`
  through one shared part table, still report one issue per document, and carry a
  new `parts` key with a per-part count (`word/header1.xml (1)` in the detail).
  A part whose XML does not parse is reported once as `omml-part-unreadable`
  (warning) instead of aborting the run.

### Changed

- **`\qquad` now converts to two spaces instead of one.** Every path that runs
  `keep_spacing()` - the single-formula entry (`insert_formula`, a `latex` block in
  `docx_create`) and the OMML branch of the batch entry alike - rewrote all six
  spacing commands to a single control space, so `x \qquad y` came out byte-identical
  to `x \quad y`: one U+00A0, the double gap lost. Only the plain-text fallback in
  `docx_mathify.py` kept two, so one source line could render at two different widths
  depending on which branch it took. `\qquad` now emits two control spaces (2 NBSP)
  while `\quad`, `\,`, `\;`, `\:` and `\!` keep one each, and the branches no longer
  diverge. The negative thin space `\!` still lands as one NBSP, and `--raw-spacing`
  still drops every spacing command; both are unchanged.
- **The refusal messages name `\qquad`, and a silent upstream error now speaks.**
  `LATEX_ONLY_COMMANDS` lets seven spacing commands through, so the replacement
  list in the `\hspace` / `\hskip` / `\mspace` messages - and in the empty
  `<m:oMath/>` message - now starts with `\qquad` (2em) and counts seven where it used
  to count six. A `latex2mathml` failure whose message body is empty used to render
  as `... -> ` and nothing else; it now carries a fallback sentence naming the
  usual cause (an incomplete command or a missing argument).
- **Failure messages are no longer cut off at 177 characters.** The `error`
  field in `formula_failures[]` (and the phasor-fix log) was built as
  `"{class}: {message}"[:200]` with the message itself already sliced to 160,
  so the outer cap never applied and every long refusal lost its last two
  sections (the replacement syntax and what to do). All seven places that build
  such a string - four with the class prefix, three in `docx_mathify` without -
  now share one definition, `math_omml.FAILURE_ERROR_MAX_CHARS = 1000`, and a
  truncated value ends in `…`. The unprefixed records keep their shape: the
  `kind` key already carries the type. The `needs_l2m` test gate lives in one
  module (`tests/_omml.py`) instead of a second local copy.

## [1.3.3] - 2026-11-27

### Added

- **`docx_validate` reports `omml_empty_omath`.** `<m:oMath>` elements with no
  children are counted into one `warning` issue carrying `count`. This is a
  document that already shipped, not this run's output: `ok` and the exit code
  stay put, and a clean document does not grow the key. It answers a different
  question from `omml_empty_slot` - that one is a single blank slot inside a
  delimiter group, this one is the formula as a whole.

### Changed

- **`insert_formula` returns `1` for content-level conversion failures.** An
  unsupported control sequence, a `latex2mathml` syntax error, illegal OMML
  structure and an XSL application failure all say the input was legal and the
  content could not be converted; they used to share exit `2` with argument
  mistakes. Usage errors and an unusable conversion environment (missing
  `latex2mathml`, a missing or malformed `MML2OMML_XSL`) still exit `2`, and that
  path guarantees a single `error:` line on stderr with no traceback.

- **`\rule`, `\hspace`, `\hskip`, `\kern`, `\mspace` and `\enspace` are
  refused before conversion.** `latex2mathml` turns the whole family into
  `<mspace>`, `MML2OMML.XSL` carries no template for it, and the math element was
  swallowed: `\rule{10pt}{2pt}` on its own produced an empty `<m:oMath/>`,
  `a \hspace{1em} b` came back as `['a','b']` with the gap gone, and
  `\hspace*{1em}` printed `1em` into the formula. Every one of them reported
  success and exited `0`. They are on layer 1's refusal table now, so the exit
  code is `1` and the message names the command together with the spacing that
  does survive (`\quad`, `\,`, `\;`, `\:`, `\!`, the control space). The starred
  form needs no separate entry: `_CMD_RE`'s `(\*?)` eats the star and the name is
  still `hspace`.

- **`assert_legal()` gained a fourth kind: an empty formula.** An `<m:oMath>` with
  zero children is now structural illegality. The package is valid XML, Word
  opens it, `docx_validate` passed it and `docx_mathify` counted no failure - the
  whole defect lived in what the reader saw on the page, which is nothing. The
  class is deliberately narrow: only `m:oMath` itself is measured, so the empty
  `<m:e/>` that `\sqrt{}` and `\frac{}{}` legitimately produce still passes. An
  empty group `{}` and a `\def` that is never used land here too.

### Fixed

- **A malformed `MML2OMML_XSL` no longer dumps a raw lxml traceback.** The
  `etree.parse` / `etree.XSLT` failure is reported as one `error:` line and exits
  `2`, instead of raising through the CLI.

- **`CONTEXT_RULES["limits"]["suggestion"]` no longer claims `\limits` makes no
  difference.** The message said the OMML structure places limits by itself, so
  the modifier changed nothing; measured, `\sum\limits` yields `m:limLoc=undOvr`
  against `subSup` without it, and `\max\limits` yields `m:limLow` against
  `m:sSub`. The advice now says when writing it is worth doing.

## [1.3.2] - 2026-11-26

A silent-delivery round. LaTeX commands that OMML has no structure for - `\eqno`,
`\nonumber`, `\textwidth`, `\hline`, `\newpage` and 43 more - used to reach the document as
**literal text inside the equation**: `latex2mathml` emits an unsupported control
sequence as plain text instead of failing, `MML2OMML.XSL` copies it into an `<m:t>`
run, and Word draws the backslash and the command name where the equation should
be. Nothing in the toolkit objected. Measured on a four-paragraph document
carrying three such commands, with the new guards patched out: `docx_mathify`
printed `失败 0` and exited `0`, `docx_validate` returned `ok: true` with no
residue key, and the file held three backslash-only `m:t` runs. Every check was
green while the deliverable was visibly wrong - a defect in what the toolkit
*reported*, not a feature it lacked.

### Added

- **A pre-emptive control-sequence guard, `assert_no_unsupported_commands()`.**
  Runs at the head of `latex_to_omml_lxml`, before `keep_spacing`, and refuses the
  48 LaTeX-only names OMML cannot express (`LATEX_ONLY_COMMANDS`), each with the
  replacement to write instead - numbering to `\tag` or the numbering segment,
  cross-references to `docx_crossref`, page and column dimensions to the `page`
  block, spacing and breaks to paragraph formatting, table rules to border
  settings, macros to expanded text. Refusing at the source is the only place a
  message can explain **why**: once the command has become text, nothing
  downstream knows what it was meant to do.
- **Five position-dependent names on the same guard.** `\limits`, `\nolimits`,
  `\middle`, `\def` and `\newcommand` are legal in one position and leak in another, so
  `CONTEXT_RULES` decides by looking around the command instead of at its name:
  `bigop_prefix` (immediately after one of the 25 `BIG_OPERATORS`), `left_right`
  (inside an unclosed pair of `\left` and `\right`), `macro_use` (defined and then
  referenced). A name-based blacklist cannot do this: measured on one build, a
  subscripted `\sum` with `\nolimits` converts cleanly while `x\nolimits` leaks, and a
  used `\newcommand` yields `['1']` while an unused one yields an **empty** formula.
- **A post-conversion residue guard, `assert_no_latex_residue()`.** Runs after
  `split_runs_for_upright` so it scans the final tree, and reports any command
  that survived as literal text - including ones nobody has catalogued, which is
  the whole reason it exists next to the name list. The criterion is that the
  whitespace-separated token *is* a command; measured against three candidates it
  is the only one that catches text-mode residue (5 of 5) without flagging a
  legitimate path-bearing formula (0 of 3). Whole-run anchoring misses every
  text-mode leak because the command shares its run with the surrounding words;
  substring matching flags `\text{C:\Users\me}`. It works because `str.split()` splits
  on NBSP, which is how `latex2mathml` spaces text mode.
- **`docx_validate` reports `omml_latex_residue`.** `<m:t>` runs whose text is a
  command name are counted into one `warning` issue carrying `count` and the first
  three distinct `samples`. `<w:t>` is never scanned - a backslash in body text is
  legitimate content. Severity is `warning` on purpose: this check inspects a
  document that may already be on someone's disk, so `ok` and the exit code stay
  put and a clean document does not grow the key. Both sides share the shape test
  but not the consequence: the converter may refuse, the health check may not.

### Changed

- **`docx_mathify` failures carry a kind.** `latex_guard` means the source text
  holds a command OMML cannot express (fix the document); `convert` means the
  converter raised (check the environment - a missing `MML2OMML.XSL`, a syntax
  error, illegal structure). The two used to arrive in one undifferentiated list,
  which sent readers to reinstall Office over a `\eqno` and to edit a formula over
  a missing stylesheet.
- **The summary line splits the failure count.** `失败 N（拒收 M，转换 K）` - the total
  is unchanged, so `N` still matches the exit code, and the parenthetical names how
  many are which. It appears **only when there is at least one failure**: a clean
  run still prints `失败 0` and nothing else, byte-identical to the previous
  release, so anything parsing that line keeps working.
- **`FAIL[guard]` / `FAIL[convert]` prefixes on stdout**, up to ten lines of each
  kind. The prefix *is* the classification - no extra section, so the count in the
  summary and the count of printed lines cannot drift apart.
- **`--report` writes two sections**, one per kind, each naming the repair it
  wants. Mixed together, the reader takes a missing-XSL error to the formula and a
  `\eqno` to the installer.

**No new exit code.** D-024 stands: a document with at least one failed formula is
still `3`, both kinds included, and the output file is still written. The kind is
carried by the prefix on stdout and by the failure record, never by the process
status.

## [1.3.1] - 2026-11-26

A delimiter round. A bracket group whose first item is a unary sign —
`\left(-\frac{y}{x}\right)`, and its bare-bracket twin `(-\frac{y}{x})` —
converted into an `m:d` with an empty first slot, which Word draws as an empty box
inside the brackets while every check in the toolkit stayed green. The cause sits
in Microsoft's `MML2OMML.XSL`, so the repair went in upstream of it: a MathML pass
that regroups the sign with its operand before the transform. Both structural
readers now see the condition, and the manual gained the section that was missing.

### Added

- **`assert_legal()` refuses a delimiter with an empty slot.** A third structural
  check next to the `m:oMath`-nesting and `m:rad` cases: an `m:d` owning an empty
  `m:e` now raises `RuntimeError` instead of shipping a blank square into the
  document. The message splits the diagnosis in two: the sign-at-head shape, which
  `wrap_leading_unary_in_delim` already repairs on the normal path (so hitting it
  means the formula bypassed `math_omml`), and a genuinely empty group
  (`()` with nothing between the delimiters), which needs content — never a
  different bracket spelling. Every conversion path runs through `assert_legal()`,
  so a formula cannot reach a document unnoticed.
- **`docx_validate` reports `omml_empty_slot`.** Delimiter groups in
  `word/document.xml` that own an empty `m:e` are counted and reported as one
  issue carrying `count`. Severity is `warning` on purpose: the report feeds
  pass/fail decisions downstream, and a document Word opens happily must not be
  rejected by a health check, so `ok` and the exit code are unchanged and a
  document with no `m:d` at all never grows the key. This is what catches work
  produced before the repair existed, or by another tool entirely.
- **`stats["delim_wraps"]`** — the number of groups the MathML pass rewrapped,
  accumulated through `latex_to_omml_lxml` → `latex_to_omml_safe` next to
  `upright_split` and `cases_aligned`. `insert_formula --dump` still prints no
  stats at all; its stdout stays parseable markup.

### Changed

- **`SKILL.md`'s output-convention list now names `pdf_export.ps1`, not
  `pdf_export`.** The list sits beside a dozen pure-Python CLIs, so a bare name
  read as `python scripts/pdf_export.py` — a file that does not exist, and the
  run dies on `can't open file`. It now carries the extension and says it is
  PowerShell (`pwsh`), matching the four other places in both manuals that
  already spell out `pwsh scripts/pdf_export.ps1`. `SKILL.zh-CN.md` carries the
  same list and the same fix. The file counts are untouched: `scripts/` is still
  28 `.py` + 1 `.ps1` = 29 files.
- **The README test readings were refreshed, and the test-module counts were
  corrected.** The developer row is this round's run (2607 passed / 239 skipped,
  2846 collected, 2026-11-26); the two runner rows keep their measured PR #6
  figures and now say they predate this round's 68 new tests, since no runner has
  run them yet. `tests/` is **84 `.py`** (83 `test_*.py` plus the `_omml.py`
  helper) after this round added `test_math_delim_slots.py` — `README.md`,
  `README.zh-CN.md`, both `SKILL` files and `THIRD-PARTY-NOTICES.md` all said
  83/82 and now agree with the tree.
- **`/docs/` is ignored by rule, not by habit.** Round reports carry machine-local
  paths, the account name and real coursework filenames; every release so far kept
  them out by typing an explicit `git add` list. `.gitignore` now anchors
  `/docs/` next to `/work/`, so `git add -A` cannot pick them up by accident.

### Fixed

- **A unary sign at the head of a delimiter group produced an empty `m:e` — an
  empty box inside the brackets in Word, and in the PDF exported through
  `pdf_export.ps1`.** `\left(-\frac{y}{x}\right)` converts to
  `<m:d><m:dPr><m:sepChr m:val="−"/></m:dPr><m:e/><m:e>…</m:e></m:d>`: the
  stylesheet reads the leading sign as the slot separator, so the slot in front of
  it stays empty. The equation is otherwise correct — which is why it survived
  review: `docx_mathify` reported `失败 0` and exit `0`, and
  `docx_validate` returned `{"ok": true, "issues": []}`.
  **The cause is in `MML2OMML.XSL`, not in this skill**: feeding
  `latex2mathml`'s MathML straight into `math_omml.xslt()`, with no skill code in
  the path, reproduces the same element. **The fix is therefore upstream of the
  stylesheet**: `wrap_leading_unary_in_delim()` (`math_omml.py`) walks the MathML
  tree before the transform and, when a group opens with a unary
  `−` / `-` / `+` / `±` / `∓` and holds at least one more item, wraps that sign
  plus the next sibling into a single `mrow`. The transform then sees one item
  where it saw two, emits no separator, and the group becomes one non-empty
  `m:e`. Nothing downstream rebuilds runs or re-copies a `w:rPr`.
  **The trigger is wider than a round bracket, and wider than `\left`:**
  `\left(-x\right)`, `\left(-x y\right)`, `\left(-1\right)`,
  `\left(-\frac{y}{x}\right)`, `\left(+\frac{a}{b}\right)`,
  `\left(\mp x\right)`, `\left[-x\right]`, the `\left\| … \right\|`
  absolute-value form and `\left\{-x\right\}` all measured one empty slot; the
  bare-bracket forms `(-x)`, `(-1)`, `(-\frac{y}{x})`, `[-x]`, `\{-x\}` and
  `\|-x\|` measured the same, because `fence="true"` is never read by the
  stylesheet. There is no bracket style to switch to, so nothing is rewritten by
  hand: both spellings broke identically, and the same pass clears both. It is not
  every leading sign either:
  `\left(-x+y\right)`, `(-\frac{a}{b}+1)` and `(-x,\ y)` were already free of
  empty slots, because a `+` or `,` behind the sign becomes the separator instead.
  **What did not change, and what only changed shape:** `\left(a+b\right)` keeps
  `sepChr='+'` and two slots and `\left(a,\ b\right)` keeps `','` — the pass never
  touches a group that opens with an ordinary symbol. The three clean rows above do
  get rewrapped, structure only: each held one slot with an empty `sepChr` and now
  holds two separated by `'+'` / `'+'` / `','`. Word draws `(−x+y)`, `(−a/b+1)` and
  `(−x, y)` identically either way; an empty separator is not a rendering
  feature. A genuinely empty `\left(\right)` still measures one empty slot, since
  there is no second item to pair a sign with; it is now rejected by
  `assert_legal()` rather than shipped.
  Both manuals carry a new section on the symptom, the trigger matrix, the
  reproduction, the self-check and the boundaries; `references/formula-guide.md`
  carries the long form.

## [1.3.0] - 2026-11-25

A formula-layout round. Word draws letters in a math zone italic because a lone
letter is a variable, so function names and differential operators arrived
slanted: `\max\{x,y\}` came through as one run of literal `max{x,y}`, and
`\frac{dy}{dx}` set the `d` italic along with the `x`. `cases` rendered
centre-aligned while every matrix looked fine, and nothing in the OMML told the
two apart. The fixes are two passes inside the converter, plus the documentation
that says what each renderer can and cannot verify.

### Added

- **Upright completion for function names and differentials.**
  `split_runs_for_upright()` (`math_omml.py`) classifies each `m:r`'s characters
  and rebuilds the run as segments, giving digit runs, operators and the 34
  whitelisted names in `UPRIGHT_FUNCS` their own `m:rPr/m:sty val="p"`. It runs
  inside `latex_to_omml_lxml()` after `apply_math_font()` — the split has to
  `deepcopy` the already-injected `w:rPr`, or the new segments fall back to
  Cambria Math mid-formula — and `assert_legal()` re-runs afterwards, because
  rebuilding runs is itself a structural edit. Deliberately not a switch: this is
  layout correctness, not a preference.
- **`\begin{cases}` columns are left-aligned.** `align_cases_left()` reads the
  MathML tree the converter still holds (a `cases` `mtd` carries
  `columnalign="left"`, a matrix's carries none) and rewrites only the matching
  `m:m` to `mcJc=left`. Positional, so the counts must agree first: only tables
  with two or more columns produce an `m:m`, and when the counts disagree it
  changes nothing and records `stats["cases_align_skipped"]`. A blanket
  `mcJc=left` pass would left-align every matrix in the document.
- **Statistics for both passes.** `upright_split` / `upright_runs` /
  `cases_aligned` / `cases_align_skipped` accumulate into the caller's `stats`
  dict, from `latex_to_omml_lxml` through `latex_to_omml_safe`.

### Changed

- **The manual no longer asks for `\mathrm{max}` as the only correct spelling.**
  Now that the converter uprights `max` on its own, `\max\{x,y\}` and
  `\mathrm{max}\{x,y\}` produce segment-for-segment identical OMML and render to
  the same pixels in Word (measured: 0 differing pixels; before the pass the two
  forms differed in several hundred to several thousand pixels depending on the
  rasterisation DPI — 371 at 72 dpi, 1195 at 150 dpi on a 1275x1650 page). The
  recommendation stands — `\mathrm{}` states the intent to every other renderer —
  but it is no longer a correctness requirement, and the documentation says so
  instead of calling the plain form wrong.
- **Documented: LaTeX literals in Python are raw strings, and why it matters.**
  32 common commands lose their backslash to a control-character escape inside an
  ordinary literal (`\frac`, `\forall` via `\f`; `\times`, `\text`, `\theta`,
  `\tan`, `\top` via `\t`; `\nabla`, `\neq`, `\nu` via `\n`; `\beta`, `\bar`,
  `\begin`, `\bmod` via `\b`; `\rho`, `\right`, `\ref` via `\r`; `\alpha`,
  `\approx`, `\angle`, `\array` via `\a`; `\vee`, `\vec`, `\varphi` via `\v`),
  and four more fail at parse time. Five of the seven escape classes then convert
  **silently** into a wrong formula (`rac12`, `2imes3`, `hoV`) rather than
  raising — that asymmetry is what makes it a hard rule. JSON doubles the
  backslash, so a `docx_create` spec writes `"latex": "\\frac{a}{b} = c"`.
- **Documented: body font and equation font are separate layers.** The equation
  layer lives inside each `m:r` and is written by `apply_math_font()` from
  `MATH_FONT`, across all four of `ascii`/`hAnsi`/`cs`/`eastAsia`. Switching the
  body's CJK font must leave the equation's `eastAsia` alone, or `\text{中文}`
  stops matching the prose around it while every Latin glyph still lines up. Change
  the equation font through `MATH_FONT`; `fix_fonts.py` already honours the split.
- **Documented: what each renderer can verify.** LibreOffice ignores `m:sty`
  entirely — an italic and an upright `max` rasterise to the same pixels through
  `docx_preview.py` (measured XOR 0 at every DPI tried; through `pdf_export.ps1`
  the same pair differs by hundreds to thousands of pixels depending on DPI) — so
  preview cannot confirm or refute the upright pass. Glyph shape, integral size and
  delimiter height are decided on the Word-exported PDF only; preview is for
  "did the equation get created, in the right paragraph, still inline". The
  per-feature pixel measurements and the three-step division of labour are in
  `references/formula-guide.md`.
- **Documented: `$...$` is single-dollar only, and `$$...$$` fails silently.**
  The doubled form is not a display marker and is not recognised at all: the
  detector lifts the LaTeX out of the run and converts it correctly, every `$` the
  author typed stays in the prose, and the run still reports `失败 0` with exit
  `0`. Measured on `docx_mathify`: `由 $$\sigma=\frac{F}{A}$$ 可知` comes back as
  `由 $$$$ 可知` with `oMath=1`. Checking it therefore means reading `w:t` back and
  grepping for a residual `$`; a display equation is a `docx_create` `latex` block
  with `"display": true` or `insert_formula.py --display`. Also recorded that the
  shipped CLIs carry no marker layer — `$x=1$` in a paragraph stays literal text —
  so the `$...$` loop in `formula-guide.md` is a recipe for your own caller, and a
  currency `$` in prose needs no escaping.
- **README test readings refreshed** against this round's runs: 2539 passed / 239
  skipped / 0 failed on a developer machine with Word installed, and 2233 passed /
  545 skipped (ubuntu) vs 2236 / 542 (windows) on the four CI legs, all 2778
  collected, dated 2026-11-25. The `ci.yml` floor moves 2231 -> **2233**, the lower
  of the two runner legs — floors only move up when a real runner run says so.
- **Documented: `cases` and matrices are the same object in OMML**, and a scanned
  textbook's printed page number is not the PDF page index — locate a formula by
  its equation number or section heading, never by offsetting the printed number.
- **Test-suite counts corrected.** `tests/` is 83 `.py` (82 `test_*.py` + the
  `_omml.py` helper), not 81/80; `pytest --collect-only -q` reports 2778 collected
  on 2026-11-25. Both `SKILL.md` and `SKILL.zh-CN.md` had the old figures.

## [1.2.1] - 2026-11-24

A documentation-and-entry-point round driven by a real delivery that hit five
walls. Two of them were code: there was no supported way to write a document
whose equations start as LaTeX, and a hand-written caller could skip the
phasor-dot repair while every documented example looked fine. The other three
were the manual telling the truth late: no section on importing the scripts from
your own code, no warning that preview output is LibreOffice rather than Word,
and a stdio note that described the intent rather than the measured behaviour.

### Added

- **A `latex` block in a `docx_create` spec.** `{"type": "latex", "latex":
  "\\frac{a}{b}=c", "display": true}` writes one native Office Math equation:
  required non-empty `latex`, optional boolean `display` (default `false`), the
  usual paragraph format keys, and the block converts through
  `latex_to_omml_safe()`. An inline equation leaves a U+200B run beside it so
  Word does not promote a paragraph-wide inline equation to a display one.
  `display` that is not a real boolean is a spec error (exit `2`, nothing
  written). A formula that fails to convert does not abort the document: the
  LaTeX source stays in the paragraph, `formula_failures` lists it on stdout,
  one `warning:` line goes to stderr, and the exit code is `3` — the JSON says
  `"ok": false` while `output` still names the file that exists, so branch on
  `output`.
- **`math_omml.latex_to_omml_safe()`** — conversion + `fix_phasor_dots` + a
  second `assert_legal` in one call, with optional `stats` counters. Hand-written
  callers no longer have to remember the phasor-dot pass. `latex_to_omml_lxml`
  stays as the pure converter and now opens its docstring with a warning that it
  repairs nothing.
- **Documentation: importing the scripts from your own code.** `scripts/` is
  flat, so a sibling import resolves only when that directory is on `sys.path`;
  a script of your own hit `ModuleNotFoundError` with nothing in the manual to
  explain it. There is now a section with both copyable forms (`sys.path.insert`
  and `import _bootstrap`), a runnable pair, and a new walkthrough for writing a
  document that contains formulas from scratch — spec route and hand-written
  route, with the three behaviours that surprise people (the zero-width run,
  one failed formula not aborting the run, the `latex2mathml` + `MML2OMML.XSL`
  requirement and the fact that a missing closing brace still converts).

### Changed

- **Windows stdio hardening is verified, not assumed.** `encoding._fix_stdio()`
  now reconfigures to UTF-8 with `errors="backslashreplace"`, re-reads the
  stream's codec-normalised encoding and `errors` (a stream still on `replace` /
  `ignore` counts as unfinished), and rebinds through `io.TextIOWrapper` only
  when that check fails; non-Windows is untouched. `STDIO_MODE` / `STDIO_MODES`
  expose which branch ran, and `tools/word_accept.py` carries the same policy in
  its own standalone copy.
- **The manual no longer claims preview output equals Word's.** `docx_preview.py`
  renders through headless LibreOffice, so line breaks, page fill and sometimes
  page count differ from a Word COM export; the delivered layout is judged from
  `pdf_export.ps1`'s PDF, and preview is for a fast look plus the structural
  lint.

## [1.2.0] - 2026-11-23

A patch round that is almost entirely about *silent* damage: four ways an edit
could finish with `exit 0`, an empty stderr and `{"ok": true}`, and still leave
the document wrong. `set-cell` was the worst of them - filling a template cell
flattened its runs and dropped sub/superscript and alignment without a word.
Reading and writing now agree on what a run is, `--replace-cell` keeps the old
clearing behaviour for callers who want it, and the validator finally looks
inside `<w:drawing>`.

The same round closes a fifth silent path on the formula side: a vulgar
fraction character (`½`, `⅓`, `⅕`…) could survive a conversion as a raw glyph.
Fourteen of the nineteen fraction code points were not even recognised as math,
and the five that were still had to justify themselves with an `=` somewhere in
the same run. `x=½` converted, `½+1` did not - same character, two outcomes.

Chasing that one turned up a sixth, older and nastier: a spacing command was two
tokens, so `1/2 m/s` came out with a denominator reading `2},`. Word opens it,
it looks like a fraction from across the desk, and nothing anywhere reports it.

A second round widened the same contract to the places the first could not
reach. `docx_preview.py` decoded soffice's UTF-8 output with the console
locale, so on a cp936 machine a document with CJK text raised
`UnicodeDecodeError` inside a pipe-reader thread that Python silently reaps -
`exit 0`, empty stderr, and a crash nobody logged. The reader could not see
text boxes at all: `docx_read.py` walked only the body's direct `p`/`tbl`
children, so 43 text boxes in a real annotated assignment read as zero, in
every mode. And the validator judged run-property values by the XML schema
instead of by Word: `darkMagenta` opens, `DARK_MAGENTA` does not, and both
passed.

### Changed

- **`docx_edit.py set-cell` keeps cell formatting by default** (was: clear and
  rewrite). Filling a template cell used to go through `_Cell.text`, whose
  setter is documented as "Any existing content or revisions are replaced": it
  clears the cell, adds one paragraph and one run, and drops paragraph
  alignment, run font, run size, bold/italic and `vertAlign`. Measured on a
  1x1 table with 2 paragraphs and 3 runs (second run `subscript`, first
  paragraph `CENTER`, Times New Roman 14 pt), writing `"d0=5"` left **1
  paragraph, 1 run, `CENTER` -> `None`, 14 pt / TNR -> `None`** - and reported
  `{"ok": true}`, exit `0`, empty stderr. The new default is `mode: "preserve"`:

  | Situation | Behaviour | `mode` |
  |---|---|---|
  | One writable run | Replace its text, leave `rPr` alone | `preserve` |
  | Several runs | Write into the first writable run, drop the rest, strip a stray `vertAlign` from that run, **warn** | `preserve` + `warnings` |
  | `--replace-cell` | Exactly the old clearing behaviour | `replace-cell` |

  A run is not writable when it is a field (`w:fldChar` / `w:instrText`), a
  drawing, or a picture - those are kept rather than clobbered, because
  replacing a field run breaks the result it produced. Whatever could not be
  kept is reported on stderr as a `warning:` line and in the JSON `warnings`
  array: `exit 0` no longer implies the cell came out identical.
- **`references/` is 7 files, not 6** - `editing-traps.md` joins it: the six
  silent-failure traps (`cell.text =` flattening, stray `vertAlign`,
  `inline_shapes` index drift, empty `drawing`, `PermissionError` from an open
  WPS/Word file, cp936 mojibake), each with the measured before/after table and
  the correct code shape (`copy.deepcopy` on the `w:r` element, matching images
  by `rId` rather than position).
- **All nineteen vulgar fraction characters convert to `\frac{n}{d}`** (was:
  five of nineteen, and only when the run also contained a relation operator).
  `½ ¼ ¾ ⅓ ⅔` were in the symbol table; `⅐ ⅑ ⅒ ⅕ ⅖ ⅗ ⅘ ⅙ ⅚ ⅛ ⅜ ⅝ ⅞ ↉` were not
  even math characters, so they stayed in body text as glyphs forever. The
  glyph is a hazard rather than an error: U+00BD renders as a tiny raised `1`,
  a slash and a lowered `2`, which looks *nearly* right in one font and wrong
  in every other - nobody notices until print. Measured before: `½` -> `½`
  (unchanged), `½+1` -> `½+1`, `x=½` -> `x=\frac{1}{2}`; the third converted
  and the first two did not, from the same character.

  A fraction character is now its own justification for opening a math span, on
  the same footing as `√`/`∑`/`∫` and as an explicit `_{...}` group: it is a
  math glyph the author typed deliberately, not a paragraph we guessed at. It
  also lifted the `len >= 2` floor for that one case, so a lone `½` between
  Chinese characters converts while all framing stays text.
- **A fraction character is a value anchor for unit strings**, so `½ m/s` reads
  as a measurement (`\frac{1}{2}\,\text{m/s}`) exactly like `0.5 m/s` does
  (`0.5\,\text{m/s}`) - same quantity, same layout. Without the anchor it went
  through the fraction rewriter instead and came out as
  `\frac{1}{2} \frac{m}{s}`, i.e. "half divided by metres per second". Two
  adjacent lines of one hand-out disagreeing is harder to spot than either
  being wrong. The unit grammar itself is untouched: `kg/m³`, `J/(mol·K)`,
  `N·m` and `8.31 J/(mol·K)` are byte-identical before and after.
- **A spacing command is one token, so a fraction no longer swallows the unit
  after it** (was: `1/2 m/s` produced malformed LaTeX). `\,` is two characters
  and contains no letter, so `_CMD_RE` (`\[A-Za-z]+`) could not match it, and
  `_split_atoms` fell through to its "backslash is a single atom" branch — the
  comma became an *operator* and the bare backslash became an *adjacent factor*.
  With a fraction and a unit string in the same span, which is what a hand-out
  writes constantly:

  ```
  1/2 m/s  → 1/2\,\text{m/s} → \frac{1}{2\},\text{m/s}   ← denominator is 2\}
  ```

  The escaped brace closed the group early: OMML came out with numerator `1`,
  denominator `2},`, then `m/s`. Word draws a stacked fraction whose denominator
  reads `2},`. It opens fine and looks like a fraction from across the desk, so
  nobody reported it. The five two-character spacing commands (`\,` `\;` `\:`
  `\!` `\ `) are now collected as a single `space` token before any operand
  scanning runs. Measured after: `1/2 m/s` → `\frac{1}{2}\,\text{m/s}` (denominator
  `2`), `3/4 m/s`, `1/2 rad/s`, `1/2 J/(mol·K)`, `1/2 kg/m³` all well-formed and
  brace-balanced. `1/2×1/2` still refuses to nest and `v=m/s` is still a
  fraction, not a unit string.

### Added

- **`docx_read.py --runs`** - per-paragraph run inventory: for each run its
  `text`, `vert_align`, `bold`, `italic`, `size_pt`, `font`, `is_field` and
  `is_drawing`, plus a paragraph-level `mixed_format` flag and a `path` such as
  `table[0].r0.c0`. `mixed_format: true` is the signal that a flat string
  cannot express the cell. Read this **before** writing into a template cell.
  `--blocks` is unchanged - its fields are consumed by the Markdown round-trip
  path, so the run detail went into a new switch rather than a new field.
- **`docx_validate.py` rejects an empty `<w:drawing>`** - code `empty-drawing`,
  severity `error`, exit `1`. A drawing must contain exactly one `wp:inline` or
  `wp:anchor`; Word does not repair one that contains neither, it refuses to
  open the file. Measured before the check existed: `{"ok": true, "issues":
  []}`, exit `0` - and `Documents.Open()` raised `com_error (-2147352567,
  '发生意外。', ..., 'Word 在试图打开文件时遇到错误。...', 'wdmain11.chm', 24601,
  ...)`. The five earlier checks (package structure, rels, referenced ids,
  media magic, style existence) all pass an empty drawing, because it
  references nothing. Verified against five real documents (`in.docx`,
  `out.docx`, `out_tnr.docx`, `final_test.docx`, `fixture.docx`) - all five
  still `{"ok": true, "issues": []}`.
- **`docx_validate.py` rejects a block element nested directly inside a run** -
  code `invalid-nesting`, severity `error`, exit `1`. A `<w:p>` or `<w:tbl>`
  inside `<w:r>` is not valid run content: Word either silently repairs it or
  refuses the file, while python-docx opens it happily, so no other check here
  would notice. Only those two tags are flagged - narrowing to the two shapes
  is deliberate, because a wider net starts reporting legal `mc:AlternateContent`
  fallbacks.
- **Malformed XML in `docx_validate.py` is a JSON verdict, not a traceback** -
  a document whose XML does not parse now produces `ok: false` with the parse
  error as an issue (`bad-document-xml` for the body, `bad-styles-xml` for the
  style part), instead of dumping a stack trace and losing the exit code
  contract.
- **`docx_validate.py` no longer reports phantom unresolved references** (a
  pre-existing bug, and the worst kind: it depended on `PYTHONHASHSEED`).
  Every `.rels` file used to be keyed by its *parent directory*, so
  `word/_rels/document.xml.rels`, `header1.xml.rels`, `footer1.xml.rels`,
  `comments.xml.rels` and friends all collapsed into one `"word"` slot and the
  last one read won. Since the file list is a `set`, which one won varied per
  process. Measured on `source-snapshot/test_unpack/full_test_input.docx`
  against the previous commit: seeds `0,3,4,5,7` reported two
  `unresolved-reference` errors while `1,2,6` reported `{"ok": true, "issues":
  []}` - same file, same code, different answer. The key is now the owning part
  (`word/document.xml`), resolved by file stem rather than by directory, and the
  `.rels` files are iterated in sorted order so the result cannot depend on
  hash order. All eight seeds now agree.
- **`docx_toc.py --levels 0` is refused** (was: exit `0` with an empty TOC of
  zero entries). An outline of nothing is a mistake, not an answer; the refusal
  names the accepted forms (`1,2` / `1-3`). Non-numeric `--indent-chars` now
  fails as a single `error:` line instead of a bare traceback.
- **`docx_read.py` reads text boxes** - `w:txbxContent` is enumerated wherever
  it sits (drawn shape, VML pict, or `mc:AlternateContent`), with `mc:Choice`
  preferred over its `mc:Fallback` twin so each box is reported once, not
  twice. `--blocks` gains `textbox` blocks with a `flavor` field, `--text`
  gains a `textboxes` key, `--runs` tags textbox paragraphs, `--md` renders
  them as quoted blocks. Measured on a real 43-box document: every mode
  reports 43 (the naive count is 86 - Choice and Fallback each carry a copy);
  an independent lxml walk agrees, 43/43/43, zero empty branches.
- **`docx_edit.py char-format`** - set `--highlight`, `--color`, `--bold`,
  `--italic` on every run matching `--find`. The 17 legal highlight values
  accept the names Word itself writes (`darkMagenta`) and the enum spellings
  (`DARK_MAGENTA`, `dark_magenta`); anything else is a single `error:` line
  and exit `2` - because Word refuses the file, not the style: measured with
  Word COM, `darkMagenta` opens while `DARK_MAGENTA` / `purple` / `FF0000`
  all raise the corrupt-file dialog (com_error 25272). Matching runs are
  split and deep-copied, so text before and after the match keeps its
  formatting. `docx_read.py --runs` now reports `highlight` and `color` per
  run.
- **`docx_validate.py` audits run-property values** - two new codes:
  `invalid-run-property` (error - a value Word refuses to open the file for:
  `w:highlight`, `w:vertAlign`, `w:effect`) and `nonstandard-run-property`
  (warning - a value Word tolerates but reinterprets: `w:u`, `w:color`).
  Severity comes from measured Word behaviour, not from the schema:
  `vertAlign="normal"` opens fine, while `effect="ants"` is schema-legal and
  Word still refuses it. Nine parts are scanned (document, styles,
  stylesWithEffects, numbering, settings, comments, footnotes, endnotes,
  headers/footers). Zero false positives across a 407-document healthy
  corpus.
- **Element order has one source** - the run- and paragraph-property
  sequences live in `docx_utils._ORDER_MAP`, consumed through a
  `successors()` helper in `docx_crossref`; the three hard-coded copies in
  `docx_create.py` are gone (two of them had quietly drifted into paragraph
  order). 40 parts re-saved byte-identical before and after the switch.

### Fixed

- **`docx_preview.py` reads soffice output as UTF-8 explicitly** -
  `encoding="utf-8", errors="replace"` on the one bare `text=True`
  subprocess call in production code. Measured: soffice emits UTF-8; under a
  cp936 locale (`PYTHONUTF8=0`) the old call died on byte `0xaf` inside the
  reaped reader thread - `exit 0`, nothing logged. Eight test-side calls were
  measured safe under the same locale and left alone.
- **README / SKILL / THIRD-PARTY-NOTICES re-aligned with the tree** - counts
  had drifted three phases behind (scripts 27 -> 29, tests 47 -> 77,
  references 6 -> 7), and the Hermes lineage list named `docx_common` and
  `docx_template` as header-marked while the markers actually sit on
  `docx_preview` and `docx_footer` (with `docx_template`'s evidence in its
  docstring and `docx_common`'s in its family header). The notices table now
  lists all fourteen derived files plus the two test modules carrying the
  same marker.

## [1.1.0] - 2026-11-13

Two halves. The first is P8-P10: an ambiguous invocation is refused instead of
silently doing something else, and none of that changes a document's content.
The second is P12, which does change what a spec produces - headings come out
black, a table can be held on one page, an image can be sized as a share of the
text block, the page-number footer learns Chinese, and a new CLI renders the
result so the layout can be checked without opening Word. Read `Changed` before
re-running an old spec.

### Added

- **`docx_preview.py` - render a document and lint the layout, in one command.**
  A headless LibreOffice produces the PDF; PyMuPDF turns it into per-page PNGs and
  measures the page. Three composable capabilities, at least one required:
  `--pdf OUT.pdf` (default: a temporary file, deleted afterwards), `--pages DIR`
  (one `page-%03d.png` per page, `--dpi` default 110), and `--lint` - per-page
  `fill_ratio`, `sparse_pages` below `--min-fill` (default 0.40), `blank_pages`,
  `image_over_width`, `table_split`, and `orphan_last` with `--max-orphan-chars`
  (default 2). `--json` prints one object, `--text` the default human-readable
  lines; a single run never mixes the two. `--timeout` (default 180) bounds the
  conversion. **`table_split` is a heuristic and may over-report** - it matches
  table geometry across a page boundary, so a table that merely ends near a break
  can be flagged. Needs `soffice` on the path, and PyMuPDF for the PNG and lint
  halves; either one missing is exit `1` with a single `error:` line, never a
  traceback, and `fitz` is imported inside a function so importing the module does
  not require it. The two checks run in the order the work does - convert, then
  read the PDF back - so a machine without both is told about `soffice` first;
  naming PyMuPDF first sent you to install the wrong thing and to hit the same
  wall one step later. This is the file that makes **`scripts/` 27 -> 28** (27 `.py` +
  1 `.ps1`, 26 CLIs of which 19 carry an argparse surface) - every count in
  `SKILL.md`, `SKILL.zh-CN.md`, `README.md` and `README.zh-CN.md` moves with it.
- **`table.keep_together`** - ask Word to hold a whole table on one page. Word has
  no table-level attribute for this, so the request is written in two layers:
  `w:trPr/w:cantSplit` on **every** row (a row may not be split across a page
  break) and `w:keepNext` on every paragraph of every row except the last (each
  row drags the next one along). Default `false`; with the key absent neither
  element is written at all, so an old spec's table XML is untouched. **`cantSplit`
  only forbids splitting a row - a table taller than one page still breaks across
  pages.** `keep_together` is a request, not a guarantee.
- **`image.width_frac`** - size an image as a share of the current section's text
  width, `0 < f <= 1`, resolved through `content_width_mm(section)` so it follows
  the page size and the margins instead of hard-coding a number. A4 with 26 mm
  left and right margins gives a 158 mm text block, so `1.0` is 158.0 mm and `0.5`
  is 79.0 mm. **Mutually exclusive with `width_mm`**: passing both is exit `2` with
  nothing written. Out-of-range values are refused with the range rather than
  clamped, and `0.0` is refused rather than read as "no width" - a number the
  caller wrote is never quietly turned into something else.
- **`docx_section.py pagenums --template zh`** - a Chinese page-number footer,
  `第 <PAGE> 页　共 <NUMPAGES> 页`. The separator between `页` and `共` is a
  full-width space (U+3000), not an ordinary one. `--total sectionpages`
  swaps the second field for `SECTIONPAGES`, so the total counts the section rather
  than the document. `zh` builds its own text and therefore ignores `--prefix` /
  `--suffix`, but reports `"ignored": [...]` rather than dropping them silently.
  The `--template` choices are driven by one constant (`PAGE_NUM_TEMPLATES`), four
  -> five, and the error message reads the same constant.
- **`custom` footer placeholders** - `{page}` and `{total}` inside `--prefix` /
  `--suffix` expand to the PAGE and total fields, split in the order they appear,
  so `--prefix "{page}/" --suffix " of {total}"` gives `1/ of 12`. With no
  placeholder in either string `custom` takes the old code path, and the four old
  templates plus a placeholder-free `custom` are **byte-for-byte unchanged**
  (aggregate SHA-256 identical before and after across nine fixtures). The same
  keys work in a spec, as a top-level `footer_page_numbers` or one inside a
  `section_break`.
- **`tests/test_fix_zoom.py` — 11 tests for the `fix_zoom` contract.** `fix_zoom`
  had no test file at all: `test_table_layout.py` imported its pure
  `fix_settings_xml` and never touched `fix_docx`, so both of that function's
  `return 2` paths were unpinned. The new file covers the refusal paths (a
  non-zip, a missing path, and "refused input must not be rewritten"), the
  success paths (idempotence on an already-valid `w:percent`, repair of a bare
  `<w:zoom/>`), and the passthrough itself — `docx_create.main()` must return `2`
  when `fix_docx` does, and `0` when it does not. The passthrough cases inject a
  stub through `monkeypatch`: the failure branch is not reachable from a real
  build, so an end-to-end test alone would have left the guard unasserted.

### Changed

- **A `styles[]` entry that names an existing style now modifies it in place
  instead of failing.** `{"name": "Heading 1", "size_pt": 16}` used to raise on
  the assumption that a name collision was a mistake, but the built-in `Normal`,
  `Heading 1`-`Heading 9`, `Title` and `Subtitle` are exactly the styles a caller
  most often wants to adjust. Only the keys the entry gives are written - `font`,
  `bold`, `italic`, `base`, `outlineLvl` and the theme-font binding stay as they
  were - so a size-only entry cannot silently undo a colour. A second apply of the
  same entry still leaves one `w:style` behind. This removes one exit-`2` path on
  purpose: a duplicate name is a request now, not an error. **To change a colour
  back, give `color` explicitly.**
- **`Heading 1`-`Heading 9`, `Title` and `Subtitle` are black by default.** A
  neutralising pass runs before any `styles[]` entry: it strips `w:themeColor` /
  `w:themeShade` / `w:themeTint` and writes `w:val="000000"`; the character
  variants (`Heading1Char` ... `TitleChar`, `SubtitleChar`) get the same
  treatment; `Title`'s paragraph bottom border switches to black with `w:sz` and
  `w:space` untouched; and `Subtitle` loses its italic (`w:i` and `w:iCs` -
  `Heading 9` keeps its own). Replacing the `w:color` element is the point: a
  surviving `themeColor` outranks `w:val` in `CT_Color`, so merely writing
  `w:val="000000"` next to it renders theme blue while the XML looks changed. A
  `styles[]` entry that gives `color` still wins, because the pass runs first.
- **`table_caption` followed immediately by a `table` is linked by default**, with
  no key to set: the caption paragraph gets `keep_with_next` and the table's first
  row gets `cantSplit`, so a one-line caption stops being stranded at the foot of
  the previous page. Anything between them - a paragraph, a page break, another
  table - breaks the linkage, because "right after" is measured on the block list.
  **This is a layout change for spec files written before it existed: re-running an
  old spec can paginate differently.** That is the defect being fixed; insert a
  paragraph between the caption and the table to restore the old behaviour.
- **`margins_mm` errors now carry a shape example.** A `margins_mm` passed as a
  list, or an unknown key inside it, gets `; expected shape: {"top": 25, "bottom":
  25, "left": 20, "right": 20}` appended **after** the original sentence, and a
  non-object where an object belongs reports `expected e.g. {"top": .., "bottom":
  .., "left": .., "right": ..}`. Prose only - the validation logic is unchanged and
  the existing `valid keys here` list is preserved verbatim.
- **Usage errors exit `2` with one readable line on stderr and never a traceback.**
  That now covers a negative or out-of-range `--index` (`docx_crossref.py`, and
  `docx_edit.py insert`), an input path that is not a readable `.docx`, an unknown
  `--bookmark-span` / `--vert-align`, and a malformed JSON spec. A negative
  `--index` used to be read as "counted from the end", so a caption or bookmark
  landed on the wrong paragraph and still reported success. Document-state
  failures — an unknown bookmark, a bookmark name already taken — stay on `1`,
  and `3` remains `docx_mathify.py`'s partial-success code alone.
- **`table_width.py --widths` refuses more values than the table has columns** —
  exit `2`, nothing written — instead of dropping the extras on the floor. Fewer
  values still pad with the last one, but the pad is now announced on stderr
  (`warning: table 1: --widths has 1 values but the table has 2 columns; padded 1
  column(s) with 3.00 cm`). `report` on a genuinely table-free document still
  exits `0`; a *mutating* action on one exits `1` with `no tables found; nothing
  written`, because not one width was written.
- **`docx_toc.py --pages` must carry exactly one value per entry** at the levels
  selected by `--levels`; a different count exits `2` and writes no file. Surplus
  values used to be dropped and missing ones left as blank slots, both silently,
  and a TOC with a blank page number in the middle reads exactly like one that was
  never paginated. The Python API stays tolerant on purpose — a caller filling
  only some slots is a different thing from a mistyped comma.
- **An unknown key in a `docx_create` spec is rejected before anything is
  written**: exit `2`, `{"ok": false, …}` on stdout, and one stderr line naming the
  offending key plus the nearest legitimate spelling. A misspelt key used to build
  a document with the content missing and exit `0`. Nested objects are checked too
  — block fields, `runs[]`, `tab_stops[]`, `page`, `page.margins_mm`, `styles[]`,
  `footer_page_numbers` — and out-of-range values are reported with their real
  range instead of being clamped.
- **`docx_mathify.py --inplace` together with `-o` is a usage error** — exit `2`,
  both files untouched, no `.bak`. `--inplace` used to win silently: the `-o` path
  was never created and the *input* file was overwritten instead. A run with none
  of the three landing flags still exits `2`. `insert_formula.py` follows the same
  rule for `--dump` with
  `--after`/`--before` and for an empty marker, and now prints the anchor it
  measured (`… at body[1]`, `at tc[i]` inside a table cell) rather than echoing
  the argument.
- **`docx_template.py --fix-formulas` and `--no-fix-formulas` are mutually
  exclusive** (argparse exit `2`). Both used to be accepted and took effect as an
  AND: the default marker pass switched off while the OMML pass received raw
  `_xx_` markers, the conversion failed, and the CLI still exited `0`.
- **`docx_edit.py page-numbers` is idempotent.** A footer that already carries a
  `PAGE`/`NUMPAGES` field — either the complex `fldChar` form or the
  `w:fldSimple` one — is reported `{"changed": false, …}`, and an in-place re-run
  writes nothing at all, so plan → apply → apply no longer staples a second
  "Page 1 of 1" onto the first.
- **`docx_pack.unpack` refuses two more entry shapes.** Windows reserved device
  names (`NUL`, `CON`, `PRN`, `AUX`, `COM0`-`COM9`, `LPT0`-`LPT9`, `CONIN$`,
  `CONOUT$`, extension ignored) and a last component with a trailing dot or space.
  `NUL` accepted the write and discarded it, so `unpack` reported success for a
  part that never reached the disk; `evil.txt ` is created as `evil.txt`, so two
  distinct entries collide on one file.

### Fixed

- **An `image` block with a bad `path` is an input error, not a traceback.** The
  path went straight into `add_picture`, so a typo reached the user as a
  `FileNotFoundError` raised from inside the build: a traceback, no JSON error
  object, and no block index anywhere in the message. It is now checked with the
  other input errors — exit `2`, one `error:` line naming `blocks[N]`, nothing
  written — and the message says the path resolves against the current working
  directory rather than the spec file's directory, which is where the first
  report of this lost ten minutes.
- **`docx_preview.py` names the first blocker, not the second.** PyMuPDF was
  checked before LibreOffice even though conversion runs first, so a machine with
  neither — every GitHub runner — was told to install PyMuPDF and then hit the
  same wall one step later. The checks now run in execution order.
- **`docx_create.py` writes `error:` on stderr where it used to write
  `docx_create:`.** Every other CLI already used the `error:` prefix that D-024
  makes the single shape of a refusal line, so a caller branching on the first
  token treated this one script's refusals as a different class of message.
  Nothing in the repository read the old prefix. The stdout JSON contract is
  untouched: `docx_create` is one of the scripts documented as emitting JSON on
  stdout, and a refusal still writes `{"ok": false, ...}` there - the two channels
  are deliberately not both empty.
- **`docx_mathify.py` refuses every pair of landing flags that disagree with each
  other.** `--inplace` together with `--dry-run` is an argparse usage error (exit
  `2`), and so is `-o` together with `--dry-run` (exit `2`, one stderr line, no
  file created). `--dry-run` used to win over `--inplace` silently, and `-o` with
  `--dry-run` used to print `输出: <path>` for a file that was never written --
  a reported output path that no pass would ever produce is the same defect as an
  echoed `--index`, just in a different flag. No silent landing-flag combination
  remains.
- **Page-number footers with `font`, `size_pt` or `bold` no longer crash.**
  `docx_section._rpr` built its `w:rFonts` element from bare `qn("ascii")` /
  `OxmlElement("b")` names, so every one of those three options raised
  `KeyError`/`ValueError` and `footer_page_numbers` was unusable in the shape the
  documentation described. The qualified names are now used in all three
  branches. Note that this helper only decorates the literal text run, not the
  `PAGE` field result: `bold: false` and omitting `bold` are not equivalent, and
  neither affects the number Word renders.
- **`docx_toc.py --insert-at` and `--section-index` refuse an index that names no
  real position** — exit `2`, nothing written. `--insert-at 999` on a short body
  used to append and report `inserted_at: null` with exit `0`; `--insert-at -1`
  used to hit Python's negative indexing and land before the *last* paragraph
  while echoing the argument back. A rebuild checks the index twice, before and
  after the previous TOC is removed, because that removal shortens the body. An
  out-of-range `--section-index` used to fall back to section 0 silently, which
  put the tab stops on the wrong section's geometry — 40 mm off on the sample;
  it now exits `2`. Negative `--section-index` (`-1` = last section) is kept.
- **`fix_zoom.py` reports an unreadable input as a usage error** (`2`) rather
  than a traceback, and `docx_create.py` now propagates that return code instead
  of discarding it. `fix_docx()` is called right after `doc.save()` to patch the
  schema-required `w:percent` that python-docx omits; its result used to be
  dropped, so the one failure it can report — a package that is not a readable
  zip — reached the caller as `{"ok": true}` and exit `0`. That path is narrow in
  practice (the file was written a line earlier), and the guard is what makes it
  closed rather than merely unlikely: any future failure mode `fix_docx()` learns
  to report will surface without another edit here.

## [1.0.0] - 2026-11-11

First tagged release. The toolkit itself had been published earlier on `main`;
this tag marks the point where the three pre-release blockers below were
closed and the sample data in the tests was replaced with neutral fixtures.

### Fixed

- **`docx_pack.unpack` accepted Windows drive prefixes.** A zip entry named
  `D:/x.txt` was extracted to the drive root: `_safe_member` only rejected names
  beginning with `/`, and `pathlib` discards the left operand when joining an
  absolute path. Relative traversal (`../`) and POSIX absolute paths were
  already blocked, so only the Windows form escaped. `_safe_member` now rejects
  any name for which `ntpath.splitdrive` yields a non-empty drive, which also
  covers `D:x` and UNC paths; on POSIX `splitdrive` always returns an empty
  drive, so the check is inert there.
- **`docx_template.py apply --to X -o Y` ignored `-o`.** The `--to` branch never
  read `args.output`, so the documented command rewrote `X` in place, produced
  no `Y`, left no backup, and still exited 0. With `-o` the template is now
  applied to a copy and `X` is never written; without `-o` the in-place write
  leaves a `.bak` first. Pointing `-o` at a missing directory is now an error
  instead of a silent overwrite.
- **`docx_pack.py` exited 0 for any argument while doing nothing.** A caller who
  mistook the library module for a CLI saw a silent success, which then made the
  next command look like a failure of the document rather than of the invocation.
  `--help` and no arguments still exit 0 with the API summary; any other argument
  reports the mistake on stderr and exits 2.

### Added

- 71 tests across four new or extended files (`pytest <files> --collect-only`:
  38 + 14 + 7 + 12):
  - `tests/test_docx_edit_subcommands.py` — 38, all eight `docx_edit` subcommands,
    including cross-run `replace` and a `normalize` case that asserts the merged
    runs keep every character.
  - `tests/test_docx_pack_safety.py` — 14, drive-prefix, POSIX-absolute and
    relative traversal, each asserting both the refusal and that nothing was
    written.
  - `tests/test_docx_template_output.py` — 7, `-o` honoured, source untouched,
    `.bak` on in-place writes.
  - `tests/test_insert_formula.py` — 12, the `--display`, `--dump` and
    `--raw-spacing` switches and a forward `--before` case.
- `## Requirements` in the English README, and a platform-boundary note in both
  languages: the formula chain needs `MML2OMML.XSL` from a local Microsoft
  Office, `find_xslt()` only probes Windows roots, and PDF export drives Word
  over COM.

### Changed

- The CLI/library split is documented consistently as 25 command-line scripts
  and 1 pure library (`_bootstrap.py`). Earlier revisions of the docs disagreed
  with each other and with the code.
- CI floors move to the newly measured runner numbers: `passed >= 1356`,
  `skipped <= 372`. The floor only ever moves up, so losing a block of tests
  trips it rather than passing silently.
- The sample data used by the regression tests no longer carries the identifiers
  of a real submission. Structure is unchanged — the 27-entry outline and its
  levels are intact — only the wording is neutral now.

### Notes

- `--fix-formulas` runs a second in-place pass after the template merge; the
  `.bak` snapshot predates both passes, so there is no separate rollback point
  between them.
- An existing `X.bak` is overwritten on the next in-place apply. The command
  says so on stdout; it does not rotate backups.

[Unreleased]: https://github.com/AureliaRen/docx-skill/compare/v1.3.13...HEAD
[1.3.13]: https://github.com/AureliaRen/docx-skill/compare/v1.3.12...v1.3.13
[1.3.12]: https://github.com/AureliaRen/docx-skill/compare/v1.3.11...v1.3.12
[1.3.11]: https://github.com/AureliaRen/docx-skill/compare/v1.3.10...v1.3.11
[1.3.10]: https://github.com/AureliaRen/docx-skill/compare/v1.3.9...v1.3.10
[1.3.9]: https://github.com/AureliaRen/docx-skill/compare/v1.3.8...v1.3.9
[1.3.8]: https://github.com/AureliaRen/docx-skill/compare/v1.3.7...v1.3.8
[1.3.7]: https://github.com/AureliaRen/docx-skill/compare/v1.3.6...v1.3.7
[1.3.6]: https://github.com/AureliaRen/docx-skill/compare/v1.3.5...v1.3.6
[1.3.5]: https://github.com/AureliaRen/docx-skill/compare/v1.3.4...v1.3.5
[1.3.4]: https://github.com/AureliaRen/docx-skill/compare/v1.3.3...v1.3.4
[1.3.3]: https://github.com/AureliaRen/docx-skill/releases/tag/v1.3.3
[1.3.2]: https://github.com/AureliaRen/docx-skill/releases/tag/v1.3.2
[1.3.1]: https://github.com/AureliaRen/docx-skill/releases/tag/v1.3.1
[1.3.0]: https://github.com/AureliaRen/docx-skill/releases/tag/v1.3.0
[1.2.1]: https://github.com/AureliaRen/docx-skill/releases/tag/v1.2.1
[1.2.0]: https://github.com/AureliaRen/docx-skill/releases/tag/v1.2.0
[1.1.0]: https://github.com/AureliaRen/docx-skill/releases/tag/v1.1.0
[1.0.0]: https://github.com/AureliaRen/docx-skill/releases/tag/v1.0.0
