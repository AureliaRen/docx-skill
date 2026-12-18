# Changelog

All notable changes to this project are documented here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.3.15] - 2026-12-18

### Fixed

- **Alternate content in ordinary reads.** Formulas, paragraphs, table cells, headers, footers and text boxes resolve each `mc:AlternateContent` to one readable branch instead of duplicating both branches or dropping plain-text ones. Deleted and moved-from branches are skipped, and a whitespace-only branch is not mistaken for readable formula content. Alternatives occupying formula structure slots, including fraction fields, n-ary limits, delimiters, matrices, equation arrays and radicals, render into that slot instead of appending content after the parent. Plain-text alternatives inside a run contribute to `docx_read --runs` consistently without splitting the run or changing its XML formatting. This is a deterministic text reader, not a full markup-compatibility processor: it does not negotiate all `Requires` capabilities or apply formula property metadata stored inside alternatives.
- **Text-box discovery.** Text-box selection checks choices in authored order, skips hidden tracked-change branches, and selects a readable second Choice or Fallback when earlier ones have no content. Nested plain-text alternatives inside a selected text box are included in its text, while duplicate DrawingML/VML copies still count as one box.
- **Image width checks in PDF previews.** `docx_preview --lint` now measures the visible width of each image after PDF transforms and active clipping against the text block, avoiding `image-over-width` reports for images cropped to fit. Images that remain too wide are still reported; unsupported clipping geometry falls back conservatively to the original placement box. Image counts and blank-page detection are unchanged. Simple concave clipping paths made of one straight-edged subpath are measured by triangulating the bounded region before clipping it to the image. Curves, holes, multiple subpaths and self-intersecting fills remain unsupported and use the conservative fallback.
- **Complete table-cell run inventories.** `docx_read --runs` now reliably visits each actual table cell instead of occasionally dropping a cell when temporary XML proxies reuse memory addresses. Repeated grid references for merged cells still count once, and nested tables remain recursively enumerated.
- **Deeply nested formula and text reading.** Formula rendering, mixed-content branch selection and paragraph, run and text-box traversal fall back to an explicit work stack when ordinary Python recursion is exhausted. Deeply nested programmatic XML therefore remains readable through the text APIs and CLI instead of failing with a recursion error, while ordinary documents keep the existing path. This covers text reading, not the XML parser: parser depth limits, linear memory use and the cost of retrying very deep input remain. Reading is a text view; it does not convert, split or replace the equation.
- **Native equations inside a run.** Runs that directly contain native Office Math, including math reached through wrapper elements, now include its linear text in authored order in paragraph text and `docx_read --runs` without splitting the run or changing its stored run properties. Math that exists only as a direct paragraph equation with no containing `w:r` remains outside the run inventory, and legacy OLE objects keep their paragraph placeholder rather than becoming run text. This is a reading view, not a formula or formatting conversion.
- **Bounded PDF geometry preprocessing.** Clip-aware image-width checks charge lexical scanning of opaque operands and comments, reuse cached Form tokens and stream metadata, and bound per-image draw records, active clip-geometry vertices, lookup-cache entries and cumulative geometry work. Exhausting a budget falls back conservatively to the original placement box for the affected check: it can restore an old width warning for a cropped image, while image counts and blank-page detection are not truncated. These are interpreter-local budgets; PDF-backend objects, decompression and process-wide memory remain outside them.

## [1.3.14] - 2026-12-17

### Changed

- **Streamlined document operations.** `docx_read --md` reuses its extracted blocks for rendering and statistics; caption and cross-reference batches reuse per-document caches while invalidating them on modifying commands; `normalize` handles long equal-format run chains in one pass; and several lightweight CLIs avoid loading `python-docx` for help and input checks.
- **Linear formula coefficients.** A plain numeric coefficient binds before a directly following implicit factor, so `E_k=1/2mv^2` becomes `E_{k}=\frac{1}{2}mv^{2}`. Parenthesize a product intended to be the whole denominator, for example `1/(2πfC)`.
- **`docx_create` cleanup.** Intermediate package cleanup is deferred so the final cleanup pass is sufficient. The default finalization path combines template-structure removal and metadata scrubbing in one in-memory pass and writes the cleaned package once; standalone operations and injected-stage fallback remain available.

### Fixed

- **Formulas in ordinary reads.** `docx_read --text`, `--blocks` and `--md` now include native OMML from paragraphs, tables, text boxes, headers and footers in authored order, using clear inline/display boundaries around readable linear notation. Legacy MathType/Equation Editor OLE objects are marked as unresolved instead of disappearing. Empty comment parts no longer set the comments flag in `--revisions`.
- **Paragraph styles stored with Word's own name capitalization.** `docx_edit style`, `insert --style` and `insert-many --style` now resolve the document's stored style names and IDs, write the actual style ID, use the built-in Normal fallback only when a missing Normal has no competing explicit default paragraph style, fail explicitly when it does, reject empty style names, and keep rejecting unknown or wrong-type styles.
- **Formula operators and handwritten matrices.** Linear input renders clearly bounded, supported bare function names as upright operators—including longer hyperbolic and supported inverse trig names and shorthand such as `Fcosθ` and `Fscosθ`. Handwritten semicolon matrices with simple braced ASCII scripts on plain letter or digit bases become native matrices when rows and columns are regular; existing unbraced forms keep working, and explicit escapes, ambiguous lowercase or identifier forms, and complex or malformed input retain existing handling.
- **Comment styles for native batch comments.** The batch path adds valid `CommentReference` / `CommentText` definitions while preserving existing styles and disambiguating display-name collisions.
- **Script handling in text formulas.** Accepted control words are read whole; unknown or structurally unbalanced scripts fall back to OMML or are reported.
- **Leading denominator groups.** An explicitly closed leading factor such as `1/(2π)` stays inside the denominator while a following root remains outside; protected `\mathrm` and `\text` scripts stay indivisible.
- **Math conversion reports.** Reports distinguish native OMML from text scripts and reconcile counts by evaluated leaf, including multi-cell alignment rows.
- **Read Markdown, caption batches, and normalization.** Output formats and numbering remain compatible across repeated operations and cache reuse.

## [1.3.13] - 2026-12-16

### Fixed

- Maintenance release improving compatibility for packaged and installed copies.

## [1.3.12] - 2026-12-15

### Added

- Repeatable cross-reference targets, static contiguous citation merging, numbering font options, ordered `insert-many` paragraph batches, cross-reference anchor warnings in validation, and optional field refresh before PDF export.

### Changed

- Stricter type and target validation for cross-reference specs; run-aware reading for `docx_read --runs`; relationship validation for table width synchronisation, document merging, and font normalization; improved zoom repair and optional XML parser fallback.
- Formula batch conversion and linear parsing improvements, including alignment numbering, forward references, safer sign and accent handling, and clearer collision errors.

### Fixed

- Preserved run formatting when splitting template markers, rejected illegal XML characters in batch insertion, and improved static TOC insertion, accents, comment handling, preview output-path checks, and overwrite protection.

## Earlier releases

- 1.3.11 — 2026-12-10
- 1.3.10 — 2026-12-07
- 1.3.9 — 2026-12-06
- 1.3.8 — 2026-12-05
- 1.3.7 — 2026-12-03
- 1.3.6 — 2026-12-03
- 1.3.5 — 2026-12-01
- 1.3.4 — 2026-12-01
- 1.3.3 — 2026-11-27
- 1.3.2 — 2026-11-26
- 1.3.1 — 2026-11-26
- 1.3.0 — 2026-11-25
- 1.2.1 — 2026-11-24
- 1.2.0 — 2026-11-23
- 1.1.0 — 2026-11-13
- 1.0.0 — 2026-11-11
