# Changelog

All notable changes to this project are documented here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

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
