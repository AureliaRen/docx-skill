# Third-party notices

This project is released under the MIT License; the full license text is in
[`LICENSE`](LICENSE) (`Copyright (c) 2026 AureliaRen`). This file records the
provenance of third-party material and the external components used at runtime.

## NousResearch/hermes-agent (MIT)

Portions of this project are derived from
[NousResearch/hermes-agent](https://github.com/NousResearch/hermes-agent),
path `skills/productivity/microsoft-office/`, released under the MIT License,
Copyright (c) 2026 Nous Research.

The derived runtime files are `docx_create.py`, `docx_edit.py`, `docx_read.py`,
`docx_validate.py`, `docx_comments.py`, `docx_revisions.py`, `docx_crossref.py`,
`docx_numbering.py`, `docx_section.py`, `docx_toc.py`, `docx_footer.py`,
`docx_preview.py`, `docx_template.py`, and `docx_common.py`. Most carry the header
`# MIT License. Part of the Hermes docx skill.`; `docx_common.py` and
`docx_template.py` identify their shared lineage through their module headers or
documented CLI conventions. Two test modules, `tests/test_edit_setcell.py` and
`tests/test_read_runs.py`, carry the same upstream header marker.

These files include local changes for portable imports, UTF-8 stdio, CLI contracts,
and additional document-editing behaviour. The upstream MIT grant applies to the
derived portions.

## Original work

The following areas are original work maintained in this repository:

- Formula conversion: `linear_to_latex.py`, `math_omml.py`, `docx_mathify.py`,
  `insert_formula.py`, `fix_phasor_dot.py`.
- Document capabilities: `table_width.py`, `fix_zoom.py`, `fix_fonts.py`,
  `merge_docs.py`, `pdf_export.ps1`, `pdf_scrub.py`, `docx_numbering.py`,
  `docx_crossref.py`, `docx_toc.py`, `docx_section.py`, `docx_pack.py`.
- Runtime plumbing: `_bootstrap.py`, `docx_input.py`, `encoding.py`,
  `minidom_compat.py`, `docx_utils.py`.
- Inspection tooling: `tools/word_accept.py` and this documentation.
- Project tests, reference guides, examples, CI configuration, and top-level
  documents.

## Runtime components not redistributed

`MML2OMML.XSL` is a Microsoft Office component. It is read at runtime from a local
Office installation, or from a copy the user points `MML2OMML_XSL` at, and is not
redistributed here. Microsoft Word itself is driven through COM by
`pdf_export.ps1` and `tools/word_accept.py`; no Microsoft code is included.

Python dependencies are installed by the user from `requirements.txt` and are not
vendored. Their declared roles:

| Package | Role | License |
|---|---|---|
| `python-docx` | Core package API | MIT |
| `lxml` | XML processing | BSD-3-Clause |
| `latex2mathml` | LaTeX to MathML conversion | MIT |
| `pypdfium2` | PDF rendering and inspection helper | BSD-3-Clause, Apache-2.0 |
| `fonttools` | Optional font metrics for footer checks | MIT |
| `defusedxml` | Optional hardened XML parser | PSF-2.0 |

`minidom_compat.py` prefers `defusedxml.minidom` when installed and otherwise uses
the standard library `xml.dom.minidom`; no third-party code is copied into it.

## Normative references

- **ISO/IEC 29500-4** (`wml.xsd`) informs element ordering in `docx_utils.py`.
  No schema file is copied into this repository.
- **MML2OMML.XSL** is read at runtime and is not shipped.
- Pandoc issue #11674 is cited in `references/formula-guide.md` as background for
  display-equation promotion behaviour. Only the citation is included.
