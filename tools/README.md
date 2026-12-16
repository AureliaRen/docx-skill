# `tools/` — document inspection helpers

`word_accept.py` is a read-only inspection utility for `.docx` packages. It combines
XML-level structure checks with Microsoft Word COM observations and prints one JSON
object on stdout. It never saves changes to the inspected document.

## Requirements

- Python 3.10 or newer.
- Optional XML-only mode: standard library only.
- Word mode: Windows with Microsoft Word installed and `pywin32` available.
- `--png`: `PyMuPDF` installed; `--pdf` is also required.

## Usage

```text
python tools/word_accept.py <in.docx> [options]
```

Common options:

| Option | Meaning |
|---|---|
| `--pdf OUT.pdf` | Export a PDF copy through Word (`ExportAsFixedFormat(..., 17)`, with a `SaveAs2` fallback). |
| `--png DIR` | Render each PDF page to `DIR/page-NNN.png`; requires `--pdf`. |
| `--dpi DPI` | Resolution for PNG rendering. |
| `--json OUT.json` | Also write the same JSON report to this UTF-8 file. |
| `--word auto\|on\|off` | `auto` (default) uses Word when available; `on` requires it; `off` uses the XML layer only. |
| `--numbering-scan numpr\|all` | `numpr` (default) reads list paragraphs efficiently; `all` scans every paragraph. |
| `--no-update-fields` | Skip `Fields.Update()` when Word is used. |
| `--limit-list N` | Cap each list-valued field in the report. |
| `--page-probe I[,J,...]` | Read the displayed page label for 1-based Word paragraph indices. This is opt-in and each index uses Word COM round trips. |
| `--quiet` | Suppress the stderr summary. |

Expectation checks: `--expect-sections`, `--expect-bookmarks`, `--expect-params`
(alias `--expect-paragraphs`), `--expect-pages`, `--expect-tables`, `--expect-fields`,
`--expect-hyperlinks`, `--expect-inline-shapes`, and `--expect-openable yes|no`.

Example:

```powershell
python tools/word_accept.py report.docx --pdf report-check.pdf `
  --png report-check-png --json report-check.json --expect-sections 2
```

## Output

- stdout contains only the JSON report.
- Human-readable counts, warnings, and errors go to stderr unless `--quiet` is passed.
- Exit `0` means the inspection completed with no failed expectation (or Word was skipped in auto mode).
- Exit `1` means `ok: false`, such as a hard structural error or a failed expectation.
- Exit `2` is a usage error.

Top-level keys include:

- Document facts: `pages`, `paragraphs`, `sections`, `bookmarks`, `inline_shapes`,
  `fields`, `hyperlinks`, `tables`.
- Lists and details: `bookmark_names`, `hyperlink_targets`, `field_list`,
  `numbering_render`, `numbering_summary`, `xref_summary`, `page_numbers`,
  `section_details`.
- Diagnostics: `errors`, `hard_errors`, `warnings`, `expectations`.
- Provenance: `sources` says whether each value came from Word, XML, TOC data, or
  could not be observed.

`--word off` still reports XML-derivable fields. Word-only values such as physical
page count are `null` without Word. `openable` is also `null` when Word did not run,
except for clearly invalid packages, which are reported as not openable.

## Notes for reliable checks

- Prefer `win32com.client.Dispatch` when automating Word from your own script;
  `gencache.EnsureDispatch` can be unreliable when called more than once in a process.
- Word paragraph indices differ from raw XML `w:p` order: Word counts table row
  markers as paragraphs. Use the reported `index_xml` and `index` fields separately.
- Automatic list labels are read from `ListFormat.ListString`; `Range.Text` alone
  does not contain the generated list label.
- XML `<w:tab/>` elements are rendered as tabs in extracted paragraph text.
- `--page-probe` reports the displayed label a reader sees, which can differ from
  the physical page index when sections restart numbering. Without Word, structural
  estimates are marked `computed` and are not a substitute for Word-displayed labels.
