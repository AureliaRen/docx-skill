---
name: docx
description: "Create, read, edit, validate, comment on, and rewrite Word documents (.docx/.dotx) with a set of small Python CLIs. Use whenever the task involves a Word file: generating a report/memo/letter from a spec, extracting or inspecting existing content, find-and-replace across a document, editing tables, managing comments and tracked changes, filling {{token}} templates, extracting/applying formatting templates, fixing table column widths, converting linear formulas into native Office Math (OMML), or writing a document whose equations start as LaTeX. Also use when a deliverable should be a .docx. Do NOT use for PDF, spreadsheets (XLSX/CSV), slide decks, or plain one-shot text extraction (use markitdown)."
license: MIT
---

> **A copy installed locally is a snapshot and may lag behind.** The
> authoritative, always-current source is the GitHub repository:
> <https://github.com/AureliaRen/docx-skill>. If a fix or a feature described
> elsewhere is missing from the copy you have, check the repository (and its
> releases) before concluding the toolkit cannot do it.

# Word documents (.docx)

Scripts live flat in `scripts/` — **30 `.py` + 1 `.ps1` = 31 files**, no
sub-package, no `__init__.py`. **28 are CLIs** (each carries an
`if __name__ == "__main__"` guard); **`_bootstrap.py` and `docx_input.py` are the two pure libraries**.
Of the 28, **21 expose an argparse surface** with `--help` and the other 7 print a
one-line self-description or run a self-check. Run them with any Python 3.10+ that
has `python-docx` and `lxml` installed.

Output convention differs by script and is deliberate:

- **JSON on stdout** — `docx_create`, `docx_read`, `docx_edit`, `docx_validate`,
  `docx_comments`, `docx_revisions`, `docx_section`, `docx_numbering`,
  `docx_crossref`, `docx_toc`. Parse these.
- **Human-readable text** — `docx_mathify`, `table_width`, `insert_formula`,
  `pdf_scrub` (human lines by default, one JSON object with `--check --json`),
  `docx_template` (except `fill`, which emits JSON on stdout), `fix_fonts`,
  `fix_zoom`, `merge_docs`, `pdf_export.ps1` (**PowerShell, not Python** — run it
  with `pwsh`; there is no `pdf_export.py`), `docx_pack` (a bare run prints how
  to import it), and `docx_common --api` (a name-plus-signature listing). These
  report progress and are meant to be read.
- **Either, on request** — `docx_preview` prints human-readable lines by default
  and one JSON object with `--json`. It never mixes the two on one run.

Exit codes are reliable: `0` on success, `1` on an expected failure, `2` on a
usage error. See [Exit codes](#exit-codes) for the full table and for `3`, the
one partial-success code.

## Setup

```bash
python -m pip install -r requirements.txt
```

`latex2mathml` is only needed for the formula features. A local Microsoft Office
install supplies `MML2OMML.XSL`, which the LaTeX→OMML converter reuses — point
`MML2OMML_XSL` at it if it lives somewhere unusual.

**Two capabilities are Windows-only, and they fail at call time rather than at
install time.** The **formula chain** needs `MML2OMML.XSL`, and
`math_omml.find_xslt()` probes only Windows Office locations
(`%ProgramFiles%`, `%ProgramFiles(x86)%`, `%LOCALAPPDATA%`, `C:\Program Files…`),
so on Linux or macOS it raises `FileNotFoundError` unless you supply a copy and
set `MML2OMML_XSL`. **PDF export** drives Word through COM. Everything else —
create / read / edit / validate / comments / revisions / numbering /
cross-references / static TOC / sections / table geometry / fonts / merge /
templates / `docx_pack` — is pure `python-docx` + `lxml` and needs no Office.

### Importing the scripts from your own code

`scripts/` is flat on purpose: no package, no `__init__.py`. A sibling import
(`from math_omml import …`) therefore resolves **only** when that directory is
itself on `sys.path`. Every script in the tree bootstraps its own directory
before importing anything, which is why `python scripts/docx_read.py` runs from
any working directory; a script of your own, or a `python -c` line at the
repository root, has no such bootstrap and stops at the first sibling import:

```
ModuleNotFoundError: No module named 'math_omml'
```

Two copyable forms. Put the directory on the path yourself:

```python
import sys
sys.path.insert(0, r"<path-to-skill>/scripts")   # the flat directory itself
import _bootstrap                                # noqa: F401
```

or, when `scripts/` is already reachable (a `PYTHONPATH` entry, or a script that
lives there), one line — `_bootstrap` re-inserts its own directory idempotently,
installs the `minidom` fallback and switches stdio to UTF-8:

```python
import _bootstrap  # noqa: F401 — sys.path + minidom fallback + UTF-8 stdio
```

Either way, sibling modules then import by bare name. A minimal runnable pair
(`\dot{I}` comes out with `limUpp=0`):

```python
from math_omml import latex_to_omml_safe    # convert + fix phasor dots + self-check
from fix_phasor_dot import fix_phasor_dots  # only for a hand-rolled pass, or to assert limUpp == 0

el = latex_to_omml_safe(r"\dot{I} = \frac{U}{Z}")
paragraph._p.append(el)     # paragraph is a python-docx Paragraph
```

Without the `sys.path.insert` line the same import raises `ModuleNotFoundError`
when `scripts/` is not on the path.

## Working on an unpacked document

Two commands (`table_width.py`, `insert_formula.py`) operate on an **unpacked**
document — a `.docx` extracted to a directory so its XML parts can be edited
directly. `docx_template.py apply --to`, `fix_fonts.py`, and `fix_zoom.py` instead
take a packaged `.docx` and rewrite it in place through a temporary file, so pass
the file itself rather than an extracted directory.
Produce one with:

```bash
python -c "import sys; sys.path.insert(0,'scripts'); from docx_pack import unpack; unpack('in.docx','unpacked/')"
# ...edit files under unpacked/ ...
python -c "import sys; sys.path.insert(0,'scripts'); from docx_pack import pack; pack('unpacked/','out.docx',original='in.docx')"
```

Or import it where you already have Python — with the same one line the command
above has, because `scripts/` is flat and nothing puts it on `sys.path` for you:

```python
import sys; sys.path.insert(0, r"<skill>/scripts")   # or: import _bootstrap
from docx_pack import unpack, pack
unpack("in.docx", "unpacked/")
pack("unpacked/", "out.docx", original="in.docx")
```

That caveat is general, not specific to `docx_pack`; it has its own section —
[Importing the scripts from your own code](#importing-the-scripts-from-your-own-code).

`pack` reuses the original's entry order and compression method, so a
round-trip that changes nothing produces an equivalent archive. Pass
`original=` and a missing, empty, or non-zip original raises rather than quietly
packing a document that lost its carry-over.

`unpack` treats the archive as untrusted input and refuses every entry that
would land outside the target directory, raising `UnsafeArchiveError` before
anything is written. The refused shapes:

- **`..` traversal** — `../escape.txt`, and the backslash spelling
  `..\..\evil.txt` (the `zipfile` layer normalises it to `../../evil.txt` on
  Windows, and the `normpath` check catches it there).
- **POSIX absolute paths** — `/abs/evil.txt`.
- **Windows drive letters** — `D:/x.txt` and `D:x.txt`. Neither is POSIX
  absolute, yet `pathlib` on Windows treats both as rooted, so `dst / name`
  would drop `dst` entirely.
- **UNC shares** — `\\server\share\x.txt`, reported as a drive prefix.
- **Reserved device names** — `CON`, `NUL`, `AUX`, `PRN`, `CONIN$`, `CONOUT$`,
  `COM0`–`COM9`, `LPT0`–`LPT9`, matched case-insensitively on the last component
  with any extension ignored, so `nul`, `CON.txt` and `word/AUX.xml` are all
  rejected. Win32 resolves these to a device in any directory, and `NUL`
  swallows the write while reporting success.
- **A trailing dot or space** in the last component — `evil.txt ` and
  `evil3. .`. Win32 strips it, so two archive entries would collide on one file
  name and the extracted tree would stop matching the archive.

## Quick reference

| Task | Command |
|------|---------|
| Create from a JSON spec | `python scripts/docx_create.py spec.json out.docx` |
| Write a document with equations | a `{"type": "latex", "latex": "\\frac{a}{b}=c", "display": true}` block — see [Writing a document that contains formulas](#writing-a-document-that-contains-formulas) |
| Read text / outline / styles | `python scripts/docx_read.py in.docx --text` |
| Extract images | `python scripts/docx_read.py in.docx --images DIR` |
| Inspect tracked changes | `python scripts/docx_read.py in.docx --revisions` |
| Inspect run formatting (before writing into a cell) | `python scripts/docx_read.py in.docx --runs` |
| Replace text | `python scripts/docx_edit.py replace in.docx --find A --replace B -o out.docx` |
| Set a table cell | `python scripts/docx_edit.py set-cell in.docx --table 0 --row 1 --col 2 --text X -o out.docx` |
| Set a cell, dropping all its formatting | `python scripts/docx_edit.py set-cell in.docx --table 0 --row 1 --col 2 --text X --replace-cell -o out.docx` |
| Insert a paragraph | `python scripts/docx_edit.py insert in.docx --index 3 --text "..." -o out.docx` |
| Insert several paragraphs in one call | `python scripts/docx_edit.py insert-many in.docx --index 3 --texts '["A", "B"]' -o out.docx` |
| Delete a paragraph | `python scripts/docx_edit.py delete in.docx --index 3 -o out.docx` |
| Apply a paragraph style | `python scripts/docx_edit.py style in.docx --index 0 --style "Heading 1" -o out.docx` |
| Merge adjacent identical runs | `python scripts/docx_edit.py normalize in.docx -o out.docx` |
| Highlight / colour / bold / italic an anchored string | `python scripts/docx_edit.py char-format in.docx --find "重点" --highlight darkMagenta --bold -o out.docx` |
| Insert a TOC *field* | `python scripts/docx_edit.py toc in.docx --index 1 -o out.docx` |
| Add "Page X of Y" to the footer | `python scripts/docx_edit.py page-numbers in.docx -o out.docx` |
| Health-check a document | `python scripts/docx_validate.py in.docx` |
| List comments | `python scripts/docx_comments.py list in.docx` |
| Add a comment | `python scripts/docx_comments.py add in.docx --target "some text" --text "note"` |
| Delete a comment | `python scripts/docx_comments.py delete in.docx --id 0` (ids start at `0`; `list` prints them) |
| List / accept / reject revisions | `python scripts/docx_revisions.py list\|accept-all\|reject-all in.docx` |
| Fill `{{token}}` placeholders | `python scripts/docx_template.py tpl.docx values.json out.docx` |
| Extract a formatting template | `python scripts/docx_template.py extract tpl.docx -o tpl.json` |
| Apply a formatting template | `python scripts/docx_template.py apply tpl.json --to in.docx -o out.docx` |
| Diagnose table widths | `python scripts/table_width.py report unpacked/` |
| Force table widths | `python scripts/table_width.py set unpacked/ --widths 2.4,4.2,4.2` |
| Copy `tcW` into the grid | `python scripts/table_width.py sync unpacked/` |
| Spread columns over the text width | `python scripts/table_width.py auto unpacked/ [--content-width 14.6]` |

`table_width.py check` annotates the page-width source in human output:
`(from document sectPr)` when auto-detected from `<w:sectPr>`, or
`(from --page-width)` when passed explicitly. `--page-width` is optional;
omitting it tries auto-detection (`_print_check`, `scripts/table_width.py:703-713`).
| Batch linear formulas → Office Math | `python scripts/docx_mathify.py in.docx -o out.docx --report conv.md` |
| Insert one LaTeX formula | `python scripts/insert_formula.py unpacked/ "\frac{-b}{2a}" --display` |
| Inspect numbering definitions | `python scripts/docx_numbering.py list in.docx` |
| Add a numbering definition | `python scripts/docx_numbering.py define in.docx --text "[%1]" -o out.docx` |
| Number paragraphs | `python scripts/docx_numbering.py apply in.docx --index 155:171 --num-id 1` |
| Restart a list mid-document | `python scripts/docx_numbering.py restart in.docx --index 7 --num-id 1` |
| Strip numbering | `python scripts/docx_numbering.py detach in.docx --index 3:9` |
| Make a numbered caption | `python scripts/docx_crossref.py caption in.docx --index 42 --label 图 --text "架构"` |
| Insert a cross-reference | `python scripts/docx_crossref.py ref in.docx --index 70 --target 图_1 --prefix "如图" --suffix 所示` |
| Insert several cross-references at once | `python scripts/docx_crossref.py ref in.docx --index 70 --targets fig_1,tab_2 --prefix "见" --suffix "。" -o out.docx` |
| Merge contiguous numeric references | `python scripts/docx_crossref.py ref in.docx --index 12 --static --targets ref_8,ref_9,ref_10 --merge-contiguous -o out.docx` |
| Put a bookmark on a paragraph | `python scripts/docx_crossref.py bookmark in.docx --index 12 --name 图_1 -o out.docx` |
| Refresh all field results | `python scripts/docx_crossref.py renumber in.docx -o out.docx` |
| List bookmarks / fields | `python scripts/docx_crossref.py list in.docx` |
| Write a static table of contents | `python scripts/docx_toc.py in.docx -o out.docx --title 目录 --pages 1,3,7` (one `--pages` value per entry — the three values here mean the source has exactly three entries; a different count is exit 2) |
| Inspect / edit sections | `python scripts/docx_section.py list\|break\|pagenum\|pagenums\|header\|footer\|cols in.docx` |
| Measure the displayed page of paragraphs | `python tools/word_accept.py in.docx --page-probe 1,9,43 --json out.json` |
| Unify fonts (CJK body / Latin Times New Roman) | `python scripts/fix_fonts.py in.docx [more.docx ...]` |
| Merge two documents | `python scripts/merge_docs.py base.docx src.docx out.docx` |
| Add the missing `w:percent` to `<w:zoom>` | `python scripts/fix_zoom.py in.docx [-o out.docx] [--percent 120]` |
| Export to PDF with the text layer intact | `pwsh scripts/pdf_export.ps1 -DocxPath in.docx [-PdfPath out.pdf] [-UpdateFields]` |
| Render + lint the layout (PDF, page PNGs, page-fill report) | `python scripts/docx_preview.py in.docx --pdf out.pdf --pages png/ --lint --json` |
| Check / strip the provenance an exported PDF carries | `python scripts/pdf_scrub.py out.pdf --check` (exit 3 if dirty), then `python scripts/pdf_scrub.py out.pdf -o clean.pdf` |

Common commands:

```bash
python scripts/docx_mathify.py in.docx -o out.docx --report conv.md --tex formulas.tex
python scripts/insert_formula.py unpacked/ "\frac{-b}{2a}" --display --after "marker"
python scripts/table_width.py set unpacked/ --table 1 --widths 2.4,4.2,2.4,5.6
python scripts/merge_docs.py base.docx src.docx merged.docx
python scripts/fix_fonts.py a.docx b.docx --heading-threshold 14
python scripts/docx_template.py fill tpl.docx values.json out.docx --strict
```

`docx_edit page-numbers` is **idempotent**: a footer that already carries a
`PAGE` or `NUMPAGES` field — complex form or `<w:fldSimple>` — is left
byte-for-byte alone, an in-place re-run writes nothing at all, and stdout grows
two extra keys, `changed` and `already_present`, so a script can tell "added" from
"was already there".

**`--index` is always 0-based**, and what it counts depends on the script:

| Script | What `--index` counts | Out of range |
|---|---|---|
| `docx_edit insert` | body paragraphs; the index is the paragraph the new one goes **before**, so the legal range is `[0, N-1]` | exit `2`, message names the legal range |
| `docx_edit delete` / `style` | body paragraphs | exit `2`, message names the legal range |
| `docx_edit toc` | body paragraphs | exit `2`, message names the legal range |
| `docx_crossref` | body paragraphs | exit `2`, message names the legal range |
| `docx_numbering` | body **and table** paragraphs: all body paragraphs are counted first, then table-cell paragraphs in table traversal order (not XML document order); indices include both; `lo:hi` is half-open and `--index` is repeatable | exit `1`, "selection matched no paragraphs" |
| `docx_toc --insert-at` | body paragraphs | exit `2`, message names the legal range |

Every one of those refusals is decided **before the document is touched**: no
file is written, the input is byte-for-byte as it was, and stdout stays empty —
the message goes to stderr as a single `error: …` line naming the option, the
value you passed, and the range that would have worked
(`error: delete --index 99 is out of range: legal range is [0, 3], current N=4`).
A negative index is refused on the same footing rather than read through Python's
negative indexing: `-1` is not "the last paragraph" in any durable sense — add or
delete one paragraph and the same argument means a different one.

**With a table in the document, `docx_numbering` and `docx_crossref` count
different paragraphs.** `docx_crossref caption` / `ref` / `bookmark` resolve
`--index` against `doc.paragraphs` (body paragraphs only), while
`docx_numbering`'s `apply` / `detach` / `restart` resolve it against body
**and** table paragraphs (`iter_paragraphs`); the same number can therefore
name different paragraphs. When the document has tables and
`docx_numbering apply` / `detach` / `restart` is given `--index`, it prints
one `warning:` line to stderr giving `total = body + table` and the body-only
count `docx_crossref` uses; the JSON and exit code do not change. The
`--index` help of `docx_crossref caption` / `ref` / `bookmark` states body
only.

`docx_toc`'s `inserted_at` in its report is a different thing: it is where the
TOC was actually written, measured after insertion, not an input.

**`docx_section.py` owns section-level page setup.** `list` prints every
section's geometry as JSON; `break` appends a section; `pagenum` writes
`<w:pgNumType>` (format and start value); `pagenums` writes the PAGE/NUMPAGES
fields into a section's footer; `header` / `footer` write that section's own
running text; `cols` sets the column count. Every subcommand except `list` takes
`--section N` (default `-1`, the last section).

```bash
python scripts/docx_section.py break in.docx --start-type new_page -o out.docx
python scripts/docx_section.py pagenum out.docx --section 1 --fmt lowerRoman --start 1 -o out.docx
python scripts/docx_section.py pagenums out.docx --template page_of -o out.docx
```

The `lowerRoman start=1` in the middle line is exactly the case `docx_toc` warns
about: that section prints `i` on whatever physical page it starts at, so the
displayed page number and the physical page index are two different numbers.

**`pagenums --template` offers five shapes**, and `zh` is the one for Chinese
delivery: `第 <PAGE> 页　共 <NUMPAGES> 页`. The separator between `页` and `共` is
a full-width space (U+3000), not an ordinary space, because a half-width gap
reads as a typo at print size. `--total sectionpages` swaps the second field for
`SECTIONPAGES`, so "共 Y 页" counts the section rather than the document. `zh`
ignores `--prefix` / `--suffix` — it builds its own text — and says so in the
report (`"ignored": ["prefix"]`) instead of dropping them in silence.

The total is a **field**, not literal text, and that changes how you verify it.
`第 1 页　共 <NUMPAGES> 页` reaches `footer*.xml` with a cached total of `1`,
because how many pages a document has is not known while the package is still
being written; Word and LibreOffice recalculate the field when the document
opens. On a five-page document the PDF says `共 5 页` and the XML still says `1`.
Check a footer in the rendered page, never in the raw XML — an XML check that
expects the real total fails on a document that is perfectly correct.

`--template custom` takes `--prefix` / `--suffix` and expands **`{page}`** and
**`{total}`** inside them into the PAGE and total fields, in the order they
appear, so `--prefix "{page}/" --suffix " of {total}"` gives `1/ of 12`. With no
placeholder in either string, `custom` behaves exactly as it always did. The
same keys work in a spec: a top-level `footer_page_numbers`, or one inside a
`section_break`, accepts `"template": "zh"` and `custom` with placeholders.

**`docx_template.py apply` carries two independent formula channels, on two
separate defaults, and they are mutually exclusive on the command line:**

| Flag | Channel | Default |
|---|---|---|
| `--no-fix-formulas` | marker channel — paired `_xx_` / `^xx^` → `vertAlign` runs | **on** |
| `--fix-formulas` | OMML channel — LaTeX / linear formulas → native Office Math (runs `docx_mathify`) | off |

They read like a `+`/`-` pair but write different destinations
(`fix_formulas` / `omml_formulas`), so passing both at once would switch the
marker pass off *and* hand raw `_xx_` markers to the OMML converter; it is
refused as an argparse conflict, exit `2`. Without `-o`, `apply --to` rewrites
the target in place and writes a `<file>.bak` first; with `-o`, the `--to` file
is left byte-for-byte alone.

**`--fix-formulas` passes `docx_mathify`'s exit code back up, including `3`.** The
OMML channel runs mathify in place, and `3` there means "the document was written,
but at least one formula is still linear text" — the one exit that combines an
artifact with a non-zero code. Reporting `0` for that would hand a half-converted
file to the caller as finished, so `apply` returns exactly what mathify
returns: `1` and `2` unchanged, and `3` as `3`. Only `0` collapses back to `0`.
`--no-fix-formulas` never calls mathify and does not run the OMML channel.

**The marker channel keeps a run's full formatting when it splits it.** Each
fragment receives a deep copy of the original `w:rPr` (fonts, bold/italic, size,
colour, language, and so on); marker fragments remove any old `w:vertAlign` and
insert the single subscript/superscript value in schema order (after `fitText`,
before `rtl`), while non-marker fragments keep their original properties
unchanged. Fragment `w:t` elements copy the source attributes such as
`xml:space`, adding `xml:space="preserve"` only when a fragment starts or ends
with a space. Runs carrying tabs, breaks, drawings or other non-plain-text
content are skipped, not rewritten, and excluded from the repaired count.

## Creating a document

`docx_create.py` takes a JSON spec. Top-level keys: `page`, `styles`, `header`,
`footer`, `footer_page_numbers`, and `blocks`. Each block has a `type`:

`footer_page_numbers` (top level or inside a `section_break`) accepts `fmt`,
`start`, `align`, `template`, `total`, `prefix`, `suffix`, and `page_type` — and
`font`, `size_pt`, `bold`, which style the runs that carry the page number:
`font` and `size_pt` reach both the literal runs and the field runs, while
`bold` reaches the field runs holding the digits only when it is truthy — the
table below is the precise statement. All three apply, and on a mixed-script
footer `font` binds all four `w:rFonts` slots (`ascii` / `hAnsi` / `eastAsia` / `cs`) so a Chinese
`第 X 页　共 Y 页` prefix does not fall back to the theme's East Asian face while the
digits use the font you asked for. (The separator here is the same full-width
space, U+3000, that the `zh` template uses — see the templates section above.)

**`bold` styles two different kinds of run by two different rules, so `"bold":
false` and leaving `bold` out are not the same request.** A `page_of` footer is a
mix of literal runs (`"Page "`, `" of "`, a Chinese prefix/suffix) and field runs
(the `PAGE` / `NUMPAGES` fields — the digits themselves plus their begin /
separate / end plumbing). The literal runs go through `run.font.bold`, which is
three-state; the field runs go through `_rpr()`, which tests `if bold:` and is
therefore two-state. With `font` and `size_pt` held constant, the difference is
visible in the XML:

| `bold` | literal runs | field runs (the digits) |
|---|---|---|
| `true` | `run.font.bold = True` → `<w:b/>` | `<w:b w:val="1"/>` **and** `<w:bCs w:val="1"/>` on every field run |
| `false` | `run.font.bold = False` → `<w:b w:val="0"/>`, an explicit *off* | **nothing written**; `False` and "unset" take the same branch |
| omitted | nothing written, the run keeps inheriting | nothing written |

`false` and omitted are therefore **not equivalent**: only `false` writes the
explicit off on the literal runs, and neither one un-bolds the page number
**digit**. The digits sit in field runs, and a field run only ever receives
`w:b` when `bold` is truthy — so on a footer whose `Footer` style is bold,
`"bold": false` suppresses bold on `"Page "` and `" of "` while the number stays
bold. That is the documented behaviour, not a bug. Either turn bold off at the
style, or leave `bold` truthy and let both kinds be bold. (The `section_break`
keys `header_bold` / `footer_bold` are a different story: those write plain text
runs with no fields in them, so `false` there is a real explicit off — it writes
`<w:b w:val="0"/>` on the run — and does mean "not bold".)

| `type` | Fields |
|---|---|
| `heading` | `text`, `level` (0–9) |
| `paragraph` | `text`, or `runs`, plus optional `style` |
| `bullet_list` | `items` |
| `numbered_list` | `items`; optional `num_id` (reuse an existing counter), `num_text` (default `%1.`), `num_fmt`, `start`, `ilvl`, `indent_left`, `hanging` |
| `caption` | `label` (default `图`), `text`, optional `bookmark` — inserts `图 N  题注` with a `SEQ` counter + bookmark |
| `table_caption` | the same fields as `caption`, for a table |
| `crossref` | `target` (a bookmark), optional `prefix`, `suffix`, `format` (`default`/`full`/`above-below`/`page`/`number`/`paragraph-number`/`relative-context`/`full-context`), `cached`, `own_paragraph`, `superscript` / `vert_align`, `hyperlink` (default `false`; `true` wraps the field in `<w:hyperlink>`), `static`, `no_mergeformat`. Single `target` only — `targets` is not a spec field |
| `table` | `header`, `rows`, optional `style` (default `Table Grid`), `header_bold`, `keep_together` |
| `image` | `path`, and `width_mm` **or** `width_frac` (mutually exclusive) |
| `page_break` | — |
| `latex` | `latex` (required, a non-empty string), `display` (bool, default `false`) — one native Office Math equation per block; see [Writing a document that contains formulas](#writing-a-document-that-contains-formulas) |
| `section_break` | `start_type`, optional `page`, `header` / `footer` (+ their `_align` / `_font` / `_size_pt` / `_bold`), `footer_page_numbers` (`fmt` / `start` / `align` / `template` / `total` / `prefix` / `suffix` / `page_type`, plus `font` / `size_pt` / `bold` for the page-number runs — see the `bold` table above, `false` reaches the literal runs but not the field runs), `different_first_page`, `cols`, `no_footer`, `reuse_last_paragraph`, `apply_to` |
| `toc` | optional `instr` — default `TOC \o "1-3" \h \z \u`; pass `TOC \h \c "图"` for a table of figures. **A field**: Word must update it (F9) before any entry exists |

**The spec is validated before a single paragraph is built, and an unknown key
or an unknown block type is an error, not a no-op.** An unknown key exits `2`
with one line naming the offending key and, when it is close enough, a "did you
mean" hint:

```
spec: unknown key "blockz" (did you mean "blocks"?); valid keys here: blocks, footer, footer_page_numbers, header, page, styles
blocks[0]: unknown block type 'paragraf' (did you mean "paragraph"?); choose one of: bullet_list, caption, crossref, heading, image, latex, numbered_list, page_break, paragraph, section_break, table, table_caption, toc
```

Exit `2` promises that **nothing was written**, so you can fix the spec and
retry without wondering whether half a document exists. Values are not clamped
either: an out-of-range value is reported with the range it would have been
clamped into.

**The spec's `hyperlink` key is a positive opt-in and defaults to false**,
matching the CLI: an omitted key or an explicit `false` writes the bare field /
bare static run, and only explicit `"hyperlink": true` wraps the reference in
`<w:hyperlink>`. The builder sets the negative alias `no_hyperlink` only when
the spec explicitly spells out `"hyperlink": false`; an omitted key leaves both
flags false, which is the bare default. `cmd_ref` reads the positive switch and
rejects both flags being set at once. The builder supplies the names
`cmd_ref` / `cmd_caption` read through `getattr(args, "name", default)`, an
idiom that cannot distinguish "absent" from "false"; a spec key that does not
match the name the command reads would therefore be a silent no-op, so keep the
spelling consistent with this table.

**Spec types are checked, not truth-tested.** `hyperlink`, `static`, `no_mergeformat`, `superscript` and `own_paragraph` must be real JSON booleans; strings such as `"false"`, numbers, `null` and other truthy/falsy values are rejected. `format` must be one of the eight strings below and `vert_align` one of `normal`, `baseline`, `superscript`, `subscript`. Spec validation reports the offending key at exit `2` with `ok: false`, without writing an output file. On the CLI, `ref --format` may be omitted (or `None` uses the default); an explicit empty, wrong-case or unknown value is a usage error, not a silent fallback. Static references declared in a `docx_create` batch are resolved after every block has been built, against the final bookmark set and in source order (so a static reference may precede its caption in the same or an earlier paragraph). They count in the final dangling/resolved report. An auto-derived empty static display value raises a usage error (exit `2`, `ok: false`, no save); a missing target with an explicit `cached` value is caught by final validation (exit `1` and no output). Field-mode and direct single-reference calls remain immediate. Numeric `header` / `footer` values of `0`, `0.0` or a negative number are written as their text; only an absent or `null` key omits that header/footer part.

**`bottom_border: false` is an explicit suppression, not a no-op.** On a
paragraph it removes any direct `w:pBdr`; the style chain is then inspected
nearest-first, and if an inherited style would still paint a bottom border, an
explicit `<w:pBdr><w:bottom w:val="nil"/></w:pBdr>` is written in schema order
to stop it. An inherited `nil`/`none` already suppresses the line, and an
ordinary paragraph with no inherited bottom border gains no empty `pBdr`.
`true` and the other border settings keep their normal behaviour.

`styles[]` entries take `font`, `font_east_asia`, `size_pt`, `bold`, `italic`,
`color`, `base`, and `outline_level` — the last one writes
`<w:pPr><w:outlineLvl>` so Word treats the style as a heading. Without it a
template's own `卷标题` / `ChapterTitle` is *body text* to Word no matter how it
looks: the navigation pane is empty and `TOC \o` collects nothing.

**A `styles[]` entry that names an existing style modifies it in place — it does
not fail, and it touches only the keys you gave.** `{"name": "Heading 1",
"size_pt": 16}` changes the size of Word's built-in `Heading 1` and leaves its
font, its weight, its colour and its `outlineLvl` exactly as they were; a second
apply of the same entry still leaves one `<w:style>` behind. Keys you omit are
never reset, so nothing silently reverts. To change a colour back, say so
explicitly with `color` — and note that `Heading 1`–`Heading 9`, `Title` and
`Subtitle` are **black by default** in a document this toolkit builds (see
[Headings are black by default](#headings-are-black-by-default)), so a style you
never coloured is already `000000` rather than the theme's blue.

```json
{"styles": [
  {"name": "卷标题", "base": "Normal", "font": "黑体", "size_pt": 16,
   "bold": true, "outline_level": 1}
]}
```

`outline_level` is 1-based (`1` → `w:outlineLvl val="0"`). `0` means "explicitly
body text" (`val="9"`), for a style that must never be collected.

`heading.level` is `0`–`9`, not `1`–`9`: python-docx's `add_heading` treats `0`
as Word's **Title** style and `1`–`9` as Heading 1–9. `10` is a spec error, not
a clamp.

### Writing a document that contains formulas

Two routes. The first is a spec key; the second is a few lines of `python-docx`
when you already own the paragraph handling.

**Route 1 — a `latex` block.** One block, one equation, native Office Math:

```json
{"blocks": [
  {"type": "heading", "text": "Ohm's law", "level": 1},
  {"type": "latex", "latex": "E = mc^2"},
  {"type": "latex", "latex": "\\frac{a}{b} = c", "display": true}
]}
```

`latex` is required and must be a non-empty string; `display` is optional and
must be a real JSON boolean — `"display": "yes"` is a spec error (exit `2`, one
`error:` line, nothing written), because it is truthy and would otherwise turn an
inline equation into a display one without a word. The block also accepts the
paragraph format keys listed above (`alignment`, `space_before_pt`,
`keep_with_next`, …), and it converts through `latex_to_omml_safe()`, so
`\dot{I}` arrives as `m:acc` instead of the `m:limUpp` Word draws as a large
glyph with a floating dot.

**Route 2 — hand-written `python-docx`.** The same conversion, with your own
paragraph handling. This skeleton runs as written (the imports come from
[Importing the scripts from your own code](#importing-the-scripts-from-your-own-code)):

```python
import sys
sys.path.insert(0, r"<path-to-skill>/scripts")
import _bootstrap  # noqa: F401 — sys.path + minidom fallback + UTF-8 stdio

from docx import Document
from math_omml import latex_to_omml_safe

FAILS = []
doc = Document()
for tex, display in [(r"E = mc^2", False), (r"\frac{a}{b} = c", True)]:
    p = doc.add_paragraph()
    try:
        p._p.append(latex_to_omml_safe(tex, display=display))
        if not display:
            p.add_run("\u200b")      # see (a) below
    except Exception as exc:          # log it, then fall back to text
        FAILS.append((tex, str(exc)[:150]))
        p.add_run(tex)
doc.save("out.docx")
print("FAILS:", FAILS)                # never let a formula vanish silently
```

Three behaviours belong to both routes and cost an hour each when they surprise
you:

**(a) `display: false` is an inline equation *plus* a zero-width run.** The
paragraph that carries an inline equation holds `m:oMath` **and** one U+200B run.
Without it, an equation that is the only content of its paragraph is *promoted*
by Word to a display equation — centred, `\sum` stacked — and the layout moves
under the author. `docx_read.py --blocks` then reports a paragraph whose `text`
is a single invisible character, which is the expected reading, not damage. Same
trick and same reason as `insert_formula` rule 2 and the `docx_mathify` cell
branch.

**(b) One equation that fails does not abort the document.** For example, when
the third formula is `\frac`, the payload looks like this:

```json
{"ok": false,
 "output": "…/out.docx",
 "blocks": 4,
 "formula_failures": [{"block": 2, "latex": "\\frac",
                       "error": "LatexSyntaxError: latex2mathml 转换失败: '\\\\frac' -> 上游未给出原因；常见是命令不完整或参数缺失"}]}
```

(Shown decoded: in the bytes on the wire every non-ASCII character inside a JSON
string is `\u`-escaped, which changes nothing about the shape.)

One line goes to stderr —

```
warning: 1 latex block(s) did not convert; the document was written with the LaTeX source left as plain text
```

— the exit code is **3**, and the paragraph that failed holds the LaTeX source
as ordinary text rather than an empty gap. `ok` is `false` in that payload while
`output` still names the file that exists: **branching on `ok` alone will
conclude nothing was written, so read `output`.**

**(c) Conversion needs `latex2mathml` *and* `MML2OMML.XSL`.** `math_omml` is
imported inside the block handler on purpose, so `docx_create` still imports and
every formula-free spec still works on a machine that has neither. When
`MML2OMML_XSL` points at a nonexistent file, each `latex` block produces an
entry in `formula_failures`, the document is written with those equations left
as LaTeX text, and the exit code is `3` — the same outcome `docx_mathify` gives
when the XSL is missing.

A caveat that can cost an hour: **`latex2mathml` tolerates a missing closing
brace.** `\frac{a` converts into a perfectly normal `m:oMath`; what actually
raises is `\frac`, `\sqrt`, `\left(`, `x^{`, `\mathrm`, `\overline{`, and the
empty string. Do not use `\frac{a` as an example of broken input in a validation
step — it passes while the formula is still malformed.

### Headings are black by default

Every document this toolkit builds gets a pass over `Heading 1`–`Heading 9`,
`Title` and `Subtitle` **before** any `styles[]` entry is applied: the theme
colour binding (`w:themeColor` / `w:themeShade` / `w:themeTint`) is removed and
`w:val="000000"` written in its place, all four character variants
(`Heading1Char` … `TitleChar`, `SubtitleChar`) get the same treatment, `Title`'s
paragraph bottom border switches to black (`w:color="000000"` on `w:pBdr`, with
`w:sz` and `w:space` unchanged), and `Subtitle` loses its italic (`w:i` and
`w:iCs`). The point is that a heading looks the same on a machine whose theme
resolves to a different accent, and that a generated document does not arrive in
theme blue when nobody asked for blue.

This is a **default, not a lock**. A `styles[]` entry that gives `color` wins,
because the neutralising pass runs first — the same door the in-place modify
above opened. Heading 9 keeps its italic; only `Subtitle` loses its italic.

### Making a table stay on one page

`{"type": "table", …, "keep_together": true}` asks Word to hold the whole table
together. Word has no table-level "keep together" attribute, so the request is
written in two layers: `w:trPr/w:cantSplit` on **every** row (a row may not be
split across a page break) and `w:keepNext` on every paragraph of every row
except the last (each row pulls the next one with it). The default is `false`,
and when the key is absent not one of those elements is written.

**`cantSplit` only forbids splitting a row — a table taller than one page will
still break across pages.** `keep_together` is a request, not a guarantee; it
helps the 8-row table that would otherwise lose its last two rows, and does
nothing for a 60-row table that cannot fit on a page in the first place.

`table_caption` followed immediately by a `table` is **linked by default**,
with no key to set: the caption paragraph gets `keep_with_next` and the table's
first row gets `cantSplit`, so a one-line caption is not orphaned at the bottom
of the previous page. Anything between them — a paragraph, a page break, another
table — breaks the linkage, because "right after" is evaluated on the block
list, not guessed. The linkage changes the caption's layout; to keep a caption
unlinked from the table, put a paragraph between them.

### Sizing an image relative to the text block

`image` blocks take `path` plus **either** `width_mm` (an absolute width) **or**
`width_frac` (a share of the current section's text width, `0 < f ≤ 1`), never
both — passing both is exit `2` with nothing written. `width_frac` is resolved
against `content_width_mm(section)`, so it follows the page size and the margins
instead of hard-coding a number: A4 with 26 mm left and right margins gives a
158 mm text block, so `1.0` is 158.0 mm and `0.5` is 79.0 mm. Out-of-range
values are refused with the range rather than clamped, and `0.0` is refused
rather than read as "no width" — a number the caller wrote is never quietly
turned into something else.

`path` resolves against the **current working directory**, not against the
spec file's directory, and a path that does not exist is refused as an input
error — exit `2`, the block index in the message, nothing written — instead of
surfacing later as a `FileNotFoundError` traceback from inside the build.

### Forcing a heading onto a new page

Any block's `page_break_before: true` sets `<w:pageBreakBefore/>` in its
`<w:pPr>`, which is what Word itself writes for "page break before" in
*Paragraph → Line and Page Breaks*. Use that key on the heading.

**Do not reach for a `{"type": "page_break"}` block instead.** A page break is an
empty paragraph carrying a break run; it sits wherever the block order puts it,
so one stray break before a heading, or two in a row, produces a blank page or
pushes content a page too far — and a blank page in the middle of a document is
exactly the artefact that `docx_preview.py --lint` reports as `blank_pages`.
`page_break_before` attaches the break to the paragraph it belongs to, so moving
that paragraph moves the break with it.

## A static table of contents

`toc` above is a **field**: the entries do not exist until someone presses F9,
and a hand-written cache inside the field is discarded the moment they do. When
the file must be right on open — a deliverable, a PDF conversion, a diff — write
the entries as real paragraphs with `scripts/docx_toc.py` instead.

```
# one --pages value per TOC entry: this line assumes the document has exactly
# three entries. A mismatched count is a usage error (exit 2), not a silent pad.
python scripts/docx_toc.py in.docx -o out.docx --title 目录 --pages 1,3,7
```

```python
import docx_toc as toc
report = toc.build_static_toc(doc, levels=(1, 2, 3), pages=["1", "3", "7"],
                              title="目　录")
# report: entries / levels / styles / tab_pos_mm / tab_pos_source
#         dropped_entries / dropped_titles / adopted / section_index / inserted_at
```

Each entry is `title<TAB>page` in style `toc 1/2/3`, with a right tab stop at the
text-block width and a dot leader. The width comes from
`docx_create.content_width_mm(section)` — never hard-code it, because the text-block width differs between
page setups (for example 170 mm vs 160 mm).

The flags worth knowing:

| Flag | Effect |
|---|---|
| `--levels` | outline levels to include, `1,2` or `1-3` (default `1,2,3`) |
| `--pages` | one page number per entry; **a different count is a usage error (exit 2)** |
| `--title` | the heading text of the TOC itself |
| `--insert-at` | body paragraph index to insert before (default: where the previous TOC was, else the end); out of range is exit `2` |
| `--section-index` | which section's text width sets the right tab stop |
| `--indent-chars` | per-level left indent in characters (default `0,2,4`) |
| `--adopt-unmarked` | also replace an unmarked TOC this module did not write — off by default, because that may be the user's own |
| `--dry-run` | report what would be written, save nothing |

**Page numbers have to be measured, not guessed.** `pages=None` leaves the slot
empty; fill it from `tools/word_accept.py --page-probe`, which reports
`paragraph_pages[].displayed_text` — the number the reader sees, taken from
`Information(WD_ACTIVE_END_ADJUSTED_PAGE)`. `docx_toc.py` has no probing flag of
its own: you measure with `word_accept.py`, then pass the numbers back through
`--pages`. That is *not* the physical page
order: a `lowerRoman start=1` section prints `i` on what is physically page 8.
See `references/toc.md` for the two-pass recipe and the full trap list.

Rebuilding is safe and idempotent: every entry carries a `_DocxTocEntry…`
bookmark, and `drop_existing_toc` removes only what *this module* wrote — a
table of contents the user brought along with the built-in `toc 1` style is left
alone unless `adopt_unmarked=True` is passed.


`numbered_list` writes a real numbering definition: it defines an `abstractNum`
+ `num` and attaches a real `numId` to each numbered paragraph. (Word's
`List Number` *style* alone carries no `numPr` and renders unnumbered.) Pass the
same `num_id` to two blocks to continue one sequence, or call
`docx_numbering.py restart` to break it.

```json
{
  "blocks": [
    {"type": "heading",   "text": "Report title", "level": 1},
    {"type": "paragraph", "text": "Plain paragraph."},
    {"type": "paragraph", "runs": [
        {"text": "bold ", "bold": true},
        {"text": "italic", "italic": true},
        {"text": ", underlined", "underline": true},
        {"text": ", red marker", "color": "C4483C", "highlight": "yellow"}
    ]},
    {"type": "bullet_list", "items": ["first", "second"]},
    {"type": "numbered_list", "items": ["甲", "乙"], "num_text": "[%1]"},
    {"type": "caption", "label": "图", "text": "系统架构示意图"},
    {"type": "paragraph", "text": "系统架构如"},
    {"type": "crossref", "target": "图_1", "suffix": "所示。"},
    {"type": "table",  "header": ["Item", "Value"],
     "rows": [["Voltage", "220 V"]]}
  ]
}
```

`crossref` appends its field to the *previous* paragraph, so a sentence can be
split across the two blocks above and read as `系统架构如1所示。`. Set
`"own_paragraph": true` to give it a fresh paragraph instead.

A `runs[]` entry takes `color` (type colour) and `highlight` (marker background)
besides `bold` / `italic` / `underline` / `vert_align`. Both are checked against
the same rules `docx_edit char-format` applies — `docx_edit.normalize_color` and
`normalize_highlight` are the single source, so `"color": "F00"` is refused here
exactly as `--color F00` is refused there (a three-digit shorthand is not
expanded). `color` is six hex digits with an optional `#`, or `auto`;
`highlight` is an `ST_HighlightColor` name (`yellow`, `darkMagenta`, `none`, …)
in any spelling. They reach `w:rPr` at their schema position through
`RPR_ORDER`; a run property written out of order is well-formed XML that Word
silently drops.

**A table cell and a header/footer line are plain text.** `header` / `rows`
take strings or numbers, and anything else exits `2` rather than being written
into the cell as its Python repr (for example, `{'text': 'x', 'bold': True}`).
Rich text belongs in a `paragraph` block's `runs`, and a formula inside a table
cell is not supported (use a `latex` block). The same applies to `header` /
`footer` at the top level and inside `section_break`.

## Numbering and cross-references

Two scripts own these features:

- `docx_numbering.py` — `list` / `define` / `apply` / `detach` / `restart`
- `docx_crossref.py` — `caption` / `ref` / `bookmark` / `renumber` / `list`
- `docx_toc.py` — static TOC: `build_static_toc` / `collect_outline` / `drop_existing_toc`

Word numbering is a two-level indirection that no other script here exposed:
`<w:abstractNum>` defines the format (``lvlText`` like `[%1]`), `<w:num>` is a
counter instance pointing at it, and a paragraph's `<w:numPr>` names the
`numId`. Two paragraphs sharing a `numId` share one running counter.

A cross-reference is a `REF <bookmark>` field, and a caption is a
`SEQ <label> \* ARABIC` field wrapped in a bookmark. Every field this toolkit
writes carries a **cached result** (`begin / instrText / separate / result /
end`), so the number is visible before Word recalculates anything and stays
correct after F9. `renumber` recomputes `SEQ` counters and rewrites every
cached `REF` value, which is what makes a generated document correct for
readers that never update fields.

`docx_crossref bookmark` is the piece the `crossref` block type needs first: it
puts a named bookmark on one paragraph so a later `ref` — or a `crossref` block
in a spec — has something to point at. The name has to be unique; a second run
with the same name exits `1` with `bookmark already exists`.

### `define`: level run properties, and the `--index` basis

`docx_numbering define` always writes `<w:rPr><w:rFonts w:hint="default"/></w:rPr>`
after `pPr` in each `lvl` (at its schema position in `CT_Lvl`), matching the
shape Word writes. Two options add fonts: `--font NAME` writes NAME into all
four `rFonts` slots (`ascii`, `hAnsi`, `eastAsia`, `cs`), and
`--east-asia-font NAME` overrides only `eastAsia`, winning over `--font` on
that slot. The JSON report carries `rPr` (`true`), `font`,
`east_asia_font`, and `rFonts` (the attributes actually written; `hint` is
always `"default"`).

**`--index` for `apply` / `detach` / `restart` counts body and table
paragraphs** (`iter_paragraphs`): all body paragraphs come first, then the
table-cell paragraphs in table traversal order (tables → rows → cells →
paragraphs), never interleaved by XML document position; indices include both
groups. This differs from `docx_crossref`'s `--index`, which counts
`doc.paragraphs` only. In a document with tables the same number can
name different paragraphs, so those three subcommands print a one-line warning
to stderr whenever tables exist and `--index` is given, naming
`total = body + table` and the body-only count. The JSON and exit code are
unchanged; see the `--index` table in Quick reference.

### `ref --format`: the eight values, and the field each one writes

`--format` picks which Word field the reference becomes. There are eight legal
values; the first five cover the ordinary cases and the last three are the ones
that only appear when a document needs them.

| `--format` | Writes | Reads as |
|---|---|---|
| `number` | a bare `REF <bookmark>` number | `3` |
| `default` | a bare `REF <bookmark> \h` field — `\h` is a field switch, not a wrapper element | `3` |
| `full` | the whole caption text (needs the bookmark to span the paragraph) | `图 3 一张…` |
| `above-below` | `\p` — the relative-position word | `上图` / `下图` |
| `page` | `PAGEREF` — the page the bookmark falls on | `7` |
| `paragraph-number` | `\n` — the paragraph number | `[1]`, the one the reference list shows |
| `relative-context` | `\r` — the number relative to the nearest numbered item | `relative to the enclosing heading` |
| `full-context` | `\w` — the full context of the bookmark | the number plus its enclosing context |

The four switches are the difference between "a number" and "a number a reader
can act on": `\p` answers *where*, `PAGEREF` answers *on which page*, `\n`
answers *which numbered item*, `\r` answers *relative to what*. Pick the field by
the question the sentence asks, not by which output looks tidiest.

**Bare field by default; `--hyperlink` opts in to the wrapper.** `--format
default` writes a bare five-run `REF <bookmark> \h ...` complex field — the
shape Word itself writes for an ordinary cross-reference. `\h` is a field
switch that tells Word to treat the recalculated result as a hyperlink; it is
not a `<w:hyperlink>` element in the package. `--hyperlink` additionally
wraps the whole field in `<w:hyperlink w:anchor="...">`, providing a real
clickable shell that does not depend on a field update. Through Word COM, the
bare default leaves `Document.Hyperlinks.Count` at `0`, while the opted-in
wrapper exposes each reference with `SubAddress` equal to its bookmark name.
`--no-hyperlink` remains a compatibility alias for the bare default and
is mutually exclusive with `--hyperlink`; passing both is a usage error (exit
`2`). `--static` follows the same rule: one bare `<w:r>` by default,
`<w:hyperlink>` around it only with `--hyperlink`.

> **Numbered bibliography entries.** In a numbered reference list the number a
> reader sees comes from the paragraph's list numbering (`w:numPr`), not from
> the bookmark text. A `--format default` or `--format full` reference over a
> bookmark spanning the whole entry returns the entry body, not `[1]`. To cite
> an entry from its reference-list paragraph, use `--format relative-context`
> (`\r`) or `--format paragraph-number` (`\n`); those formats carry the
> list number (`[1]`) as their cached result.

`--format full` needs the bookmark span. `--format page` cannot be combined with
`--static` (see below): the page number does not exist until pagination does.

### Empty auto-derived cached results: the `empty-cached` warning

When `ref` runs without an explicit `--cached` and the value it derives is
empty for a format that normally has a readable result, the field would render
blank until Word updates fields. In **field mode**, `ref` prints one
`warning: empty cached result for <target> ...` line to stderr and adds
`"warning": "empty-cached"` to its JSON. With `--targets`, the top-level
`warning` is `"empty-cached"` when any target warned, and each affected
`references[i]` also carries `"warning": "empty-cached"`. `page` and
`above-below` have `CACHED_KIND == "word"` — Word decides the value — so an
empty derived value is by design and does not warn. An explicit `--cached ""`
is the caller's choice and stays silent. In **static mode** there is no later
field update: an auto-derived empty value raises a usage error instead (exit
`2`, single-line error, paragraph and file untouched), saying to supply
`--cached` or drop `--static`. Explicit `--cached ""` remains allowed and
silent, and `page` / `above-below` remain unsupported by `--static`.

### Several references in one call: repeated `--target` or `ref --targets`

`ref` takes either `--target BOOKMARK` or `--targets NAMES`, never both and
never neither (exit `2`). `--target` is repeatable (`action=append`): every
occurrence is one literal bookmark name, so commas and spaces in a name are
part of that name. The older `--targets` spelling still splits on commas,
strips surrounding whitespace (an empty piece is a usage error), and may
itself be repeated. Both forms keep the given order and remove duplicates by
keeping the first occurrence. Field mode and
`--static` both accept it. Every target is validated before the paragraph is
touched: if any bookmark is missing the command exits `1` and leaves the file
unchanged. `--allow-missing` skips that check for forward references — the
spec builder uses it and verifies anchors once the whole document exists.

`--prefix` is written once before the first reference and `--suffix` once after
the last: both are batch-level, not repeated per target. Each target gets its
own field (`REF` / `PAGEREF` in field mode) or its own plain run
(`--static`), in order. An explicit `--cached` value applies to every target
in the batch.

The JSON report keeps the legacy single-target keys (`target`, `cached`,
`switch`, `field`, `anchor`, `hyperlink`, …) mirroring the **first** target,
and adds `references`: one object per target in output order with `target`,
`cached`, `switch`, `field`, `anchor` and `hyperlink` (plus
`warning: "empty-cached"` when applicable). Under `--static`, `switch` and
`field` are `null`; `anchor` is the target name only when `--hyperlink`
wrapped the reference, otherwise `null`. `docx_create`'s `crossref` block
still accepts a single `target` only — `targets` is not a spec field.

### Superscript references: field or static, and what each one costs

A superscript citation like 图¹ is the case where the two designs visibly
differ, and the choice is not cosmetic. `--superscript` writes
`<w:vertAlign w:val="superscript">` on the runs of the reference. Whether that
survives to the PDF depends on which of two shapes you asked for.

| | `ref` (default, a field) | `ref --static` |
|---|---|---|
| Markup | a bare 5-run `REF` field; `--hyperlink` wraps it in `<w:hyperlink>` | **one** bare `<w:r>` holding the number as `<w:t>`; `--hyperlink` wraps it in `<w:hyperlink>` |
| Number tracks its caption | yes — F9 / print recomputes it | **no** — frozen at write time |
| Survives `Fields.Update()` | yes, **but only with `\* MERGEFORMAT`** | yes, unconditionally: there is no field to re-render |
| Needs F9 before it reads right | no (cached result written) | never |
| Add a figure above it | renumbering is automatic | re-run the command |

Both shapes are bare by default; `--hyperlink` is the opt-in wrapper for either
one. The middle row is the one that bites: after a full `Fields.Update()` and
PDF export, a field without `\* MERGEFORMAT` loses its raised superscript,
while the default field and `--static` keep it.

So `MERGEFORMAT` is not decoration: without it Word re-renders the field result
from the bookmark target and the raised look is lost on the next update — which
is exactly what a PDF export performs. It is written by default; `--no-mergeformat`
turns it off knowingly.

`--static` is for when you want the look to be **structural** rather than
dependent on a switch — for example when something else in the pipeline rebuilds
fields, or when the document must read correctly in a viewer that never updates
fields. Take it knowing the number stops tracking: adding or removing a figure
means re-running the build. For a document still being edited, the field form is
the right default; `--static` is for the last pass.

`--static` refuses `--format page` and `--format above-below` (exit `2`): a page
number depends on pagination that does not exist at build time, and 上方/下方 is
decided by Word per occurrence. Freezing either would write a plausible-looking
wrong number.

Both modes report which one they used — `"mode": "field"` with
`"needs_field_update": true`, or `"mode": "static"` with
`"needs_field_update": false` — so a build script can assert it got the shape it
asked for instead of inferring it from the markup.

### Merging contiguous numeric references: `--static --targets … --merge-contiguous`

`--merge-contiguous` compresses a sorted run of static numeric citations into
one plain-text display. It is legal only with `--static` and at least **two
distinct** bookmark names supplied through `--target` (repeatable) or
`--targets` (comma-separated or repeated); the two options are mutually
exclusive. `--cached` and `--hyperlink` cannot be combined with it, and each
other misuse is a usage error (exit `2`). Field mode cannot merge: one `REF`
field resolves to the complete result of one bookmark and cannot display a
range assembled from several bookmarks.

Every target's auto-derived cached value must be zero or more wrapper
characters followed by an ASCII decimal integer matching `[0-9]+` and a
matching wrapper around the whole value (`pre + digits + post`). Wrapper
characters must be Unicode category P (punctuation) or Z (whitespace), with
`#`, `§`, ASCII hyphen/comma, fullwidth comma and the Unicode minus sign
U+2212 explicitly rejected, and all dash punctuation (`Pd`) excluded. Thus
square brackets, Chinese parentheses and spaces are allowed, while `"图 1"`,
`"Fig. 1"`, `#1` and `§1` are rejected. All targets must share the same
`(pre, post)` wrapper. Non-ASCII digits (Arabic-Indic, fullwidth, Devanagari)
are rejected, and a multi-digit value with a leading zero is rejected. Valid
padded or CJK-wrapped forms such as `[ 8 ]`, `（8）` and `[8]` are preserved;
empty, non-numeric or badly wrapped values are usage errors with an ASCII
explanation, exit `2`, and nothing written. Numbers are sorted ascending
regardless of
the order the targets were given. Consecutive runs of **three or more** collapse
to `a-b`; a run of **two** stays `a,b`; a singleton stays `a`; groups are
joined with commas and the shared wrapper is applied once around the joined
result:

| Cached values | Merged text |
|---|---|
| `[8]`, `[9]`, `[10]` | `[8-10]` |
| `[11]`, `[12]` | `[11,12]` |
| `[1]`, `[2]`, `[3]`, `[5]`, `[6]`, `[7]` | `[1-3,5-7]` |
| `[8]`, `[9]`, `[10]`, `[12]` | `[8-10,12]` |
| `[10]`, `[8]`, `[9]` (unordered input) | `[8-10]` |

The paragraph receives up to three runs in this mode, each emitted once:
prefix when given, the merged text, suffix when given. The merged run is one
plain `<w:r>` with no field; it carries the requested `vert_align` (for
example `superscript` from `--superscript`), while prefix and suffix keep the
paragraph's base formatting. The JSON report has `mode: "static"`,
`merge_contiguous: true`, `merged: true`, `text` (the full merged display,
e.g. `[8-10,12]`), and `groups`: one entry per output group in display order
with `text` (the inner fragment without the shared wrapper, e.g. `8-10`),
`targets`, `numbers` and `cached` (the original cached strings), all in
ascending numeric order. `references` still lists one entry per requested
target in request order, with `switch`, `field` and `anchor` null and
`hyperlink: false`.

## Formula conversion (LaTeX → native Office Math)

Two entry points share one engine (`math_omml.py`):

- **`docx_mathify.py` — batch.** Scans a whole document for formulas written as
  Unicode characters plus real sub/superscript runs (`U`+sub`oc`, `√2`,
  `1kΩ=10³Ω`, `∠53.1°`), converts each into native OMML, and leaves the Chinese
  prose, table structure, and font sizes untouched. `--dry-run` reports without
  writing; `--report md` records every before/after pair, plus a count and a
  per-paragraph table for spans that took the no-layout tier. `--inplace` writes
  a `<name>.bak.docx` first; `--inplace` together with `-o` is a usage error
  (exit `2`), because the write target would be ambiguous. So is `-o` together
  with `--dry-run` (exit `2`): dry-run writes nothing, so the path `-o` names could
  never be produced; accepting it would echo a destination that is never created.
- **`insert_formula.py` — single.** Takes LaTeX and drops one equation into an
  unpacked document at an anchor.

**Batch and linear-conversion behaviour.** Equation numbering requires at
least one non-newline whitespace separator before the trailing `(N)`, and the
remaining stripped text must be a complete formula (balanced groups, actual
operands and operators, no trailing operator or backslash). Thus `y=sin(2)` and
`f(x)=log(2)` are formulas, not accidental numbered equations; tabs, NBSP and
fullwidth spaces count as separators. `--number-align` pre-scans untagged
`align`/`gather` rows to assign their numbers before the second pass rewrites,
so forward `\eqref`/`\ref` resolve during that same run; genuinely unresolved
references remain `?` and are reported. Outside an `align`/`gather`
environment, a prefix before the environment goes into the first row's left
column and a suffix after it into the last row's right column (with no right
column, the suffix follows on the left); spacing is preserved. Splices add a
space only where a letter meets a digit or two digits meet, without discarding
source spaces. Mathify checks at entry that source, output, report, TeX
output and `--inplace` backup paths do not collide (using same-file identity
for existing paths and normalised absolute paths otherwise); a collision is a
single-line `error: 输出路径冲突：…` exit `2` before any directory or file is
written. `--inplace` alone has its independent backup. The
`_mark_commands` guard is at `scripts/docx_mathify.py:611`.

`linear_to_latex.py` treats both ASCII `-` and Unicode minus U+2212 as
binary operators at the right boundary; unary `+`/`-` start an expression or
follow an operator and bind only to the immediately following factor (so
`a-b/c` keeps the fraction and `-b/c` puts the sign on the numerator).
Combining vector/dot/double-dot/bar/hat marks wrap a complete atom: a bare
Unicode Greek letter becomes its command under the accent, and bracketed or
parenthesised groups stay whole. Unattached or unknown combining marks are
preserved rather than swallowed.

For a plain numeric coefficient, an implicit factor written directly after it stays outside the fraction: `E_k=1/2mv^2` → `E_{k}=\frac{1}{2}mv^{2}`, `x=1/2at^2` → `x=\frac{1}{2}at^{2}`, and `E=3/2kT` → `E=\frac{3}{2}kT`. When the whole product is meant to be the denominator, put parentheses around it: `1/(2mv^2)` → `\frac{1}{2mv^{2}}` and `1/(2πfC)` → `\frac{1}{2\pi fC}`. The parentheses matter for physical reciprocals: without them, `1/2πfC` is read with coefficient precedence, as `(1/2)·π·f·C`, and `1/4πε_0` as `(1/4)·π·ε_0`. Write `1/(2πfC)` or `1/(4πε_0)` to keep the whole product in the denominator.

`insert_formula.py` has three rules, and each one exists to stop a silent
misfire rather than to be polite:

- **An anchored insert reports where it landed.** After writing, the script
  looks the new paragraph up in the tree and appends the resulting coordinate to
  stdout — `at body[3]` for a body-level anchor, `at tc[1]` for one that went
  into a table cell. The index is the container's own child index (counted with
  `w:sectPr` and `w:tbl` included), which is what makes it checkable against
  `<w:body>` directly; it is not the argument you passed.
- **`--dump` together with `--after` / `--before` is a usage error, exit `2`.**
  `--dump` only prints the OMML and never writes the document, so the anchor
  would be swallowed without a word. `--after` and `--before` are mutually
  exclusive for the same reason.
- **An empty marker is a usage error, exit `2`.** `--after ""` would append the
  formula at the end of the document while looking anchored; omit the flag when
  appending at the end is what you actually want.

A marker that matches nothing exits `1` and names the range it searched — the
0-based body paragraph range plus the table-cell count.

**Exit codes.** The four tiers below are the toolkit-wide ones, read for a single
insert: the dividing line is *whose problem the failure is*, not how far the
conversion got.

| Code | Meaning here |
|---|---|
| `0` | the equation went in, or `--dump` printed it |
| `1` | the input was legal and the content could not be converted — an unsupported control sequence such as `\eqno`, a `latex2mathml` syntax error, illegal OMML structure, an XSL application failure |
| `2` | a usage error, or an unusable conversion environment — `--dump` together with `--after`, an empty marker, `MML2OMML_XSL` naming a file that does not exist or is not valid XSLT |

`MathEnvError` messages are collapsed to a single line (`" ".join(str(m).split())`)
so that downstream stderr consumers always see exactly one line per failure
(`collapsed` in `math_omml.py:61`).
| `3` | not produced here: `3` means the document was written while a formula stayed unconverted, and a single insert that cannot convert writes nothing, so there is no partial product to report (that tier belongs to `docx_mathify`, a `docx_create` `latex` block, and `docx_template apply --fix-formulas`) |

**Stderr contract.** A `2` prints exactly one line, prefixed `error: `, with no
traceback: the caller has to be able to read the whole diagnostic in one line,
and a stack trace is a bug report rather than a usage message. A `1` carries no
such limit — the guard names every offending command together with the
replacement to write, so several lines are the intended shape there.

`linear_to_latex.py` decides *what counts as a formula*. It deliberately stays
conservative so ordinary prose survives: `[0, 1]`, `f(x, y)`, and CJK headings
are left alone; `U=IR` and `ΣI=0` become equations. Recognising a span is not
the same as needing an equation *object* — see the tiers below.

### What counts as evidence (and the fraction characters)

A span has to earn its way in. The default demand is a relation operator
(`=`, `≈`, `≤`, `±`) or a strong operator (`√`, `∑`, `∫`, `∂`, `∇`). Two things
are exempt because they are the author's own declaration rather than our guess:

- an explicit sub/superscript group — `S_{甲}`, `m^{2}`;
- **a vulgar fraction character** — `½ ¼ ⅓ ⅕ ⅛ ⅐ ↉` and the other eleven.

The second one is worth spelling out, because the character is a hazard rather
than an error. U+00BD is a single code point that fonts render as a small `1`,
a slash and a lowered `2`: it looks *nearly* right in one font and wrong in
every other, so nothing gets reported and the problem surfaces at print. All
nineteen Unicode fraction code points translate to `\frac{n}{d}`, and one of
them alone is enough to open a span — `½+1` converts even though it contains no
`=`, and so does a lone `½` between Chinese characters (`第½章`, with the
framing left as text).

A fraction character is also a **value anchor** for the unit grammar, which is
what keeps the two meanings apart:

```
½ m/s     → \frac{1}{2}\,\text{m/s}     measurement: "half a metre per second"
0.5 m/s   → 0.5\,\text{m/s}             the same quantity, same layout
v=m/s     → v=\frac{m}{s}               a formula: m divided by s
m/s       → \,\text{m/s}                a bare unit string
```

The rule behind that column is not "both sides look like units" — `m/s` and
`v=m/s` are identical on that test. It is an anchor check: a unit string is a
*measurement* when a number (`0.5`, `10⁻⁷`, `½`, a closing paren or a power)
sits to its left. So `½ m/s` and `0.5 m/s` take the unit path, while `v=m/s`
does not and stays a fraction.

One consequence worth knowing when you read the intermediate output: a spacing
command (`\,` `\;` `\:` `\!` `\ `) is **one token**, not a backslash plus
punctuation. (`\qquad` and `\quad` are word-form commands and are one token
each; `\qquad` rewrites to two control spaces — 2 NBSP — while each of the
other positive spacing commands yields one. `\!` yields exactly what `\,`
yields — one control space, one NBSP — and increments
`stats["negspace_as_thin_space"]`: OMML has no negative-spacing primitive, so
what comes out is a thin-space marker that keeps its direction and loses no
information rather than a "tighten" that pushes the operands apart. The
plain-text fallback chain (`docx_mathify._PLAIN_CMD`) lands the same NBSP, so
the two chains stay in step.)

The family also covers the five alphabetically spelled aliases and a bare `~`. `\negthinspace`, `\negmedspace` and `\negthickspace` land exactly what
`\!` lands — one NBSP, counted in the same `stats["negspace_as_thin_space"]` —
while `\medspace` lands what `\:` lands and `\thickspace` lands what `\;` lands:
each width has one product, so an alias and its canonical spelling cannot drift
apart. A bare `~` is the LaTeX non-breaking space, handled in two forms on
purpose. Outside `\text{}` / `\textrm{}` it is rewritten to a control space,
because a literal NBSP in math mode is swallowed by `latex2mathml` (`a\xa0b`
comes out as two adjacent `<mi>`) and the gap vanishes; inside those groups it
becomes a literal NBSP, because a control space there prints its own backslash
into `mtext` (`a\&#xA0;b` in the deliverable). `docx_mathify._PLAIN_CMD` lands
the same NBSP for every one of these spellings, so the two chains produce
the same result.

It has to be one token, or the operand scan of a fraction pulls the backslash
into the denominator and the brace closes early — `1/2 m/s` would come out as
`\frac{1}{2\},\text{m/s}`, whose denominator renders as the literal `2},`. The
triggering shape is "a fraction followed by a unit string", common in physics
hand-outs.

The chain has three steps, and skipping one leaves half a formula:

```
linear text --(linear_to_latex)--> LaTeX --(latex2mathml)--> MathML --(MML2OMML.XSL via lxml)--> OMML
```

`latex_to_omml_lxml(latex, display=False, raw_spacing=False)` returns an element
carrying `xmlns:m`, ready to append into a `w:p`. `assert_legal()` rejects the

`raw_spacing=True` keeps `\qquad`, `\quad`, `\,`, `\;`, `\:` and `\!` as literal
LaTeX (the XSLT then drops them), and the same goes for `\medspace`,
`\thickspace` and the three `\neg*` names — the flag bypasses `keep_spacing()`
entirely, so none of the aliases is rewritten on this path.
**Exception:** `\hspace{W}`, `\hspace*{W}`, `\enspace`, `\hskip W` and `\kern W`
are always expanded to NBSP + `w:spacing` regardless of this flag —
`expand_explicit_spaces()` runs unconditionally before the `raw_spacing`
branch (`expand_explicit_spaces` in `math_omml.py`;
`keep_spacing` in `math_omml.py`). That spacing is **Word-specific**: `w:spacing` is a
Word-only property, so LibreOffice ignores it outright and WPS keeps only the
NBSP base width. The ≤0.1pt accuracy figure is therefore a Word statement and
does not carry to other renderers.
two structures that make Word say "the file may be corrupted": a nested
`<m:oMath>` inside `m:num` / `m:den` / `m:e` / `m:sub` / `m:sup` / `m:deg` /
`m:fName` / `m:lim`, and an `m:rad` missing its `m:e`.

### Three output tiers

`docx_mathify` places every recognised span in one of three tiers. The order is
fixed: master switch, then the no-layout tier, then the script tier, then OMML.

| Tier | Criterion | Output | Example |
|---|---|---|---|
| Structural formula | contains a command from `_STRUCTURAL_CMDS` (`\frac`, `\sqrt`, `\int`, `\sum`, `\begin{`, `\left`, `\overline`, …) | OMML equation object | `x^2/16+y^2/9=1`, `v=s/t` |
| Plain script | no structural command, and at least one `^` or `_` | ordinary run + `w:vertAlign` — a real Word superscript, restored to full size by `Ctrl+Shift+=` | `a=9.8m/s2`, `10^-7` |
| No layout needed | no structural command, no `^`/`_`, exactly one `=`, a single ASCII letter on the left, a number plus an optional unit on the right | ordinary text run | `s=10km`, `t=2h`, `m=5kg`, `v=3m/s` |

The third tier is `no_layout_reason()` in `docx_mathify.py`. Its unit tail is a
whitelist, not "any letters": each factor must be a member of
`linear_to_latex.UNITS`. That is why `y=2x` and `n=2t` stay equations — they are
function relations, not "2 metres" and "2 tonnes" — and why `v=s/t` stays a real
fraction (`t` is deliberately absent from `UNITS`). `x=3` lands here too, as
`plain_equation` rather than `plain_quantity`. By design, `T=25℃`
(no `℃` in `UNITS`) and Greek quantity symbols (`η=80%`) stay equations.

### What the plain tier costs

A span that drops to the plain tier loses its math italic — `s` becomes upright.
That is an accepted trade-off, not a defect:
where nothing needs two-dimensional layout, something expressible as text should
not become an equation object. An equation object means opening the formula
editor to change one character, losing shape when pasted elsewhere, and a line
height the formula engine stretches.

When the italic is wanted, supply it from the shape of the input rather than from
the tier: write the form with a script (`a=9.8m/s2`, which lands in the
plain-script tier), or set `vert_align` explicitly on the runs of a `docx_create`
spec — `superscript` / `subscript` booleans are accepted as aliases, and an
explicit `vert_align` wins over them.

### Switching the tiers off

Two module-level constants in `docx_mathify.py`:

| Constant | Default | Set to `False` |
|---|---|---|
| `MIXED_SUPERSCRIPT` | `True` | every span goes to OMML — the master switch |
| `NO_LAYOUT_NEEDED` | `True` | only the no-layout tier stops; the plain-script tier still applies |

`NO_LAYOUT_NEEDED` sits *inside* `MIXED_SUPERSCRIPT`: turning the master switch
off stops both. Setting `MIXED_SUPERSCRIPT = False` therefore routes every span
to OMML.

Source-text handling covers consecutive Unicode superscripts and keeps a unit
after an exponent from being read as a fraction; see the
[formula guide](references/formula-guide.md).

Equation font defaults to **Times New Roman**. Override with the `MATH_FONT`
environment variable (`MATH_FONT="Cambria Math"` restores Word's default look;
`MATH_FONT=""` disables injection entirely).

Set `MATH_FONT_EASTASIA` independently to control only the CJK glyph slot inside
equations (`w:rFonts/@w:eastAsia`). Leave it unset to mirror `MATH_FONT`; set it to
a specific font name (e.g. `"SimSun"`) to override just the East-Asian face; set it
to `""` to omit the attribute entirely and let Word inherit from the surrounding
style. This works even when `MATH_FONT` is empty: `MATH_FONT_EASTASIA` is still
applied when `math_font()` returns `None`, instead of returning early and
skipping the East-Asian slot (`math_omml.py:91–140`).

### Function names and differentials come out upright

Word sets a letter in a math zone *italic* — a lone letter is a variable. Digits,
operators and function names are not, and must stand upright. `latex2mathml`
supplies `m:sty val="p"` for `\sin` / `\log` / `\mathrm{...}` and Microsoft's
stylesheet adds no more, so `\max\{x,y\}` would arrive as a single run holding
the literal text `max{x,y}`, italic in Word.

`latex_to_omml_lxml()` repairs this on every conversion (it is layout
correctness, not a switch): `split_runs_for_upright()` classifies each run's
characters and rebuilds it as segments, giving digit runs, operators and the
whitelisted function names their own `m:rPr/m:sty val="p"`.

**The mechanism is splitting, not annotating.** `m:sty` is run-level, and one run
routinely holds both kinds of character: `\frac{dy}{dx}` produced `dy` as one run
and `dx` as another. Setting `sty=p` on `dx` uprights the `d` **and the `x`**,
which is worse than leaving both italic. Any post-processing you write has to cut
`m:r` elements by character class; an attribute-only pass cannot express this.

Practical consequence for how you write LaTeX: `\mathrm{max}` is still the
recommended spelling — it states the intent to every other renderer and to a human
reading the `.tex` — but it is not the *only* correct one. `\max\{x,y\}` and
`\mathrm{max}\{x,y\}` produce segment-for-segment identical OMML and render
identically in Word. `\text{max}` also works, but forces `m:nor` — body-text
style — so the glyph is upright by accident rather than by meaning.

`UPRIGHT_FUNCS` deliberately omits `E`: in engineering and physics it is nearly
always EMF or energy, and uprighting it wholesale would break far more formulas
than the rare `E[·]` operator would gain. A run that already carries `m:nor` or a
non-empty `m:sty` is skipped whole, so `\text{...}` and upstream decisions survive.

**Linear input before OMML.** `linear_to_latex` also writes supported bare
function names as LaTeX commands when their boundary is clear, so `sinθ`,
`coshθ`, and `arcsin(x)` reach OMML as upright operators. Longer names win
first: `sinh`, `cosh`, `tanh`, and the supported `arcsin`, `arccos`, `arctan`
are not clipped to a short prefix. A bounded shorthand also handles one
uppercase factor, optionally followed by `s`, directly before the function:
`Fcosθ` → `F\cos\theta`, `Fscosθ` → `Fs\cos\theta`, `Fscoshθ` →
`Fs\cosh\theta`. The factors stay italic, the operator is upright, and writing
`Fs\cosθ` directly gives the same operator. Existing `\cos`, `\mathrm{cos}`,
and `\text{cos}` forms are not rewritten again.

`mgsinθ`, `mvcosθ`, ordinary identifiers (`basinθ`, `xcosθ`, `xcos(x)`), and
other mixed forms such as `Fscosineθ` are not guessed. Within this shorthand,
ASCII letters directly after the name are not an argument boundary either, so
`Fscosx` stays as written. When the boundary is uncertain, make it explicit with
`Fs\cosθ`, `Fs cosθ`, or `Fs*cosθ`.

**Matrix input.** A handwritten semicolon matrix such as
`[a_{1},b_{1};a_{2},b_{2}]` becomes a native matrix when it has multiple rows
with equal, non-empty columns. Braced script support covers a single simple
ASCII alphanumeric script directly attached to an ASCII letter or digit base;
different bases may each carry one (`[a_{1}b^{2},c;d,e]`). Existing unbraced
forms such as `a_1^2` and `a^2_1` keep working. Repeated scripts, braced/bare
mixes, parenthesised bases, and other complex or malformed entries keep the
existing textual fallback. Bare-function recognition for matrix markup covers
only this linear shorthand and `bmatrix` / `pmatrix`, not arbitrary raw LaTeX
or every matrix environment. See the [formula guide](references/formula-guide.md)
for examples and fallback cases.

### `cases` and matrices are the same object in OMML

`cases`, `pmatrix`, `bmatrix`, `vmatrix`, `matrix` and `array{ll}` all convert to
an `m:m` with `baseJc=center`, `plcHide=on` and `mcJc=center` — the `mPr` is
identical across all six. Nothing in the OMML distinguishes a brace-style case
split from a matrix.

The distinction lives upstream, in two places: the LaTeX source (`\begin{cases}`)
and the MathML layer (every `mtd` of a `cases` carries `columnalign="left"`; a
matrix's `mtd` carries none). `align_cases_left()` reads the MathML tree that
`latex_to_omml_lxml` still has in hand and rewrites only the matching `m:m`.

**A blanket `mcJc=left` pass is not an option** — one line, and every matrix in the
document goes with it. The mapping is positional: only tables with two or more
columns produce an `m:m`, and those map 1:1 in document order. If the counts
disagree the function changes nothing and records the reason in
`stats["cases_align_skipped"]`, because a guessed off-by-one would silently
left-align a matrix.

One boundary that breaks the tidy mental model: the mapping is not 1:1 with MathML
`mtable` elements. A `pmatrix` wrapping a `cases` gives two `mtable`s but one `m:m`
— the outer matrix folds into `m:d` + `m:eqArr`. Count two-column tables.

### LaTeX in your own code is a raw string

Every LaTeX literal in Python is a raw string. `\f` is a form feed, `\t` a tab,
`\n` a newline, `\b` backspace, `\v` a vertical tab, `\r` a carriage return: an
ordinary literal eats the backslash **before** the converter sees it.

```python
tex = r"\frac{1}{2}"     # one backslash reaches LaTeX
tex = "\frac{1}{2}"      # U+000C + "rac{1}{2}"
```

32 common commands are hit this way (`\frac` `\forall` via `\f`; `\times` `\text`
`\theta` `\tan` `\top` via `\t`; `\nabla` `\neq` `\nu` via `\n`; `\beta` `\bar`
`\begin` `\bmod` via `\b`; `\rho` `\right` `\ref` via `\r`; `\alpha` `\approx`
`\angle` `\array` via `\a`; `\vee` `\vec` `\varphi` via `\v`) and four more
(`\xi`, `\underbrace`, `\underline`, `\underset`) fail at parse time. Five of
seven escape classes then convert **silently into a wrong formula** rather than
raising — `rac12`, `2imes3`, `hoV` — which is exactly why this is a hard rule and
not a preference.

In JSON the backslash is doubled, so a `docx_create` spec writes
`"latex": "\\frac{a}{b} = c"` — that is the same one backslash after decoding.
Full tables, the per-command breakdown and the downstream behaviour:
[formula-guide](references/formula-guide.md).

### Body font and equation font are two layers

A document carries `<w:rPr><w:rFonts>` twice over: on ordinary `<w:r>` runs, and
again **inside** every `<m:r>`. The equation layer is written by
`apply_math_font()` from `MATH_FONT`, and it sets all four attributes — `ascii`,
`hAnsi`, `cs`, `eastAsia`.

**Switch the body's CJK font and the equation's `eastAsia` must not follow.**
`\text{中文}` is an equation run, so it takes the formula layer; change the body to
楷体 and leave the formula's `eastAsia` alone and the Chinese inside `\text{}` no
longer matches the prose around it, while every Latin glyph still lines up — the
document looks right until the two lines are compared side by side. Change the
equation font *as an equation font*, through `MATH_FONT`.
`fix_fonts.py` already honours the split: inside `m:oMath` it rewrites
`ascii`/`hAnsi`/`cs` and leaves `eastAsia` untouched.

### The `$...$` marker layer

The regex must not be the thing that decides what is a formula. Let the author
mark it instead: wrap LaTeX in `$...$` in the source text, and the parser only
splits — it never guesses semantics.

This is a recipe for **code you write**, not a description of the shipped CLIs.
`docx_mathify` and `docx_create` carry no marker layer: to them a `$` is an
ordinary character, so `$x=1$` in a paragraph comes back unchanged with
`oMath=0`. The loop below is what you add when your own caller needs markers, and
it is the only place the delimiters are consumed.

```python
def _add_mixed(p, text):
    """Parse $...$ markers into OMML, everything else into runs.

    The author knows where the formula is; do not make the regex guess.
    """
    pos = 0
    for m in re.finditer(r"\$([^$]+)\$", text):
        if m.start() > pos:
            _run(p, text[pos:m.start()])
        tex = m.group(1)
        try:
            el = latex_to_omml_lxml(tex)
            fix_phasor_dots(el)      # must run, or the dots float large
            p._p.append(el)
        except Exception as exc:
            FAILS.append((tex, str(exc)[:150]))   # log it, fall back to text
            _run(p, tex)                          # never drop a formula silently
        pos = m.end()
    if pos < len(text):
        _run(p, text[pos:])
```

`FAILS` has to be printed or written to a file. A formula that vanishes without
a trace is the hardest failure to find.

**The marker is one dollar. `$$...$$` is not a marker at all** — not a display
form, not a stronger form, simply not seen. This is the trap almost every LaTeX
habit walks into, and it is silent: the formula converts fine, the run reports
`失败 0`, the exit code is `0`, and the only damage is two stray dollars left in
the prose.

| Text in the source | Visible text after `docx_mathify` | `oMath` |
|---|---|---|
| `由 $\sigma=F/A$ 可知，且 $\sigma=\frac{F}{A}$ (3-1)` | `由 $$ 可知，且 $$ (3-1)` | 2 |
| `由 $$\sigma=\frac{F}{A}$$ 可知` | `由 $$$$ 可知` | 1 |
| `$$\sigma=\frac{F}{A}$$ (3-1)` | `$$$$ (3-1)` | 1 |
| `σ = F/A` (bare linear form, no markers) | (a zero-width space only) | 1 |

What actually happens: the detector lifts the LaTeX span out of the run and
converts it, and every `$` the author typed stays where it was — so `$$x$$`
becomes a correct equation flanked by `$$`. Since the equation itself is right and
the summary line is clean, checking it means reading the `w:t` back and grepping
for a residual `$`, not trusting `失败 0`. Never write a display equation as
`$$...$$`; use a `docx_create` `latex` block with `"display": true` (or
`insert_formula.py --display`), which never goes near a marker layer. A lone
currency `$` in prose needs no escape either — `单价 $5 一件` survives untouched,
while `\$` leaves a visible backslash on the page. Full mechanism and the batch
check: [formula-guide](references/formula-guide.md).

### Phasor dots need a correction pass

`latex2mathml` turns `\dot{I}` into `m:limUpp`, which Word renders as "a large
glyph with a floating dot". `fix_phasor_dot.fix_phasor_dots(omml) -> int`
rewrites it in place as `m:acc` (the `\u0307` combining dot) and returns how many
sites it changed.

Three layers, so nothing is misread:

1. **`latex_to_omml_lxml()` does not fix it.** It is a pure conversion function;
   `\dot{I}` comes out as `limUpp=1 / acc=0`.
2. **Both CLIs already fix it, so the normal path never shows the bad form.**
   `docx_mathify.py`'s `_to_omml()` is the single exit for every conversion, and
   `insert_formula.py` fixes inside `_omml_stdlib()`. Both count their work and
   report `修正相量点 N 处` on the summary line.
3. **Hand-written callers use `latex_to_omml_safe()` and add nothing.** That
   wrapper is conversion + `fix_phasor_dots` + a second `assert_legal`, so
   `\dot{I}` arrives as `m:acc` and `limUpp == 0` holds; `docx_mathify`,
   `insert_formula` and the `docx_create` `latex` block all go through it.
   Reaching for the bare `latex_to_omml_lxml` is a deliberate choice, and its
   docstring opens with a ⚠️ saying so: pure conversion, no dot repair, no
   post-processing. Take that path only when you want the untouched OMML for a
   pass of your own — and then run `fix_phasor_dots(el)` yourself, which is also
   where you can assert `limUpp == 0` as a self-check.

Running `docx_mathify` on a document containing `\dot{I}` reports each
correction on its summary line as `修正相量点 N 处`, and the resulting equation
carries `limUpp=0`.

Self-check: `python scripts/fix_phasor_dot.py`.

### A leading sign inside a delimiter group

A bracketed group whose **first item is a unary `±` and which holds no other
operator** arrives as a delimiter with an empty first slot:

```
<m:d><m:dPr><m:sepChr m:val="−"/></m:dPr><m:e/><m:e>…</m:e></m:d>
```

Word draws that empty `m:e` as an empty box **inside** the brackets. Nothing else
is wrong: the formula is right, the fraction is a real fraction, and
`docx_mathify` prints a clean summary and exits `0`. The input shape is therefore
worth knowing even though the converter below rewrites it.

Two points about the scope:

1. **Not a round-bracket problem.** `\left[-x\right]`, `\left|-x\right|` and
   `\left\{-x\right\}` each produce one empty `m:e` before the wrap pass.
2. **Not a `\left`/`\right` problem either.** A bare `(-\frac{y}{x})` produces
   `m:d` and the empty slot just the same — only `\left…\right` sets
   `fence="true"` on the `mo`, and the XSL does not read that attribute. There
   is no bracket style to switch to; the single pass described below clears both
   spellings. No group has to be rewritten by hand.

`latex_to_omml_safe()` runs `wrap_leading_unary_in_delim()` before the transform,
so none of these shapes reaches a delivered document in the broken form. The
inputs it covers are the unary signs `−` / `-` / `+` / `±` / `∓` at the head of a
delimiter group, whether written `\left(…\right)` or plain `(…)`, and likewise
for square brackets, braces and absolute-value bars. After the pass each
affected group has a single non-empty `m:e`.

The trigger is narrower than "a leading sign": with a `+` or `,` further along
at top level, the XSL already has a real separator, so the minus stays in the
first slot and the group needs no wrap — `(-\frac{a}{b}+1)` keeps `sepChr='+'`
and `(-x,\ y)` keeps `','`. Groups that do not produce an `m:d` at all —
`\left.\frac{a}{b}\right|` and `\left\langle -x\right\rangle` — are outside
this entirely. Absolute-value bars behave like the other delimiters; the double
forms `\left\|-x\right\|`, `\|-x\|` and `\left\Vert -x\right\Vert` are
covered too.

`\left(\right)` is the one shape the wrap pass cannot help: there is no second
item to pair a sign with. `assert_legal()` raises on that empty slot, so the
conversion fails loudly instead of writing a box into the document.

**There is nothing to change at the keyboard.** A `\left(…\right)` group and a
plain `(…)` group both convert with **zero** empty slots: keep writing whichever
reads better, and do not add braces or strip `\left`/`\right` to dodge it. The
only shape the check rejects is a group that is genuinely empty — `()` or
`\left(\right)` — and there the repair is content, not a different bracket.

**The cause is in the stylesheet, not in this skill.** Feed the MathML that
`latex2mathml` produces straight into Microsoft's `MML2OMML.XSL`, with no skill
code in the path, and the same broken `m:d` comes out:

```python
from lxml import etree
import latex2mathml.converter as lconv
from math_omml import xslt

mml = etree.fromstring(lconv.convert(r'\left(-\frac{y}{x}\right)').encode('utf-8'))
out = xslt()[0](mml).getroot()
print(etree.tostring(out, encoding='unicode').count('<m:e/>'))   # 1
```

**The fix is upstream of the XSL.** `wrap_leading_unary_in_delim()`
(`scripts/math_omml.py`) walks the MathML tree before the transform: when a group
opens with a unary `−` / `-` / `+` / `±` / `∓` and holds at least one more item, it
wraps that sign and the item after it into a single `mrow`. The XSL then sees one
item where it saw two, emits no separator, and a group that was broken becomes a
single non-empty `m:e`. Both spellings go through the pass, so both reach zero empty
slots; the count accumulates in `stats["delim_wraps"]`.

Groups the pass never touches keep their structure: `\left(a+b\right)` keeps
`sepChr='+'` with two slots, and `\left(a,\ b\right)` keeps `','`. Groups that
already carry a real operator separator are normalised into two slots with that
operator as the separator — `\left(-x+y\right)` becomes `['−x','y'], '+'`,
`(-\frac{a}{b}+1)` becomes `['−a/b','1'], '+'`, and `(-x,\ y)` becomes
`['−x',' y'], ','`. Word draws these the same either way; the wrapper removes
empty slots without changing how the formula renders.

**To check a document you already shipped**, count `m:d` elements that own an
empty `m:e`:

```python
import zipfile
from lxml import etree

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
with zipfile.ZipFile("report.docx") as z:
    root = etree.fromstring(z.read("word/document.xml"))
bad = [d for d in root.iter("{%s}d" % M)
       if any(len(e) == 0 for e in d.findall("{%s}e" % M))]
print(len(bad))          # 0 is what you want
```

`docx_validate` reports the same condition as an `omml_empty_slot` issue
(reported, never fatal: `ok` and the exit code are unchanged), and
`assert_legal()` treats an empty `m:e` inside `m:d` as a third structural error
alongside the `m:oMath`-nesting and `m:rad` cases, so a freshly converted formula
cannot reach a document unnoticed. Full mechanism, the wider matrix and the
adjacent traps:
[formula-guide](references/formula-guide.md).

### Control sequences that OMML cannot express

A LaTeX source can contain commands that only mean something to a typesetting
engine: `\eqno`, `\nonumber`, `\textwidth`, `\hline`, `\newpage`. OMML has no
structure for any of them. Left alone, `latex2mathml` turns an unrecognised
control sequence into literal text, `MML2OMML.XSL` copies that text into an
`m:t` run, and Word then draws the backslash and the command name **inside** the
equation. The formula is otherwise correct: the fraction is a real fraction and
the document opens normally.

**The toolkit refuses such commands instead of letting them through silently.**
Without the guards the summary would read `失败 0`, the exit code would be `0`,
`docx_validate` would return `ok: true`, and the equation would contain literal
backslash commands in its `m:t` runs. With the guards, a document carrying
`\eqno`, `\nonumber` and `\textwidth` reports `失败 3（拒收 3，转换 0）`, exits `3`,
and reads back zero backslash runs.

**Three layers, each answering a question the others cannot.**

| Layer | Where it runs | What it covers | What it does |
|---|---|---|---|
| 1. Pre-emptive rejection | `scripts/math_omml.py:1294` (`assert_no_unsupported_commands`), before `keep_spacing` | the 54 known LaTeX-only names, plus 5 position-dependent ones | raises, naming each command with the replacement to write |
| 2. Post-conversion residue | `scripts/math_omml.py:1399` (`assert_no_latex_residue`), after `split_runs_for_upright` | **any** command, including ones it has never heard of | raises, quoting the command it found in the output |
| 3. After-the-fact health check | `scripts/docx_validate.py`, code `omml_latex_residue` | documents already on disk | adds a warning; `ok` and the exit code stay put |

Layer 1 is the only one that can explain *why*, because it works on the source
while the command name is still a name — but that needs a list, and the list is
closed. Layer 2 reads the artefact, so it covers the unbounded set of unknown
commands; its limit is that it only sees a command that survives as its own
token. Layer 3 runs where neither converter-side layer can reach: a file written
last month by an older build, opened today. It must not move any exit code,
because "this archive has residue" is not "this run failed".

**The 54 names, grouped the way the source groups them.** Layer 1 matches the
command name exactly, so every name below is refused wherever it appears. The
right-hand column is the advice the error message prints.

Numbering and references — LaTeX's `\label`/`\ref` machinery, with no OMML counterpart:

| Command | Write instead |
|---|---|
| `\eqno` | Drop it; number with `\tag{n}`, which this toolkit lands as a literal `(n)` in the text |
| `\nonumber` | Drop it; numbering is decided by the numbering segment or `\tag`, nothing needs suppressing per line |
| `\notag` | Drop it; same family as `\nonumber` — OMML has no "leave this line unnumbered" slot |
| `\label` | Drop `\label{}`; cross-references are `docx_crossref`'s job (bookmark + REF field), a formula carries no tag |
| `\eqref` | Write the number by hand, or let `docx_crossref` produce the REF field; no `\eqref{}` inside a formula |
| `\ref` | Write the number by hand, or let `docx_crossref` produce the REF field; no `\ref{}` inside a formula |

Page and column dimensions — Word owns these, in paragraph, table and section settings:

| Command | Write instead |
|---|---|
| `\textwidth` | Use a concrete length, or put the formula in a paragraph as wide as the text column |
| `\textheight` | Page geometry belongs to the `page` block of `docx_create`; do not reference it from a formula |
| `\columnwidth` | Use a concrete length; column width comes from Word's column settings |
| `\linewidth` | Use a concrete length; line width comes from paragraph or table settings |
| `\baselineskip` | Line spacing belongs to paragraph formatting (`line_spacing`); do not reference it from a formula |
| `\setlength` | Drop it; lengths are set by the formatting arguments of `docx_create` / `docx_edit` |

Vertical and horizontal spacing — OMML has no spacing node, paragraphs do:

| Command | Write instead |
|---|---|
| `\vspace` | Drop it; paragraph spacing uses `space_before` / `space_after` |
| `\hfill` | Drop it; right alignment is a paragraph property, not something a formula says |
| `\vfill` | Drop it; vertical fill is page and paragraph layout |
| `\hfil` | Drop it; horizontal fill is the alignment |
| `\smallskip` | Drop it; paragraph spacing is set by paragraph formatting |
| `\medskip` | Drop it; paragraph spacing is set by paragraph formatting |
| `\bigskip` | Drop it; paragraph spacing is set by paragraph formatting |
| `\bigskipamount` | Drop it; paragraph spacing is set by paragraph formatting |

Line and page breaks — a break is a paragraph or a page-break run, never formula content:

| Command | Write instead |
|---|---|
| `\cr` | Drop it; in a matrix or align environment a new row is a double backslash, outside a formula a break is a new paragraph |
| `\newline` | Drop it; a break inside a formula is a double backslash, or write two formulas |
| `\linebreak` | Drop it; breaking is the paragraph's job |
| `\nolinebreak` | Drop it; break control belongs to the paragraph, or write a non-breaking space |
| `\pagebreak` | Drop it; a page break is `docx_edit`'s page-break run |
| `\newpage` | Drop it; a page break is `docx_edit`'s page-break run |
| `\clearpage` | Drop it; a page break is `docx_edit`'s page-break run |
| `\allowbreak` | Drop it; break points belong to the layout engine, OMML has no such concept |
| `\break` | Drop it; breaking belongs to the paragraph |
| `\displaybreak` | Drop it; where a multi-line formula breaks is paragraph pagination |
| `\allowdisplaybreaks` | Drop it; where a multi-line formula breaks is paragraph pagination |

Table rules and column merge — border settings, not formula content:

| Command | Write instead |
|---|---|
| `\hline` | Drop it; table borders come from `docx_create` / `table_width` border settings |
| `\cline` | Drop it; table borders come from the border settings |
| `\hrule` | Drop it; a horizontal rule is a paragraph or table border |
| `\vrule` | Drop it; a vertical rule is a table border |
| `\multicolumn` | Drop it; merging cells is `docx_edit`'s `merge_cells` |

Spacing and rules — `MML2OMML.XSL` has no `mspace` template, so this family swallows the whole formula into an empty `<m:oMath/>`:

| Command | Write instead |
|---|---|
| `\rule` | Drop it; a horizontal rule is a paragraph or table border, a fraction is `\frac`, an overline is `\overline{…}` |
| `\hspace` | Legal simple-size forms (`\hspace{W}`, `\hspace*{W}`) are **auto-converted** to NBSP + `w:spacing` before `latex2mathml` (accuracy ≤0.1pt **in Word** — `w:spacing` is a Word-only property, so LibreOffice and WPS do not reproduce it and the figure does not apply to them); unsupported forms (mu units, `plus`/`minus` stretch, malformed widths, **a zero or negative width**) are refused at layer 1. `\!` produces exactly what `\,` produces and counts in `stats["negspace_as_thin_space"]`: OMML has no negative-spacing primitive |
| `\hskip` | Legal simple-size forms (`\hskip W`) are **auto-converted** to NBSP + `w:spacing` before `latex2mathml` (≤0.1pt); unsupported forms (stretch/shrink components, malformed widths) are refused at layer 1 (`\!` yields the same as `\,`) |
| `\kern` | Legal simple-size forms (`\kern W`) are **auto-converted** to NBSP + `w:spacing` before `latex2mathml` (≤0.1pt); unsupported forms (stretch/shrink components, malformed widths) are refused at layer 1 (`\!` yields the same as `\,`) |
| `\mspace` | Drop it; that is the MathML spelling (`\mspace{1mu}`) and this chain only knows the LaTeX family — use `\qquad` (2em), `\quad` (1em), `\,` (3/18em), `\;`, `\:` or the control space (`\!` yields the same as `\,`) |
| `\enspace` | Legal simple-size form (fixed 0.5em) is **auto-converted** to NBSP + `w:spacing` before `latex2mathml` (≤0.1pt **in Word**) |
| `\medspace` | Rewritten to one NBSP before `latex2mathml`, exactly what `\:` produces — both are 4mu, and the chain keeps one product per width rather than one per spelling |
| `\thickspace` | Rewritten to one NBSP, exactly what `\;` produces — both are 5mu |
| `\negthinspace` | Rewritten to one NBSP, byte-identical to `\!`, counted in `stats["negspace_as_thin_space"]`; OMML has no negative-spacing primitive, so the marker is kept rather than inverted |
| `\negmedspace` | Same product as `\negthinspace` and `\!` — one NBSP, one increment of the same counter. The three negative widths are not told apart, because no OMML mechanism produces real tightening |
| `\negthickspace` | Same product as `\negthinspace` and `\!` — one NBSP, one increment of the same counter |
| `~` | The LaTeX non-breaking space, not a command: one NBSP on both chains. In math mode it is rewritten to a control space first, because `latex2mathml` drops a literal NBSP there; inside `\text{}` / `\textrm{}` it stays a literal NBSP, because a control space would print its own backslash into `mtext`. `\~{n}` is the tilde accent and is left alone |

`\hspace*{1em}` needs no row of its own: `_CMD_RE`'s `(\*?)` accepts the star and the name is still `hspace`, so it takes the same path.

**A zero width is refused, not approximated.** One NBSP is the narrowest unit
this chain can emit, so `\hspace{0pt}` would come out as one NBSP with
`w:spacing="0"` — a visible gap where the author asked for none. A width of `0`
or a negative one therefore takes the same refusal path as an unknown unit, and
the layer-1 message names the width as the reason (the command itself is
supported). To remove a gap, delete the command.

Boxes — no OMML structure exists:

| Command | Write instead |
|---|---|
| `\makebox` | Drop it; fixed-width content is a table, or write `\text{}` |
| `\raisebox` | Drop it; vertical shifting belongs to a sub/superscript structure |

Macros and fine layout adjustments — nothing on the Word side corresponds:

| Command | Write instead |
|---|---|
| `\renewcommand` | Drop it; `latex2mathml` does not expand it and the whole string leaks into the output, so write commands that convert |
| `\settowidth` | Drop it; it measures a LaTeX layout length and has no OMML equivalent — control width with table column widths |
| `\ignorespaces` | Drop it; spacing is controlled directly by the source text |
| `\unskip` | Drop it; it removes a LaTeX spacing node that OMML does not have |
| `\protect` | Drop it; it is a LaTeX expansion-control modifier with no counterpart |

Paragraphs — a formula fragment is not a paragraph:

| Command | Write instead |
|---|---|
| `\par` | Drop it; a new paragraph is a paragraph (`docx_edit`'s `add_paragraph`) |
| `\noindent` | Drop it; first-line indent is paragraph formatting, `first_line_indent` |

Interoperating with the surrounding prose:

| Command | Write instead |
|---|---|
| `\intertext` | Drop it; to put prose between two display lines, split into formula + paragraph + formula |
| `\shortintertext` | Drop it; same as `\intertext`, split into a formula and a paragraph |
| `\qed` | Drop it; end a proof with `\square` / `\Box`, or type the tombstone character in the body text |

**Five more names are legal or illegal depending on position, so they are not on
that list.** A name-based blacklist cannot work: the same name converts cleanly
in one place and leaks in another.

| Name | Legal only when | Illegal use |
|---|---|---|
| `\limits`, `\nolimits` | immediately after a big operator (`bigop_prefix`) | `x\nolimits` reports `\nolimits` and gives `m:t` `['x', '\nolimits']` |
| `\middle` | inside an unclosed `\left`/`\right` pair (`left_right`) | bare use reports it and raises |
| `\def`, `\newcommand` | defined **and** then referenced (`macro_use`) | defined but never used reports it and produces an **empty** formula |

The allowed forms work as expected: after a big operator, a subscripted
`\sum` with `\nolimits` converts with no report; inside a real delimited group
the `\middle` form converts with no report; `\def`+`\foo{1}` followed by `\foo` converts to
`['1']`, and so does `\newcommand`+`{`+`\x`+`}{1}` followed by `\x`. The big operators the rule
knows are exactly those in `BIG_OPERATORS` (`scripts/math_omml.py`).

Two details worth knowing before you edit a formula:

- The rule reads the text **immediately** before the command, so a later
  `\nolimits` after the subscript also trips: `\sum_{i=1}^{n}`+`\nolimits`+` a_i` is reported,
  because the character before the command is a closing brace, not an operator
  name. Write it straight after the operator, or drop it — dropping is simpler,
  **not the same thing**: `\limits` really does change the structure that comes
  out. For a big operator (`\sum` and the rest of its family) it flips `m:limLoc`
  from `subSup` to `undOvr`, stacking the limits above and below; for a function
  name (`\max`, `\lim`, `\sup`, `\inf`, `\det`, `\gcd`, `\Pr`) it swaps `m:sSub` for
  `m:limLow`. `\nolimits` is the one that matches writing nothing at all. And note
  that with no `\limits` you get `subSup` even in display mode, which is *not* what
  LaTeX display style does by habit — write `\limits` explicitly when you want the
  limits stacked above and below.
- At top level `\limits` is silently eaten (`x`+`\limits` becomes `['x']`, no leak), but inside
  `\text{}` it survives in one token with its neighbour — `\text{a\limits}` gives
  `['a\limits']` — which layer 2 cannot see. That is exactly why the name stays in
  layer 1 instead of being trusted to the output scan.

**`\label`, `\eqref` and `\ref`: know which entry point the guard is for.** In the
whole-document chain `docx_mathify` strips these three before the LaTeX is
analysed (`_mark_commands`, `scripts/docx_mathify.py:611`, runs before `_analyze`),
so they become numbering atoms and never reach the converter — layer 1 neither
sees them nor needs to. The guard is the **single-formula** defence:
`insert_formula` and a `latex` block in `docx_create` have no such pre-pass, and
there `\label` would go all the way to the converter as literal text. For numbering in
a whole document use the numbering segment or `\tag`; for a cross-reference use
`docx_crossref`.

**Six conversion boundaries worth knowing.**

1. **`\rule` and `\mspace` are refused before conversion; the other four have a pre-pass.**
   `\hspace` / `\hskip` / `\kern` / `\enspace` expand their legal simple-size
   forms to NBSP + `w:spacing` before layer 1 runs (accuracy ≤0.1pt in Word), so
   only the illegal forms (mu units, `plus`/`minus` stretch, malformed widths,
   zero or negative widths) reach the refusal table. `\rule` and `\mspace` are
   unconditionally refused: they are wrong in every position, so they stay
   name-based and need no context rule. The starred form goes through the same
   pre-pass: `_CMD_RE`'s `(\*?)` accepts the star and the name is still `hspace`.
   Left unguarded, `\rule` and `\mspace` vanish from the output without leaving
   a trace, and `\hspace` loses its space; neither is a literal command leak, so
   layer 1 is where these names are stopped.
2. **Documents already carrying the damage are caught by `docx_validate`.** The
   `omml_empty_omath` check reports one `warning` (with `count`) for every `<m:oMath>`
   that has zero children; `ok` and the exit code do not move, because Word opens these
   files and merely draws a blank where the formula should be. Same division of labour
   as `omml_latex_residue`: the converter refuses the cause, the health check inspects
   documents that already exist.
3. **A backslash glued to the previous word is missed by both layers.**
   `\text{a\zzz b}` becomes the single token `a\zzz` and `find_latex_residue` returns
   empty. Catching it would mean substring matching, and that fires on ordinary
   path content: `\text{C:\Users\me}` is a legitimate formula and must not be reported.
4. **Punctuation or a brace glued to the command hides it.** `\text{a \zzz, b}`,
   `\text{a (\zzz) b}` and `\text{where \zzz{x}}` all return an empty residue.
5. **`\limits` is inconsistent between positions.** At top level it is eaten (`x`+`\limits`
   becomes `['x']`); inside `\text{}` it leaks as `a\limits`, invisible to layer 2.
   Layer 1 keeps the name for this reason alone.
6. **A bare `\middle` gets a readable error.** `latex2mathml` raises
   `ExtraLeftOrMissingRightError` with `str(e) == ''` and empty `e.args`; layer 1
   replaces that with a message that says what to write instead.

The criterion behind layer 2 is documented in full, together with why the three
candidate rules differ — why "the whole `m:t` is a command" misses text mode,
and why "a backslash anywhere" flags every Windows path:
[formula-guide](references/formula-guide.md).

**Two kinds of failure, and the summary line tells them apart.** Every failure
`docx_mathify` records carries a kind. `latex_guard` means the source text
holds a command OMML cannot express — **fix the document**. `convert` means the
converter itself raised — **check the environment** (a missing `MML2OMML.XSL`,
a syntax error, illegal structure). Example output for each kind:

```text
$ python scripts/docx_mathify.py report.docx --out report-fixed.docx
段落 4　片段 4　编号段 0　对齐编号块 0　引用域 0　量纲串 0　失败 3（拒收 3，转换 0）　修正上下标 0　修正相量点 0
error: 3 formula(s) failed to convert
  FAIL[guard] E=mc^{2} \eqno{(3-1)} -> LaTeX 含 OMML 表达不了的控制序列（…）：\eqno。
  FAIL[guard] a=b \nonumber -> LaTeX 含 OMML 表达不了的控制序列（…）：\nonumber。
  FAIL[guard] w=0.5\textwidth -> LaTeX 含 OMML 表达不了的控制序列（…）：\textwidth。
```

```text
[with MML2OMML_XSL pointing at Z:\nowhere\MML2OMML.XSL]
段落 2　片段 2　编号段 0　对齐编号块 0　引用域 0　量纲串 0　失败 2（拒收 0，转换 2）　修正上下标 0　修正相量点 0
error: 2 formula(s) failed to convert
  FAIL[convert] x=\frac{a}{b} -> MML2OMML_XSL=Z:\nowhere\MML2OMML.XSL 不是文件
  FAIL[convert] y=\sqrt{x} -> MML2OMML_XSL=Z:\nowhere\MML2OMML.XSL 不是文件
```

`失败` is the failure count, `拒收` the rejections and `转换` the converter errors.
Both kinds exit `3` and the output document is written either way. Three rules
about that line:

- **The parenthetical appears only when there are failures.** A clean run prints
  `失败 0` and nothing more, so anything that parses the line keeps working.
- **One partial-success exit code.** Partial success is `3`, and the kind is
  carried by the `FAIL[guard]` / `FAIL[convert]` prefix on stdout and by the
  failure record — never by the process status.
- **Up to ten lines per kind on stdout**; the rest live in the file named by
  `--report`, which writes **two sections**, one per kind, because they call for
  opposite repairs:

```text
## 转换失败 · 守卫拒收（源文本里有 OMML 表达不了的命令，已保留原文）
## 转换失败 · 转换器报错（多为环境问题：缺 XSL / 语法错 / 结构非法，已保留原文）
```

**`docx_validate` reports the damage after the fact.** Its criterion is deliberately
**not** shared with the converter. The converter asks "would this produce
residue?" and can afford to be strict, because a false positive stops a run a
human is watching. Validate asks "did this document already ship residue?" while
walking a file that may have been written a year ago, so it reports and never
blocks: `ok` stays `true` and the exit code does not move. It scans `<m:t>` only,
never `<w:t>` — a backslash in body text is legitimate content (`C:\Users\me` in a
paragraph is correct) — and on a clean document it grows no key at all. The issue
it adds has this shape:

```json
{"severity": "warning", "code": "omml_latex_residue", "count": 2, "samples": ["\\zzz", "\\eqno"]}
```

`count` is the number of `m:t` runs that are wrong — the number a caller acts on —
and `samples` names the first three distinct commands, so the report says *which*
without dumping the document. Both sides split the run on whitespace and anchor
the **token**: this catches text-mode residue without flagging legitimate
path-bearing formulas. The trade-off is a false-positive class: a path fragment
that stands alone as its own word, `\text{见 \Users 目录}` → token `\Users`, is
reported. It is a warning, not a failure, and cheaper than missing text mode
altogether.

### A bare `_` or `^` left in body text

`docx_create`'s `text` field is copied into the run verbatim and never goes
through `docx_mathify`, whose plain-script tier would have produced
`w:vertAlign`. So a paragraph whose source said `(m0-qt)^(-f/q)` keeps a
literal caret and `I_xi_z` keeps a literal underscore: Word draws two ordinary
characters where a superscript and a subscript were meant. The package is
legal, every reference resolves, and no other check here notices.

`docx_validate` reports it as `bare-script-marker` — a **warning**, so `ok` and
the exit code do not move. It is a check gap, not a capability gap: the repair
deliberately never happens here, because turning `_` into a subscript
automatically would mangle `snake_case`, `BEFORE_MARKER` and every code
fragment. The fix is to rewrite the source as a `latex` block, or to split the
run and set `superscript` / `subscript` on it.

Reporting every `_` would cry wolf, so three questions must all answer "yes"
before a marker counts: it has a **base** in front of it (not whitespace, not an
opening `( [ {`, not another underscore — this keeps a regex `^abc` and a dunder
`__init__` out), the token is **not a URL**, and an underscore is **not inside
an identifier** (two or more ASCII alphanumerics on each side). `U_0`, `R_1`
and `x_1` stay in the report because a one-character side is exactly what a real
subscript looks like; identifier-shaped runs that were skipped are counted and
named at the end of `detail` rather than dropped silently. A body with none of
these characters grows no key at all.

Run it on anything you are about to deliver:

```bash
python scripts/docx_validate.py report.docx
```

## Reading equations and choosing paragraph styles

Plain `docx_read --text`, `--blocks` and `--md` calls include native Office Math (OMML) in authored order across body paragraphs, table cells, text boxes, headers and footers. Inline `m:oMath` is wrapped as `⟦…⟧`; display `m:oMathPara` uses `⟦⟦…⟧⟧`. Inside the boundaries, equations are rendered to a deterministic, readable linear notation such as `\frac{…}{…}`, `\sqrt{…}`, scripts and matrix rows. This is a text view, not a lossless serializer or guaranteed compilable LaTeX: visual choices such as fraction bars and operator limits are not encoded. Unrecognised OMML is traversed for its text instead of being discarded. Markdown tables retain ordinary cell escaping, so backslashes are doubled and pipes are escaped in raw table source.

Formula and mixed-text reading normally uses its existing path. If deeply nested equations, branches or text boxes exceed Python's recursion depth, it finishes the same text rules with an explicit work stack instead of raising a recursion error. This does not change the interpreter limit or truncate content. It applies to text reading, not XML parsing: the parser's own depth limit, the memory needed by a large result and the cost of first attempting the ordinary path on very deep input still apply.

Legacy MathType / Equation Editor OLE objects are binary and their mathematics is not decoded. At each formula-class `Equation.*`, `DSMT4*` or `MathType*` object, ordinary reads show `[legacy equation: MathType OLE]` so a reader can tell that a formula is present but unresolved. Convert such objects separately before expecting their contents. Other embedded object types do not get this placeholder. Formula-free paragraphs keep their existing text representation.

`docx_read --revisions` reports comment tracks from actual `w:comment` elements in the comments story, not merely from a retained empty comments part.

For `docx_edit style`, `insert --style` and `insert-many --style`, paragraph styles are resolved against the document's stored names and IDs, with names taking priority and ASCII case differences tolerated. For example, a package storing `w:name="Heading 1"` with style ID `Heading1` accepts `--style "Heading 1"`; the written `w:pStyle` uses the document's actual style ID. Matching is not fuzzy. When the package omits the Normal definition and marks no other paragraph style as its default, requesting `Normal` clears an explicit `w:pStyle`, allowing Word's built-in Normal fallback to apply. If the package marks another paragraph style as its default instead, requesting the missing `Normal` fails explicitly rather than silently assigning that other style. An empty style name is always rejected. An unknown style still fails, and a non-paragraph style is still rejected when a paragraph style is required.

## Editing a table cell without destroying its formatting

`set-cell` writes a *flat string* into a cell. Templates are rarely flat: one
cell often holds several runs, and only one of them carries the formatting that
makes the line readable. A template row like

```
v₀ = 12.5 m/s      ← three runs: "v" plain, "0" subscript, "= 12.5 m/s" bold
```

must not be overwritten with `cell.text = ...`. That setter is documented as
"Any existing content or revisions are replaced": it clears the cell, adds one
paragraph, adds one run, and drops every run-level property — paragraph
alignment, size, font, `vertAlign`, everything. Worse, it does so silently,
with `exit 0` and no warning, and the loss only shows up when a human opens the
file.

So `set-cell` defaults to `mode: "preserve"` and reports what it had to do:

| Situation | What happens | `mode` |
|---|---|---|
| Cell holds exactly one writable run | The run's text is replaced; its `rPr` is untouched | `preserve` |
| Cell holds several runs | The first writable run receives the text; the rest are **removed**; `vertAlign` is stripped from that run when it carries one, so the new text does not inherit a stray subscript | `preserve` + `warnings` |
| `--replace-cell` | Clear, one paragraph, one run, no formatting | `replace-cell` |

A run is *not writable* when it is a field (`w:fldChar` / `w:instrText`), a
drawing, or a picture — those are left alone rather than clobbered, because
replacing a field run breaks the field result it produced.

Read the cell before you write into it:

```bash
python scripts/docx_read.py in.docx --runs
```

which prints, per paragraph, a `mixed_format` flag and one row per run with
`text` / `vert_align` / `bold` / `italic` / `size_pt` / `font` / `is_field` /
`is_drawing`, plus a `path` such as `table[0].r0.c0` so you can find the cell in
the output. For `--runs`, the run list, `text` and `mixed_format` all come from
the same XML-order walk of visible runs, including runs inside `hyperlink`,
`fldSimple`, `ins`, `moveTo`, `smartTag` and inline content controls. Deleted
and moved-from runs (`w:del`, `w:moveFrom`) and field instruction text
(`w:instrText`) are excluded; complex-field control runs remain listed as
fields with empty text and their result runs are kept. `text` always equals
the concatenated visible run texts. `--text`, `--blocks` and `--md` follow
separate paths and may not see text hidden inside non-hyperlink wrappers.
`mixed_format: true` means "a flat string cannot express this cell"
— either pass `--replace-cell` on purpose, or rewrite the cell contents through
`python-docx` with a deep copy of the run you want to keep (see
`references/editing-traps.md`).

Table cells are inventoried once per actual cell: repeated grid references shared by a horizontal or vertical merge count once, nested tables are still visited recursively, and ordinary tables neither lose nor duplicate cells because of temporary-object reuse or garbage-collection timing.

Anything the call could not keep is reported on stderr as a `warning:` line and
in the JSON `warnings` array; `exit 0` alone does not mean the cell came out
identical.

## Batch-inserting paragraphs: `docx_edit insert-many`

`insert-many` adds several paragraphs before the same body anchor in one call:

```bash
python scripts/docx_edit.py insert-many in.docx --index 3 --texts '["First", "Second"]' -o out.docx
python scripts/docx_edit.py insert-many in.docx --index 0 --texts-file paras.json --style "Body Text" -o out.docx
```

`--texts` takes a JSON array of strings inline; `--texts-file` reads the same
JSON from a UTF-8 file (a leading BOM is tolerated). The two are mutually
exclusive and one is required. The payload must be valid JSON, a non-empty
array, and every element a string. `--style`, when given, applies to every
inserted paragraph.

Everything is checked before the document is modified: the payload, the
`--index` rule shared with `insert` (0-based body paragraphs only, table
paragraphs excluded; on a non-empty body the legal range is `[0, N-1]`, so
`index == N` is out of range rather than an append; on an empty body only `0`
is legal), and the paragraph style. A bad payload or index exits `2` with a
single `error:` line on stderr, empty stdout and nothing written. An unknown
style fails exactly as `insert` does — python-docx raises `KeyError`, not
converted into a usage error — before any paragraph is added.

Paragraphs appear in array order before the original anchor. The JSON report
has `inserted` (count), `inserted_at` (the body positions of the inserted
paragraphs, each position determined after insertion, in order) and `texts` (the inserted
paragraph texts). On an empty body all paragraphs are added from index `0`
onward.

Every string from `--texts` / `--texts-file` is checked code point by code point
against XML 1.0 before the index or style work: TAB, LF, CR and legal graphic
characters (including astral characters such as emoji) pass, while NUL and
other disallowed C0 controls, surrogates, U+FFFE and U+FFFF are refused. The
first illegal character produces an ASCII `error: --texts...` line naming its
code point and offset, exit `2`, empty stdout and no save. If an unexpected
exception happens mid-batch, newly inserted body children are rolled back.
Only `insert-many` has this validation and safety net.

### Replacing text across runs

`docx_edit replace` handles a hit spread across several runs of the same
paragraph. It joins a snapshot of `para.runs` texts, scans the original text
once from left to right for non-overlapping occurrences, attributes each hit to
the original runs it touches, and applies edits from right to left within each
run so offsets stay stable. Replacement text inherits the formatting of the
run where the hit starts; breaks and tabs in the hit are preserved, and a
replacement that contains the old text cannot consume the budget of a later
hit. The returned count is the number of occurrences in the original snapshot
(even when old and new are equal). Only direct `para.runs` participate;
hyperlink or other wrapper runs are outside this replacement path.

## Character formatting: highlight / colour / bold / italic on an anchor

`set-cell` and `replace` write text. `char-format` changes only the *appearance*
of text that is already there, and it addresses the text by content, not by
index:

```bash
python scripts/docx_edit.py char-format in.docx --find "重点" --highlight darkMagenta
python scripts/docx_edit.py char-format in.docx --find "重点" --color 00a0ff --bold -o out.docx
python scripts/docx_edit.py char-format in.docx --find "关键词" --bold --italic -o out.docx
```

**Scope is an anchor string, and every occurrence is formatted.** `--find`
matches against the text of each paragraph (body, tables, nested tables, headers
and footers) and every occurrence counts; the JSON reports `occurrences`,
`runs_changed`, `paragraphs_touched` and `paragraphs_searched` for the call.
There is no `--index`:
`docx_read --runs` numbers paragraphs across body *and* cells *and* boxes while
`doc.paragraphs` numbers body paragraphs only, so "index 7" would mean two
different paragraphs in the same tool pair. Text is also the durable selector —
an edit shifts every later position, and a shifted position still "works" while
formatting the wrong line.

**Runs are split when the anchor is only part of one**, so the characters
around it keep the formatting they had. For example, after `--find 重点` on
`本段包含重点两个字，其余不变。`, `--runs` reports three runs: `本段包含` / `重点` /
`两个字，其余不变。`, and only the middle one carries the new properties. A run
that cannot be split (it also holds a tab, a break, a field or a drawing) is
refused rather than formatted whole, because "highlight a bit more text than you
asked for" is indistinguishable from a bug at your end.

### `--highlight` values, and the ones python-docx cannot name

Legal `w:highlight` values (all 17, from `ST_HighlightColor`):

```
black blue cyan darkBlue darkCyan darkGray darkGreen darkMagenta darkRed
darkYellow green lightGray magenta none red white yellow
```

**Spelling is free, the value is not.** `darkMagenta`, `DARK_MAGENTA`,
`dark_magenta` and the python-docx member name `VIOLET` all normalize to
`darkMagenta`; `--highlight violet` exits `0` and stores
`w:highlight w:val="darkMagenta"`. The command takes the alias route:
`WD_COLOR_INDEX` has 18 members of which only 16 are legal here (`AUTO` writes
`default`, `INHERITED` writes nothing) **and it has no `darkMagenta` member**;
`VIOLET` writes that colour under a different name. The enum is read for its
`xml_value` as an alias source, never used as the gate — the 17-value list is.

The report echoes the **normalized** value both inside `applied` and at top level,
so confirming what actually landed does not require opening the XML. Alongside
the count fields, `applied` and the top-level keys both carry the normalized
`highlight` / `color` / `bold` values that were written.

`--color` takes six hex digits with or without `#` (`FF0000`, `#00a0ff`) or
`auto`; it is upper-cased on write (`#00a0ff` lands as `00A0FF`) and replaces a
theme colour on that run, because in `CT_Color` a theme attribute wins over the
RGB twin at render time.

### `--highlight none` and `--highlight inherit` are not the same thing

Both leave the page looking unhighlighted on a plain run, which is exactly why
the difference has to be stated. For a run that already carries
`w:highlight w:val="yellow"`:

| Flag | `w:rPr` after the call | Meaning |
|---|---|---|
| `--highlight none` | `<w:rPr/>` — the element is **removed** | explicitly no highlight; a style-level highlight is overridden |
| `--highlight inherit` | `<w:rPr><w:highlight w:val="yellow"/></w:rPr>` — untouched | nothing is written; whatever the style says applies |

`inherit` is the "don't touch this flag" option: it exists so one call can set
`--color` (or `--bold`) without silently clearing a highlight somebody else put
there. `none` is a deliberate removal. Both are legal *values* of `--highlight`;
neither writes a fake `w:val`.

For bold and italic the same three-state logic applies, with `w:val="0"` as the
explicit off: `--bold` writes `<w:b/>`, `--no-bold` writes
`<w:b w:val="0"/>` (for example `<w:rPr><w:b w:val="0"/><w:highlight w:val="yellow"/></w:rPr>`),
and omitting both writes nothing. Only the Latin twin `w:b` / `w:i` is written, never
`w:bCs` — a `w:bCs` that disagrees with `w:b` is its own kind of surprise.

### Refusals: `exit 2`, one line on stderr, nothing written

Every rejection below happens **before** `doc.save()`, so the input file is
byte-for-byte unchanged and stdout stays empty:

| Case | stderr |
|---|---|
| a value outside the 17 | `error: --highlight 'purple' is not a legal w:highlight value; legal: black, blue, cyan, … (any spelling, e.g. darkMagenta / DARK_MAGENTA / dark_magenta)` |
| an anchor no run carries | `error: char-format --find '不存在的字': no run in the document carries this text. Searched 8 paragraph(s) across body, tables, headers and footers (text boxes and tracked-change content are out of scope, as for every other run-level writer).` |
| no format flag at all | `error: char-format needs at least one format to set: --highlight, --color, --bold/--no-bold, --italic/--no-italic` |
| `--color` that is not hex | `error: --color 'red' is not a colour: expected 6 hex digits (FF0000 or #00a0ff) or 'auto'` |

A misspelt colour is refused rather than written verbatim: written verbatim it
would produce a document that validates, opens, and shows **no highlight at
all** — nothing to explain why. An anchor that matches nothing is refused for
the same reason `replace` is
(see [Never rewrite text through a shell string
replacement](#4-never-rewrite-text-through-a-shell-string-replacement)): a silent
zero looks like success.

### Verify by reading it back

Setting is not evidence; reading it back is. `docx_read --runs` reports
`highlight` and `color` per run, which is the pair this command writes:

```bash
python scripts/docx_edit.py char-format in.docx --find "重点" --highlight darkMagenta -o out.docx
python scripts/docx_read.py out.docx --runs
```

After the split, the run that held `重点` reports
`{"text": "重点", "highlight": "darkMagenta", "color": "00A0FF", "bold": true}`,
and its two neighbours report `null` for all three. That null-in-the-neighbours
part is the real check — it is what proves the split did not bleed formatting
into the surrounding text.

## Floating text boxes

A text box's paragraphs are not body paragraphs. They live in
`w:txbxContent`, whose only parents are `wps:txbx` (inside a DrawingML
`w:drawing`) or `v:textbox` (inside a VML `w:pict`) — never a direct child of
`w:body`. So `doc.paragraphs` does not list them, `body.iterchildren()` does not
reach them, and `Paragraph.text` stops at its own `w:r` children: **every mode
that walks body paragraphs alone reads such a document as empty**: a file whose
annotations live only in floating boxes looks blank to `--text` / `--blocks` /
`--runs` unless the reader descends into `w:txbxContent`.

All read modes cover them:

| Mode | Where the box text appears |
|---|---|
| `--text` | a separate `textboxes` key (one string per box); `body` keeps its meaning |
| `--blocks` | a `textbox` block right after the paragraph that anchors it, with `index` / `flavor` / `text` / `paragraphs` |
| `--runs` | the box's own paragraphs, each carrying `textbox: <n>` and a `path` of `body textbox[<n>]` |
| `--md` | the box text as a quoted (`>`) block |

**Body paragraphs and table cells are untouched by this.** On a document with no
boxes, the block list and `body` keep their existing shape, and every
per-paragraph run field keeps its value; the only additions are an empty
`textboxes` list and a `textbox: null` field on each `--runs` record. The
`--runs` output therefore remains a **superset** of the earlier shape, not the
same bytes.

Indices move in a document that *does* have boxes, and that is unavoidable:
a `textbox` block is inserted after its host paragraph, so every entry after the
insertion point shifts down — each box contributes its own paragraph record plus
a `textbox` block, so a later entry can move by more than one slot. It is worth
knowing before you cache an index across an edit — the block's `type` / `text` /
`style` keys are the stable part, not its position.

Points to know when you read the output:

- **One box, one entry.** Word and WPS write a box as an
  `mc:AlternateContent` holding an `mc:Choice` (DrawingML) **and** an
  `mc:Fallback` (VML) that both carry the same text. The reader takes the first
  Choice in authored order with visible content, tries Fallback only when no
  Choice is readable, and keeps the first Choice conservatively when all are
  blank. Whole `w:del` / `w:moveFrom` branches are not visible, while native
  OMML counts as content. Ordinary duplicate text is still reported once, and
  a hidden first branch no longer masks a readable Fallback. If you write your
  own traversal, collapse that pair or you will silently double every count.
  This is a deterministic text-reading rule: it does not negotiate every
  feature named by `Requires` or claim full markup-compatibility support.
- **Ordinary text branches share the rule.** A paragraph containing
  `mc:AlternateContent` enters the mixed reader, so `--text` / `--blocks` /
  `--md`, text-box text APIs and `--runs` select the same plain-text Choice or
  Fallback instead of dropping content between surrounding runs. When an
  alternative sits inside a single `w:r`, its visible text is rebuilt with the
  same mixed rule so paragraph APIs, `--runs` and the CLI agree. Reading does
  not split the run or rewrite its XML or `w:rPr`, so its formatting is kept;
  ordinary runs without alternatives retain their existing text behavior.
  `--runs` still inventories only `w:r`; native formulas contribute linear text
  to ordinary reads but are not runs. A run that directly contains native
  Office Math, including through wrapper elements, includes its linear text in
  authored order in the run inventory and paragraph text without splitting the
  run or changing its stored formatting. A direct paragraph-level equation with
  no containing `w:r` remains outside the run inventory; legacy formula OLE
  placeholders belong to ordinary paragraph text, not run text. Run inventory
  covers body paragraphs, table cells and text boxes; headers and footers are
  read as text but are not enumerated by `--runs`.
- **Formula structure fields keep their slot.** When `mc:AlternateContent`
  occupies a whole structural slot, the readable branch is placed in that slot.
  Fraction numerators and denominators, n-ary limits, delimiter content,
  matrix and equation-array cells or rows, radical degrees and similar slots do
  not append the chosen content after the parent or render it twice. This
  covers structural slots and ordinary content; it does not interpret
  alternatives inside formula property metadata such as `*Pr`, negotiate every
  `Requires` feature or claim full MCE support.
- **`index` is the box ordinal**, shared by `--blocks` and `--runs`, so the two
  modes name the same box with the same number.

`docx_footer.py` reads boxes in header/footer parts and measures their geometry;
`docx_read.py` reads box **text** in the body. Neither duplicates the other.

## Table geometry

Word resolves column widths in a way that surprises people:

- `tblLayout` absent (autofit) → each cell's `<w:tcW>` acts as a *hint*; columns
  come out proportional to it.
- `tblLayout type="fixed"` → the renderer lays out purely from
  `<w:tblGrid><w:gridCol>` and **ignores `tcW`**. A default grid makes every
  column equal no matter what you set.

`table.autofit = False` writes exactly that `fixed` layout, which is why setting
only `cell.width` silently yields equal columns. All three places have to agree:
`tblW` + `gridCol` + `tcW`, in dxa (1 cm = 566.93 dxa).

`table_width.py` keeps the three consistent. Use `report` first to see the
current state, then `sync` to derive grid widths from the cell widths, `set
--widths` to pin them explicitly, or `auto` to spread the columns over the
usable text width (`--content-width`, default 14.6 cm = A4 minus 3.17 cm
margins).

`sync` checks the table's widths instead of copying the first `tcW` it
sees. It expands every row across `gridSpan` and requires positive integer
dxa `tcW` values covering all columns; rows are combined as prefix-sum
constraints (allowing unequal widths when the rows genuinely agree).
Contradictory rows and insufficient, short or non-dxa widths are reported.
Only when **no** row has a dxa `tcW` does it fall back to `tblGrid`, which must
contain exactly the right number of positive integers. A table that cannot be
planned is skipped with `skip table N: <reason>` on stderr; other good tables
are still written and the exit is `0`. When every table is skipped nothing is
written, stdout stays empty and the exit is `1`. A width shared between
columns splits into dxa integers with the remainder distributed one twip to
the earlier columns (6001 over two columns is 3001 + 3000).

Width arguments are validated before the package is opened: `--content-width`
must be a finite positive number in cm, `--widths` values must each be finite,
positive and produce a positive integer dxa count. Bad values exit `2` with a
single error line and leave the file unchanged. `set --widths` with more values
than columns is likewise exit `2` and refuses to drop extras; too few values
still pads the last column with a warning:

```
error: table 1: --widths has 5 values but the table has 3 columns; refusing to drop the extra 2
```

## Fonts: two rules that Word enforces

`fix_fonts.py` unifies fonts across three layers at once — styles, runs, and
manual headings — and binds the CJK face to the `eastAsia` slot while
`ascii` / `hAnsi` / `cs` stay `Times New Roman`. Equation runs (`m:r` inside
`m:oMath`) get a fourth, separate pass: it rewrites `ascii` / `hAnsi` / `cs`
only, and fills `eastAsia` in solely when that attribute is missing. The reason
it has to touch the XML by hand is the two rules below. Break either one and Word opens the file
with "the file may be corrupted", not with a warning and not with a silent
reformat.

**All four layers run over five kinds of part, not just the body**:
`word/document.xml`, `word/header*.xml`, `word/footer*.xml`,
`word/footnotes.xml`, `word/endnotes.xml`. Parts are picked by member name
through one regex (the same rule `docx_validate._OMML_PARTS` uses), never by a
hard-coded `header1.xml` — how many exist is a property of the document. Every
part the regex does not match is written back **byte for byte**, which is what
makes in-place rewriting safe to reason about.

A body that will not parse still raises; a header that will not parse is
skipped with one line on stderr and a note in the closing line. The asymmetry
is deliberate: an unreadable body means the file is broken, while an unreadable
header must not make this editing tool fail on a document every other check
passed.

> Header, footer, footnote and endnote parts are ordinary parts of the package and
> often carry text and formulas. A document whose header was 楷体 and whose body
> was 宋体 would otherwise report a clean run with the header untouched, exit `0`
> and nothing on stderr; formulas inside headers would be missed the same way.

1. **Duplicate children inside `w:rPr` are illegal.** `w:rPr` is an
   `xsd:sequence` and most of its children declare `maxOccurs="1"`, so a second
   `w:rFonts` is a schema violation even though parsers happily read it. Real
   Word and WPS both show the repair prompt on a document that carries one.
   `dedupe_rpr(rpr)` collapses each name to its **last** occurrence before
   anything else runs, so later attributes win — the same precedence a lenient
   reader would have applied.
2. **`w:rFonts` must be the first child of `w:rPr`.** It opens the `CT_RPr`
   sequence. After deleting the old `rFonts`, the replacement has to go back in
   with `rpr.insert(0, rf)`; `append` parks it at the tail, which is a legal XML
   tree and an illegal `w:rPr`, and Word rejects it. That line is
   `set_fonts(rpr, ea)`.

When collecting ordinary run properties `fix_fonts` uses `_owned_runs(p)`:
it walks all descendant `w:r` elements in XML order, including runs wrapped in
`hyperlink`, `ins`, `sdt`, `smartTag`, `fldSimple`, `customXml`, `dir` or
`bdo`, but skips nested paragraphs and text-box content (`w:txbxContent`) so
the inner paragraph applies its own rule. Counts include those wrapper runs;
plain documents with only direct runs stay byte-identical in behaviour.

```
python scripts/fix_fonts.py in.docx [more.docx ...] [--heading-threshold 14]
```

Runs are dispatched by whether their paragraph is a heading, and a run with no
`w:pStyle` whose font size reaches `--heading-threshold` (default 14 pt) is
treated as a *manual* heading — that is the only way to catch a document whose
author formatted headings by hand instead of applying `Heading 1`. Formula runs
inside `m:oMath` are the exception: only `ascii` / `hAnsi` / `cs` are touched,
`eastAsia` is left alone, because OMML manages its own glyph selection and an
overwritten `eastAsia` visibly degrades the equation.

Files are rewritten in place through a temporary file and `shutil.move`, so an
interrupted run leaves the original intact. **It keeps no extra copy**: unlike
`docx_mathify --inplace` and `docx_template apply --to`, `fix_fonts` leaves no
`.bak` behind, so copy the file yourself if the original matters.

## `<w:zoom>` and its required attribute

python-docx emits `<w:zoom w:val="bestFit"/>` on save, without the
`w:percent` that `CT_Zoom` declares `use="required"`. It is well-formed XML and
invalid OOXML, so a strict validator stops with

```
Element '{...}zoom': The attribute '{...}percent' is required but missing.
```

Word tolerates it; the XSD does not, and any pipeline that validates against the
schema fails on a document this toolkit just produced.

`docx_create.py` patches this itself, right after `doc.save()`: it calls
`fix_zoom.fix_docx()`, so a document it produces already carries
`w:percent="100"` and no manual second pass is needed. Use the CLI directly for
documents that came from somewhere else — python-docx in your own script, an
older file, or a template written by another tool:

```
python scripts/fix_zoom.py in.docx [-o out.docx] [--percent 120]
```

What the script handles that a naive patch does not:

- A `<w:zoom>` that already carries `w:percent` is returned untouched. Adding a
  second `percent` would be a duplicate attribute — malformed XML, worse than
  missing. It is idempotent: a second run reports `zoom element already valid`.
- Detection is namespace-aware lxml parsing, not a regular expression: single
  or double quotes, extra whitespace, self-closing or paired tags and alternate
  namespace prefixes all work. An existing expanded `percent` (including
  Word's `bestFit` + `percent` mixed state) is left alone; missing percent is
  added under the real namespace, and foreign-namespace lookalikes are ignored.
  Malformed `settings.xml` raises; the CLI prints one error line, returns `1`
  and writes nothing. An unchanged document is returned byte-for-byte.
- Rewriting the zip reuses the original `ZipInfo` entries, so part order and
  compression survive the round trip.
- A package with no `word/settings.xml` is legal, not broken: the script reports
  `nothing to do` and exits `0` rather than inventing the part.

The pure entry point is `fix_settings_xml(xml, percent) -> tuple[str, int]`: XML
in, `(patched_xml, sites_changed)` out, no file I/O, so it can be called
directly instead of shelling out.

## Merging two documents

`merge_docs.py base.docx src.docx out.docx` appends `src` to `base` and keeps
styles, numbering, and media. Three decisions are deliberate and worth knowing
before you inspect the result:

- **Page setup comes from `base` only; `src`'s `sectPr` is dropped.** Keeping
  both would not error — Word takes the last section's geometry, so a merge of a
  document with 170 mm text width into one with 160 mm silently reflows the
  whole base document to the wrong measure.
- **Numbering is deduplicated by `w:numId` as a set union**, together with the
  `w:abstractNum` those ids depend on. If `base` has no `numbering.xml` at all,
  the part is copied wholesale plus a `[Content_Types]` override and a
  relationship entry, since those are what actually make the part reachable.
- **Styles are deduplicated by `w:styleId`**; a style that already exists in
  `base` is never overwritten, so the base document's look wins.
- **Relationships referenced by moved content are copied safely.** Before any
  output or progress message, the merger checks source relationship ids for
  missing, duplicate or dangling references, missing or external image parts,
  internal hyperlink relationships and unsupported body-referenced relationship
  types (such as OLE objects, altChunk, charts/diagrams or footnote-like parts).
  Such input is refused with one error line, exit `1`, unchanged existing output
  and no artifact. Body-referenced external hyperlinks are copied with fresh
  unique relationship ids and reported as `hyperlinks: 新增 N 个`; existing
  internal images are remapped and unchanged. An unsupported `r:*` reference in
  moved content is rejected before disk writes rather than becoming a dangling
  id. Unreferenced source hyperlink relationships are not copied. Input and
  usage errors retain their existing exit codes.

Self-checks after a merge: paragraph count equals `base × 2 + 1` (the extra
paragraph carries the page break), the `word/media/*` count is conserved, and
exactly one `sectPr` survives with every attribute equal to `base`'s. If a
merged file looks wrong, those three numbers localise the problem faster than
reading the XML.

## Exporting to PDF (additional capability)

This is not what the toolkit is for, and the frontmatter says so — it is a
delivery path for documents this toolkit *produced*, not a general converter.

It exists for one specific case: **the document contains OMML equations.** WPS
exports those with a broken text layer — the formula area becomes an image or
disappears, and the text around an equation can no longer be searched in the PDF.
Word's own exporter keeps the layer intact, so the second prerequisite is
**Windows with Microsoft Word installed**. Both conditions together, or the
script is not the right tool.

```powershell
pwsh scripts/pdf_export.ps1 -DocxPath in.docx [-PdfPath out.pdf] [-UpdateFields]
```

It drives Word COM: `Documents.Open($path, $false, $true)` — the third argument
is `ReadOnly`, so the source file is not held open and picks up no
"recently opened" state — then `ExportAsFixedFormat($pdf, 17)`, where `17` is
`wdExportFormatPDF`. Everything sits inside `try` / `finally` with
`Close($false)` (do not save) and `Quit()`, because a COM exception without the
`Quit()` leaves a zombie `WINWORD` process holding the file handle, and a locked
directory is much harder to diagnose than an error message. Pass absolute paths;
COM resolves relative ones against the process working directory, which is not
the shell's.

**By default the export is read-only.** It opens with `ReadOnly = $true`, does
not update fields, does not `Save()`, and leaves the original `.docx`
byte-for-byte unchanged. The flip side is that stale caches travel into the PDF:
a table of contents, `REF` / `PAGEREF` or `SEQ` result that was never refreshed
is exported as whatever the file currently caches.

**`-UpdateFields` refreshes and saves the source document first.** It opens the
document writable (`ReadOnly = $false`), fails early if Word still reports
`$doc.ReadOnly`, runs `$doc.Fields.Update()` on the body, then walks
`$doc.StoryRanges` and each story's `NextStoryRange` chain to update fields in
headers, footers and other stories, and calls `$doc.Save()` **in place on the
original `.docx`** before `ExportAsFixedFormat`. Saving with Word can rewrite
the OOXML serialization and metadata and changes the file's modification time;
keep a backup of anything you care about. If updating or saving throws, no
export runs and the error propagates; if the save succeeded and the later export
fails, the updated `.docx` stays updated. `finally` still closes the document,
quits Word and releases the COM objects. The `Close($false)` in `finally` does
not save again — the explicit `Save()` is what persists the update.

Do not route a document with OMML through WPS.

### Scrubbing an exported PDF

The export above keeps the text layer, but it still stamps *provenance* on the
file. `ExportAsFixedFormat($pdf, 17)` is the two-argument form, which behaves as
`IncludeDocProps=false`: `/Author` `/Title` `/Subject` `/Keywords` are **not**
written, so nothing `python-docx` put in `docProps/core.xml` reaches the PDF. What
*is* written, every time:

- **`/Creator` and `/Producer`** — both `Microsoft® Word 适用于 Microsoft 365`,
  and the same two strings again inside the XMP packet as `pdf:Producer` and
  `xmp:CreatorTool`. This names the application, not you.
- **`/CreationDate` and `/ModDate`** — local time with the offset spelled out
  (`+08'00'`), which narrows down the machine's time zone.
- **`/ID` plus `xmpMM:DocumentID` / `InstanceID`** — a fresh uuid per export, so
  two PDFs can be recognised as coming from the same export run. It also means
  an export is never byte-reproducible.

None of that affects the body text, and for an audit or a legal record you may
*want* it. So the toolkit never removes it by itself. `pdf_scrub.py` exists for
the case where the PDF leaves your hands and the provenance does not need to go
with it — and it is reachable only from the command line:

```bash
python scripts/pdf_scrub.py out.pdf --check          # report only, exit 3 if dirty
python scripts/pdf_scrub.py out.pdf --check --json   # same, machine-readable
python scripts/pdf_scrub.py out.pdf -o clean.pdf     # write elsewhere
python scripts/pdf_scrub.py out.pdf                  # scrub in place
```

It clears the Info dictionary, deletes the XMP packet, and saves with
`garbage=3, deflate=True`. Two details are not obvious and both are load-bearing:
MuPDF writes `/Info<</Producer(MuPDF x.y.z)>>` into the catalog on `save()`, so
the catalog key is nulled *before* saving and the `% Written by MuPDF` comment is
blanked in the output bytes afterwards — otherwise you trade one producer stamp
for another. And the fingerprint search runs over three encodings (raw UTF-8,
raw UTF-16BE, and the decoded hex-string form), because Word writes `/Creator`
and `/Producer` as `<FEFF…>` hex strings that a plain UTF-8 scan never matches.

Scrubbing rewrites the whole file: cross-reference table rebuilt, streams
recompressed, timestamps gone. It is not reversible, so keep the export until you
have looked at the result. It also needs PyMuPDF, which is not in
`requirements.txt` (only `pypdfium2` is) — a missing `fitz` is exit `1` with one
`error:` line, not a traceback. Nothing else in the toolkit imports this module,
no environment variable switches it on, and neither `pdf_export.ps1` nor
`docx_preview.py` calls it.

## Workflow: the checks after every save

Four checks, each guarding a failure mode that is easy to miss. The order below
runs from the highest return on effort to the most specific:

### 1. Lint after every save — highest priority

```bash
python scripts/docx_preview.py FILE.docx --lint --text
```

`--lint` alone converts to a temporary PDF (deleted afterwards), measures every
page and reports **eight** issue codes — seven of them always, and `tail-gap`
only once `--gaps` is added. (`fill_ratio` is a per-page number, not a code.)
Read the second
output line first —
`sparse_pages` non-empty means half-empty pages, and that is work left undone,
not a warning to accept:

| JSON key | Issue code (severity) | What it means, and what to do |
|---|---|---|
| `sparse_pages` | `sparse-page` (warning) | pages whose `fill_ratio` is under `--min-fill` (default `0.40`). **Non-empty = must be dealt with**: move a block, shrink a figure, remove a needless page break |
| `blank_pages` | `blank-page` (error) | a page with neither text nor an image |
| `table_split` | `table-split` (warning) | a table continues onto the next page. Heuristic, may over-report — read it as "look at this page" |
| `orphan_last` | `orphan-last` (warning) | the page's last body line holds 1–2 characters (`--max-orphan-chars`) |
| `image_over_width` | `image-over-width` (error) | the visible width of an image on the page exceeds the text block (`content_width_mm`). Width is measured after PDF transforms and active clipping, not from the unclipped placement box. Supported clipping includes convex regions and simple concave regions made from one straight-edged subpath; curves, holes, multiple subpaths, self-intersecting fills, malformed geometry or exhausted interpreter budgets fall back conservatively to the original box |
| `issues` | `content-width-unknown` (warning) | the document reports no section page width, so image widths **were not checked at all**. A degradation signal, not a defect: `image_over_width` being empty here means "not measured", not "clean" |
| `issues` | `section-margins-differ` (warning) | sections disagree on margins while the geometry is taken from section 1 only, so `head_gap_mm` / `tail_gap_mm` on later sections are measured against the wrong text-block edges |
| `gap_pages` (needs `--gaps`) | `tail-gap` (warning) | `tail_gap_mm` over `--max-tail-gap` (default `60`) |

Clip-aware width measurement runs within finite interpreter-local budgets for scan work, cached Form tokens and nested graphics state. Unusually large or deliberately constructed PDFs may therefore fall back to the original box earlier and keep a pre-existing false positive. The fallback affects only the width decision: image counts, blank-page results and other lint fields keep their original meaning. PDF-backend parsing and decompression costs are outside these budgets, which are not a process-wide CPU or memory limit.

**`exit 0` does not mean the layout is fine.** Lint findings are *output*, not
failure: `main()` prints the report and returns `0` whatever the severities were.
For example, an `orphan-last` warning still leaves the exit code at `0`. So grep
the report — `sparse_pages`, `blank_pages`, `issues` — and
never gate on the exit code. This is the same trap `docx_validate` documents from
the other side: there, `1` *is* the answer.

`fill_ratio` is a **ratio**; `--gaps` adds **absolute lengths** in millimetres.
The two answer different questions — a page can score `0.213` and still have a
small tail gap if its text starts low on the page. When the report is for a
human, quote the millimetres: `tail_gap_mm` and `head_gap_mm` are what a ruler
would say ("8.3 cm of white"), and `top_margin_mm + head_gap_mm` is checkable
against the rendered first line.

### 2. Before saying "the document has no X", cross-check with a second reader

`python-docx` walks one tree, and it silently skips the others. `paragraph.runs`
covers **direct runs only**: `w:txbxContent` (text-box content) and
`mc:AlternateContent` (compatibility wrapper) are not on that path and are
dropped without an error. A `paragraph.runs` sweep can therefore return zero
runs for a document that is full of annotations in floating boxes; a zero from
that loop measures the loop, not the file.

Cross-read the three modes instead:

```bash
python scripts/docx_read.py FILE.docx --blocks   # ordered body stream + textbox blocks
python scripts/docx_read.py FILE.docx --text     # body text + a separate textboxes list
python scripts/docx_read.py FILE.docx --runs     # per-paragraph runs, textbox: <n>
```

All three reach floating boxes — `--text` carries a `textboxes` key,
`--blocks` emits a `textbox` block, `--runs` tags each box paragraph with
`textbox: <n>`. The mechanics, the `mc:Choice` / `mc:Fallback` double-count trap
and the shared box ordinal are in [Floating text boxes](#floating-text-boxes);
read that before writing your own traversal.

The rule is one line: **"I swept it and saw nothing" is not "the document does
not contain it" — sweep it with a different tool.** A count of zero from one
reader is a measurement of that reader, not of the file.

### 3. Validate after every save

```bash
python scripts/docx_validate.py FILE.docx
```

`docx_validate` answers the structural question lint cannot: is this package
sound? It catches an **empty `<w:drawing/>`** (Word refuses to open the file),
**invalid nesting** of the content parts, dangling relationships
(`dangling-rel`), an `r:embed` / `r:id` with no relationship
(`unresolved-reference`), a style reference with no style definition
(`missing-style`), a run property carrying a value Word will not accept
(`invalid-run-property` / `nonstandard-run-property`, below), and the footer
checks: a floating footer box too narrow to hold its line
(`footer-textbox-overflow`), a footer with no PAGE field (`footer-no-page-field`), an unreadable footer
part. Cross-reference anchors add two warnings, `dangling-ref` and
`orphan-ref-bookmark`, described next.

**Cross-reference anchor warnings.** Neither changes `ok` or the exit code: the
package opens and the cached text still renders.

- `dangling-ref` — a `REF` / `PAGEREF` field instruction (from body
  `w:instrText`, including instructions nested inside `w:hyperlink`) or a
  `w:hyperlink/@w:anchor` names a bookmark that does not exist in the body. One
  aggregated issue lists every missing target in `targets`, with `count`
  (total references) and per-target REF/PAGEREF-field / hyperlink-anchor
  occurrence counts in `detail`.
- `orphan-ref-bookmark` — a bookmark named `_Ref` followed by optional digits
  (Word's caption cross-reference bookmarks) is not referenced by any `REF` /
  `PAGEREF` field or hyperlink anchor in the body. Aggregated into one issue
  with `count` (total bookmark occurrences) and `targets`. `_Toc*`,
  `_Reference` and ordinary custom bookmarks are not in this family and stay
  silent.

Both scans cover the body only — the same scope as
`docx_crossref.check_crossref_anchors`. Both use the shared
`collect_ref_field_targets` scanner: complex fields are followed as a stack of
`w:fldChar` frames, `w:instrText` contributes only to the top frame, `separate`
ends the instruction phase and `end` pops a complete frame for parsing.
Instructions split across several runs, multiple fields and nested fields are
handled independently; self-contained `w:fldSimple/@w:instr` fields are
included. Stray or unclosed fields are ignored. Relationship ids (`r:id`,
`r:embed`) are not touched by either check; they remain `unresolved-reference`'s
business.

### `invalid-run-property` and `nonstandard-run-property`

`<w:rPr>` children whose `w:val` comes from a closed value list (`w:highlight`,
`w:vertAlign`, `w:effect`, `w:u`, `w:color`) are checked against what **Word**
does with the value, not against what the schema allows. Two codes come out of
that split, and the difference is whether the file opens:

| Code | Severity | Meaning |
|---|---|---|
| `invalid-run-property` | **error** (exit `1`) | the value makes Word **refuse to open the whole package** — `文件可能已经损坏`, COM `Documents.Open` → `com_error` `0x800A1529`. Every relationship in such a file still resolves and python-docx still opens it, so no other check in the tool can see it |
| `nonstandard-run-property` | **warning** (exit `0`) | the value is outside the schema but Word **opens the file and re-interprets** it. Real, worth naming, not a rejection |

Counter-examples, one per direction:

- `w:highlight="purple"` → **the file does not open**. `invalid-run-property`.
  The same applies to `DARK_MAGENTA`, `Magenta`, `FF0000`, `darkMagento`,
  `vertAlign="SUPERSCRIPT"`, `vertAlign="Baseline"`, `effect="blink"`, and to
  `<w:highlight/>` / `<w:vertAlign/>` / `<w:effect/>` with no `w:val` at all.
- `w:u="SINGLE"` → **the file opens**, Word just re-reads it as `single`.
  `nonstandard-run-property`. `w:color="#FF0000"`, `w:color="F00"`,
  `w:color="red"`, `w:color="ZZZZZZ"` and `w:color=""` behave the same way.

**Why two tiers and not one.** This report is consumed downstream by
`docx_edit`, `docx_template` and `docx_mathify`, and `ok: false` makes them
refuse the document. Calling `w:color="red"` an error therefore rejects a file
that Word opens fine — the validator becomes the defect. The split is the whole
design point: **severity is decided by how Word actually behaves, never by the
schema**, because schema and Word disagree in *both* directions:

| Value | In the schema? | Word opens? | Verdict |
|---|---|---|---|
| `vertAlign="normal"` | **no** | **yes** (baseline, `Superscript=0 Subscript=0`, dropped on save) | accepted — no issue at all |
| `effect="ants"` | **yes** | **no** | `invalid-run-property` |

`normal` is also `docx_crossref.py`'s default spelling of "no offset", i.e. the
default value of `--vert-align`: rejecting it would reject the repository's own
output. `ants` is the opposite trap — a schema-legal value listed as legal while
Word refuses the package, which is the one outcome a validator must never
produce.

`missing-style` stays an **error** even though Word opens the file, and the
distinction is worth knowing: Word does not merely re-read an unknown style id,
it *substitutes* a different style on save, so the page is silently
re-formatted. That is content loss, not a spelling difference.

It is a **structure** check, not a layout check. A file can come back
`{"ok": true, "issues": []}` and still have three half-empty pages and an image
hanging past the right margin — that verdict belongs to `--lint`. Run both; they
do not overlap.

Read the JSON, not the exit code: `ok: false` with `issues` is this tool's normal
answer and exits `1`, while a bad input path exits `2` with one `error:` line on
stderr and empty stdout. That asymmetry is deliberate and is spelled out under
[Exit codes](#exit-codes).

### 4. Never rewrite text through a shell string replacement

`-replace` in PowerShell, and `.Replace()` on any .NET string, **return the input
unchanged when nothing matches** and report nothing. A script that logs
`saved: …` after the call proves only that the call returned. The failure can
repeat silently because nothing raises. Multi-line text, CJK, and indented blocks
break the match most easily — an invisible difference of whitespace or a soft
line break is enough.

Use a precise single-point replacement:

```bash
python scripts/docx_edit.py replace FILE.docx --find "OLD EXACT TEXT" --replace "NEW" -o OUT.docx
```

Then read the count. `docx_edit.py` reports `{"replacements": n, …}`; a
`--find` that matches nothing exits `0`, writes the output file, and claims
`"ok": true` — with `"replacements": 0`. The count
is the only signal the replacement happened, so **read the text back**: `--text`
or `--runs` on the output, and confirm the old string is gone and the new one is
present. An editor's exact-match edit or an agent's `edit` tool is equally fine;
a regex over the whole file is not.

### The sequence, in one block

| After you… | Run |
|---|---|
| saved the document (any writer) | `docx_preview.py FILE.docx --lint --text` — `sparse_pages` empty, `issues` reviewed |
| suspect something is missing | `docx_read.py` with all three of `--blocks` / `--text` / `--runs` |
| changed structure (tables, images, footers, cross-references) | `docx_validate.py FILE.docx` — `ok: true` |
| replaced or inserted text | `docx_read.py --text` and read the passage back |
| are about to hand the file over | all of the above, plus one look at the page PNGs (`--pages DIR --dpi 150`) |

## Rendering and linting the layout

`docx_preview.py` answers the question the rest of the toolkit cannot: **does
page 4 look right?** It renders the document through a headless LibreOffice,
writes a PDF and one PNG per page, and reports what it sees about the page fill.
No Word, no COM, no Office licence:

> **LibreOffice is not Word at delivery time.** The same `.docx` breaks lines at
> different words, fills a page differently, and can even change page count
> between the two renderers. **Judge the delivered layout from the
> `pdf_export.ps1` PDF** — page breaks, page count, fill — and use preview to
> look at layout fast and to run the structural lint, which measures geometry
> instead of trusting a renderer.
>
> **And it does not see `m:sty` at all.** LibreOffice ignores the upright
> marker, so an italic `max` and an upright `max` rasterise to the *same pixels*
> through preview. Through `pdf_export.ps1` the same pair renders differently.
> Equation glyph shape — upright letters, integral size, delimiter height — is
> settled only on the Word-exported PDF; preview tells you an equation exists,
> sits in the right paragraph, and was not promoted to a display equation. The
> per-feature notes are in [formula-guide](references/formula-guide.md).
>
> **A scanned book's printed page number is not the PDF page index.** Front matter
> carries its own numbering, so book page 137 can be PDF page 149 — find the
> formula by its equation number or the heading around it, never by offsetting the
> printed number.
>
> **A scanned book's printed page number is not the PDF page index.** Front matter
> carries its own numbering, so book page 137 can be PDF page 149 — find the
> formula by its equation number or the heading around it, never by offsetting the
> printed number.

```bash
# all three capabilities in one conversion
python scripts/docx_preview.py in.docx --pdf out.pdf --pages png/ --lint --json
# a quick look: page images only, any DPI
python scripts/docx_preview.py in.docx --pages png/ --dpi 150
# machine-readable layout report, no files kept
python scripts/docx_preview.py in.docx --lint --json
```

| Flag | Effect |
|---|---|
| `--pdf OUT.pdf` | write the converted PDF here (default: a temporary file, deleted afterwards). Naming the input document itself or any alias of it — relative/absolute spelling, case variant, symlink, junction or hard link — is refused before conversion and again before moving the result into place: exit `2`, one `error:` line on stderr, empty stdout and no write. A normal different path is unchanged |
| `--pages DIR` | one `page-%03d.png` per page into `DIR`, at `--dpi` (default 110) |
| `--lint` | report the layout: fill ratio, half-empty pages, blank pages, oversized images, split tables, orphaned last lines |
| `--min-fill RATIO` | pages below this share of ink are "sparse" (default `0.40`) |
| `--max-orphan-chars N` | a page's last line of at most N characters is an orphan (default `2`) |
| `--gaps` | also report absolute white space in mm: `text_bottom_mm`, `tail_gap_mm`, `head_gap_mm`, `top_margin_mm`, plus `next_page_lead` and `gap_pages` |
| `--max-tail-gap MM` | a page whose body ink stops more than this above the text block's bottom is a `gap_page` (default `60`) |
| `--skip-last-page-gap` | do **not** report the final page's tail white. Off by default: whether an ending page counts as "half empty" is a judgement, not a measurement |
| `--no-header-band` | count running headers as body ink (legacy behaviour). Only for reproducing an older report |
| `--timeout SECONDS` | soffice conversion timeout (default `180`) |
| `--json` / `--text` | one JSON object, or human-readable lines (the default) |

The three capabilities compose: pass all of them and one conversion produces
everything. At least one is required. The `--lint` report carries **eight issue
codes** — seven always, plus `tail-gap` once `--gaps` is added — alongside a
per-page `fill_ratio` number. The codes: `sparse_pages`, `blank_pages`,
`image_over_width` (an image wider than the text block), `table_split` (a table
that continues onto the next page), `orphan_last` (a single character alone on
the last line), `content-width-unknown` (no page width in the document, so image
widths were not checked at all), `section-margins-differ` (sections disagree
on margins, so geometry from section 1 stands in for the rest), and `tail-gap`.
`table_split` is
a **heuristic and may over-report**: it matches
table geometry across a page boundary, so a table that merely ends near a page
break can be flagged. Read it as "look at this page", not "this is broken".
`content-width-unknown` and `section-margins-differ` are the two **degradation**
codes: they do not describe the layout, they say a measurement was skipped or
approximated. A clean report from a document that emitted either one is a weaker
statement than the same report without them.

### What counts as body ink (and why the header is not)

`--gaps` answers "how much blank paper is at the bottom of this page" — the number
a person measures with a ruler when they say *8.3 cm of white*. Two bands are
removed first, or the answer is meaningless:

- **footer**: a block starting below `0.88 × page height` is a page number, not body;
- **header**: a block ending above the **text-block top** is a running header.

The header cut is anchored on the document's own top margin, not on a fixed
fraction of the page height. A fraction-based cut would silently delete the
first line of every tightly-margined document.

The numbers reconcile, and that is how you check them rather than trust them:

```
top_margin_mm + head_gap_mm == y of the first body line, in mm
```

When no top margin is available the header cut is skipped rather than guessed.
The asymmetry is deliberate: an escaped header shows up as a *negative*
`head_gap_mm` a reader will notice, while a body line deleted by a guessed cut is
invisible in the report.


Requirements differ from the rest of the toolkit: `docx_preview.py` needs
`soffice` on `PATH` (or in a standard LibreOffice location) and PyMuPDF for the
PNG and lint halves. Either one missing is exit `1` with one `error:` line — an
environment that cannot do the job, not a bad argument. `fitz` is imported inside
a function, never at module level, so importing the module never needs PyMuPDF.

> **Manual `soffice` calls need `-Wait`.** If you drive the converter yourself
> instead of through this script, `Start-Process soffice --headless --convert-to
> pdf …` **without `-Wait`** returns immediately: the exit code is empty, the PDF
> has not been written yet, and the next line of your script reads a file that
> does not exist. Add `-Wait`, or use `& soffice …` and let the shell wait.
> `docx_preview.py` does not have this problem because it calls `subprocess.run`,
> which blocks until the child exits.

## Library modules

**`_bootstrap.py` and `docx_input.py` are the two pure libraries**: no `__main__`, no argparse. `_bootstrap.py` is imported
by every other script before argument parsing. The seven modules below also exist
to be imported — six ship a one-line `__main__` self-description and
`fix_phasor_dot` ships a self-check, so all seven answer a bare run without doing
any work. Scripts reach them all by bare name, which works because every script
bootstraps its own directory onto `sys.path` (see [Conventions](#conventions)).
**Your own script needs that bootstrap once** — a bare `from math_omml import …`
outside `scripts/` is a `ModuleNotFoundError`, not a typo; see
[Importing the scripts from your own code](#importing-the-scripts-from-your-own-code).

| Module | What it provides |
|---|---|
| `linear_to_latex.py` | `find_math_spans` / `atoms_to_linear` / `linear_to_latex` / `repair_merged_scripts`, plus the `UNITS` whitelist |
| `math_omml.py` | `latex_to_omml_safe` (convert + phasor-dot repair + self-check — the entry point to use) / `latex_to_omml_lxml` / `latex_to_omml_string` / `assert_legal` / `apply_math_font` / `find_xslt` |
| `fix_phasor_dot.py` | `fix_phasor_dots(omml) -> int`; `python scripts/fix_phasor_dot.py` runs its self-check |
| `docx_pack.py` | `unpack` / `pack` — the round-trip described under [Working on an unpacked document](#working-on-an-unpacked-document) |
| `docx_utils.py` | `wtag` / `register_all` / `insert_ordered` / `fix_child_order` / `cm_to_dxa` / `FONT_TNR`, `FONT_HEITI`, `FONT_SONG` |
| `encoding.py` | `_fix_stdio()` / `harden_stream()` — UTF-8 stdio on Windows, with a verification step and a `TextIOWrapper` fallback; `STDIO_MODE` / `STDIO_MODES` report the branch that ran |
| `minidom_compat.py` | `defusedxml.minidom` with a stdlib fallback |

`docx_input.py` is the standard-library-only input-guard leaf: `InputError` and `_check_input(path)` preserve the three input diagnostics, and `docx_read` re-exports both. Lightweight CLIs import this leaf rather than loading `python-docx` on their import-only and help paths.

`docx_common.py` deliberately is **not** in that table: it has a real argparse
surface (`--api` prints the helpers it exports), so it counts as a CLI.

`minidom_compat` matters more than it looks. `defusedxml` hardens XML parsing
against entity expansion, but a bundled interpreter — the DSH runtime, a portable
Python, a slim container — often has no third-party packages at all, and then
every script that touches docx XML dies at *import* time. The module installs a
stand-in built on `xml.dom.minidom` when the real package is missing, so call
sites stay identical; parsing is simply unhardened, which is an acceptable
trade for documents this toolkit wrote itself.

`_bootstrap.py` is the single entry that wires all of this up, and **the first
line of every new script is `import _bootstrap`** — one import covers `sys.path`
self-location, the minidom fallback, and the UTF-8 stdio switch. `encoding.py`
is the concrete implementation of that last part; import it directly only when
you genuinely want the stdio fix without the rest.

## Reference notes

The body of this file covers the decisions. Detailed notes — recipes, trap
lists, schema quotes — live in `references/`, loaded only when you need it.

| File | Read it when |
|---|---|
| `references/formula-guide.md` | writing formula-chain production code, calling `_add_mixed`, debugging Word's "file may be corrupted", handling `%` / `℃` / `～` / absolute-value / compound-unit source traps, and deciding what each renderer can actually verify (LibreOffice ignores `m:sty`; judge delivery from the `pdf_export.ps1` PDF) |
| `references/table-geometry.md` | column widths not taking effect, deciding between `set` and `sync`, `<w:zoom>` missing `w:percent`, keeping a table on one page (`keep_together`), sizing an image by `width_frac` |
| `references/font-scheme.md` | mixed CJK/Latin font conventions, `w:rPr` ordering and dedupe, what `--heading-threshold` means, why Heading/Title/Subtitle come out black and how to colour one deliberately |
| `references/merge-and-export.md` | after merging: page area / numbering / images wrong; Word COM export details; multi-page PDF via PIL; driving `soffice` by hand (`-Wait`, `docx_preview.py`) |
| `references/revisions-and-comments.md` | OOXML representation of comments and tracked changes, and the CLI semantics |
| `references/editing-traps.md` | editing an existing document and the result came out silently wrong: `cell.text =` flattening a multi-run cell, a stray `vertAlign` subscripts a whole line, `inline_shapes` index drift, `empty-drawing` that Word refuses to open, `PermissionError` from an open WPS/Word file, cp936 mojibake in console output, and a package that still names the writer that made it |
| `references/toc.md` | building a static TOC: the two-pass recipe (`--page-probe` first, then write entries), tab stops and dot leaders, the full trap list, the five page-number footer templates (`zh` / `custom` placeholders) |

## Layout

```
scripts/     flat, imported by bare module name — 30 .py + 1 .ps1 = 31 files (28 CLIs, 2 pure libraries)
references/  longer how-to notes, loaded on demand — 7 files
tools/       Word COM acceptance helper; --page-probe lives here, in word_accept.py
```

## Where a write lands, and what protects it

Three different things are true of different scripts, and the difference matters
because it decides whether a mistake costs you the original.

**`-o` defaults to overwriting the input.** Every editing CLI takes `-o` /
`--output`, and leaving it off means "write back over the file you gave me":
`docx_edit` (all eleven subcommands), `docx_section`, `docx_crossref`,
`docx_toc`, `docx_comments`, `docx_revisions`. The help text says so — `output
path (default: overwrite input)` or `(default: overwrite)` — and it is the
reason to pass `-o` explicitly whenever a human may have the file open in Word
or WPS (see [`references/editing-traps.md`](references/editing-traps.md)).

Two writers take the output as a **positional** argument with no default —
`docx_create` (`spec.json out.docx`) and `merge_docs` (`out.docx`) — because a
document that overwrites something by omission is never what you wanted. Both
serialise straight to that path; neither keeps a copy of anything it replaced.

**Rewriting is atomic or backed up — and the two are not the same guarantee.**

| Script | Mechanism | Leaves a `.bak`? |
|---|---|---|
| `docx_edit`, `docx_section`, `docx_crossref`, `docx_toc`, `docx_comments`, `docx_revisions` | `doc.save(out)` directly — python-docx serialises over the target | no |
| `docx_template apply --to`, `fix_fonts`, `fix_zoom` | temp file → `shutil.move` / `Path.replace`, so an interrupted run leaves the original byte-intact | `apply --to` writes `<file>.bak`; `fix_fonts` / `fix_zoom` **do not** |
| `docx_mathify --inplace` | `doc.save()` then the original is renamed to `<name>.bak.docx` | yes, `.bak.docx` |
| `merge_docs` | builds the merged package in memory and writes it straight to the positional `out` | no |

`fix_zoom` is the odd one among the atomic writers: it takes `-o` (default
"patch in place"), so you can send the result somewhere else — but the swap is
still temp-file-then-replace, and it still keeps no copy of the input.
`fix_fonts` takes **no** output argument at all: it rewrites each file you name.
Both are crash-safe (the swap is atomic) but not mistake-safe — a wrong flag
still ends with a rewritten file and no second copy, which is why the docs say
to copy the file yourself when the original matters.

The `.bak` from `apply --to` and `--inplace` is a one-deep backup — running
twice does not produce `.bak.1`, it overwrites the earlier backup.

**An unpacked directory is a different target.** `table_width.py` and
`insert_formula.py` take an extracted directory, not a `.docx`, and edit the XML
parts in place; you repack afterwards. Passing one of them a `.docx` is a usage
error, not a silent conversion. See [Working on an unpacked
document](#working-on-an-unpacked-document).

## Writer fingerprints in a delivered file

A document built with bare `python-docx` carries its template's signature.
`python-docx` copies its template's `docProps/core.xml` and `docProps/app.xml`
verbatim and adds nothing, so every file carries the same signature:

| Where | What the template leaves |
|---|---|
| `core.xml` | `creator` = `python-docx`, description "generated by python-docx", an empty `<dc:title/>`, `2013-12-23T23:15:00Z` for both timestamps |
| `app.xml` | `Application` = `Microsoft Macintosh Word`, `AppVersion` = `14.0000`, and `Words` / `Characters` / `Lines` / `Paragraphs` / `CharactersWithSpaces` all `0` |
| `docProps/thumbnail.jpeg` | the template thumbnail plus its relationship in `_rels/.rels` |
| the package | `word/stylesWithEffects.xml`, a `customXml` store, four template rsids, a `<w:zoom w:val="bestFit"/>` that carries no `w:percent` |

A `0` under `Words` in a file full of text is misleading: absent means "not
known", `0` reads as "measured, and empty". Word rewrites those counts on every
save, so the zeros stand out, just as the `python-docx` creator and
`stylesWithEffects` do — Word writes neither in a document it saves. The `bestFit`
Word writes carries a `w:percent` of its own; the missing attribute, not the
value, is the fingerprint.

**Every writer cleans up after itself, and you do not have to call anything.**
`docx_utils.finalize_output()` is invoked right after each save — the ten
`doc.save()` sites and the four zip-rebuilding writers. It scrubs the metadata
family in place and swallows its own failures (they come back as
`{"scrubbed": false, "error": ...}`), because at that point the document on disk is
already the deliverable and a cleanup problem must not turn a successful write into
a failed run. `docx_create` goes one step further with `detemplate=True`: a
document this skill just built has no author yet, so it also drops
`stylesWithEffects`, the `customXml` store, the template rsids and the
percent-less `bestFit` zoom. The editing CLIs deliberately do **not** — removing a
part from a file somebody is already working on is a different decision.

The structural pass drops only template leftovers: parts the pass does not touch
stay as they were, zip entry order and compression are preserved, and the text and
tables are identical. `docx_validate` returns `{"ok": true}` whether or not the
fingerprints are present — they are a delivery concern, not a well-formedness one
— and adds one `metadata-fingerprint` **warning** that lists the markers it found.

To check one by hand, or to write your own name into an inherited file, use the
CLI rather than a Python session:

```bash
# read-only: does this file carry either fingerprint family?  exit 3 if it does
python scripts/docx_edit.py meta inherited.docx --check

# write author + title, leaving the structural parts alone
python scripts/docx_edit.py meta inherited.docx --author "Zhang San" --title "Report"

# deliverable: drop the structural leftovers too, into a second file
python scripts/docx_edit.py meta inherited.docx --detemplate -o out.docx
```

`--check` writes nothing and answers as one line per field, or as JSON with
`--json`; it exits `0` when both marker lists are empty and `3` when any marker is
left — the same "it produced a report, and the report found something" code the
rest of this toolkit uses. Without `--check` the subcommand scrubs, and
`--author` is worth using on a deliverable: Word's own `creator` is empty and its
`lastModifiedBy` is whichever account was logged in, so leaving both unfilled
produces a file that looks more anonymous than a real Word document, not less.
Inventing a name is worse — it reads like a person signed it, which is exactly
what a reviewer is checking for.

Three environment variables, all optional:

| Variable | Effect |
|---|---|
| `DOCX_META_SCRUB=off` (`0` / `no` / `false`, case-insensitive) | skips the metadata pass and writes **not one byte**; a byte comparison stays meaningful |
| `DOCX_DETEMPLATE=off` | skips the structural pass on `docx_create`; it never turns one on by itself |
| `DOCX_META_NOW=YYYY-MM-DDTHH:MM:SSZ` | pins `created` / `modified`, which is what makes an output reproducible; a malformed value is ignored rather than failing the write |

Two things `detemplate_structure` refuses, and reports instead of doing: a part that
is still referenced by an `r:id` / `r:embed` / `r:link` (it raises rather than
leaving a dangling relationship), and a `customXml` store that is bound by a content
control or holds real `<b:Source>` bibliography entries (`custom-xml-kept:data` /
`:referenced`). Deleting either would erase user data while every relationship
still looked clean.

`docx_validate` is still the thing to run before handing a file over, but read the
warning as what it is: the metadata pass runs in this toolkit, so a warning means the
file came from somewhere else — or `DOCX_META_SCRUB` was off.

## What `{"ok": true}` covers — and what it does not

`docx_validate` answers one question: **is this a well-formed, internally
consistent Word package?** A `{"ok": true, "issues": []}` means the parts are
present, the relationships resolve, the XML matches the schema's element order,
no `<w:drawing/>` is empty, and python-docx can open it. That is worth knowing,
and it is not the same as "this document looks right".

**It is legal XML, not healthy layout.** Either of these can come back
`{"ok": true, "issues": []}`:

- a table wider than the text block — it overflows the margins and Word draws it
  off the page, while nothing in the package is malformed;
- a **floating-textbox footer** whose box is too narrow for its line — the page
  number is clipped the moment it reaches two digits, and again every part is valid.

So a passing `docx_validate` is a necessary condition, not a delivery check. Ask
the layout-aware commands separately:

| Question | Command |
|---|---|
| Do the columns add up to something the page can hold? | `table_width.py check --page-width 16` (`exit 1` on overflow) |
| Is the footer clip-safe, and does it carry a PAGE field? | `docx_footer.py check` |
| Where is the ink on each page, and how much of the page is empty? | `docx_preview.py --lint --gaps` |
| Do cross-reference anchors all resolve? | `docx_crossref.py list` / `check_crossref_anchors` |

The rule of thumb: **`docx_validate` reads the package, these read the page.**
Run `docx_validate` before handing a file over; run the layout checks before
believing it is finished.

### `docx_footer check`: the width is an estimate, in both directions

`page_number_width_pt` is not a measurement. No `hmtx` is read and no layout
engine is invoked, so the width is computed from a declared character model —
full-width 1.0 em, ASCII digits/letters 0.5 em, space 0.25 em, other printable
half-width 0.3 em — at the footer's own font size. The `estimate_model` field in
the report states which model ran, so a number can be explained rather than
trusted.

**The error goes both ways**, which matters because a reader will treat
`overflow: false` as "measured, and it fits":

| case | model error | effect |
|---|---|---|
| CJK at the box's limit | underestimates the width | a box that passes the check can still clip on paper |
| Roman numerals | overestimates the width | a narrow box whose text actually fits is reported as an error |

So treat the verdict as **reliable at the extremes and unreliable at the
boundary**: a box far too narrow for its contents is a real finding, while a box
within a few points of the estimate should be confirmed by rendering one page
(`docx_preview.py --pages`). The `usable_width_pt` (box minus insets) is
included for exactly that comparison.

One more thing the numbers do not say: whether the text box is *floating*. A
floating box does not re-flow and does not push its neighbours, so clipping there
is content loss; an inline box would wrap instead. `shape: "floating-textbox"` in
the report is what makes the difference explicit.

## Updating fields: `Fields.Update()` renumbers SEQ too

When a document comes back from Word with stale cross-references, the reflex is
`doc.Fields.Update()`. That is a **document-wide, ordered** recalculation, not a
refresh of one thing: it walks every field in body order and rewrites each
result — `SEQ` counters included. A global update can therefore *change*
numbering that was already correct (if two caption families were interleaved by
hand, a full update can swap 表 3 and 表 4), and it also drops any field result
that was hand-formatted where the
instruction does not pin the format (`\* MERGEFORMAT`; see the superscript table
above).

What to do instead, by intent:

| Goal | Use |
|---|---|
| Refresh the table of contents only | `doc.TablesOfContents(i).Update()` |
| Refresh one field | `doc.Fields(i).Update()` |
| Refresh a page-number or TOC field after a repagination | update that field, not the collection |
| Inspect without recalculating anything | `tools/word_accept.py --no-update-fields` |
| Nothing at all (fields written with cached results) | do nothing — open the document |

`word_accept.py` exposes `--no-update-fields` for exactly the last two rows: a
probe that must observe what the file says, not what Word would make of it.

## Exit codes

| Code | Meaning |
|---|---|
| `0` | success |
| `1` | expected failure — a marker that did not match, an unknown or duplicate bookmark name, "the document does not contain what you asked for", a runtime exception, a formula whose content cannot be converted (an unsupported control sequence, a `latex2mathml` syntax error, illegal OMML structure, an XSL application failure) |
| `2` | usage error — argparse, an unknown key or unknown block type in a spec, more `--widths` values than columns, a `--pages` count that does not match the entry count, mutually exclusive flags passed together (including `width_frac` with `width_mm`), an `--index` / `--insert-at` outside the legal range (or negative), an input path that is missing, a directory, or not a Word package, an `image` block whose `path` points at nothing on disk or is not a string — and, for `insert_formula`, an unusable conversion environment: `latex2mathml` missing, or `MML2OMML_XSL` naming a file that does not exist or is not valid XSLT |
| `3` | the document was written, but at least one formula did not convert — `docx_create` (a `latex` block, listed in `formula_failures`), `docx_mathify`, and `docx_template apply --fix-formulas`, which passes mathify's code through |

A usage error is a **refusal, not a repair**: it is decided before anything is read
or written, the input file is byte-for-byte untouched, the message is one
`error: …` line on stderr, and stdout stays empty.

`insert_formula` is where the `1` / `2` line is drawn by **content versus
environment**: a formula the converter cannot express is `1` although every
argument was legal, while an unusable conversion environment is `2`. Each side is
spelled out with examples in that script's own section, and the `2` side keeps
the one-line `error:` promise stated here.

The input-path clause in row `2` is scoped to the CLIs that open a document, and it
is not a claim that the whole tree answers the same way: `docx_validate` is the
deliberate exception, because "this package is broken" is its *answer* rather than
a misuse of the tool — it prints `{"ok": false, …}` on stdout and exits `1`, so
read its JSON, not its exit code. Every other failure that a document-reading CLI
reports as `1` (a marker that did not match, a bookmark that is not there) happens
*after* the path was accepted, which is exactly the line row `2` draws.

`docx_mathify` returning `3` is deliberate: the output file is valid and mostly
converted, but at least one equation is still linear text. Check the exit code if
you are delivering the result. "Missing XSL" does not always mean `3` — a
document whose spans are all degradable (text runs, text scripts) never touches
the XSL and still exits `0`.

`docx_create` reuses `3` for a `latex` block that did not convert, and it is the
one payload in the toolkit where `"ok": false` still means a file exists:
`output` is non-null there and names the document that was written. Judge it by
`output`, not by `ok`.

`docx_read` is the sharpest case of the stdout rule, because *every* one of its
success modes writes JSON: on a missing file, a directory, a non-ZIP, or a ZIP
that is not a Word package it exits `2` with one line on stderr and **nothing at
all on stdout**. Relaying the failure through stdout as JSON would make every
`json.loads(stdout)` caller read a failure as a success. "The document is real but
has a problem" is `docx_validate`'s job and exits `1` instead.

## Conventions

- Every script bootstraps its own directory onto `sys.path`, so it runs from any
  working directory — `python scripts/x.py` and `python x.py` both work. Your own
  script needs the same line once; see
  [Importing the scripts from your own code](#importing-the-scripts-from-your-own-code).
- Machine-readable scripts write JSON to stdout; human-facing ones write prose.
  Diagnostics and errors always go to stderr.
- Exit code reflects the outcome; check it before parsing.
- Files are read and written as UTF-8 explicitly. On Windows `_bootstrap` →
  `encoding._fix_stdio()` puts stdout and stderr on UTF-8 **and verifies it**:
  `reconfigure(encoding="utf-8", errors="backslashreplace")`, then a
  codec-normalised re-read of `stream.encoding` and of `errors` (a stream still
  on `replace` / `ignore` counts as not done), and only when that check fails an
  `io.TextIOWrapper(stream.buffer, …)` rebind. Non-Windows is left exactly as it
  was — PEP 538/540 already lift the C locale there. `encoding.STDIO_MODE` and
  `STDIO_MODES` say which branch ran; read them first when someone reports
  mojibake, because they separate "the switch worked" from "it never ran".
- **The bytes are UTF-8; the display is not this toolkit's call.** A reader that
  decodes those bytes as GBK/cp936 — a Windows PowerShell 5.1 pipeline, a
  `chcp 936` console, a parent `subprocess(text=True)` with no `encoding=` —
  shows mojibake from a perfectly correct stream, and the fix belongs on that
  side (`[Console]::OutputEncoding`, `encoding="utf-8"`). This skill guarantees
  the bytes, not every terminal.
- `requirements.txt` is pure ASCII on purpose — pip reads it with the system
  locale encoding, and a stray em dash breaks the install on a CJK Windows.

## Hard rules

- Formulas in reports and formal documents go through LaTeX→OMML. Only
  `H₂O`-level sub/superscripts use a `vertAlign` run instead.
- **Every LaTeX literal in your own code is a raw string** — `r"\frac{1}{2}"`,
  never `"\frac{1}{2}"`. `\f` `\t` `\n` `\b` `\v` `\r` are control characters;
  32 common commands lose their backslash that way and five of the seven escape
  classes then convert **silently** into a wrong formula instead of raising.
  In JSON the backslash is doubled: `"latex": "\\frac{a}{b} = c"`.
- Every script runs under `python -X utf8`. On Windows `_bootstrap` already
  hardens stdio (see [Conventions](#conventions)) — do not add a second
  `reconfigure()`. If `encoding.STDIO_MODE` still reads `untouched` on Windows,
  the stream had no `.buffer` to rebind; that is a caller's stream, not this
  toolkit's.
- Back up before an in-place rewrite. `docx_mathify --inplace` writes
  `<name>.bak.docx` and `docx_template.py apply --to` without `-o` writes
  `<file>.bak`; `fix_fonts.py`, `fix_zoom.py`, and `merge_docs.py` keep no copy,
  so copy the file yourself when the original matters.
- Only `docx_template.py apply -o` needs node (docx-js skeleton). When the chain
  is broken, use `apply --to` instead.
- **Never write into a template cell through `cell.text =`.** It clears the cell
  and drops every run-level property. Use `docx_edit.py set-cell` (default
  `preserve`), and read `docx_read.py --runs` first when the cell may hold more
  than one run.
- **`exit 0` is not evidence the document is right.** Read the output back —
  `docx_read.py --runs` for a filled template, `docx_validate.py` before
  handing anything over — and open it in a real renderer at least once. See
  [`references/editing-traps.md`](references/editing-traps.md) for failure modes
  that stay silent while every check passes.
