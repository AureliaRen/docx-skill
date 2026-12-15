# docx

> **This repository is the authoritative, always-current source:**
> <https://github.com/AureliaRen/docx-skill>. A copy found elsewhere on disk is
> a snapshot and may lag behind — check the repository (and its releases) before
> concluding a feature is missing.

Create, read, edit, validate, and rewrite Word documents from the command line.

A skill for agents and humans alike: small, single-purpose Python CLIs that each
do one thing to a `.docx` and print JSON. No Office installation required for the
core operations — only `python-docx` and `lxml`.

> Chinese version: [README.zh-CN.md](README.zh-CN.md) — the same sections in the
> same order, kept at the same level of detail. English is the published edition;
> script names, flags, and XML element names stay untranslated in both.

## Why another docx toolkit

Most document automation either hides the XML completely (and then can't express
what you need) or drops you into raw OOXML with no guard rails. This one sits in
between: each script is a narrow, testable operation with an argparse surface
you can call from a shell, a Makefile, or an agent.

Two things it does that are hard to find elsewhere:

- **Native Office Math from LaTeX.** Converts equations into real OMML —
  editable in Word, not an image and not a text approximation. Works in bulk
  across a whole document, or one equation at a time.
- **Table widths that actually stick.** Explains and fixes the
  `tblLayout` / `gridCol` / `tcW` interaction that makes column widths appear to
  be ignored.

And two more, added after an audit against a real 20-page thesis:

- **Real Word auto-numbering.** Writes `<w:abstractNum>` / `<w:num>` / `<w:numPr>`
  instead of applying the numeral-less `List Number` style, so `[1] … [14]`
  actually renders.
- **Cross-references that survive.** `SEQ` caption counters plus `REF` pointers
  with cached results, so `如图3所示` is correct the moment the file opens — and
  `renumber` puts it right again after an edit shifts the numbering.

### Beyond the basics

The hard cases above are not the only ones that usually end with "so I opened Word
and clicked". Six more capabilities cover the rest — five repairs, plus one export
path:

- **`fix_fonts`** — font normalisation that survives CJK mixing. Two rules on
  `w:rPr` are non-negotiable: each of its child elements may appear at most once,
  and `w:rFonts` must be the first child. East Asian faces bind to the `eastAsia`
  slot, not `ascii`, or Word substitutes without telling you. Run traversal is
owned: it also reaches runs wrapped in hyperlinks, tracked insertions, content
controls and simple fields, while leaving nested paragraphs and text boxes to
their own paragraph pass.
- **`merge_docs`** — appending one document to another, with three rulings worth
  knowing before you inspect the result: page setup comes from `base` and `src`'s
  `sectPr` is dropped; `numbering` is unioned by `w:numId`; `styles` are unioned
  by `w:styleId` and a style `base` already has is never overwritten. Moved
  content's relationships are validated before anything is written; supported
  external hyperlinks are copied with fresh ids, and unsupported references are
  refused without touching an existing output.
- **`fix_zoom`** — python-docx writes `<w:zoom w:val="bestFit"/>` with no
  `w:percent`; a strict XSD validator rejects that and Word's zoom control opens
  blank. `docx_create` already patches its own output, so the CLI is for
  documents from elsewhere. It now patches only the real namespace with a
  namespace-aware XML parse, respects alternate prefixes and existing `percent`
  values, and leaves malformed input untouched with a clear error.
- **`minidom_compat` + `_bootstrap`** — `defusedxml` hardens XML parsing but is
  absent from most bundled interpreters, and then every script dies at *import*
  time. `minidom_compat` supplies a stdlib stand-in; `_bootstrap` is the single
  line that wires `sys.path`, that fallback, and UTF-8 stdio together.
- **`encoding`** — puts stdout and stderr on UTF-8 on Windows, where the default
  console codec mangles CJK output, and then **checks its own work**:
  `reconfigure(encoding="utf-8", errors="backslashreplace")`, a codec-normalised
  re-read of `encoding` and `errors` (a stream still on `replace` / `ignore`
  counts as unfinished), and a `io.TextIOWrapper(stream.buffer, …)` rebind only
  when that check fails. Non-Windows returns untouched — PEP 538/540 already
  lifted the C locale there. `STDIO_MODE` / `STDIO_MODES` report which branch
  ran, which is what separates "the switch worked" from "it never ran".

One more is an **additional capability** rather than a core operation.
`pdf_export.ps1` gives a document this toolkit produced a PDF export path that
does not lose its formulas: Word's own exporter keeps the OMML text layer intact,
so the equations stay searchable and nothing degrades into an image. It is not a
general docx→PDF converter. Two prerequisites have to hold — **the document
contains OMML equations**, and **it runs on Windows with Microsoft Word
installed** — because it drives Word COM. See
[Exporting to PDF](SKILL.md#exporting-to-pdf-additional-capability). The export
leaves provenance on the file (`/Creator` and `/Producer` name Word, the dates
carry the machine's UTC offset, each export gets a fresh `/ID`);
[`pdf_scrub.py`](SKILL.md#scrubbing-an-exported-pdf) removes it, but only when you
name it on the command line.

## A table of contents that reads correctly without Word

A `TOC` field is empty until someone presses F9, and a cache pre-filled into it
is thrown away the moment they do. For a deliverable — anything that gets PDF'd,
diffed, or opened by a tool that has no Office engine — the entries have to be
ordinary paragraphs. `scripts/docx_toc.py` writes them that way:

```bash
python scripts/docx_toc.py in.docx -o toc1.docx --title 目录
```

Each line is `title<TAB>page` in Word's own `toc 1/2/3` styles, with a
right-aligned dot-leader tab stop at the text-block width. Page numbers are
*measured*, never guessed: `tools/word_accept.py --page-probe` reports the glyph
the reader sees (`Information(WD_ACTIVE_END_ADJUSTED_PAGE)`), which is not the
physical page order — a `lowerRoman` section prints `i` on page eight.

**Page numbers are measured, never guessed — which makes this a two-pass job:**

1. First pass, the command above: `--pages` omitted, so the entries go in and the
   page slots stay empty. That is a real artefact, not a dry run — it is what step 2
   measures.
2. `python tools/word_accept.py toc1.docx --page-probe 1,3 --json probe.json` lets
   Word lay the document out, then reads back `paragraph_pages[].displayed_text`
   for those 1-based word-paragraph indices. `1,3` is what this demo document
   needs, not a universal constant, and every index costs two COM round trips.
3. Second pass with the measured numbers, exactly one per entry — a different count
   is a usage error (exit `2`):
   `python scripts/docx_toc.py toc1.docx -o toc-final.docx --pages 1`

Never deliver a number whose `source` is `computed`: that is the structural
estimate produced without Word (`basis: section-start`), and it is wrong the moment
a section restarts its numbering.

Two prerequisites it will not invent for you: the heading styles need
`outline_level` in the spec (a style that merely *looks* like a heading is body
text to Word), and the numbers come from a second pass over the finished file.
`references/toc.md` has the recipe, the trap list, and the measured limits.

## Formulas are not all the same thing

A converter that turns everything it recognises into an equation object gets the
easy cases wrong. This one sorts each recognised span into three tiers:

| What the span is | What you get | Example |
|---|---|---|
| Structural — fractions, roots, integrals, sums, matrices, delimiters | an OMML equation object | `x^2/16+y^2/9=1`, `v=s/t` |
| Scripts only, no structure | a plain run carrying `w:vertAlign`, i.e. the superscript Word itself makes with `Ctrl+Shift+=` | `a=9.8m/s2`, `10^-7` |
| Neither — one `=`, one letter, a number and maybe a unit | plain text | `s=10km`, `t=2h`, `m=5kg` |

The third tier exists because an equation object is a cost when nothing needs
two-dimensional layout: one character takes a formula editor to change, a copy
into another program reshapes, and the line box grows. The trade is that a
quantity symbol there is no longer math italic — `s` in `s=10km` comes out
upright. That is deliberate. When you want the italic, write the span with a
script or set `vert_align` in a `docx_create` spec.

Both lower tiers sit behind switches in `docx_mathify.py` — `NO_LAYOUT_NEEDED`
for the third, `MIXED_SUPERSCRIPT` as the master switch covering the second and
third. See [SKILL.md](SKILL.md#three-output-tiers).

## Requirements

| Item | Requirement |
|---|---|
| Python | **3.10 or newer** — the CI floor; the matrix runs 3.10 and 3.12 on both Linux and Windows |
| Dependencies | `python-docx`, `lxml`, `latex2mathml` — `python -m pip install -r requirements.txt` (that file also carries `pypdfium2`; see Testing) |
| Tests | additionally `pypdfium2` (listed in `requirements.txt`) and `pytest` (**not** listed — it sits commented out there; install it yourself, `python -m pip install pytest`); no script imports either one |
| Formula chain | **Windows** + Microsoft Office: needs `MML2OMML.XSL` (ships with Office; `math_omml.find_xslt()` probes the Windows install paths, `MML2OMML_XSL` overrides) |
| PDF export | **Windows** + Microsoft Word (COM). **Not WPS**: WPS drops the text layer of a document that carries OMML |
| Template `apply` (building a new document from a template) | Node.js with the `docx` package |

**The platform boundary, stated plainly: two capabilities do not leave Windows.**

- **The formula chain** — `docx_mathify.py`, `insert_formula.py`, and anything
  that reaches `math_omml`. The LaTeX→OMML step reuses Microsoft's
  `MML2OMML.XSL`, and `math_omml.find_xslt()` looks for it under
  `%ProgramFiles%`, `%ProgramFiles(x86)%`, `%LOCALAPPDATA%` and the hard-coded
  `C:\Program Files…` roots — Windows paths only — then raises
  `FileNotFoundError` with the two ways to fix it. On Linux or macOS there is
  nothing for it to find unless you supply a copy yourself and point
  `MML2OMML_XSL` at it; the chain has only been measured on Windows.
- **PDF export** — `pdf_export.ps1` drives Word through COM, so it is Windows
  plus a local Word install by construction.

Everything else — create, read, edit, validate, comments, revisions, numbering,
cross-references, static TOC, sections, table geometry, fonts, merge, template
`extract` / `fill`, and `docx_pack` — is pure `python-docx` + `lxml` and runs
with no Office installed at all.

Neither boundary stops a Linux or macOS run from going green: the affected **tests**
skip themselves — the formula ones with `needs latex2mathml + MML2OMML.XSL`, the
Word COM ones the same way — so a green suite there means "green minus the formula
and COM tests", not "the formula chain works".

Legacy `.doc` (binary) files are not supported — save as `.docx` first, or use
LibreOffice externally.

## Install

**For agents** (Claude Code, Cursor, Codex, Copilot, Gemini CLI and 20+ others):

```bash
npx skills add AureliaRen/docx-skill
```

**For humans:**

```bash
git clone https://github.com/AureliaRen/docx-skill.git
cd docx-skill
python -m pip install -r requirements.txt
```

Python **3.10** or newer. `requirements.txt` carries exactly three hard
requirements — `python-docx`, `lxml`, `latex2mathml` — plus `pypdfium2`, which only
the PDF text-layer assertions need. `pytest` is **not** installed by it: line 19 is
`# pytest>=7.4`, a comment, because it is dev-only tooling. A plain
`pip install -r requirements.txt` therefore leaves you without a test runner, and
`python -m pytest` answers `No module named pytest`. Install it in the same breath —
which is exactly what `ci.yml` does:

```powershell
python -m pip install -r requirements.txt pytest
```

Optional extras:

| Feature | Extra requirement |
|---|---|
| Formula conversion | `latex2mathml` + a local **Windows** Microsoft Office (for `MML2OMML.XSL`) |
| Template apply (creating a doc from a template) | Node.js with the `docx` package |

The formula step reuses the stylesheet the local Office already ships instead of
re-deriving a MathML→OMML mapping. When Office lives somewhere unusual, point the
environment variable at it:

```powershell
$env:MML2OMML_XSL = 'D:\Office\root\Office16\MML2OMML.XSL'
```

`docx_mathify.py` and `insert_formula.py` share that lookup, and only the formula
features need it — every other script runs on a machine with no Office at all.

## Use

Every script runs from a shell on its own, and **21 of the 28 CLIs expose an
argparse surface** — start with `--help`:

```bash
python scripts/docx_create.py --help
python scripts/docx_read.py --help
```

`docx_create.py` takes two **positional** arguments —
`python scripts/docx_create.py <spec> <output>`. It has no `--spec` / `--output`
flags, and passing them is a usage error, not a silent no-op:

```text
docx_create.py: error: unrecognized arguments: --spec --output   (exit 2)
```

A minimal round trip. The spec comes from the repo, so nothing has to be quoted at
a shell prompt:

```bash
# create — examples/formulas.json ships with the repo and holds 5 convertible lines
python scripts/docx_create.py examples/formulas.json report.docx

# inspect
python scripts/docx_read.py report.docx --structure

# convert the formulas into native Office Math
python scripts/docx_mathify.py report.docx -o report-math.docx --report conv.md
```

`examples/basic.json` is the wider tour — every common block type, a table, a page
break — if block coverage is what you want to see first; `examples/formulas.json`
is the one worth feeding to `docx_mathify`.

**Writing your own spec under PowerShell.** The bash heredoc
`cat > spec.json <<'JSON' … JSON` is a parse error in both `powershell.exe` and
`pwsh` — `ParserError: 重定向运算符后缺少文件规范` ("missing file specification after
redirection operator"), exit `1`. Use a here-string instead:

```powershell
$spec = @'
{"blocks": [
  {"type": "heading",   "text": "Report", "level": 1},
  {"type": "paragraph", "text": "Ohm's law: U=IR"}
]}
'@
Set-Content -Path spec.json -Value $spec -Encoding utf8
python scripts/docx_create.py spec.json report.docx
```

Five operations that cover most of the day-to-day work:

```bash
# 1. every linear formula in the document -> native OMML, with a conversion report
python scripts/docx_mathify.py in.docx -o out.docx --report conv.md --tex formulas.tex

# 2. one display formula, anchored after the paragraph containing "marker"
python scripts/insert_formula.py unpacked/ "\frac{-b+\sqrt{b^2-4ac}}{2a}" --display --after "marker"

# 3. table geometry: read what is there, then pin four columns in cm
python scripts/table_width.py report unpacked/
python scripts/table_width.py set unpacked/ --table 1 --widths 2.4,4.2,2.4,5.6

# 4. merge two documents, then export the result to PDF
python scripts/merge_docs.py base.docx src.docx merged.docx
pwsh scripts/pdf_export.ps1 -DocxPath merged.docx -PdfPath merged.pdf

# 5. fill {{token}} placeholders, failing loudly on any token left behind
python scripts/docx_template.py fill template.docx values.json out.docx --strict
```

Steps 2 and 3 read an **unpacked** directory, so produce one first with
`python -c "import sys; sys.path.insert(0,'scripts'); from docx_pack import unpack; unpack('in.docx','unpacked/')"`.
`--after "marker"` needs a paragraph that actually contains `marker`; the widths in
step 3 need a table with exactly four columns.

Full command table in [SKILL.md](SKILL.md).

One rule holds for an agent consumer: the scripts that report structure write it
to **stdout as JSON** — `docx_create`, `docx_read`, `docx_edit`, `docx_validate`,
`docx_comments`, `docx_revisions`, `docx_section`, `docx_numbering`,
`docx_crossref`, `docx_toc`, `docx_footer`. The rest write human-readable text
that is meant to be read: `docx_mathify`, `table_width`, `insert_formula`,
`docx_template` (`fill` excepted — it emits JSON). Diagnostics always go to
stderr, and the exit code is
worth branching on rather than testing against zero:

| Code | Meaning |
|---|---|
| `0` | success |
| `1` | expected failure — marker not found, bad spec |
| `2` | usage error — argparse, a required mode flag missing, an `--index` / `--insert-at` outside the legal range, or an input path that is missing, a directory, or not a Word package |
| `3` | partial success — the document was written but at least one formula did not convert: `docx_mathify` (still linear text), `docx_create` (a `latex` block, listed in `formula_failures`), and `docx_template apply --fix-formulas` by pass-through |

`3` comes from `docx_mathify`, and `docx_template apply --fix-formulas` passes it
through unchanged, because it runs mathify in place; `--no-fix-formulas` never
calls mathify. Either way it is deliberate: the output file is valid and mostly
converted, so check the code before you deliver it. `docx_create` reaches `3` the
same way when a `latex` block fails, and it is the one payload whose JSON says
`"ok": false` while `output` still names a file that exists — read `output`.

A usage error writes one line to stderr, leaves stdout empty, and touches nothing —
the input file is byte-for-byte as it was. `docx_read` is where that matters most:
every one of its success modes emits JSON, so a missing file, a directory, a
non-ZIP, or a ZIP that is not a Word package exits `2` with **nothing** on stdout
rather than a JSON failure that every `json.loads(stdout)` caller would read as
success.

## Scripts

`scripts/` holds **29 `.py` + 1 `.ps1` = 30 files**, all flat, no sub-package and
no `__init__.py`. The split below follows one definition, and `ci.yml` derives it
mechanically rather than trusting this prose — two unioned rules,
`_*`-prefixed **or** no `if __name__ == "__main__"` guard, mean *pure library*:

| Bucket | Count | Test |
|---|---|---|
| **CLI** | **28** | carries a `__main__` guard, so it can be run from a shell |
| **pure library** | **1** | `_bootstrap.py` — private, imported before argument parsing, never run on its own |

Of those 28 CLIs, **21 expose an argparse surface** (`--help` prints `usage: …`)
and are tabulated first. The other 7 have a `__main__` but no argparse: six print
a one-line `… is a library module, import it:` self-description (`docx_pack`,
`docx_utils`, `encoding`, `linear_to_latex`, `math_omml`, `minidom_compat`) and
`fix_phasor_dot` runs its self-check. They are imported by bare name, exactly
like `_bootstrap`. Full flags per command are in [SKILL.md](SKILL.md).

**CLI tools (21 `.py` with argparse)**

| File | What it does |
|---|---|
| `docx_create.py` | Builds a `.docx` from a JSON spec (`page` / `styles` / `header` / `footer` / `blocks`) |
| `docx_read.py` | Reads a document back: `--text` / `--structure` / `--styles` / `--images DIR` / `--revisions` / `--blocks` / `--runs` (per-paragraph run inventory in visible XML order, including hyperlink/simple-field/insert wrappers, excluding deleted content and field instructions) / `--md` |
| `docx_edit.py` | `replace` / `set-cell` / `insert` / `insert-many` / `delete` / `style` / `normalize` / `toc` / `page-numbers` / `char-format` / `meta` |
| `docx_validate.py` | Package-level health check; exits 1 when `ok:false` |
| `docx_comments.py` | Comments: `list` / `add --target` / `delete --id` (**ids start at `0`**) |
| `docx_revisions.py` | Tracked changes: `list` / `accept-all` / `reject-all` / `accept` / `reject` |
| `docx_common.py` | Shared paragraph walkers: `iter_all_paragraphs` / `iter_part_roots` / `replace_in_paragraph`; `--api` prints the exported surface |
| `docx_template.py` | `extract` / `apply` (`-o` needs node + docx-js, `--to` writes into an existing file, `--fix-formulas` passes mathify's exit code through; marker splitting preserves full run formatting and skips non-plain-text runs) / `fill` (`{{token}}`) |
| `docx_numbering.py` | Real auto-numbering: `list` / `define` / `apply` / `detach` / `restart` |
| `docx_crossref.py` | Captions and cross-references: `caption` / `ref` (`--static` writes literal text; repeatable literal `--target` or comma-separated `--targets`; `--merge-contiguous` accepts ASCII digits without leading zeros) / `bookmark` / `renumber` / `list` |
| `docx_toc.py` | Static TOC as ordinary paragraphs: `build_static_toc` / `collect_outline` / `drop_existing_toc` |
| `docx_section.py` | Sections: `list` / `break` / `pagenum` / `pagenums` / `header` / `footer` / `cols` |
| `docx_mathify.py` | Bulk-converts linear formulas to OMML (`--report` / `--tex` / `--number-align` / `--dry-run` / `--no-merged-script-fix`); equation numbers need a whitespace boundary and a complete formula, forward refs resolve with alignment numbering, and colliding output/report/TeX/backup paths exit `2` with no writes |
| `insert_formula.py` | Inserts one LaTeX formula into an unpacked directory (`--after` / `--before` / `--display` / `--dump`) |
| `table_width.py` | Table geometry: `report` / `set --widths` / `sync` (gridSpan-aware positive-dxa validation across rows; bad tables skipped, all skipped exits `1`) / `auto --content-width` / `check --page-width` (overflow check, `--json`) |
| `fix_fonts.py` | Font normalisation across style layer, run layer, and over-sized headings (`--heading-threshold`) |
| `fix_zoom.py` | Adds the missing `w:percent` `<w:zoom>` needs through namespace-aware XML parsing, leaving existing values and malformed files untouched (`--percent`) |
| `merge_docs.py` | Appends one document to another, keeping styles / numbering / media and copying referenced external hyperlink relationships safely; unsupported or dangling relationships fail before writes (`base src out`) |
| `docx_preview.py` | Renders and lints the layout: `--pdf` (refuses the input file or any alias before conversion and move) / `--pages DIR` (per-page PNG, `--dpi`) / `--lint` (fill ratio, half-empty and blank pages, oversized images, split tables, orphan last lines) / `--gaps` (page-tail white in mm, `--max-tail-gap`, `--skip-last-page-gap`, `--no-header-band`) / `--json` |
| `docx_footer.py` | Read-only footer health check, JSON on stdout: `check` / `--section` — footer shape, box width, and whether the page number actually fits |
| `pdf_scrub.py` | Strips the author / producer fingerprints an exported PDF carries (Info keys, the XMP packet, the timestamps): `--check` reports only (`--json`), `-o` writes elsewhere, a bare run scrubs in place. Exit `3` from `--check` means fingerprints are still there. Never called by anything else — see [Scrubbing an exported PDF](SKILL.md#scrubbing-an-exported-pdf) |

P47 also hardened the editing paths: `docx_edit replace` scans the original paragraph runs once for non-overlapping cross-run hits and returns the original occurrence count; `insert-many` validates every string against XML 1.0 before any write (exit `2` with nothing saved) and rolls back on unexpected mid-batch failure; static `docx_template` markers preserve the complete run formatting; paragraph `bottom_border: false` now suppresses inherited borders explicitly. Crossref specs reject truthy non-boolean values and merge contiguous references only from plain ASCII decimal integers. The dynamic TOC drops its old block before re-inserting at the true body sibling anchor, and combined math accents stay attached to the whole following atom.

The one file in `scripts/` that is not a `.py`: `pdf_export.ps1` is the PowerShell export path —
Word COM, `ExportAsFixedFormat(17)`, opened `ReadOnly` by default (`-DocxPath` /
`-PdfPath`); `-UpdateFields` opens the document writable, updates fields in the
body and other stories, saves the original `.docx` in place, then exports. See
[Exporting to PDF](SKILL.md#exporting-to-pdf-additional-capability).

**Library and self-describing modules (7)** — imported by bare name; the first
six ship a one-line `__main__` self-description, `fix_phasor_dot` ships a
self-check. `_bootstrap.py` is the one pure library and is documented last.

| Module | What it provides |
|---|---|
| `docx_pack.py` | `unpack` / `pack` — round-trips a `.docx` through a directory, restoring the original entry order and per-entry compression. `table_width.py` and `insert_formula.py` operate on a directory produced by it, though neither imports it. |
| `docx_utils.py` | `wtag` / `insert_ordered` / `fix_child_order` / `cm_to_dxa` / `FONT_TNR`, `FONT_HEITI`, `FONT_SONG` |
| `linear_to_latex.py` | `find_math_spans` / `linear_to_latex` / `repair_merged_scripts`, plus the `UNITS` whitelist |
| `math_omml.py` | LaTeX → MathML → OMML: `latex_to_omml_safe` (convert + phasor-dot repair + self-check — the entry point to use) / `latex_to_omml_lxml` / `assert_legal` / `apply_math_font` |
| `fix_phasor_dot.py` | `m:limUpp` → `m:acc`, so a phasor dot stops rendering oversized; `python scripts/fix_phasor_dot.py` runs its self-check |
| `encoding.py` | `_fix_stdio()` / `harden_stream()` — UTF-8 stdio on Windows with a verification step and a `TextIOWrapper` fallback; `STDIO_MODE` / `STDIO_MODES` report the branch that ran |
| `minidom_compat.py` | `defusedxml.minidom` with a stdlib fallback when the package is absent |

And the one file that is a **pure library**:

| Module | What it provides |
|---|---|
| `_bootstrap.py` | Flat-layout bootstrap: `sys.path` self-location plus the minidom / UTF-8 fallbacks. No `__main__`, no argparse — every other script imports it before parsing arguments. |

`docx_pack` is worth knowing by name even if you never call the CLI:

```python
from docx_pack import unpack, pack

unpack("in.docx", "unpacked/")
# ... edit the XML under unpacked/ ...
pack("unpacked/", "out.docx", original="in.docx")
```

That is Python, not a shell line: `docx_pack` lives in `scripts/`, so pasting it
into an interpreter at the repo root gives `ModuleNotFoundError`. Either `cd scripts`
first, or put the directory on `sys.path` — as a one-liner,
`python -c "import sys; sys.path.insert(0,'scripts'); from docx_pack import unpack; unpack('in.docx','unpacked/')"`.
That caveat covers every module in `scripts/`, not just `docx_pack`; the two
importable forms and a runnable snippet are in
[SKILL.md](SKILL.md#importing-the-scripts-from-your-own-code).

Passing `original` is what lets `pack` reuse the source archive's entry order and
compression, so a no-op round trip produces an equivalent archive rather than a
re-zipped approximation. `unpack` refuses archive entries that would escape the
target directory (`../`, absolute paths, backslashes, and Windows drive-letter
forms such as `D:/x.txt`) and raises `UnsafeArchiveError` — a `.docx` is untrusted
input.

## Layout

```
scripts/     flat CLI modules, imported by bare name — 30 files (29 .py + 1 .ps1)
tools/       Word COM acceptance helper — word_accept.py, which owns --page-probe
references/  longer notes loaded on demand
tests/       pytest suite
examples/    sample specs
```

`tools/` holds one large helper, `word_accept.py`, which drives Word COM to accept
pending revisions and to report the page each paragraph actually lands on. **The
`--page-probe` flag lives there and only there** — `docx_toc.py` has no probing
flag of its own; you run `word_accept.py --page-probe` first and hand the measured
numbers to `docx_toc.py --pages`. Page numbers are measured, never computed. That
matters because the probe returns the glyph the reader sees, which is not the
physical page order once a section restarts its numbering.

All scripts share one import discipline: each puts its own directory on
`sys.path` before importing a sibling. That means `python scripts/x.py`,
`python x.py` from inside `scripts/`, and an absolute path from a different
directory all work — no `__init__.py` chain to get wrong.

### Reference notes

The measured detail — recipes, trap lists, schema quotes — lives in `references/`
and is loaded only when you need it:

| File | Read it when |
|---|---|
| [references/toc.md](references/toc.md) | building a static TOC: the two-pass recipe, measured page numbers, the three hard requirements on bookmarks |
| [references/formula-guide.md](references/formula-guide.md) | the three output tiers in detail, source-text traps, `MATH_FONT`, the two defects already fixed |
| [references/table-geometry.md](references/table-geometry.md) | `tblLayout` / `gridCol` / `tcW` agreeing, with measured before-and-after numbers |
| [references/revisions-and-comments.md](references/revisions-and-comments.md) | comment anchoring, and the boundary of accept/reject on tracked changes |
| [references/font-scheme.md](references/font-scheme.md) | style-layer plus run-layer font normalisation, and how the heading-size threshold is decided |
| [references/merge-and-export.md](references/merge-and-export.md) | what to watch when merging two documents and exporting to PDF |
| [references/editing-traps.md](references/editing-traps.md) | an edit finished green but the document came out wrong: `cell.text =` flattening a multi-run cell, a stray `vertAlign`, `inline_shapes` index drift, an empty `<w:drawing/>` Word refuses to open, `PermissionError` from an open WPS/Word file, cp936 mojibake, and a package that still names the writer that made it |

## Testing

```bash
python -X utf8 -m pytest tests -q
```

The suite drives the argparse CLIs through `subprocess`, generates its fixtures on
the spot, and writes artifacts to a temp directory. Tests that need
`latex2mathml` **and** `MML2OMML.XSL` (`test_formula`, `test_units`,
`test_mixed_superscript`) skip themselves with an explicit reason —
`needs latex2mathml + Microsoft MML2OMML.XSL (local Office install)` — so a machine
without Office gets a **green run with a larger skip count, not a red one**. Two
runs, same commit, different machines; the numbers differ only because the skips do:

| Where | Result |
|---|---|
| Developer machine, local Office installed, measured 2026-11-26 | **2607 passed / 239 skipped / 0 failed** (2846 collected) |
| GitHub Actions, ubuntu-latest (py3.10 and py3.12 alike), measured 2026-11-25 on PR #6, before this round's 68 tests | **2233 passed / 545 skipped / 0 failed** (2778 collected) |
| GitHub Actions, windows-latest (py3.10 and py3.12 alike), same run | **2236 passed / 542 skipped / 0 failed** (2778 collected) |

The developer row and the two runner rows are **not from the same run**: the runner
figures are the historical reading dated above, and the developer figure moves with
every round. Do not subtract one from the other — the difference is the set of tests
that need `latex2mathml` **and** `MML2OMML.XSL` plus those that read the `_smoke/`
baseline kept above a development checkout, but its size only means something when
both numbers come from one run. No row is a number to chase by editing a constant;
`ci.yml` gates `passed >= 3431` (the lower of the two runner legs at v1.3.12) and
`skipped <= collected / 3`. In the PR #18 release measurement both Python versions
agreed on each OS: ubuntu-latest read **3431 passed / 1004 skipped / 0 failed**
(4435 collected), windows-latest **3451 passed / 988 skipped / 0 failed** (4439
collected). The floor is a measured value, so it moves only when a new test actually
*runs* on a runner — a test that skips there changes nothing.

`tests/` holds 132 `test_*.py` modules plus two shared helpers, `_helpers.py` and
`_omml.py` (134 `.py` files in all). `python -X utf8 -m pytest --collect-only -q` currently
collects 4439 tests in this working tree. `pypdfium2` backs the PDF text-layer assertions and `pytest` is the
runner; neither is a runtime dependency. Word COM tests skip exactly the same way
when Word is absent.

## License

MIT — see [LICENSE](LICENSE).

**Local increments** — written here rather than adapted from upstream:
`linear_to_latex.py`, `math_omml.py`, `fix_phasor_dot.py`, `docx_mathify.py`,
`insert_formula.py` (the formula chain), `table_width.py`, `fix_zoom.py`,
`fix_fonts.py`, `merge_docs.py`, `pdf_export.ps1` (the six locally ported
capabilities live in that batch — `fix_fonts`, `merge_docs`, `pdf_export`,
`fix_zoom`, `minidom_compat`, `encoding`), plus `docx_numbering.py`,
`docx_crossref.py`, `docx_toc.py`, `docx_section.py`, and `docx_pack.py`.

The formula engine reuses Microsoft's `MML2OMML.XSL` from a local Office
installation at runtime; that file is not redistributed here.

## Acknowledgments

The core CLIs — CRUD, validation, comments, revisions, numbering,
cross-references, TOC, sections, template, footer, and preview — are adapted
from the clean-room MIT implementations in
[NousResearch/hermes-agent](https://github.com/NousResearch/hermes-agent)
(`skills/productivity/microsoft-office`), originally written from functional
specs against `python-docx` and friends.

Files derived from that base: `docx_create` / `docx_edit` / `docx_read` /
`docx_validate` / `docx_comments` / `docx_revisions` / `docx_preview` /
`docx_footer` / `docx_template` / `docx_common` / `docx_numbering` /
`docx_crossref` / `docx_toc` / `docx_section` — fourteen in all. Twelve of
them carry the header `# MIT License. Part of the Hermes docx skill.`; the
other two are `docx_template` (its docstring documents the hermes CLI's
positional-argument form) and `docx_common` (its header reads
`# MIT License. Shared helpers for the docx skill scripts.`). Local
changes are limited to the `sys.path` bootstrap header, UTF-8 stdio, and
portability/defect fixes, plus (`docx_common`) an `--api` self-description entry
and a replacement-iteration budget so a replacement value containing the needle
cannot loop forever.

**Written here, not derived**: the formula chain —
`linear_to_latex`, `math_omml`, `fix_phasor_dot`, `docx_mathify`,
`insert_formula` — plus `table_width`, `fix_zoom`, `fix_fonts`, `merge_docs`,
`pdf_export.ps1`, `docx_pack`, and the plumbing modules `_bootstrap`,
`docx_utils`, `encoding`, and `minidom_compat`.

Per-file provenance and the list of local changes are in
[THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md). That file also records what this
repository does **not** redistribute: `MML2OMML.XSL` is read from a local Microsoft
Office at runtime, `pdf_export.ps1` drives Word through COM without containing any
Microsoft code, and `latex2mathml` / `python-docx` / `lxml` are installed by the
user.
