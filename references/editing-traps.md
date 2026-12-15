# Editing traps: seven things that fail silently

Every trap here has the same shape: the script exits `0`, stdout says `{"ok":
true}`, stderr is empty — and the document that comes out is wrong in a way only
a human opening it in Word will notice. That is what makes them expensive.

The rule that follows from all seven: **`exit 0` is not evidence that the edit
did what you meant it to do.** Read the output document back before you hand it
over.

Three of the seven are fixed in the scripts (a warning or an error now fires).
The other four are not fixable in a library — they are mistakes in how a caller
uses it, so the fix lives here.

---

## 1. `cell.text = "..."` flattens a multi-run cell

### What happens

`python-docx`'s `_Cell.text` setter is not a text replacement. Its docstring
says so plainly:

> Any existing content or revisions are replaced.

Its implementation is `clear_content()` → `add_p()` → `add_r()` → `r.text = text`.
Everything that made the cell readable goes: paragraph alignment, run font, run
size, bold/italic, and any `vertAlign` sub/superscript. A three-run cell becomes
one run; a two-paragraph cell becomes one paragraph.

Reproduced on a 1×1 table, 2 paragraphs, 3 runs (second run `subscript`), first
paragraph `CENTER`, Times New Roman 14 pt, after writing `"d0=5"`:

| | before | after |
|---|---|---|
| paragraphs in cell | 2 | **1** |
| runs | 3 | **1** |
| `vertAlign` on run 2 | `subscript` | **gone with the run** |
| paragraph alignment | `CENTER` | **`None`** |
| run size / font | 14 pt / Times New Roman | **`None` / `None`** |
| exit code / stderr / stdout | — | **`0` / empty / `{"ok": true}`** |

### What the script does now

`docx_edit.py set-cell` no longer calls that setter. Its default is
`mode: "preserve"`: it writes into the first *writable* run and leaves the
paragraph alone. `--replace-cell` restores the old clearing behaviour for the
cases where you actually want a clean cell — use it deliberately, not by
accident.

The multi-run case still loses the extra runs (a flat string cannot express
them), but it now tells you: a `warning:` line on stderr, a `warnings` array in
the JSON, and `mode: "preserve"` rather than a bare `ok`.

### What you have to do instead

Read the cell first:

```bash
python scripts/docx_read.py in.docx --runs
```

`mixed_format: true` on a paragraph is the signal that a flat string cannot
carry this cell. When you need the formatting back, edit through `python-docx`
directly:

```python
import copy
from docx import Document

doc = Document("in.docx")
cell = doc.tables[0].cell(row=1, col=2)

# Keep the shape: take the run that already looks right, clone it, refill it.
template_run = cell.paragraphs[0].runs[0]
new_run = copy.deepcopy(template_run._r)
new_run.find(qn("w:t")).text = "d0=5"          # keeps rPr, incl. vertAlign
cell.paragraphs[0]._p.append(new_run)
cell.paragraphs[0]._p.remove(template_run._r)

doc.save("out.docx")
```

`copy.deepcopy` on the `w:r` **element** (not on the `Run` wrapper) is the point:
it carries `w:rPr` with it, so font, size, bold and `vertAlign` survive the
replacement. Build a run from scratch and you are back to guessing at formatting.

If the cell needs several differently formatted runs, clone the template run
once per run you need and refill each clone. Do not append plain strings and
then try to fix the formatting afterwards — `w:rPr` ordering rules ([see
`font-scheme.md`](font-scheme.md)) make retrofitting fragile.

---

## 2. A stray `vertAlign` turns a whole line into a subscript

### What happens

`vertAlign` lives on `w:rPr` of a *run*, but it renders as if it applied to the
line — a run carrying `subscript` makes its text sit below the baseline, and if
that run holds the start of a line, the line reads as one long subscript. This
is common in templates built from a subscripted formula whose author then kept
typing in the same run.

### What the script does now

`docx_edit.py` has two helpers:

- `_writable_run(run)` — tells you whether a run may be overwritten at all: it
  returns `False` for field runs (`w:fldChar`, `w:instrText`), drawings, and
  pictures.
- `_strip_vert_align(run)` — removes `w:rPr/w:vertAlign` and returns the value it
  removed, so the caller can report it.

In `preserve` mode, when the receiving run carries `vertAlign`, it is stripped
before the new text is written — otherwise the replacement text inherits the old
subscript. That is a deliberate change of the run's formatting, so it is reported
as a warning rather than done silently.

### What you have to do

When you want the sub/superscript kept (a variable name like `v₀`), do not
write into the subscripted run — write into the plain one and leave the
subscripted run alone. `docx_read.py --runs` shows you which run is which.

---

## 3. `inline_shapes` is a live collection — index-based access shifts

### What happens

`document.inline_shapes` is a *view* over the live XML, not a snapshot. Delete or
insert an inline shape and every later index moves. Code that captures
`shapes[i]` in one loop and uses `i` in a later step (or after any edit) silently
addresses the wrong image — and if the document mixes a school logo with content
figures, "the wrong image" means you just edited the logo.

### What you have to do

Match by identity, not by position. The shape's relationship id is stable across
edits:

```python
from docx.oxml.ns import qn

def embedded_images(paragraph):
    """Yield (rId, blob) for every inline image in a paragraph."""
    for blip in paragraph._p.iter(qn("a:blip")):
        rid = blip.get(qn("r:embed"))
        if rid:
            yield rid, paragraph.part.related_parts[rid].blob
```

Resolve the part you care about from the `rId` of the shape you inspected, and
re-resolve it after every structural edit. If you must iterate, collect the
`rId` list once, then re-look-up by `rId` on each use.

Same rule for `part.related_parts`: the dict is stable per `rId`, so pin to the
`rId` and never to insertion order.

---

## 4. An empty `<w:drawing/>` makes Word refuse to open the file

### What happens

Removing an image by deleting its `a:blip` — or by clearing the wrong node while
trying to remove a shape — can leave behind an empty drawing container:

```xml
<w:r><w:drawing/></w:r><w:r><w:t xml:space="preserve"> after</w:t></w:r>
```

That is not a valid drawing: `w:drawing` must contain exactly one `wp:inline` or
`wp:anchor`. Word does not repair it — `Documents.Open()` raises:

```
com_error (-2147352567, '发生意外。', ..., 'Word 在试图打开文件时遇到错误。...',
           'wdmain11.chm', 24601, ...)
```

Until P13, `docx_validate.py` reported `{"ok": true, "issues": []}` for such a
file and exited `0`, because its checks only covered package structure, rels,
referenced ids, media magic bytes and style existence — an empty drawing
references nothing, so nothing looked at it.

### What the script does now

`docx_validate.py` checks every `w:drawing` for a `wp:inline` or `wp:anchor`
child and reports:

```json
{"ok": false, "issues": [{"severity": "error", "code": "empty-drawing",
  "detail": "document.xml: <w:drawing> has neither wp:inline nor wp:anchor; Word refuses the file"}]}
```

with exit code `1`. The gate is "does Word accept it", not "does it look
plausible": the check was verified against five real documents
(`in.docx`, `out.docx`, `out_tnr.docx`, `final_test.docx`, `fixture.docx`) and
all five still come back `{"ok": true, "issues": []}`.

The same pass also flags a block element sitting directly inside a run
(`<w:p>` or `<w:tbl>` inside `<w:r>`, code `invalid-nesting`). That shape comes
out of hand-editing XML or from copying nodes across the block/inline boundary;
python-docx opens it fine, and Word either repairs it silently or refuses the
file. Only those two tags are flagged — a wider net starts reporting legal
`mc:AlternateContent` fallbacks, which are paragraphs inside something that
looks like a run but is not one.

### What you have to do

When removing an image, remove the whole enclosing `w:r` (or the whole
`w:drawing`), not just the `a:blip` inside it. Then run the validator before
declaring the edit finished:

```bash
python scripts/docx_validate.py out.docx
```

A `0` exit is only meaningful now that this check exists — before P13 it was
not evidence of anything about drawings.

---

## 5. A file open in WPS or Word blocks the write with `PermissionError`

### What happens

Word and WPS both hold the `.docx` open with a share mode that denies writes
while the document is being edited. `Document.save()` against an open file
raises:

```
PermissionError: [Errno 13] Permission denied: 'report.docx'
```

The message names the file, not the cause, so it reads like a path problem.

### What you have to do

- Check the obvious first: `Get-Process WINWORD, wps -ErrorAction SilentlyContinue`,
  and close the document in the editor (not just the window — WPS keeps a
  background process holding recent files).
- Write to a *different* path (`-o out.docx`) while iterating. The skill's CLIs
  default `-o` to overwriting the input, which is exactly the case that collides
  with an open editor. Pass `-o` explicitly when a human may have the file open.
- A stale `~$report.docx` lock file next to the document means an editor crashed;
  the lock is not enforced by the OS but Word may still prompt. Deleting a `~$`
  file is safe when no editor is running.
- Retry with a short backoff rather than immediately: an editor finishing a
  save releases the handle within a second or two.

---

## 6. Console output is mojibake on a Chinese Windows console (cp936)

### What happens

Chinese Windows consoles default to cp936. A script that prints a character cp936
cannot encode — an em dash, `→`, `≥`, a typographic quote, a rare CJK glyph —
raises:

```
UnicodeEncodeError: 'gbk' codec can't encode character '\u2192' in position ...
```

and if the exception fires mid-write the document may already be saved while the
report is lost, so you cannot tell what happened. On the read side the mirror
image occurs: a UTF-8 file read as cp936 produces `锟斤拷` or `口口`.

### What you have to do

Set the interpreter's I/O encoding, do not set the console codepage:

```powershell
$env:PYTHONIOENCODING = 'utf-8'
python -X utf8 scripts/docx_read.py in.docx --runs
```

`-X utf8` also switches the filesystem encoding, which matters when the path
itself contains CJK characters. Both are per-process, so they cannot break
anything else on the machine.

When writing a report file, be explicit rather than relying on the locale:

```python
Path("report.txt").write_text(text, encoding="utf-8")
```

If output is already garbled, do not guess at re-encoding — load the
`garbled-text-checker` skill, which identifies the specific corruption type
first. Text containing U+FFFD has lost information and cannot be recovered; go
back to the source.

---

## 7. The package still names the writer that made it

### What happens

Nothing in the document looks wrong. Open it, read it, print it — every word is
where you put it, `docx_validate` returns `{"ok": true}`, exit code 0. The
signature is in `docProps/` and in one structural part: `creator` =
`python-docx`, `Application` = `Microsoft Macintosh Word`, both timestamps
`2013-12-23T23:15:00Z`, `Words` / `Characters` / `Paragraphs` = `0`
next to a full page of text, a 438 KB `word/stylesWithEffects.xml` that Word 16
never writes, and a `<w:zoom w:val="bestFit"/>` that carries no `w:percent`
(Word writes `bestFit` too, but always with a percent of its own — the missing
attribute is the fingerprint, not the value).

Why it matters beyond tidiness: the file is supposed to say who wrote it and
when. A `0` under `Words` is not "unknown", it is a claim that the document
is empty — and a reviewer comparing two submissions, or a journal's metadata
pass, reads exactly those fields.

### What the scripts do now

`docx_utils.finalize_output()` runs after every save, so a file produced by
this toolkit arrives without the metadata family, and `docx_create`'s output
also has the structural parts removed (17 parts / 827,420 B → 13 / 387,858 B on
the P37-C sample, untouched parts byte-identical). `docx_validate` emits a
`metadata-fingerprint` **warning** — it does not fail the file, because nothing
about the metadata changes how it renders.

### What you have to do

Read the warning instead of the exit code. A `metadata-fingerprint` warning on
a file this toolkit produced means one of two things, and both are worth a
look: the document came from somewhere else (a template, a colleague, an older
run), or `DOCX_META_SCRUB=off` was set. For a file you inherited, three ways out:

```python
from docx_utils import finalize_output
finalize_output('inherited.docx')          # metadata only, in place
```

or, with no Python session and without writing a byte:

```bash
python scripts/docx_edit.py meta inherited.docx --check      # report only, exit 3 while any marker is left
python scripts/docx_edit.py meta inherited.docx --author "Your Name" --title "Report"
```

or re-save it once through Word / WPS, which rewrites `core.xml` and
`app.xml` wholesale. Renaming the file removes none of this. And if the
document is a deliverable that third parties will inspect, the structural pass
(`detemplate=True`) is what removes the parts a Word 16 package never
contains — do not run it on a document whose rsid history or `customXml` store
somebody still needs: it remaps the first and keeps the second, reporting
`custom-xml-kept:data` when a bibliography store is in use.

---

## `bottom_border`: ruled paper and boxed notes

Not one of the seven, and the count at the top of this file is left alone. It
belongs to the second family described there — a caller mistake with no fix in
the library — but it is a usage rule rather than a defect, so it is not
numbered. It is here because it clears every check the toolkit has: the spec
validates, the build exits `0`, and neither `docx_validate` nor
`docx_preview --lint` has anything to say about it. What the page shows is
decided by the renderer.

`docx_create` writes `bottom_border` into `w:pPr/w:pBdr`, one element per
paragraph, carrying exactly the sides you named. It has no logic for how
adjacent borders combine and no warning about it — the checks above look at
page geometry and package structure, never at `w:pBdr`. Three behaviours
follow, and all three are the renderer's, not the writer's — the XML is one
`w:pBdr` per paragraph either way.

### What happens: adjacent bordered paragraphs merge into one rule

Four paragraphs, each carrying the same rule:

```json
{"blocks": [
  {"type": "paragraph", "text": "", "bottom_border":
   {"style": "single", "size": 6, "space": 2, "color": "7FA6D9"}},
  {"type": "paragraph", "text": "", "bottom_border":
   {"style": "single", "size": 6, "space": 2, "color": "7FA6D9"}},
  {"type": "paragraph", "text": "", "bottom_border":
   {"style": "single", "size": 6, "space": 2, "color": "7FA6D9"}},
  {"type": "paragraph", "text": "", "bottom_border":
   {"style": "single", "size": 6, "space": 2, "color": "7FA6D9"}}
]}
```

One rule comes out, under the fourth paragraph. Nothing is drawn between the
four. Four `w:pBdr` elements were written and the renderer merged them into a
single border block.

One rule per row needs the rules kept apart, which means a bordered paragraph
alternating with an unbordered one:

```json
{"blocks": [
  {"type": "paragraph", "text": "", "space_after_pt": 0, "bottom_border":
   {"style": "single", "size": 6, "space": 2, "color": "7FA6D9"}},
  {"type": "paragraph", "text": "", "space_after_pt": 0},
  {"type": "paragraph", "text": "", "space_after_pt": 0, "bottom_border":
   {"style": "single", "size": 6, "space": 2, "color": "7FA6D9"}},
  {"type": "paragraph", "text": "", "space_after_pt": 0}
]}
```

`space_after_pt: 0` on **both** kinds of paragraph is what holds the pitch: the
borderless paragraph is the gap, so the rule repeats at a fixed distance
instead of drifting with whatever `space_after_pt` the style carries. Repeat
the pair downward to fill the page.

| spec | paragraphs | rules drawn | source |
|---|---|---|---|
| four consecutive bordered paragraphs | 4 | **1**, below the last one | measured |
| 4 bordered + 3 borderless, alternating, `space_after_pt: 0` | 7 | **4**, one per bordered paragraph | measured |
| the 4-paragraph alternating snippet above | 4 | **2**, one per bordered paragraph | by construction, not rendered |

Readings, 110 dpi, LibreOffice:

- Merged group: one rule for four paragraphs, drawn below the fourth. The probe
  page also carried a table, so rule detection saw five lines across it at
  spacings `[65, 23, 24, 23, 21]` px; the `23`/`24` px gaps are that table's
  edges, and there is no line between the four paragraphs.
- Alternating group, **7 paragraphs = 4 bordered + 3 gaps → 4 rules and 3
  gaps between them**: pitch `[56, 55, 56]` px — 12.9 / 12.7 / 12.9 mm, stable
  across the run. Three numbers for four rules is the arithmetic to expect:
  *n* rules have *n − 1* gaps between them.
- 46 border rows (46 bordered paragraphs, each followed by a gap) over three
  pages: **16 / 16 / 14** rules — 46 in total, one per bordered paragraph, none
  lost at a page break — at pitch `[69, 70, 69, …]` px on all three pages.
  That pitch belongs to the spec's larger text and spacing, not to the feature —
  the `56` px run is the same pattern at another size. `docx_preview --lint` on
  the same file: `0 issue(s)`, `sparse_pages=[]`, `blank_pages=[]`.

### What happens: `sides` draws a box, and neighbouring boxes merge too

The key is named `bottom_border`, but `sides` selects the edges:

```json
{"type": "paragraph", "text": "note text",
 "bottom_border": {"style": "single", "size": 8, "space": 4,
                   "color": "8FA3BD",
                   "sides": ["top", "left", "bottom", "right"]}}
```

Two consecutive paragraphs written this way render as **one** box enclosing
both — not a box inside a box, and not two boxes stacked. That is the merge of
the previous subsection applied vertically, and it is what a multi-paragraph
note box wants.

The converse was not rendered: two *separate* boxes presumably need an
unbordered paragraph between them, by the same mechanism, but only the merge
was measured. If you need two boxes, put the gap in and look at the page.

`sides` accepts `top`, `left`, `bottom`, `right` (`_BORDER_SIDES` in
`docx_create.py`). OOXML's `CT_PBdr` also allows `between` and `bar`, and the
style-neutralising code in the same file knows all six, but the spec vocabulary
exposes only the four — `"sides": ["between"]` is not a way to draw a
separator between paragraphs.

Also worth knowing before you debug a spec: keys inside the border object are
checked strictly against `color`, `sides`, `size`, `space`, `style`. `size` is
in eighths of a point (`8` = 1 pt, `6` ≈ 0.75 pt) and `space` is in points
between the text and the rule. A typo inside the object exits `2` with the
valid key list — the silence in this section starts only once the spec is
accepted.

### What happens: the rule lands under the last line of a wrapped paragraph

A paragraph that folds into three lines gets its rule under the **third** line,
not the first. The border belongs to the paragraph, not to a line.

So "one rule per line" has one precondition: **one line per paragraph**. A
paragraph long enough to wrap produces one rule below a block of text, which
reads as a paragraph rule, not as ruled paper. Two controls: keep each
bordered paragraph short enough not to wrap, or narrow the text column with
`indent_right_mm` so fewer characters fit per line. There is no way to ask for
a rule under every line of a wrapped paragraph — the vocabulary has no
line-level border.

### What you have to do instead

A ruled answer area, complete and runnable — the pair repeats as many times as
you need rows:

```json
{
  "page": {"width_mm": 210, "height_mm": 297,
           "margins_mm": {"top": 20, "bottom": 20,
                           "left": 20, "right": 20}},
  "blocks": [
    {"type": "paragraph", "text": "", "space_after_pt": 0,
     "bottom_border": {"style": "single", "size": 6, "space": 2,
                       "color": "7FA6D9"}},
    {"type": "paragraph", "text": "", "space_after_pt": 0},
    {"type": "paragraph", "text": "", "space_after_pt": 0,
     "bottom_border": {"style": "single", "size": 6, "space": 2,
                       "color": "7FA6D9"}},
    {"type": "paragraph", "text": "", "space_after_pt": 0}
  ]
}
```

```bash
python scripts/docx_create.py spec.json ruled.docx
python scripts/docx_preview.py ruled.docx --pages png --lint
```

Then count the rules in one PNG. That count is the only check that answers the
question; `--lint` reports layout fill and page breaks, not borders.

Three rules, in the order that avoids the trap:

1. One line per bordered paragraph. Do not let a ruled paragraph wrap.
2. Never put two bordered paragraphs next to each other — the second one
   absorbs the first into one border block.
3. Put `space_after_pt: 0` on the bordered paragraph *and* on the gap
   paragraph, or the pitch follows the style instead of your numbers.

For a boxed note, `sides` with all four edges on every paragraph that belongs in
the box — they merge into one frame, which is the effect a note box wants.

### What was measured, and what was not

Everything above was measured by rendering to PDF through LibreOffice and
reading the PNGs at 110 dpi (`docx_preview.py --pages`, PyMuPDF). The pixel
readings are that renderer's output.

**Word was not opened on these files.** The XML written is the same either way
— one `w:pBdr` per paragraph — so the merge is the renderer's decision, but
which of these three behaviours Word reproduces, and at what pixel pitch, is
not established here. Treat the numbers as LibreOffice numbers and re-check on
Word before a document depends on an exact pitch.

Also unmeasured:

- Whether a pair split across a page break keeps its rhythm. The 46-row run
  above ended its pages evenly (16 / 16 / 14) and no pair was lost there, but
  that is one spec at one size; `keep_with_next` on the gap paragraph is the
  obvious lever and was not tried.
- A border inherited from a paragraph style meeting a **non-false border object**.
  P47 changed and pinned `"bottom_border": false`: direct `pBdr` is removed,
  and when the base-style chain still paints a bottom border an explicit
  `<w:pBdr><w:bottom w:val="nil"/></w:pBdr>` is written in schema order to
  suppress it (inherited `nil`/`none` needs no extra node). How two neighbouring
  bordered paragraphs merge when one inherits a border was not rendered again.

---

## Checklist before you hand a document over

1. `python scripts/docx_read.py out.docx --runs` — did the runs and their
   formatting survive where you meant them to?
2. `python scripts/docx_validate.py out.docx` — exit `0`, no `empty-drawing`
   issue, and no `metadata-fingerprint` warning (that warning means the file did
   not come from this toolkit, or `DOCX_META_SCRUB` was off — see trap 7).
   `python scripts/docx_edit.py meta out.docx --check` answers the same question
   with the markers spelled out, and exits `3` while any of them survives.
3. Open it once in Word or WPS. A file that passes both checks can still look
   wrong (column widths, page breaks), and only the renderer can tell you.
4. For a template fill: diff the run inventory before and after, not just the
   visible text. Text equality does not imply formatting equality.

## P47 编辑路径的硬口径（已测）

- **跨 run 替换一次扫描。** `docx_common.replace_in_paragraph`（`docx_edit replace` 走它）先取 `para.runs` 原文本快照并拼整段，从左到右非重叠枚举原文出现位置，命中归因其覆盖的原 run，每个 run 的改动从右往左应用。新文字继承命中起点 run 的格式并保留命中的换行/制表；新文包含旧文不抢后续命中的预算；旧文等于新文也照数每个命中。返回值仍是原文出现次数且只覆盖直接 `para.runs`（不含 hyperlink 等包装层）。旧的"先单 run、再跨 run"描述作废。
- **`docx_edit insert-many` 在写入前逐码点校验 XML 1.0。** `--texts`/`--texts-file` 允许 #x9/#xA/#xD、#x20–#xD7FF、#xE000–#xFFFD、#x10000–#x10FFFF；拒绝其余 C0（0000–0008、000B、000C、000E–001F）、代理项、FFFE、FFFF。首个非法码点给 ASCII 单行 `error: --texts: element ... contains ... U+XXXX at offset ...`，exit `2`、stdout 为空、不保存；API 抛 `InsertTextsError` 文档不动。`\r` 合法（python-docx 写出换行、读回为 `\n`），emoji 合法。批插若遇意外异常，安全网移除本次新增的 body 子元素再抛出。其他子命令未加这套校验。
- **`docx_read --runs` 的可见 run 口径。** 新 `_iter_visible_runs` 按 XML 顺序递归：进入 `hyperlink`、`fldSimple`、`ins`、`moveTo`、`smartTag`、`customXml`、`dir`、`bdo`，`w:sdt` 只进内容控件内容，`mc:AlternateContent` 延用首选分支，`w:r` 产出后停止下钻且不泄漏文本框。`w:del`/`w:moveFrom` 整棵子树排除；`instrText` 不是可见文本，`fldSimple/@w:instr` 也不进文本；复杂域控制 run 仍在清单里、`is_field: true`、文本空，结果 run 保留。`runs`、段落 `text`、`mixed_format` 同源，`text == join(run text)`。`mixed_format` 只比较直接 `rPr` 的 `(vert_align,bold,italic,size_pt,font)`。`--text`/`--blocks`/`--md` 不改，仍可能读不到非 hyperlink 包装里的文字。
- **静态公式标记拆 run 不丢格式。** `docx_template._fix_formula_markers` 对每个片段 `copy.deepcopy(rpr)`，marker 片段移除旧 `vertAlign` 后按 `RPR_ORDER` 在 `fitText` 后、`rtl` 前插入一个上下标值，非 marker 片段保留原属性（含原上下标）；新 `w:t` 复制源属性（含 `xml:space`），仅在片段头尾有空格时补 `preserve`。带 tab/break/drawing 等非纯文本 run 整体跳过、不改、不计入 repaired 数。
