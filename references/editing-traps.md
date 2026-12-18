# Editing traps: seven things that fail silently

Every trap here has the same shape: the script exits `0`, stdout says `{"ok":
true}`, stderr is empty — and the document that comes out is wrong in a way only
a human opening it in Word will notice. That is what makes them expensive.

The rule that follows from all seven: **`exit 0` is not evidence that the edit
did what you meant it to do.** Read the output document back before you hand it
over.

The scripts detect some of these traps with a warning or an error. The rest
are caller-side usage mistakes that a library cannot detect, so the guidance
lives here.

---

## 1. `cell.text = "..."` flattens a multi-run cell

### What happens

`python-docx`'s `_Cell.text` setter is not a text replacement: it replaces any
existing content or revisions. Its implementation is `clear_content()` →
`add_p()` → `add_r()` → `r.text = text`. Everything that made the cell readable
goes: paragraph alignment, run font, run size, bold/italic, and any
`vertAlign` sub/superscript. A three-run cell becomes one run; a two-paragraph
cell becomes one paragraph. The write still reports success: exit code `0`,
empty stderr, and `{"ok": true}` on stdout.

### What the script does

`docx_edit.py set-cell` uses `mode: "preserve"` by default: it writes into the
first *writable* run and leaves the paragraph alone. `--replace-cell` uses the
clearing behaviour of `_Cell.text` for the cases where you actually want a clean
cell — use it deliberately, not by accident.

The multi-run case still loses the extra runs (a flat string cannot express
them), but the script reports it: a `warning:` line on stderr, a `warnings`
array in the JSON, and `mode: "preserve"` rather than a bare `ok`.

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

### What the script does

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

An empty drawing container references no missing part and no missing
relationship, so package-level checks alone can report the file as valid.

### What the script does

`docx_validate.py` checks every `w:drawing` for a `wp:inline` or `wp:anchor`
child and reports:

```json
{"ok": false, "issues": [{"severity": "error", "code": "empty-drawing",
  "detail": "document.xml: <w:drawing> has neither wp:inline nor wp:anchor; Word refuses the file"}]}
```

with exit code `1`. The check follows the OOXML requirement that a
`w:drawing` contain a `wp:inline` or `wp:anchor` child.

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

Check the validator's `issues` for `empty-drawing`; exit code `0` alone does
not tell you whether a drawing container is valid.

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
`python-docx`, `Application` = `Microsoft Macintosh Word`, default timestamps
such as `2013-12-23T23:15:00Z`, `Words` / `Characters` / `Paragraphs` = `0`
next to a full page of text, template-only parts such as a
`word/stylesWithEffects.xml` that Word 16 does not write, and a
`<w:zoom w:val="bestFit"/>` that carries no `w:percent`
(Word writes `bestFit` too, but always with a percent of its own — the missing
attribute is the fingerprint, not the value).

Why it matters beyond tidiness: the file is supposed to say who wrote it and
when. A `0` under `Words` is not "unknown", it is a claim that the document
is empty — and a reviewer comparing two submissions, or a journal's metadata
pass, reads exactly those fields.

### What the scripts do

`docx_utils.finalize_output()` runs after every save, so a file produced by
this toolkit arrives without the metadata family. `docx_create`'s output also
omits template-only structural parts that a current Word package does not need;
unrelated parts remain byte-identical. `docx_validate` emits a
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

A usage rule for ruled paper and boxed notes, outside the numbered traps
above. It clears every check the toolkit has: the spec validates, the build
exits `0`, and neither `docx_validate` nor `docx_preview --lint` reports
anything about borders. What the page shows is decided by the renderer.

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

In an alternating spec, *n* bordered paragraphs produce *n* rules, with *n − 1*
gaps of the borderless paragraphs between them. The LibreOffice preview draws
one rule per bordered paragraph in that arrangement; check the rendered pages
for your own spec and target renderer.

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

For separate boxes, separate them with unbordered paragraph content and check
the rendered page: the guide's renderer observations cover the merging case.

`sides` accepts `top`, `left`, `bottom`, `right` (`_BORDER_SIDES` in
`docx_create.py`). OOXML's `CT_PBdr` also allows `between` and `bar`, and the
style-neutralising code in the same file knows all six, but the spec vocabulary
exposes only the four — `"sides": ["between"]` is not a way to draw a
separator between paragraphs.

A paragraph style can also supply a bottom border. `"bottom_border": false`
removes direct `pBdr`; if the base-style chain still paints a bottom border,
the writer emits an explicit `<w:pBdr><w:bottom w:val="nil"/></w:pBdr>` in schema
order to suppress it. An inherited `nil`/`none` needs no extra node.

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

### Renderer differences and verification boundaries

`bottom_border` writes one `w:pBdr` per paragraph; how adjacent borders combine
is the renderer's decision. The merging behaviour described above is what
LibreOffice draws through `docx_preview.py`. The XML is the same in Word, but
which of these behaviours Word reproduces, and at what spacing, depends on
Word's layout engine.

Verify the rendered pages in Word before a document depends on exact rule
pitch. In particular, check the result when a bordered pair crosses a page
break, when a gap paragraph uses `keep_with_next`, and when a border inherited
from a paragraph style neighbours a non-false border object.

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

## 编辑路径的行为约定

- **跨 run 替换一次扫描。** `docx_common.replace_in_paragraph`（`docx_edit replace` 走它）先取 `para.runs` 原文本快照并拼整段，从左到右非重叠枚举原文出现位置，命中归因其覆盖的原 run，每个 run 的改动从右往左应用。新文字继承命中起点 run 的格式并保留命中的换行/制表；新文包含旧文不抢后续命中的预算；旧文等于新文也照数每个命中。返回值是原文出现次数，只覆盖直接 `para.runs`（不含 hyperlink 等包装层）。
- **`docx_edit insert-many` 在写入前逐码点校验 XML 1.0。** `--texts`/`--texts-file` 允许 #x9/#xA/#xD、#x20–#xD7FF、#xE000–#xFFFD、#x10000–#x10FFFF；拒绝其余 C0（0000–0008、000B、000C、000E–001F）、代理项、FFFE、FFFF。首个非法码点给 ASCII 单行 `error: --texts: element ... contains ... U+XXXX at offset ...`，exit `2`、stdout 为空、不保存；API 抛 `InsertTextsError` 文档不动。`\r` 合法（python-docx 写出换行、读回为 `\n`），emoji 合法。批插若遇意外异常，安全网移除本次新增的 body 子元素再抛出。这套校验只适用于 `insert-many`。
- **`docx_read --runs` 的可见 run 口径。** `_iter_visible_runs` 按 XML 顺序用显式栈遍历（深层包装不依赖 Python 调用栈）：进入 `hyperlink`、`fldSimple`、`ins`、`moveTo`、`smartTag`、`customXml`、`dir`、`bdo`，`w:sdt` 只进内容控件内容，`w:r` 产出后停止下钻且不泄漏文本框。`mc:AlternateContent` 不再固定取第一支：按书写顺序取第一条有可见内容的 Choice，跳过整棵 `w:del`/`w:moveFrom` 隐藏子树，原生 OMML 与已识别的旧公式对象是可见性信号，没有可读 Choice 才取 Fallback，全空白保守保留首条 Choice。普通读法 `--text`/`--blocks`/`--md`、段落与文本框文本 API 对纯文本分支用同一选择规则；单个 `w:r` 内部嵌有分支时也按同一混合规则重建它的报告文本，读取不拆 run、不改写该 run 的 XML 或 `rPr`，格式保留；没有分支或数学的 run 沿用 `Run.text` 原口径；`w:r` 内直接嵌原生 `m:oMath`（含经包装元素）时，段落文本与该 run 的 `text` 按共享混合规则包含公式的线性文本，不拆 run、不改其保存的属性。段落直属而无承载 `w:r` 的数学与旧式公式 OLE 占位不计入 run。原生 OMML 在普通读法里带线性边界，`--runs` 仍只清点 `w:r`（正文、表格、文本框；页眉脚只作普通文本读取），复杂域控制 run 仍在清单里、`is_field: true`、文本空，`instrText` 和 `fldSimple/@w:instr` 不进文本。`mixed_format` 只比较直接 `rPr` 的 `(vert_align,bold,italic,size_pt,font)`。公式结构槽被分支整体占据时，选中内容归位到该字段（分式、运算符上下限、定界符、矩阵/方程组等），不追加在父结构后；公式属性元数据内的分支不解析。此规则是确定性文本读取，不协商全部 `Requires` 能力；测量仍以 Word/WPS 实际渲染为准。表格按实际底层 `w:tc` 逐格清点一次：横向或纵向合并的重复网格引用不重复计数，嵌套表继续递归；去重不依赖临时代理对象的内存地址或 GC 时机。深层公式文本、选择器与段落/run/文本框遍历超过 Python 递归深度时改用显式工作栈完成同一规则，不调高解释器限额也不截断；不解除 XML 解析器深度限制，读取不改写该 run 的存储属性；库访问可能对其它内存树产生副作用（如补关系引用），不属于本规则的格式保证，也不承诺整包重存后逐字节相同。
- **静态公式标记拆 run 不丢格式。** `docx_template._fix_formula_markers` 对每个片段 `copy.deepcopy(rpr)`，marker 片段移除旧 `vertAlign` 后按 `RPR_ORDER` 在 `fitText` 后、`rtl` 前插入一个上下标值，非 marker 片段保留原属性（含原上下标）；新 `w:t` 复制源属性（含 `xml:space`），仅在片段头尾有空格时补 `preserve`。带 tab/break/drawing 等非纯文本 run 整体跳过、不改、不计入 repaired 数。
