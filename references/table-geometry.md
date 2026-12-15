# 表格几何技术参考

> 本文覆盖 `table_width.py` 的三处宽度一致性、`docx_create.py` 的表格与版面键
> （`keep_together` / `width_frac` / `page_break_before`），以及 `<w:zoom>` 的 schema 坑。
> 判据都是本机实测。

## `docx_create.py` 的两个版面键：`keep_together` 与 `width_frac`

`table_width.py` 管的是**既有文档的列宽**；`docx_create.py` 管的是**生成时就把版面钉住**。两套键各管一件事，别混：

### `keep_together`：表格不跨页（`docx_create.py:1656`，实现 `_keep_rows_together` `:1437-1457`）

`{"type": "table", …, "keep_together": true}`。Word **没有**表级「keep together」属性，所以这个请求必须分两层写：

| 层 | 落点 | 语义 | 代码 |
|---|---|---|---|
| 行 | `w:trPr/w:cantSplit` | 这一行不许被分页切成两半 | `_cant_split()`（`:1425-1434`），走 `docx_utils.TRPR_ORDER` 用 `insert_ordered` 落位 |
| 段 | 单元格内每个段落 `w:pPr/w:keepNext` | 本行把下一行拽住 | `_keep_rows_together()`（`:1437-1457`），除**末行**外每行每段都写 |

**红线：`keepNext` 不是 `trPr` 的子元素。** `TRPR_ORDER`（`scripts/docx_utils.py:1390`）里没有它，写进 `trPr` 会被 Word **静默忽略**，而 `docx_validate` 照样返回 `{"ok": true}` —— 典型的假绿灯。所以这两层必须分开放：`cantSplit` 在 `trPr`，`keepNext` 在 `pPr`。

**`cantSplit` 只禁「拆行」，不禁「表跨页」。** 一张高过一整页的表开了 `keep_together` 仍然会跨页——Word 的行为如此，不是本实现的缺口。它救的是「本来只差两行」的中等表：实测 12 行 + 表头，不开时拆成 6+6 且第 2 页丢表头，开时整表落在一页（LibreOffice 渲染实测）。

**`table_caption` 与紧随的 `table` 默认联动**（`_caption_glues_to_next_table`，`scripts/docx_create.py:1460-1477`），无需 spec 声明：caption 段拿 `keep_with_next`、表首行拿 `cantSplit`。「紧随」是在 **block 列表**上判的（`add_block(doc, block, blocks=blocks, index=i)` 传入 `blocks` 与 `index`），中间插任何一个别的 block 就断开。这属**行为变更**：旧 spec 重跑可能得到不同的分页结果。

**默认 `False`**：不写这个键时 `trPr` 根本不会生成，产物在表格 XML 层与旧版完全一致。

### `width_frac`：按版心比例给图片定宽（`docx_create.py:1667-1673`）

`image` block 的 `width_frac` 是**当前节正文宽的比例**，`0 < f ≤ 1`，与 `width_mm` **互斥**（同给 exit `2`、零写盘）：

```json
{"type": "image", "path": "fig.png", "width_frac": 1.0}
```

- 折算用 `content_width_mm(doc.sections[-1])`，所以跟着纸张与页边距走。**A4 + 左右各 26 mm → 158 mm 正文宽**，于是 `1.0` = 158.01 mm、`0.5` = 79.005 mm（实测）。
- 判定必须是 `is not None` 而不是真值判断：`width_frac: 0.0` 若走 `if block.get("width_frac"):` 会静默落回原尺寸，调用方写下的数字被悄悄换掉。现在 `0.0` 与 `1.5` 一样 exit `2`，报错带合法区间，不 clamp。
- `{"width_frac": null}` 走「没给」分支（保持原尺寸、exit 0）——这是**有意的决策**，别顺手改成崩溃。
- 给了 `width_frac` 就不看 `width_mm`：互斥是校验层先拒绝，不是谁优先。
- 版心宽度只来自纸张与页边距（`content_width_mm(doc.sections[-1])`），跟字形无关；本仓唯一按**字形宽度**估算的是 `docx_footer` 的页脚检查 —— 它读 `hmtx`，P35-C 起覆盖字体**全 `cmap`**（不再是固定字符集；TNR 3678 / SimHei 28522 / SimSun 28849 / 微软雅黑 29905 个码位），并支持 `.ttc` 字体集合（`simsun.ttc` / `msyh.ttc` 按 `w:rFonts` 族名选 face，选不到退 face 0）。

### `page_break_before`：段前分页（`docx_create.py:1084-1086`）

`<w:pageBreakBefore/>` 写在段落的 `<w:pPr>` 里，是 Word 自己在*段落 → 换行和分页*里写的元素。`heading` / `paragraph` 等 block 都吃这个键（`PARA_FORMAT_KEYS`，`:221`），实测 XML 顺序合法、`docx_validate` `ok:true`。

**用它，别用 `{"type": "page_break"}` 空段。** 分页 block 是「空段落 + 分页 run」，位置由 block 顺序决定：多一个、或连着两个，就多出空白页或把内容顶过一页。段前分页跟着段落走，段落挪到哪分页跟到哪。

⚠ **`docx_read` 没有回读通道**：`--blocks` / `--structure` 输出里都没有这个字段（源码 0 命中）。要断言它只能直接读 XML（`pPr.find(qn("w:pageBreakBefore"))`）。

## OOXML 怎么解析列宽

Word/WPS 实测（2026-10-27）：

- `tblLayout` 缺失（autofit）→ 把每格 `<w:tcW>` 当**宽度提示**，列宽按 tcW 比例分配。
- `tblLayout w:type="fixed"` → **只认** `<w:tblGrid><w:gridCol>`，**忽略 tcW**。grid 若是默认
  等分，不管 tcW 写什么每列都一样宽。

第二条是陷阱本体：**python-docx 的 `table.autofit = False` 写的正是 `tblLayout=fixed`**，所以
只设 `cell.width` 会静默得到等宽列。三处必须同时写且自洽：

```xml
<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="TOTAL"/>
          <w:tblLayout w:type="fixed"/>
       <w:tblGrid><w:gridCol w:w="W1"/><w:gridCol w:w="W2"/>...
       <w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="W1"/>
```

单位一律 dxa：**1 cm = 566.93 dxa**，`cm_to_dxa(cm) = int(round(cm / 2.54 * 1440))`。
`tblW` = 各列之和；gridCol = 逐列宽（fixed 下才是渲染依据）；tcW = 该格跨列之和
（`gridSpan > 1` 要累加）。

## 三处宽度必须一致

上面那段骨架的三处不是「都写上就完事」，而是必须**彼此一致**：无论渲染器把哪一处当权威，另外两处都得跟它对齐，否则同一个文件的表现会随改动的先后顺序变——先动 `tblLayout` 再动 `tcW`，与反过来做，出来的列宽能不一样。原文这条规则是：

> Keep all three consistent. Whichever element is authoritative, the other two must agree with it, or you get behaviour that changes depending on which toggle happened last.

落到操作上就是三句：`tblW` = `gridCol` 之和；`gridCol` 逐列等于该列应有宽度；`tcW` 等于该格跨列宽度之和。只改其中一处，另外两处立刻成了新的错配源——后面「常见症状与修法」一节列的四种表现，全都是这个原因。

## 四个子命令

`action` 只接受 `report` / `set` / `sync` / `auto`。`unpacked_dir` 下必须有
`word/document.xml`。表格序号 1-based；不给 `--table` 也不给 `--all` 时作用于全部。

| 模式 | 命令 | 行为 |
|---|---|---|
| `report` | `table_width.py report mydoc/` | 只看不改，打 tblW/tblLayout/gridCol |
| `set` | `set mydoc/ --table 1 --widths 2.4,4.2,2.4,5.6` | 显式给 cm，列数不足补末列 |
| `sync` | `sync mydoc/` | 把第一行 tcW 抄进 grid 再钉死 |
| `auto` | `auto mydoc/ --content-width 14.6` | 文本宽按列均分（默认 14.6 cm） |

**`--widths` 个数与列数不等时，两个方向的处理并不对称**（2026-11-11 实测，2 列表）：

- **多于列数 → exit 2，零写入**：`set --widths 2.4,4.2,2.4,5.6`（4 个值给 2 列）报
  `error: table 1: --widths has 4 values but the table has 2 columns; refusing to drop the extra 2`，
  退出码 `2`，`word/document.xml` 的 SHA256 不变。丢多余的宽度等于静默改写调用方的意图，所以拒收。
- **少于列数 → 补末列，但 stderr 必须说明**：`set --widths 3.0`（1 个值给 2 列）退出 `0`、
  两列都写成 3.00 cm，同时 stderr 打
  `warning: table 1: --widths has 1 values but the table has 2 columns; padded 1 column(s) with 3.00 cm`。
  补末列本身是刻意保留的便利（模板常只量第一列），但**不申报的补全就是在发明调用方没给的宽度**，
  所以补齐一定留痕。

`report` 还会做 tcW vs gridCol 比对（容差 `TOL = 20` dxa ≈0.35 mm），超过打
`! col N: tcW=… != gridCol=…`；若同时 `fixed` 再补 `tblLayout=fixed ignores tcW`，提示跑 `sync`。

**report 先跑**：它把 grid、各格 `tcW`、以及两者是否打架一次打全。不要一上手就 `set`，因为该修哪一步取决于
眼前到底是哪种错配——grid 没跟上 tcW 就是 `sync`，宽度本身就不对才轮到 `set`，盲目先 `set` 会把
本来正确的比例一起改掉。

P47 起所有宽度参数在打开包之前统一校验：`--content-width` 须为有限正数（拒绝 nan、±inf、0、负数、空串和非数字），换算后的 dxa 须为正整数；`--widths` 的逗号列表每项同样须有限为正并产出正整数 dxa（末尾逗号仍保留一个待校验项）。非法 `--content-width` / `--widths` 是单行 `error: --content-width ...` 或 `error: --widths ...`、exit `2`、stdout 为空、XML 字节不动。缺 `set --widths` 仍报 `'set' requires --widths`、exit `1`；`auto` 若每列四舍五入后都是 0 dxa 则 exit `2`。`set --widths` 多于列数 exit `2` 且不写盘，少于列数仍补末列并告警。

**当前退出码口径：**

| 场景 | 退出码 | stderr |
|---|---|---|
| `report` 一份没有表格的文档 | `0` | 无（stdout `no tables found`） |
| `set` / `sync` / `auto` 打没有表格的文档 | `1` | `no tables found; nothing written` |
| `--widths` / `--content-width` 非法 | `2` | 单行原因，零写入 |
| `--widths` 多于列数 / 少于列数 | `2` / `0` | 拒绝多出的值 / 告警并补末列 |
| `sync` 某表规划失败但还有好表 | 好表照写，整体 `0` | `skip table N: <原因>` |
| `sync` 所有表都跳过 | `1` | stdout 为空，零写入 |

> 2026-11-11 的旧读矩阵曾把纯数字解析失败记为 exit `1`、把缺 `--widths` 混为同类；P47 已将非法宽度输入统一为用法错误 exit `2`。`word/document.xml` 缺失分支仍按其运行时实际返回处理。

`sync` 不再从第一行抄 `tcW`。新规划路径 `_read_tcw_checked()` 逐行枚举单元格，用 `gridSpan` 展开覆盖区间，要求每行覆盖全部 n 列且每个 `tcW` 都是正的 dxa 整数（`w:type` 只认缺省或 `dxa`；缺宽度、非正宽度、覆盖列数不对都报 `insufficient tcW info: ...`）。所有行的跨度建立前缀和约束：覆盖列 a..b-1、宽 v 的格声称 `prefix[b] - prefix[a] = v`；从 `prefix[0]=0` 在边界图上传递势值，同一势值被算出两个不同数就报 `contradictory tcW widths: ... (rows disagree)`。被任一行钉住的边界之间差值固定；每一行都合并的受限区间按整数 `_split_width` 均分，余数每列 1 twip 优先给靠前列（6001 分两列 → 3001 + 3000，6001 分三列 → 2001 + 2000 + 2000），并检查每列为正整数、总和等于总宽。只有**没有任何一行**提供 dxa `tcW` 时才退回 `tblGrid`，要求恰好 n 个正整数，否则同样跳过。`_sync_widths()` 先规划全部表再写：坏表逐张在 stderr 记 `skip table N: <原因>`，其余好表照写并 exit `0`；全部被跳过时零写盘、stdout 为空、exit `1`。

### 写盘（三模式共用 `_apply_widths`）

`_ensure_grid` 保证 `tblGrid` 行列对齐并逐 gridCol 写 `w:w`；`_set_tbl_width` 写 `tblW` =
各列之和；`_set_fixed_layout` 写 `tblLayout type="fixed"`；最后遍历 `w:tr`/`w:tc` 按
`gridSpan` 累加写 `tcW`。行高不动。

## 常见症状与修法

| 症状 | 成因 | 修法 |
|---|---|---|
| 每列一样宽 | `tblLayout=fixed` 但 grid 还是默认等分 | `set --widths` 显式给宽度 |
| 编辑某一格后列宽整体跳变 | autofit 模式在按 `tcW` 重算 | 先钉 `fixed`，再跑 `sync` |
| 第一列对、其余全错 | grid 与 `tcW` 不一致 | 先 `report` 看差在哪，再 `sync` |
| 总宽超出页面 | `tblW` 与 grid 之和不等 | `set`（会重算 `tblW`） |

四行的共同根因都是「三处宽度只有一处是对的」。`report` 打出来的 `! col N: …` 就是定位工具。

## w:zoom 的 schema 坑

`docx_create.py` / `docx_template.py` 生成的文档，python-docx 写的是
`<w:zoom w:val="bestFit"/>`。CT_Zoom 把 `w:percent` 声明为 `use="required"`，严格 XSD 直接拒：
`Element '{...}zoom': The attribute '{...}percent' is required but missing.`

```
python scripts/fix_zoom.py file.docx                # 就地修复
python scripts/fix_zoom.py file.docx -o out.docx    # 写到别处
python scripts/fix_zoom.py file.docx --percent 120  # 非默认缩放
```

P47 已移除旧正则 `ZOOM_RE` / `PERCENT_ATTR_RE`，改为 lxml 命名空间感知的解析：

- 用 `XMLParser(resolve_entities=False, no_network=True, remove_blank_text=False, strip_cdata=False)`
  读 UTF-8 字节；`ZOOM_TAG` 与 `PERCENT_ATTR` 是展开名（`W + "zoom"`、`W + "percent"`，
  `W = docx_utils.W_BRACED`），`root.iter(ZOOM_TAG)` 只看真实命名空间。
- 单双引号、属性间任意空白、自闭合或成对标签、任意替代命名空间前缀都一视同仁；外来命名空间
  中同名的 zoom/percent 不算数。
- 只当展开后的 `{W}percent` **不存在**才补属性；已经存在的（包括 Word 写出的
  `bestFit` + `percent` 混合态，例如 138）一律不动，不再归一。
- `touched == 0` 返回原字符串逐字节相同；`touched > 0` 才 `etree.tostring`，并保留原 XML
  声明有无与 `standalone`。畸形 `settings.xml` 抛
  `ValueError("settings.xml is not well-formed XML: ...")`，CLI 在 stderr 打
  `error: <src>: ...` 并返回 `1`（不是 `2`），不创建也不覆盖输出，就地文件不动。
- 旧的无命名空间裸片段若 lxml 报未声明前缀 `w`，会绑定 `w:` 到真实 W URI 重试一次；其他畸形
  不兜底。

仍保留的契约：已有 `w:percent` 不能再加（重复属性让 XML 非法）；zip 重写必须**复用原
`ZipInfo`**，条目顺序才一致；没有 `word/settings.xml` 的包合法（报 `nothing to do` + exit 0）；
幂等，第二次跑报 `zoom element already valid`。纯函数入口
`fix_settings_xml(xml, percent) -> tuple[str, int]`（`tests/` 直接 import）。

## 解包自检

```python
import zipfile
from xml.etree import ElementTree as ET

from docx_utils import W_BRACED as W  # scripts/ on sys.path; the literal has one home

with zipfile.ZipFile("out.docx") as z:
    root = ET.fromstring(z.read("word/document.xml"))

for i, tbl in enumerate(root.iter(W + "tbl"), 1):
    grid = [int(g.get(W + "w")) for g in tbl.iter(W + "gridCol")]
    total = int(tbl.find(f"{W}tblPr/{W}tblW").get(W + "w"))
    assert sum(grid) == total, f"table {i}: gridCol {sum(grid)} != tblW {total}"
    layout = tbl.find(f"{W}tblPr/{W}tblLayout")
    assert layout.get(W + "type") == "fixed"
    for tr in tbl.findall(W + "tr"):
        row = sum(int(tc.find(f"{W}tcPr/{W}tcW").get(W + "w")) for tc in tr.findall(W + "tc"))
        assert row == total, f"table {i}: 该行 tcW {row} != tblW {total}"
```

失败基本就三种：gridCol 没写、tblW 是 `auto` 不是 `dxa`、`gridSpan` 格的 tcW 没累加。
再跑 `python scripts/docx_validate.py out.docx`——它是**健康检查不是 XSD 校验**，`w:zoom` 缺
`w:percent` 这类问题抓不到，那件事归 `scripts/fix_zoom.py`。
