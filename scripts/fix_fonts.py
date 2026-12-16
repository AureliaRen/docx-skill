# -*- coding: utf-8 -*-
r"""fix_fonts.py —— docx 字体统一（v2 样式层 + v3 手动大标题 合并版，就地改写 .docx）

解决什么问题
------------
中英混排 docx 的字体乱象：正文该宋体/标题该微软雅黑却五花八门，公式（OMML）
的西文字体被 eastAsia 设置连带污染。本工具一次跑完三层，另加公式 run 那一遍：

1. **样式层**（v2）：``Normal`` → eastAsia=宋体；``Heading*``/``Title`` → eastAsia=微软雅黑；
   ``docDefaults`` → 宋体。样式改了，正文跟着样式走的部分自动对齐。
2. **run 层**（v2）：所有 ``w:r`` 按所在段落是否 heading 分派 eastAsia
   （heading/Title → 雅黑，否则宋体）；ascii/hAnsi/cs 一律 Times New Roman。
3. **手动大标题**（v3）：``w:sz >= --heading-threshold``（默认 14pt，内部 ×2 成半磅）
   **且段落无 ``w:pStyle``** 的 run → eastAsia=微软雅黑。这是给"没套标题样式、
   只是手动把字号放大"的独立标题段兜底；「无 pStyle」是判据核心——套了样式的
   段落归样式层管，免得双重分派。

**公式 run 是独立的一遍，不属于上面三层**（跑在 run 层之前，与 ``pStyle`` / ``w:sz`` 无关）：
``m:oMath`` 里的 ``m:r`` 只改 ascii/hAnsi/cs=TNR、``eastAsia`` 只在**缺失**时补 TNR ——
公式的中文/字形由 OMML 自己管理，覆盖已有的 eastAsia 会污染公式观感。判据是**元素自身**
（遍历到的本来就是 ``m:r``），不靠 ``id()`` 反查 ``m:oMath`` 的后代（见「踩过的坑」）。

接口
----
::

    python fix_fonts.py <docx> [<docx2> ...] [--heading-threshold 14]

就地改写（临时文件 + shutil.move，先写后挪，中断不损原文件）。可一次传多个文件。
每个文件收尾打一行 ``正文 B  标题 H  手动大标题 K  公式 N 处（M 个 run）``：
``N`` 是 ``m:oMath`` 对象数，``M`` 是这些公式里的 ``m:r`` 总数（旧版只给一个数，
且它恒为 0 —— 见「踩过的坑」）。

两条铁律（硬约束 #42；违反任意一条 Word 就报「文件可能已损坏」）
--------------------------------------------------------------
1. ``dedupe_rpr()``：``w:rPr`` 内**同名子元素只留最后一个**——OOXML 对 rPr 的
   子元素是 xsd:sequence 且多数 maxOccurs=1，重复即 schema 非法；实测 Word/WPS
   打开含重复 ``w:rFonts`` 的文件直接弹修复提示。
2. ``set_fonts()``：删旧 ``w:rFonts`` 后必须 ``rpr.insert(0, rf)``——
   **``w:rFonts`` 必须是 ``w:rPr`` 的第一个子元素**（CT_RParaProps 的序列首位）。
   ``append`` 放到尾部 Word 判非法。v2/v3 各踩一次才通。

踩过的坑
--------
- zip 就地改写必须"全部读入内存 → 写临时文件 → shutil.move"；边读边写同一
  zip 会把自己截断。
- 阈值单位：界面给 pt，XML 里 ``w:sz`` 是**半磅**（14pt = 28）；不做 ×2 换算
  就会把 7pt 当 14pt，全文档误判。
- **公式 run 曾经用 ``id()`` 集合判归属，那是错的，已删除。** 旧写法先把
  ``m:oMath`` 的每个后代元素的 ``id()`` 收进一个集合，再在 ``p.findall(w:r)``
  里靠 ``id(r) in math_ids`` 判「这是公式 run」。两层都坏：
  ① ``m:oMath`` 里装的是 ``m:r``（math 命名空间），``w:r`` 数量恒为 0，
  ``p.findall(w:r)`` 一个都取不到，公式分支**从未执行**；
  ② CPython 回收临时 proxy 后地址会复用，后来的普通 ``w:r`` 撞上旧地址就被
  误判成公式 run —— 收尾那行于是打出「公式 1」「公式 2」这种**幽灵计数**。
  现在的判据是元素自身：``for mr in om.iter(m:r)``，不再有 id 集合。
- lxml 序列化时 ``standalone=True`` 是 Word 原文件的形态，缺了也不致命，
  但保持一致让 diff 最小。
"""
from __future__ import annotations

import argparse
import os
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import _bootstrap  # noqa: F401 - flat-layout bootstrap + minidom / UTF-8 fallbacks

from lxml import etree  # noqa: E402

# `InputError` / `_check_input` 定义在仅 stdlib 的 `docx_input`，`docx_read` 重导出同一对象。
# 这里只 import、不复制判定；轻量字体工具不必为守卫拉起 python-docx。
from docx_input import InputError, _check_input  # noqa: E402
# D-008: reuse the remote root-element repair so the bare-zipfile output gets
# the same full xmlns declaration set + rewritten mc:Ignorable that
# docx_utils.write() applies automatically to every part it serializes.
from docx_utils import W, M, finalize_output, fix_root_any, wtag as q  # noqa: E402


# ---- 哪些部件跑 run 层与公式层 ----
# ``word/document.xml`` 不是唯一带 ``<m:oMath>`` 的部件：页眉、页脚、脚注、
# 尾注各自是独立部件，也都是公式的正常落点；页眉页脚还各自带普通 ``w:r``。
# 只扫正文意味着「整份文档的字体已统一」这句话，对它从未打开过的每个部件
# 都不成立 —— 而 stdout 照样报成功。
#
# 部件按**包里的成员名**选，不硬编码 ``header1.xml``：有几个是这份文档的
# 属性，不是格式的属性。``sorted(names)`` 过正则再 ``zf.read``，与
# ``docx_validate._RUN_PROPERTY_PARTS`` 同一套选法。不存在的部件本来就不在
# ``names`` 里，自然不被扫 —— 没有页眉的文档才是常态。
#
# 单一事实源在 ``docx_validate._OMML_PARTS``；这里**照抄**那段正则与它的
# 理由，而不是 ``import``：``fix_fonts`` 是独立 CLI，``docx_validate`` 另有
# 自己的 import 面（``docx_utils`` 等），跨脚本 import 会把两条依赖链缠在
# 一起。两处形状必须一致，改一处要同步另一处。
_OMML_PARTS = re.compile(
    r"^word/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$")


# ---- 铁律 1：rPr 内同名子元素只留最后一个 ----
def dedupe_rpr(rpr) -> None:
    by_tag: dict[str, list] = {}
    for child in list(rpr):
        by_tag.setdefault(child.tag, []).append(child)
    for tag, els in by_tag.items():
        for e in els[:-1]:
            rpr.remove(e)


# ---- 铁律 2：rFonts 必须是 rPr 第一个子元素（insert(0)，不是 append）----
def set_fonts(rpr, ea: str) -> None:
    for old in rpr.findall(q("rFonts")):
        rpr.remove(old)
    rf = etree.Element(q("rFonts"))
    rf.set(q("ascii"), "Times New Roman")
    rf.set(q("hAnsi"), "Times New Roman")
    rf.set(q("eastAsia"), ea)
    rf.set(q("cs"), "Times New Roman")
    rpr.insert(0, rf)


# ---- D-008：根元素声明收尾（import 复用 docx_utils.fix_root_any）----
def _fix_root_bytes(data: bytes) -> bytes:
    """Apply fix_root_any() to a serialized XML part via a temp file.

    fix_root_any() 吃磁盘路径（读文本→改根元素→写回），本脚本是
    lxml→blobs→zip 内存管线，故用临时文件中转一次：把序列化结果落盘、
    修复根元素 xmlns 声明集 + mc:Ignorable，再读回 bytes 进 zip。
    """
    fd, name = tempfile.mkstemp(suffix=".xml", prefix="fontfix_root_")
    os.close(fd)
    tmp = Path(name)
    try:
        tmp.write_bytes(data)
        fix_root_any(tmp)
        return tmp.read_bytes()
    finally:
        tmp.unlink(missing_ok=True)


def _counts() -> dict[str, int]:
    """一次运行要累加的计数。五字段名与收尾行的字段顺序绑死，别重排。

    ``body`` / ``head`` / ``manual`` 是 run 层的三类 run，``math`` 是
    ``m:oMath`` 个数，``math_runs`` 是它们的 ``m:r`` 总数。**跨部件累加**：
    页眉里的公式与正文里的公式进同一栏，否则「公式 3 处」这种总数报不出来。
    """
    return {"body": 0, "head": 0, "manual": 0, "math": 0, "math_runs": 0}


def _part_label(parts: list[str]) -> str:
    """``["word/header1.xml", "word/footer1.xml"]`` → ``"header1, footer1"``.

    只留 stem：``word/`` 前缀与 ``.xml`` 后缀是格式常数，每天都一样，
    写进收尾行只是噪音。
    """
    return ", ".join(Path(p).stem for p in parts)


def _para_is_heading(p) -> bool:
    ppr = p.find(q("pPr"))
    if ppr is None:
        return False
    ps = ppr.find(q("pStyle"))
    if ps is None:
        return False
    val = (ps.get(q("val")) or "").lower()
    return val.startswith("heading") or val == "title"


def _owned_runs(p):
    """产出归属于段落 ``p`` 的全部 ``w:r``：按「最近的 ``w:p`` 归属」判定。

    旧写法 ``p.findall(w:r)`` 只拿直接子 run，``w:hyperlink`` / ``w:ins`` /
    ``w:smartTag`` / ``w:sdt`` / ``w:fldSimple`` 等包装层里的 run 静默漏改、
    也不计数。这里改用后代遍历，包装层不再是边界。

    嵌套段落（典型是文本框 ``w:txbxContent`` 里的 ``w:p``）的 run 也是外层
    段落后代，但归内层段落管：祖先链上先碰到 ``w:p`` 或 ``w:txbxContent``
    就说明不归 ``p``。每个 run 只由它最近的段落处理一次，不双计。
    """
    for r in p.iter(q("r")):
        anc = r.getparent()
        while anc is not None and anc is not p:
            if anc.tag == q("p") or anc.tag == q("txbxContent"):
                break
            anc = anc.getparent()
        if anc is p:
            yield r


def _apply_run_layers(root, threshold_half_pt: int,
                      counts: dict[str, int]) -> None:
    """对**一个部件**的根元素跑公式层 + run 层（v2）+ 手动大标题（v3）。

    旧版把这三段写死在 ``_fix_docx()`` 里、只对 ``word/document.xml`` 跑一遍；
    现在抽成一个函数，五类部件各调一次（见模块 docstring 的表）。计数累加进
    调用方传进来的 ``counts``，所以收尾行报的是**整份文档**的数，不是正文的数。

    页眉页脚里的文字 run 是普通 ``w:r``，走的就是下面这套 run 层逻辑——
    不需要第二份实现，也**不要**为它们另写判据：``pStyle`` / ``w:sz`` 在页眉里
    的含义与正文完全相同。
    """

    def set_math_fonts(rpr) -> None:
        """把一个公式 rPr 的 ``w:rFonts`` 重建为 TNR，eastAsia 只补不改。

        ``w:rFonts`` 必须回到 ``w:rPr`` 首位（铁律 2 在 ``m:r`` 里同样成立）。
        eastAsia 先记住原值（多个 rFonts 时取最后一个，与 ``dedupe_rpr`` 的
        「留最后一个」口径一致），**缺失**才补 TNR —— 公式的中文/字形由 OMML
        自管，覆盖已有 eastAsia 会污染公式观感。
        """
        ea = None
        for old in rpr.findall(q("rFonts")):
            ea = old.get(q("eastAsia")) or ea
        dedupe_rpr(rpr)
        for old in rpr.findall(q("rFonts")):
            rpr.remove(old)
        rf = rpr.makeelement(q("rFonts"), {})
        rf.set(q("ascii"), "Times New Roman")
        rf.set(q("hAnsi"), "Times New Roman")
        rf.set(q("cs"), "Times New Roman")
        rf.set(q("eastAsia"), ea or "Times New Roman")
        rpr.insert(0, rf)

    def fix_math_run(mr) -> None:
        """公式 run（``m:r``）：判据是元素自身，不查 id()。

        CT_R 的子元素顺序是 ``m:rPr? → w:rPr? → m:t``，所以缺 ``w:rPr`` 时要插在
        ``m:rPr`` **之后**、``m:t`` **之前**（run 层对 ``w:r`` 用的「首位」规则在
        ``m:r`` 上不成立）。Word for Mac 另外会在 ``m:rPr`` 里复写一份
        ``w:rPr/w:rFonts``（值往往还是 ``Cambria Math``）；那份 Word 渲染时不采用
        （实测按字符取 `Font.NameAscii` 全是外层 `w:rPr` 的 TNR），但留着会让
        「公式字体已统一」在字符串层面永远是假的，所以一并按同一规则改写。
        """
        if mr.find(q("rPr")) is None:
            rpr = etree.Element(q("rPr"))
            mt = mr.find(f"{{{M}}}t")
            if mt is not None:
                mr.insert(mr.index(mt), rpr)          # w:rPr 必须在 m:t 之前
            else:
                mpr = mr.find(f"{{{M}}}rPr")
                mr.insert(1 if mpr is not None else 0, rpr)
        for props in mr.iter(q("rPr")):
            set_math_fonts(props)

    # ---- 公式层：遍历 m:r，判据是元素自身（不再有 id() 集合）----
    for om in root.iter(f"{{{M}}}oMath"):
        counts["math"] += 1
        for mr in om.iter(f"{{{M}}}r"):
            fix_math_run(mr)
            counts["math_runs"] += 1

    # ---- run 层（v2）+ 手动大标题（v3）：段内所有后代 w:r，含包装层内 run ----
    for p in root.iter(q("p")):
        head = _para_is_heading(p)
        ppr = p.find(q("pPr"))
        has_style = ppr is not None and ppr.find(q("pStyle")) is not None
        for r in _owned_runs(p):
            rpr = r.find(q("rPr"))
            if rpr is None:
                rpr = etree.Element(q("rPr"))
                r.insert(0, rpr)
            # v3：手动放大（sz >= 阈值）且段落无 pStyle → 当标题
            is_manual = False
            sz = rpr.find(q("sz"))
            if sz is not None:
                try:
                    big = int(sz.get(q("val"))) >= threshold_half_pt
                    is_manual = big and not has_style
                except (TypeError, ValueError):
                    pass
            dedupe_rpr(rpr)
            set_fonts(rpr, "微软雅黑" if (head or is_manual) else "宋体")
            if head:
                counts["head"] += 1
            elif is_manual:
                counts["manual"] += 1
            else:
                counts["body"] += 1


def _fix_docx(path: Path, threshold_half_pt: int) -> None:
    """就地改一份 .docx：样式层一次，run 层与公式层对五类部件各一次。

    顺序是**正文优先**，且正文的失败语义与其余部件不同：``document.xml``
    解析失败照旧让它抛（正文读不出来就是这份文件坏了）；页眉/页脚/脚注/尾注
    某一个解析失败只跳过该部件。理由见模块 docstring —— 这是个健康检查/编辑
    工具，一个坏页眉不该让整份文档失败，但正文坏了没有「部分成功」可言。
    """
    src = path
    tmp = src.with_suffix(".fontfix.tmp.docx")

    with zipfile.ZipFile(src) as zin:
        names = zin.namelist()
        blobs = {n: zin.read(n) for n in names}

    doc = etree.fromstring(blobs["word/document.xml"])
    styles = etree.fromstring(blobs["word/styles.xml"])

    # ---- 样式层（v2）----
    # 只有 ``word/styles.xml`` 一个部件：样式本来就是全局的，页眉页脚引用的是
    # 同一份 ``Normal`` / ``Heading 1``，逐部件再跑一遍只会重复劳动。
    for st in styles.iter(q("style")):
        sid = st.get(q("styleId")) or ""
        if sid == "Normal":
            ea = "宋体"
        elif sid.lower().startswith("heading") or sid == "Title":
            ea = "微软雅黑"
        else:
            continue
        rpr = st.find(q("rPr"))
        if rpr is None:
            rpr = etree.SubElement(st, q("rPr"))
        dedupe_rpr(rpr)
        set_fonts(rpr, ea)

    for dd in styles.iter(q("docDefaults")):
        rpr = dd.find(f"{q('rPrDefault')}/{q('rPr')}")
        if rpr is None:
            continue
        dedupe_rpr(rpr)
        set_fonts(rpr, "宋体")

    counts = _counts()

    # ---- 正文：先处理，报错语义不变 ----
    _apply_run_layers(doc, threshold_half_pt, counts)
    blobs["word/document.xml"] = _fix_root_bytes(etree.tostring(
        doc, xml_declaration=True, encoding="UTF-8", standalone=True))

    # ---- 页眉 / 页脚 / 脚注 / 尾注：按成员名选，逐个处理 ----
    # ``sorted`` 而不是 ``namelist()`` 的原始顺序：zip 条目顺序是写入方的
    # 一次性产物（Word、python-docx、本脚本各写各的），按名字排才让「跳过
    # 了哪几个」在两次运行之间可比。
    extra_parts = [n for n in sorted(names)
                   if n != "word/document.xml" and _OMML_PARTS.match(n)]
    skipped: list[str] = []
    for part in extra_parts:
        try:
            root = etree.fromstring(blobs[part])
        except (etree.XMLSyntaxError, ValueError) as exc:
            # 跳过而不是失败：见 ``_fix_docx`` 的 docstring。stderr 留一行，
            # 收尾行也记一笔 —— 静默跳过会让 exit 0 变成一句谎话。
            skipped.append(part)
            print(f"warning: {part}: {exc}; fonts in this part were not touched",
                  file=sys.stderr)
            continue
        _apply_run_layers(root, threshold_half_pt, counts)
        blobs[part] = _fix_root_bytes(etree.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone=True))

    blobs["word/styles.xml"] = _fix_root_bytes(etree.tostring(
        styles, xml_declaration=True, encoding="UTF-8", standalone=True))

    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for nm in names:
            zout.writestr(nm, blobs[nm])

    shutil.move(str(tmp), str(src))

    # ---- 收尾一行：五个字段名与顺序不变，新增字段只在有东西可报时出现 ----
    # 「零噪音」与 ``omml_empty_slot`` 那条「无残留不出键」同一套哲学：只有正文
    # 的文档，输出必须和改动前逐字相同。
    line = (f"  正文 {counts['body']}  标题 {counts['head']}"
            f"  手动大标题 {counts['manual']}"
            f"  公式 {counts['math']} 处（{counts['math_runs']} 个 run）")
    scanned = [n for n in extra_parts if n not in skipped]
    if scanned:
        line += f"  页眉页脚 {len(scanned)} 处（{_part_label(scanned)}）"
    if skipped:
        line += f"  跳过 {len(skipped)} 个部件（读不出来）"
    print(f"{line}   [{src.name}]")


def main() -> int:
    ap = argparse.ArgumentParser(
        description="Unify fonts in a .docx (styles + runs + manual headings)")
    ap.add_argument("docx", nargs="+", help=".docx file(s) to fix in place")
    ap.add_argument("--heading-threshold", type=float, default=14.0,
                    help="minimum font size in pt for a styleless run to be "
                         "treated as a manual heading (default: 14)")
    args = ap.parse_args()
    threshold_half_pt = int(round(args.heading_threshold * 2))  # pt → 半磅
    paths = [Path(a) for a in args.docx]

    # ---- 输入校验（P9-C）：**全部**先过一遍，再逐个动手 --------------------
    # 两个理由，都是实测（2026-11-11）：
    #   1. 旧版只查 `p.exists()`，于是目录走 `zipfile.ZipFile` 抛
    #      IsADirectoryError、非 zip 抛 BadZipFile —— 13~14 行 traceback + exit 1；
    #   2. `nargs="+"` 下旧版**边校验边处理**：第一个文件已经被就地改写过，
    #      才发现第二个是垃圾。一次「用法错误」的调用不该改动别的文件，所以
    #      校验先全量跑完，再进改写循环。
# 判定本身来自 `docx_input._check_input`（全仓唯一实现，`docx_read` 重导出）；只把消息里的
    # `--path` 前缀抹掉，本脚本的位置参数叫 `docx`。
    for p in paths:
        try:
            _check_input(str(p))
        except InputError as exc:
            msg = str(exc).replace("--path ", "", 1)
            print(f"error: {msg}", file=sys.stderr)
            return 2

    for p in paths:
        _fix_docx(p, threshold_half_pt)
        finalize_output(p)
    return 0


if __name__ == "__main__":
    sys.exit(main())
