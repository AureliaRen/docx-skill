# pdf_export.ps1 —— docx → PDF 导出（Word COM）
# MIT License. Part of the docx skill scripts.
#
# 解决什么问题
# ------------
# 把带 OMML 公式的 docx 导出成 PDF，且**文本层必须保留**（公式附近文字能搜到）。
#
# 为什么不用 WPS（硬约束 #43）
#   WPS 导出带 OMML 公式的 docx → PDF **文本层残缺**：公式变成图或整段被丢，
#   PDF 里搜不到公式附近文字。生产验证过一次（10 份 40 页 A4、463 个 OMML 的
#   交付物全部走 Word COM 导出）。Word COM 的 `ExportAsFixedFormat(17)`
#   （17 = wdExportFormatPDF）保留完整文本层。
#
# 用法
# ----
#   .\pdf_export.ps1 -DocxPath <path.docx>              # 输出同目录同名 .pdf
#   .\pdf_export.ps1 -DocxPath <path.docx> -PdfPath <out.pdf>
#   .\pdf_export.ps1 -DocxPath <path.docx> -UpdateFields # 先更新域并写回原 docx，再导出
#
# -UpdateFields 的语义与副作用
# ----------------------------
#   默认（不给 -UpdateFields）只读打开：不更新域、不 Save，原 docx 一个字节都不动；
#   已知限制：目录（TOC）、交叉引用（REF）、SEQ、文档属性等字段若缓存陈旧，导出的
#   PDF 会沿用旧缓存，需要调用方先用 Word/F9 更新或显式加 -UpdateFields。
#   给了 -UpdateFields：以 ReadOnly=$false 可写打开原 docx，先更新正文所有字段
#   （$doc.Fields.Update()），再遍历其余可用的 StoryRanges（页眉/页脚/脚注/尾注/
#   批注/文本框等）及其 NextStoryRange 链更新域，随后 $doc.Save() 把新的字段缓存
#   **原地写回原 docx**（副作用：原文件会被修改，Word 可能整体重写 OOXML 序列化、
#   元数据/修改时间也会变化；重要文件请先备份），最后才导出 PDF。保存后原 docx
#   已更新，即使随后 PDF 导出失败也不会回滚。更新或保存抛异常时不导出，异常向上
#   抛出，finally 仍会 Close/Quit/释放 COM；失败时 Close($false) 不保存未落盘改动。
#
# 坑
# --
# - 默认 `Documents.Open` 第三个参数 $true = ReadOnly：只读打开不占用原文件，
#   也不给原 docx 写"最近打开"之类的脏数据。只有 -UpdateFields 才用 $false 可写打开。
# - COM 对象必须 try/finally 兜底：任何一步抛异常都要 `Quit()`，否则留僵尸
#   WINWORD 进程占文件句柄（任务管理器里杀不干净就锁目录）。
# - `$doc.Close($false)` 的 $false = 不保存：默认路径导出不修改文档；-UpdateFields
#   已在导出前显式 Save()，关闭时不需要也不应再次保存。
# - Word 路径必须是绝对路径（COM 对相对路径的解析依赖进程工作目录，不可靠）。
# - 遍历 StoryRanges 而非硬编码 Header/Footer 下标：没有内容的 story 不枚举、字段数为 0
#   就跳过，NextStoryRange 可能为 $null，逐条判空避免对不可用 story 调用报错。
#   PowerShell 5.1 / 7 都能跑，不依赖任何外部模块。

param(
    [Parameter(Mandatory = $true)]
    [string]$DocxPath,
    [string]$PdfPath,
    [switch]$UpdateFields = $false
)

$ErrorActionPreference = 'Stop'

$docxFull = [System.IO.Path]::GetFullPath($DocxPath)
if (-not [System.IO.File]::Exists($docxFull)) {
    Write-Error "docx not found: $docxFull"
    exit 1
}
if (-not $PdfPath) {
    $PdfPath = [System.IO.Path]::ChangeExtension($docxFull, '.pdf')
}
$pdfFull = [System.IO.Path]::GetFullPath($PdfPath)

Write-Host "docx: $docxFull"
Write-Host "pdf : $pdfFull"

$word = $null
$doc  = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false

    if ($UpdateFields) {
        $word.DisplayAlerts = 0
        # 可写打开：第三个参数 ReadOnly=$false，后续 Save() 会原地写回 docx
        $doc = $word.Documents.Open($docxFull, $false, $false)
        if ($doc.ReadOnly) {
            # 文件带只读属性/只读推荐时 Word 仍可能以只读打开；提前失败，避免 Save 弹窗挂起
            throw "document opened read-only; cannot update fields in place: $docxFull"
        }
        Write-Host "UpdateFields: updating fields in body and other stories"
        $doc.Fields.Update() | Out-Null

        # 1 = wdMainTextStory，正文已在上面更新；其余 story 逐个更新并沿链处理下一节/关联 story
        foreach ($story in $doc.StoryRanges) {
            if ($story.StoryType -ne 1 -and $story.Fields.Count -gt 0) {
                $story.Fields.Update() | Out-Null
            }
            $next = $story.NextStoryRange
            while ($null -ne $next) {
                if ($next.Fields.Count -gt 0) {
                    $next.Fields.Update() | Out-Null
                }
                $next = $next.NextStoryRange
            }
        }

        $doc.Save()
        Write-Host "UpdateFields: original docx updated (field caches refreshed and saved): $docxFull"
    }
    else {
        # 默认路径：只读打开，不更新域、不 Save，原 docx 保持不变
        $doc = $word.Documents.Open($docxFull, $false, $true)   # 第三个 $true = ReadOnly
    }

    $doc.ExportAsFixedFormat($pdfFull, 17)                   # 17 = wdExportFormatPDF
    Write-Host "exported OK"
}
finally {
    if ($doc)  { try { $doc.Close($false) } catch { Write-Warning "Close failed: $_" } }
    if ($word) { try { $word.Quit() }       catch { Write-Warning "Quit failed: $_" } }
    # 释放 COM 引用，帮 GC 收尾（不释放偶尔会留半死的 WINWORD）
    if ($doc)  { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch { Write-Warning "Release doc failed: $_" } }
    if ($word) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch { Write-Warning "Release Word failed: $_" } }
}

if (-not [System.IO.File]::Exists($pdfFull)) {
    Write-Error "PDF was not created: $pdfFull"
    exit 1
}
Write-Host "pdf_export done"
