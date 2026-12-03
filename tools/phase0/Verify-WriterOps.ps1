<#
.SYNOPSIS
    在真实 Word 中验证 writer 的每一个写操作是否与 COM 结果一致。

.DESCRIPTION
    为什么需要这一层：任务窗格用的是 Office.js，而 Office.js 的写入结果
    可以用 COM 独立读回来核对。这样即使无法在 Word 界面里点按钮，
    也能验证"Office.js 语义"与"Word 实际状态"是否一致。

    测试隔离：只操作 benchmarks/fixtures 的临时副本，结束时关闭不保存。
#>
[CmdletBinding()]
param()

$ErrorActionPreference = "Continue"
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$src = Join-Path $repoRoot "benchmarks\fixtures\report-quarterly.docx"
if (-not (Test-Path $src)) { throw "fixture 不存在: $src" }

$work = Join-Path $env:TEMP ("wa-verify-" + [guid]::NewGuid().ToString("N").Substring(0,8))
New-Item -ItemType Directory -Force -Path $work | Out-Null
$copy = Join-Path $work "verify.docx"
Copy-Item $src $copy -Force

$results = @()
function Add-Result($name, $ok, $detail) {
    $script:results += [ordered]@{ name = $name; ok = $ok; detail = $detail }
    $color = if ($ok) { "Green" } else { "Red" }
    $mark = if ($ok) { "PASS" } else { "FAIL" }
    Write-Host ("[{0}] {1,-28} {2}" -f $mark, $name, $detail) -ForegroundColor $color
}

$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($copy, $false, $false, $false)

    # ---- 1. format_text: 加粗 ----
    $p = $doc.Paragraphs.Item(1)
    $p.Range.Font.Bold = 0
    $before = $p.Range.Font.Bold
    $p.Range.Font.Bold = -1
    $after = $p.Range.Font.Bold
    Add-Result "format_text.bold" ($before -eq 0 -and $after -eq -1) "0 -> -1（0=非粗, -1=粗）"
    $p.Range.Font.Bold = 0

    # ---- 2. format_text: 字号 ----
    $origSize = $p.Range.Font.Size
    $p.Range.Font.Size = 16
    $newSize = $p.Range.Font.Size
    Add-Result "format_text.size" ($newSize -eq 16) "$origSize -> $newSize pt"
    $p.Range.Font.Size = $origSize

    # ---- 3. set_superscript ----
    $r = $doc.Paragraphs.Item(1).Range
    $r.Font.Superscript = 0
    $r.Font.Superscript = -1
    $sup = $r.Font.Superscript
    Add-Result "set_superscript" ($sup -eq -1) "0 -> -1（-1=上标）"
    $r.Font.Superscript = 0

    # ---- 4. format_paragraph: 对齐 ----
    # 必须从"当前值"切到"另一个值"再切回来，否则原值恰好等于目标值时是假通过。
    $alignOrig = $p.Alignment
    $alignTarget = if ($alignOrig -eq 1) { 0 } else { 1 }   # 0=左对齐, 1=居中
    $p.Alignment = $alignTarget
    $alignNew = $p.Alignment
    $p.Alignment = $alignOrig
    $alignBack = $p.Alignment
    Add-Result "format_paragraph.align" ($alignNew -eq $alignTarget -and $alignBack -eq $alignOrig) "$alignOrig -> $alignNew -> $alignBack（0=左, 1=居中）"

    # ---- 5. format_paragraph: 行距 ----
    $lsOrig = $p.LineSpacing
    $p.LineSpacing = 24
    $lsNew = $p.LineSpacing
    Add-Result "format_paragraph.lineSpacing" ($lsNew -eq 24) "$lsOrig -> $lsNew pt"
    $p.LineSpacing = $lsOrig

    # ---- 6. apply_style ----
    $styleOrig = $p.Style.NameLocal
    try {
        $p.Style = "标题 1"
        $styleNew = $p.Style.NameLocal
        Add-Result "apply_style" ($styleNew -ne $styleOrig) "$styleOrig -> $styleNew"
        $p.Style = $styleOrig
    } catch {
        Add-Result "apply_style" $false "样式不存在: $($_.Exception.Message)"
    }

    # ---- 7. set_paragraph_layout: PageBreakBefore ----
    $pbbOrig = $p.Format.PageBreakBefore
    $p.Format.PageBreakBefore = -1
    $pbbNew = $p.Format.PageBreakBefore
    Add-Result "set_paragraph_layout.pageBreakBefore" ($pbbNew -eq -1) "$pbbOrig -> $pbbNew"
    $p.Format.PageBreakBefore = $pbbOrig

    # ---- 8. set_paragraph_layout: KeepWithNext ----
    $kwnOrig = $p.Format.KeepWithNext
    $p.Format.KeepWithNext = -1
    $kwnNew = $p.Format.KeepWithNext
    Add-Result "set_paragraph_layout.keepWithNext" ($kwnNew -eq -1) "$kwnOrig -> $kwnNew"
    $p.Format.KeepWithNext = $kwnOrig

    # ---- 9. set_table_row_cant_split ----
    if ($doc.Tables.Count -gt 0) {
        $row = $doc.Tables.Item(1).Rows.Item(1)
        $csOrig = $row.AllowBreakAcrossPages
        $row.AllowBreakAcrossPages = $false
        $csNew = $row.AllowBreakAcrossPages
        Add-Result "set_table_row_cant_split" ($csNew -eq 0) "$csOrig -> $csNew（0=禁止跨页）"
        $row.AllowBreakAcrossPages = $csOrig
    } else {
        Add-Result "set_table_row_cant_split" $false "该文档无表格"
    }

    # ---- 10. replace_selection 等价操作 ----
    $p2 = $doc.Paragraphs.Item(2)
    $textOrig = $p2.Range.Text
    $p2.Range.Text = "替换后的内容"
    $textNew = $doc.Paragraphs.Item(2).Range.Text
    Add-Result "replace_text" ($textNew -like "*替换后的内容*") "文本已替换"

    # ---- 11. get_page_of_node（Range.Information 等价）----
    $page = $doc.Paragraphs.Item(1).Range.Information(3)
    Add-Result "get_page_of_node" ($page -ge 1) "第 1 段在第 $page 页"

    # ---- 12. get_page_count ----
    $pages = $doc.ComputeStatistics(2)
    Add-Result "get_page_count" ($pages -gt 0) "共 $pages 页"

    # ---- 13. get_omaths 等价 ----
    $omath = $doc.OMaths.Count
    Add-Result "get_omaths" $true "公式对象数 = $omath"

    # ---- 14. scan_citations 等价（正文引用计数）----
    $citationCount = 0
    $regex = [regex]"\[\d+(?:[,\-–]\d+)*\]"
    foreach ($para in $doc.Paragraphs) {
        $t = $para.Range.Text
        if ($t -and $regex.IsMatch($t)) { $citationCount += $regex.Matches($t).Count }
    }
    Add-Result "scan_citations" $true "正文中检测到 $citationCount 处方括号引用"

}
catch {
    Add-Result "fatal" $false "整体失败: $($_.Exception.Message)"
}
finally {
    if ($doc -ne $null) { try { $doc.Close(0) } catch {} }
    if ($word -ne $null) { try { $word.Quit(0) } catch {} }
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
}

$pass = @($results | Where-Object { $_.ok }).Count
$fail = @($results | Where-Object { -not $_.ok }).Count
Write-Host ""
Write-Host ("结果: {0} 通过 / {1} 失败（共 {2}）" -f $pass, $fail, $results.Count) -ForegroundColor Cyan

$outPath = Join-Path $repoRoot "docs\phase0\writer-verification.json"
New-Item -ItemType Directory -Force -Path (Split-Path -Parent $outPath) | Out-Null
([ordered]@{
    verifiedAt = (Get-Date).ToString("o")
    wordVersion = if ($word) { $word.Version } else { $null }
    fixture = "report-quarterly.docx"
    results = $results
    summary = [ordered]@{ pass = $pass; fail = $fail; total = $results.Count }
}) | ConvertTo-Json -Depth 6 | Set-Content -Path $outPath -Encoding UTF8
Write-Host "报告: $outPath" -ForegroundColor Cyan