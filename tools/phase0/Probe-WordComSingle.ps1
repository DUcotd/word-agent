<#
.SYNOPSIS
    执行单个 Word COM 探测，结果写到 JSON。由 Probe-WordCom.ps1 以独立进程+超时调用。

.DESCRIPTION
    为什么一个探测一个进程：某些 COM 调用（如 SaveCopyAs、ExportAsFixedFormat）在特定文档上
    会阻塞数分钟甚至永久挂起。放在同一进程里会让整个探测脚本失去响应，
    也无法区分"这一项慢"和"这一项挂了"。独立进程 + 外部超时能给出确定结论。
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Probe,
    [Parameter(Mandatory = $true)][string]$Fixture,
    [Parameter(Mandatory = $true)][string]$OutFile
)

$ErrorActionPreference = "Stop"
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$src = Join-Path $repoRoot "benchmarks\fixtures\$Fixture"
$workDir = Join-Path $env:TEMP ("wa-probe-" + [guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -ItemType Directory -Force -Path $workDir | Out-Null
$copy = Join-Path $workDir $Fixture
Copy-Item $src $copy -Force

$result = [ordered]@{ id = $Probe; status = "unavailable"; detail = ""; value = $null }
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($copy, $false, $false, $false)

    switch ($Probe) {
        "SaveCopyAs" {
            $before = $doc.FullName
            $out = Join-Path $workDir "copy.docx"
            $doc.SaveCopyAs($out)
            $after = $doc.FullName
            $size = (Get-Item $out -ErrorAction SilentlyContinue).Length
            $result.status = if ($before -eq $after) { "available" } else { "unavailable" }
            $result.detail = "路径未变=$($before -eq $after)，副本 $size 字节"
            $result.value = [ordered]@{ pathUnchanged = ($before -eq $after); byteSize = $size }
        }
        "RangeInformation" {
            $r1 = $doc.Paragraphs.Item(1).Range
            $page = $r1.Information(3)
            $vert = $r1.Information(6)
            $last = $doc.Paragraphs.Item($doc.Paragraphs.Count).Range
            $lastPage = $last.Information(3)
            $result.status = "available"
            $result.detail = "首段 页码=$page 纵向=$vert；末段 页码=$lastPage（-1=不可见）"
            $result.value = [ordered]@{ firstPage = $page; firstVertical = $vert; lastPage = $lastPage }
        }
        "PageBreakBefore" {
            $p = $doc.Paragraphs.Item(2)
            $orig = $p.Format.PageBreakBefore
            $p.Format.PageBreakBefore = $true
            $on = $p.Format.PageBreakBefore
            $p.Format.PageBreakBefore = $false
            $off = $p.Format.PageBreakBefore
            $p.Format.PageBreakBefore = $orig
            $result.status = if ($on -eq -1 -and $off -eq 0) { "available" } else { "unavailable" }
            $result.detail = "True 读回=$on，False 读回=$off（-1=True, 0=False），已还原为 $orig"
            $result.value = [ordered]@{ onValue = $on; offValue = $off; restored = $orig }
        }
        "TableRowBreak" {
            if ($doc.Tables.Count -eq 0) {
                $result.status = "unverified"
                $result.detail = "该 fixture 无表格"
            }
            else {
                $row = $doc.Tables.Item(1).Rows.Item(1)
                $orig = $row.AllowBreakAcrossPages
                $row.AllowBreakAcrossPages = $false
                $off = $row.AllowBreakAcrossPages
                $row.AllowBreakAcrossPages = $true
                $on = $row.AllowBreakAcrossPages
                $row.AllowBreakAcrossPages = $orig
                $result.status = if ($off -eq 0 -and $on -eq -1) { "available" } else { "unavailable" }
                $result.detail = "False 读回=$off，True 读回=$on（0=False, -1=True），已还原"
                $result.value = [ordered]@{ falseValue = $off; trueValue = $on; restored = $orig }
            }
        }
        "OMaths" {
            $n = $doc.OMaths.Count
            $result.status = "available"
            $result.detail = "公式对象数=$n"
            $result.value = $n
        }
        "Counts" {
            $result.status = "available"
            $result.value = [ordered]@{
                paragraphs = $doc.Paragraphs.Count
                fields = $doc.Fields.Count
                bookmarks = $doc.Bookmarks.Count
                revisions = $doc.Revisions.Count
                inlineShapes = $doc.InlineShapes.Count
                shapes = $doc.Shapes.Count
                tables = $doc.Tables.Count
                pages = $doc.ComputeStatistics(2)
            }
            $result.detail = ($result.value | ConvertTo-Json -Compress)
        }
        "PageSetup" {
            $ps = $doc.PageSetup
            $result.status = "available"
            $result.value = [ordered]@{
                paperSize = $ps.PaperSize
                top = [math]::Round($ps.TopMargin, 2)
                bottom = [math]::Round($ps.BottomMargin, 2)
                left = [math]::Round($ps.LeftMargin, 2)
                right = [math]::Round($ps.RightMargin, 2)
                pageWidth = [math]::Round($ps.PageWidth, 2)
                pageHeight = [math]::Round($ps.PageHeight, 2)
            }
            $result.detail = "纸张=$($ps.PaperSize) 上=$([math]::Round($ps.TopMargin,1)) 左=$([math]::Round($ps.LeftMargin,1))pt"
        }
        "ExportPdf" {
            $pdf = Join-Path $workDir "out.pdf"
            $doc.ExportAsFixedFormat($pdf, 17)
            $size = (Get-Item $pdf -ErrorAction SilentlyContinue).Length
            $result.status = if ($size -gt 0) { "available" } else { "unavailable" }
            $result.detail = "PDF $size 字节"
            $result.value = [ordered]@{ byteSize = $size; path = $pdf }
        }
        "UndoRecord" {
            $ur = $word.UndoRecord
            $p = $doc.Paragraphs.Item(3)
            $orig = $p.Range.Text
            $ur.StartCustomRecord("WAProbe")
            $p.Range.Text = "WA_PROBE_MARKER"
            $applied = $p.Range.Text -like "*WA_PROBE_MARKER*"
            $ur.EndCustomRecord()
            $doc.Undo()
            $restored = ($doc.Paragraphs.Item(3).Range.Text -eq $orig)
            $result.status = if ($applied -and $restored) { "available" } else { "unavailable" }
            $result.detail = "分组修改生效=$applied，撤销后还原=$restored"
            $result.value = [ordered]@{ applied = $applied; undone = $restored }
        }
        "HiddenBookmark" {
            $name = "_WAI_" + [guid]::NewGuid().ToString("N").Substring(0, 12)
            $doc.Bookmarks.Add($name, $doc.Paragraphs.Item(1).Range)
            $exists = $doc.Bookmarks.Exists($name)
            if ($exists) { $doc.Bookmarks.Item($name).Delete() }
            $result.status = if ($exists) { "available" } else { "unavailable" }
            $result.detail = "名称 $($name.Length) 字符，创建成功=$exists（已删除）"
            $result.value = [ordered]@{ nameLength = $name.Length; created = $exists }
        }
        default { $result.detail = "未知探测项：$Probe" }
    }
}
catch {
    $result.status = "unavailable"
    $result.detail = "异常：$($_.Exception.Message)"
}
finally {
    if ($doc -ne $null) { try { $doc.Close(0) } catch {} }
    if ($word -ne $null) { try { $word.Quit(0) } catch {} }
    Remove-Item $workDir -Recurse -Force -ErrorAction SilentlyContinue
}

$result | ConvertTo-Json -Depth 6 | Set-Content -Path $OutFile -Encoding UTF8
Write-Host ("[{0}] {1} :: {2}" -f $result.status, $result.id, $result.detail)
