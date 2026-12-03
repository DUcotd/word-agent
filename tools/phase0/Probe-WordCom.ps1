<#
.SYNOPSIS
    逐项运行 Word COM 探测，每项独立进程 + 硬超时，汇总为 JSON 报告。

.DESCRIPTION
    每项一个进程的原因：某些 COM 调用（SaveCopyAs / ExportAsFixedFormat）在特定文档上会挂起，
    放在同一进程会让整个探测失去响应。独立进程 + 超时能区分"慢"与"挂了"，
    并保证挂了的那一项不影响其余结论。

.PARAMETER Fixture
    benchmarks/fixtures 下的文件名。

.PARAMETER TimeoutSeconds
    单项超时秒数，默认 90。
#>
[CmdletBinding()]
param(
    [string]$Fixture = "thesis-30p.docx",
    [int]$TimeoutSeconds = 90
)

$ErrorActionPreference = "Continue"
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$probeScript = Join-Path $PSScriptRoot "Probe-WordComSingle.ps1"
$outDir = Join-Path $repoRoot "docs\phase0"
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
$tmp = Join-Path $env:TEMP ("wa-probes-" + [guid]::NewGuid().ToString("N").Substring(0,8))
New-Item -ItemType Directory -Force -Path $tmp | Out-Null

# 表格类探测需要带表格的 fixture
$probes = @(
    @{ id = "Counts";          fixture = $Fixture },
    @{ id = "PageSetup";       fixture = $Fixture },
    @{ id = "RangeInformation";fixture = $Fixture },
    @{ id = "PageBreakBefore"; fixture = $Fixture },
    @{ id = "HiddenBookmark";  fixture = $Fixture },
    @{ id = "TableRowBreak";   fixture = "table-dense.docx" },
    @{ id = "OMaths";          fixture = "equations-omml.docx" },
    @{ id = "ExportPdf";       fixture = $Fixture },
    @{ id = "UndoRecord";      fixture = $Fixture },
    @{ id = "SaveCopyAs";      fixture = $Fixture }
)

$results = @()
foreach ($p in $probes) {
    $outFile = Join-Path $tmp ("$($p.id).json")
    Write-Host ""
    Write-Host "=== $($p.id) ($($p.fixture)) ===" -ForegroundColor Cyan
    $proc = Start-Process -FilePath "powershell.exe" -ArgumentList @(
        "-NoProfile", "-ExecutionPolicy", "Bypass",
        "-File", "`"$probeScript`"",
        "-Probe", $p.id,
        "-Fixture", $p.fixture,
        "-OutFile", "`"$outFile`""
    ) -PassThru -NoNewWindow -RedirectStandardOutput (Join-Path $tmp "$($p.id).out") -RedirectStandardError (Join-Path $tmp "$($p.id).err")

    $finished = $proc.WaitForExit($TimeoutSeconds * 1000)
    if (-not $finished) {
        try { $proc.Kill() } catch {}
        Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        $results += [ordered]@{ id = $p.id; fixture = $p.fixture; status = "unavailable"; detail = "超时 $TimeoutSeconds 秒未返回（该 COM 调用在此文档上挂起）"; value = $null }
        Write-Host "[timeout    ] $($p.id)" -ForegroundColor Red
        continue
    }

    $outText = Get-Content (Join-Path $tmp "$($p.id).out") -Raw -ErrorAction SilentlyContinue
    if ($outText) { Write-Host $outText.Trim() }

    if (Test-Path $outFile) {
        $j = Get-Content $outFile -Raw | ConvertFrom-Json
        $results += [ordered]@{ id = $p.id; fixture = $p.fixture; status = $j.status; detail = $j.detail; value = $j.value }
    }
    else {
        $err = Get-Content (Join-Path $tmp "$($p.id).err") -Raw -ErrorAction SilentlyContinue
        $results += [ordered]@{ id = $p.id; fixture = $p.fixture; status = "unavailable"; detail = "无结果文件：$($err -replace "\s+", " ")".Trim(); value = $null }
        Write-Host "[no-result  ] $($p.id)" -ForegroundColor Red
    }
}

# 补一次 Word 版本信息
$verInfo = [ordered]@{}
try {
    $w = New-Object -ComObject Word.Application
    $w.Visible = $false
    $verInfo.version = $w.Version
    $verInfo.build = $w.Build
    $verInfo.operatingSystem = $w.OperatingSystem
    $w.Quit(0)
}
catch { $verInfo.error = $_.Exception.Message }

$report = [ordered]@{
    probedAt = (Get-Date).ToString("o")
    host = "PowerShell $($PSVersionTable.PSVersion) / Word COM 后期绑定"
    word = $verInfo
    results = $results
    summary = [ordered]@{
        available = @($results | Where-Object { $_.status -eq "available" }).Count
        unavailable = @($results | Where-Object { $_.status -eq "unavailable" }).Count
        unverified = @($results | Where-Object { $_.status -eq "unverified" }).Count
        total = $results.Count
    }
}

$outPath = Join-Path $outDir "com-probe.json"
$report | ConvertTo-Json -Depth 8 | Set-Content -Path $outPath -Encoding UTF8
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue

Write-Host ""
Write-Host ("可用 {0} / 不可用 {1} / 待验证 {2}（共 {3}）" -f $report.summary.available, $report.summary.unavailable, $report.summary.unverified, $report.summary.total) -ForegroundColor Cyan
Write-Host "报告：$outPath" -ForegroundColor Cyan
