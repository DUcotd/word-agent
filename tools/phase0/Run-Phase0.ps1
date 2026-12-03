<#
.SYNOPSIS
    Phase 0 真机验证一键脚本：证书 → 构建 → 启动收集器 → 启动开发服务器 → 侧载 → 启动 Word。

.DESCRIPTION
    脚本本身不点击任何 Word UI 按钮，也不伪造任何探测结果。
    它只负责把环境准备好，然后等待诊断页把真实报告 POST 给收集器。

.PARAMETER SkipInstall
    跳过侧载注册。

.PARAMETER TimeoutSeconds
    等待报告的最长时间。
#>
[CmdletBinding()]
param(
    [switch]$SkipInstall,
    [int]$TimeoutSeconds = 600
)

$ErrorActionPreference = "Stop"
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
Push-Location $repoRoot

try {
    Write-Host "=== 1/6 证书 ===" -ForegroundColor Cyan
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot "..\dev\New-DevCert.ps1")

    Write-Host "=== 2/6 构建核心包 ===" -ForegroundColor Cyan
    pnpm --filter "@word-agent/protocol" --filter "@word-agent/intel" --filter "@word-agent/engine" --filter "@word-agent/tools" run build
    if ($LASTEXITCODE -ne 0) { throw "核心包构建失败" }

    Write-Host "=== 3/6 启动报告收集器 ===" -ForegroundColor Cyan
    Start-Process -FilePath "node" -ArgumentList "tools/phase0/collector.mjs" -NoNewWindow
    Start-Sleep -Seconds 2

    Write-Host "=== 4/6 启动任务窗格开发服务器 ===" -ForegroundColor Cyan
    Start-Process -FilePath "pnpm" -ArgumentList "--filter", "@word-agent/addin", "run", "dev" -NoNewWindow
    Start-Sleep -Seconds 8

    if (-not $SkipInstall) {
        Write-Host "=== 5/6 侧载注册 ===" -ForegroundColor Cyan
        & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot "..\dev\Install-Addin.ps1")
    }

    Write-Host "=== 6/6 启动 Word ===" -ForegroundColor Cyan
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot "Launch-Word.ps1")

    Write-Host ""
    Write-Host "环境已就绪。请在 Word 中打开 Word Agent 任务窗格并切到诊断页点击运行。" -ForegroundColor Yellow
    Write-Host "报告会自动 POST 到 http://127.0.0.1:5199/report" -ForegroundColor Yellow
    Write-Host ""

    $reportPath = Join-Path $repoRoot "docs\phase0\phase-0-report.json"
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        if (Test-Path $reportPath) {
            Write-Host "已收到报告：$reportPath" -ForegroundColor Green
            break
        }
        Start-Sleep -Seconds 5
    }

    if (-not (Test-Path $reportPath)) {
        Write-Warning "在 $TimeoutSeconds 秒内没有收到报告。请确认任务窗格已打开且诊断已运行。"
    }
}
finally {
    Pop-Location
}
