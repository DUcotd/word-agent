<#
.SYNOPSIS
    以可复现的方式启动 Word 并打开指定测试文档，用于 Phase 0 真机验证。

.DESCRIPTION
    测试隔离要求：所有修改类测试只能作用于独立测试文档副本。
    本脚本拒绝打开 benchmarks/fixtures 以外的文档，避免把用户正在使用的正式文档卷进自动化测试。

.PARAMETER Document
    benchmarks/fixtures 下的文件名，默认 thesis-30p.docx。

.PARAMETER Wait
    启动后等待多少秒再返回，给 Word 与加载项加载留时间。
#>
[CmdletBinding()]
param(
    [string]$Document = "thesis-30p.docx",
    [int]$Wait = 20
)

$ErrorActionPreference = "Stop"
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$fixturesDir = Join-Path $repoRoot "benchmarks\fixtures"
$docPath = Join-Path $fixturesDir $Document

if (-not (Test-Path $docPath)) {
    throw "测试文档不存在：$docPath（先运行 tools/fixtures/Generate-Fixtures.py）"
}

$resolved = [System.IO.Path]::GetFullPath($docPath)
$fixturesFull = [System.IO.Path]::GetFullPath($fixturesDir)
if (-not $resolved.StartsWith($fixturesFull, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "拒绝打开 fixtures 目录以外的文档：$resolved"
}

Write-Host "打开测试文档：$resolved" -ForegroundColor Cyan

$word = Get-Process WINWORD -ErrorAction SilentlyContinue
if (-not $word) {
    $quoted = [char]34 + $resolved + [char]34
    Start-Process -FilePath "C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE" -ArgumentList $quoted
}
else {
    Write-Host "Word 已在运行，直接打开文档" -ForegroundColor Yellow
    Start-Process -FilePath $resolved
}

Write-Host "等待 $Wait 秒让 Word 与加载项完成加载..." -ForegroundColor Cyan
Start-Sleep -Seconds $Wait

$word = Get-Process WINWORD -ErrorAction SilentlyContinue
if ($word) {
    Write-Host "Word 进程 PID：$($word.Id -join ",")" -ForegroundColor Green
}
else {
    Write-Warning "未检测到 WINWORD 进程，可能启动失败或已退出。"
}
