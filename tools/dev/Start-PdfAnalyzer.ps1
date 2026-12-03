#requires -Version 5.1
<#
.SYNOPSIS
    启动 PDF Analyzer（Python + PyMuPDF），并把地址与 token 打印出来。

.DESCRIPTION
    为什么单独一个脚本：PDF Analyzer 是**可选**服务，
    用户不装它也能用基础的格式修改；但"留白测量 / 分页诊断"必须靠它。
    把启动与凭证获取做成一条命令，用户不需要去翻文档找端口和 token 文件。

    端口固定 5180，与加载项 DEFAULT_PDF_ANALYZER_URL 保持一致——
    两边不一致的后果是"设置里填对了也永远连不上"。
#>
[CmdletBinding()]
param(
    [int]$Port = 5180,
    [string]$Python = ''
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$serviceDir = Join-Path $repoRoot 'services\pdf-analyzer'

if (-not (Test-Path $serviceDir)) { throw "找不到 PDF Analyzer 目录：$serviceDir" }

if (-not $Python) {
    # 优先用带 PyMuPDF 的解释器；仓库记录过两个可用路径。
    $candidates = @(
        'D:\miniforge3\python.exe',
        (Join-Path $env:LOCALAPPDATA 'Programs\Python\Python313\python.exe'),
        'python'
    )
    foreach ($candidate in $candidates) {
        if ($candidate -eq 'python' -or (Test-Path $candidate)) {
            $Python = $candidate
            break
        }
    }
}

Write-Host "启动 PDF Analyzer（$Python）于 127.0.0.1:$Port ..." -ForegroundColor Cyan
Push-Location $serviceDir
try {
    # 服务自己会在状态目录写 pdf-analyzer.token / pdf-analyzer.port，
    # 这里先把路径算出来，启动后直接告诉用户填什么。
    $stateDir = if ($env:WORDAGENT_STATE_DIR) { $env:WORDAGENT_STATE_DIR } else { Join-Path $env:LOCALAPPDATA 'WordAgent' }
    $tokenFile = Join-Path $stateDir 'pdf-analyzer.token'

    Write-Host ""
    Write-Host "启动后在加载项「设置 → PDF Analyzer」填入：" -ForegroundColor Yellow
    Write-Host "  地址  : http://127.0.0.1:$Port"
    Write-Host "  Token : 见 $tokenFile"
    Write-Host ""
    Write-Host "按 Ctrl+C 停止。" -ForegroundColor DarkGray
    Write-Host ""

    & $Python -m pdf_analyzer --port $Port
}
finally {
    Pop-Location
}
