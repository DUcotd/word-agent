<#
.SYNOPSIS
    一键启动开发环境：证书 → 构建核心包 → 并行启动 Gateway 与任务窗格开发服务器。
#>
[CmdletBinding()]
param(
    [switch]$SkipCert,
    [switch]$Install,
    # 只打印 Gateway 访问令牌然后退出（不启动任何服务）。
    [switch]$ShowToken
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)

<#
    把 Gateway 访问令牌展示出来并复制到剪贴板。

    为什么必须做这一步：任务窗格第一次打开时 token 是空的，
    它会提示"去 %LOCALAPPDATA%\WordAgent\gateway.token 复制"。
    让用户自己去翻一个隐藏目录、再手工选中一整行随机字符串，
    是这类工具最常见的放弃点。启动脚本顺手复制一下，成本几乎为零。
#>
function Show-GatewayToken {
    $candidates = @()
    if ($env:LOCALAPPDATA) { $candidates += (Join-Path $env:LOCALAPPDATA "WordAgent\gateway.token") }
    if ($env:TEMP) { $candidates += (Join-Path $env:TEMP "WordAgent\gateway.token") }

    $found = $candidates | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $found) {
        Write-Host "Gateway 令牌：尚未生成（Gateway 第一次启动时会创建）" -ForegroundColor DarkGray
        Write-Host "              启动完成后重新运行本脚本即可看到。" -ForegroundColor DarkGray
        return
    }

    $token = (Get-Content $found -Raw).Trim()
    if ([string]::IsNullOrWhiteSpace($token)) {
        Write-Host "Gateway 令牌文件是空的：$found" -ForegroundColor Yellow
        return
    }

    <# Set-Clipboard 在非交互 / MTA 会话里会失败，clip.exe 通常还能用。 #>
    $copied = $false
    try { Set-Clipboard -Value $token -ErrorAction Stop; $copied = $true } catch {
        try { $token | clip.exe; $copied = $true } catch { $copied = $false }
    }

    Write-Host ""
    Write-Host "==================== Gateway 访问令牌 ====================" -ForegroundColor Cyan
    Write-Host "  $token" -ForegroundColor White
    Write-Host "=========================================================" -ForegroundColor Cyan
    if ($copied) {
        Write-Host "  已复制到剪贴板。" -ForegroundColor Green
    } else {
        Write-Host "  （剪贴板不可用，请手工选中上面那行复制）" -ForegroundColor Yellow
    }
    Write-Host "  用法：Word → 打开 Word Agent → 设置 → 「Gateway 访问令牌」→ 粘贴 → 保存" -ForegroundColor Gray
    Write-Host "  文件位置：$found" -ForegroundColor DarkGray
    Write-Host ""
}

if ($ShowToken) {
    Show-GatewayToken
    exit 0
}

Push-Location $repoRoot
try {
    if (-not $SkipCert) {
        & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'New-DevCert.ps1')
    }

    Write-Host "构建核心包..." -ForegroundColor Cyan
    pnpm --filter "@word-agent/protocol" --filter "@word-agent/intel" --filter "@word-agent/engine" --filter "@word-agent/tools" run build
    if ($LASTEXITCODE -ne 0) { throw "核心包构建失败" }

    if ($Install) {
        & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'Install-Addin.ps1')
    }

    Write-Host ""
    Write-Host "启动 Gateway (http://127.0.0.1:5178) 与任务窗格 (https://localhost:3000)..." -ForegroundColor Green
    Write-Host "按 Ctrl+C 停止。" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "提示：留白测量/分页诊断还需要 PDF Analyzer，另开一个终端运行：" -ForegroundColor DarkGray
    Write-Host "      powershell -ExecutionPolicy Bypass -File tools/dev/Start-PdfAnalyzer.ps1" -ForegroundColor DarkGray
    Write-Host ""
    Show-GatewayToken
    pnpm -r --parallel --filter "@word-agent/gateway" --filter "@word-agent/addin" run dev
}
finally {
    Pop-Location
}