<#
.SYNOPSIS
    将 Word 加载项侧载注册到当前用户（开发者模式）。
#>
[CmdletBinding()]
param(
    [string]$ManifestPath,
    [string]$Id
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
if (-not $ManifestPath) { $ManifestPath = Join-Path $repoRoot 'apps\addin\manifest.xml' }
$ManifestPath = [System.IO.Path]::GetFullPath($ManifestPath)

if (-not (Test-Path $ManifestPath)) {
    throw "找不到清单文件：$ManifestPath"
}

[xml]$manifest = Get-Content -Path $ManifestPath -Raw -Encoding UTF8
$ns = New-Object System.Xml.XmlNamespaceManager($manifest.NameTable)
$ns.AddNamespace('o', 'http://schemas.microsoft.com/office/appforoffice/1.1')

$idNode = $manifest.SelectSingleNode('//o:Id', $ns)
if (-not $idNode) { throw '清单缺少 <Id> 节点' }
if (-not $Id) { $Id = $idNode.InnerText.Trim() }

$sourceNode = $manifest.SelectSingleNode('//o:SourceLocation', $ns)
$sourceLocation = $null
if ($sourceNode) { $sourceLocation = $sourceNode.GetAttribute('DefaultValue') }

Write-Host "加载项 Id       : $Id"
Write-Host "清单路径        : $ManifestPath"
Write-Host "SourceLocation  : $sourceLocation"

if ($sourceLocation) {
    try {
        $uri = [Uri]$sourceLocation
        $client = New-Object System.Net.Sockets.TcpClient
        $task = $client.ConnectAsync($uri.Host, $uri.Port)
        $connected = $task.Wait(3000) -and $client.Connected
        $client.Close()
        if ($connected) {
            Write-Host "开发服务器可达  : 是 ($($uri.Host):$($uri.Port))" -ForegroundColor Green
        }
        else {
            Write-Warning "开发服务器不可达：$($uri.Host):$($uri.Port)。请先运行 pnpm dev:addin。"
        }
    }
    catch {
        Write-Warning "无法解析 SourceLocation：$sourceLocation"
    }
}

$devKey = 'HKCU:\SOFTWARE\Microsoft\Office\16.0\WEF\Developer'
if (-not (Test-Path $devKey)) {
    New-Item -Path $devKey -Force | Out-Null
    Write-Host "已创建开发者注册表项" -ForegroundColor Green
}

New-ItemProperty -Path $devKey -Name $Id -Value $ManifestPath -PropertyType String -Force | Out-Null
Write-Host "已注册加载项（重启 Word 后生效）" -ForegroundColor Green
Write-Host ""
Write-Host "验证方式：打开 Word → 插入 → 我的加载项 → 开发者加载项" -ForegroundColor Cyan
Write-Host "清除方式：powershell -ExecutionPolicy Bypass -File tools/dev/Uninstall-Addin.ps1" -ForegroundColor Cyan
Write-Host ""
Write-Host "下一步（第一次使用必须做）：把 Gateway 访问令牌填进任务窗格" -ForegroundColor Yellow
Write-Host "  运行：powershell -ExecutionPolicy Bypass -File tools/dev/Start-Dev.ps1 -ShowToken" -ForegroundColor Gray
Write-Host "  它会打印令牌并复制到剪贴板，然后粘到 设置 → Gateway 访问令牌。" -ForegroundColor Gray
Write-Host "  不填的话，检查清单会显示「访问令牌 ✕」，聊天请求会被 Gateway 拒绝（401）。" -ForegroundColor DarkGray
