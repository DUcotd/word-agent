<#
.SYNOPSIS
    移除开发者侧载注册。
#>
[CmdletBinding()]
param([string]$Id)

$ErrorActionPreference = 'Stop'
$devKey = 'HKCU:\SOFTWARE\Microsoft\Office\16.0\WEF\Developer'

if (-not (Test-Path $devKey)) {
    Write-Host "开发者注册表项不存在，无需清理" -ForegroundColor Yellow
    return
}

if ($Id) {
    Remove-ItemProperty -Path $devKey -Name $Id -Force -ErrorAction SilentlyContinue
    Write-Host "已移除加载项 $Id" -ForegroundColor Green
}
else {
    $props = (Get-Item $devKey).Property
    foreach ($p in $props) {
        Remove-ItemProperty -Path $devKey -Name $p -Force -ErrorAction SilentlyContinue
        Write-Host "已移除 $p" -ForegroundColor Green
    }
}

Write-Host "完成。重启 Word 后生效。" -ForegroundColor Cyan
