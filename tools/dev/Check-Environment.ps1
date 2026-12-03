<#
.SYNOPSIS
    环境自检：Node / pnpm / .NET / Python / Word / 证书 / 端口占用。
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Continue'
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$script:fail = $false

function Write-Check {
    param([string]$Name, [bool]$Ok, [string]$Detail)
    if ($Ok) {
        Write-Host ("[OK  ] {0,-22} {1}" -f $Name, $Detail) -ForegroundColor Green
    }
    else {
        Write-Host ("[FAIL] {0,-22} {1}" -f $Name, $Detail) -ForegroundColor Red
        $script:fail = $true
    }
}

Write-Host "=== Word Agent 环境自检 ===" -ForegroundColor Cyan
Write-Host "仓库：$repoRoot"
Write-Host ""

$nodeCmd = Get-Command node -ErrorAction SilentlyContinue
if ($nodeCmd) {
    $nodeVer = (node --version).TrimStart('v')
    Write-Check 'Node.js' ([version]$nodeVer -ge [version]'20.0.0') "v$nodeVer"
}
else {
    Write-Check 'Node.js' $false '未安装'
}

$pnpmCmd = Get-Command pnpm -ErrorAction SilentlyContinue
if ($pnpmCmd) {
    Write-Check 'pnpm' $true (pnpm --version)
}
else {
    Write-Check 'pnpm' $false '未安装'
}

$dotnetLocal = Join-Path $repoRoot '.tools\dotnet\dotnet.exe'
if (Test-Path $dotnetLocal) { $dotnetExe = $dotnetLocal }
elseif (Get-Command dotnet -ErrorAction SilentlyContinue) { $dotnetExe = 'dotnet' }
else { $dotnetExe = $null }

if ($dotnetExe) {
    $sdks = & $dotnetExe --list-sdks 2>$null
    $sdk10 = $sdks | Where-Object { $_ -match '^10\.' } | Select-Object -First 1
    if ($sdk10) { Write-Check '.NET SDK 10' $true $sdk10 }
    else { Write-Check '.NET SDK 10' $false '未找到 10.x SDK' }
}
else {
    Write-Check '.NET SDK 10' $false '未安装'
}

$pythonCmd = Get-Command python -ErrorAction SilentlyContinue
if ($pythonCmd) {
    $pyVer = (python --version 2>&1) -join ' '
    Write-Check 'Python' $true $pyVer
    $fitzOut = (python -c "import fitz; print(fitz.__doc__.splitlines()[0])" 2>&1) -join ' '
    Write-Check 'PyMuPDF' ($LASTEXITCODE -eq 0) $fitzOut
}
else {
    Write-Check 'Python' $false '未安装'
}

$wordPath = 'C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE'
if (Test-Path $wordPath) {
    Write-Check 'Microsoft Word' $true (Get-Item $wordPath).VersionInfo.FileVersion
}
else {
    Write-Check 'Microsoft Word' $false '未找到 WINWORD.EXE'
}

$certPath = Join-Path $repoRoot 'certs\localhost.pem'
if (Test-Path $certPath) { Write-Check '开发证书' $true $certPath }
else { Write-Check '开发证书' $false '未生成，运行 tools/dev/New-DevCert.ps1' }

# 5180 是 PDF Analyzer（固定端口）；5179 是 Word Bridge（实际端口随机，这里只是惯例值）。
foreach ($port in @(3000, 5178, 5179, 5180)) {
    $conn = Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue
    if ($conn) {
        Write-Host ("[INFO] 端口 {0,-15} 已占用（服务运行中）" -f $port) -ForegroundColor DarkGray
    }
    else {
        Write-Host ("[INFO] 端口 {0,-15} 空闲" -f $port) -ForegroundColor DarkGray
    }
}

Write-Host ""
if ($script:fail) {
    Write-Host "存在未满足的必需项，请先修复。" -ForegroundColor Red
    exit 1
}
Write-Host "环境自检通过。" -ForegroundColor Green
exit 0
