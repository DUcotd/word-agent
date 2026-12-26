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

$pythonExe = $null
if ($env:WORDAGENT_PYTHON -and (Test-Path $env:WORDAGENT_PYTHON)) { $pythonExe = $env:WORDAGENT_PYTHON }
elseif (Get-Command python -ErrorAction SilentlyContinue) { $pythonExe = (Get-Command python).Source }
if ($pythonExe) {
    $pyVer = (& $pythonExe --version 2>&1) -join ' '
    Write-Check 'Python' $true "$pyVer ($pythonExe)"
    $fitzOut = (& $pythonExe -c "import fitz; print(fitz.__doc__.splitlines()[0])" 2>&1) -join ' '
    Write-Check 'PyMuPDF' ($LASTEXITCODE -eq 0) $fitzOut
}
else {
    Write-Check 'Python' $false '未安装（可设置 WORDAGENT_PYTHON）'
}

$wordPath = 'C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE'
if (Test-Path $wordPath) {
    Write-Check 'Microsoft Word' $true (Get-Item $wordPath).VersionInfo.FileVersion
}
else {
    Write-Check 'Microsoft Word' $false '未找到 WINWORD.EXE'
}

$certPath = Join-Path $repoRoot 'certs\localhost.pfx'
if (Test-Path $certPath) { Write-Check '开发证书' $true $certPath }
else { Write-Check '开发证书' $false '未生成，运行 tools/dev/New-DevCert.ps1' }

# 3000 = Vite 开发任务窗格；5178 = Gateway；5180 = PDF Analyzer 默认端口；
# Word Bridge 默认随机端口并写入状态目录 bridge.port；开发代理 /__bridge 惯例为 5181（仅作回退提示）。
$stateDirs = @()
if ($env:WORDAGENT_STATE_DIR) { $stateDirs += $env:WORDAGENT_STATE_DIR }
if ($env:LOCALAPPDATA) { $stateDirs += (Join-Path $env:LOCALAPPDATA 'WordAgent') }
if ($env:TEMP) { $stateDirs += (Join-Path $env:TEMP 'WordAgent') }
$bridgePort = $null
foreach ($dir in $stateDirs) {
    $portFile = Join-Path $dir 'bridge.port'
    if (Test-Path $portFile) {
        $rawPort = (Get-Content $portFile -Raw).Trim()
        if ($rawPort -match '^\d+$') { $bridgePort = [int]$rawPort; break }
    }
}
$ports = @(3000, 5178, 5180)
if ($bridgePort) {
    if ($ports -notcontains $bridgePort) { $ports += $bridgePort }
}
else { $ports += 5181 }
foreach ($port in $ports) {
    $conn = Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue
    if ($conn) {
        Write-Host ("[INFO] 端口 {0,-15} 已占用（服务运行中）" -f $port) -ForegroundColor DarkGray
    }
    else {
        Write-Host ("[INFO] 端口 {0,-15} 空闲" -f $port) -ForegroundColor DarkGray
    }
}
if ($bridgePort) {
    Write-Host ("[INFO] Word Bridge 端口取自 bridge.port：{0}" -f $bridgePort) -ForegroundColor DarkGray
}
else {
    Write-Host "[INFO] 未找到 bridge.port：按开发惯例检查 5181（实际端口以状态目录 bridge.port 为准）" -ForegroundColor DarkGray
}

Write-Host ""
if ($script:fail) {
    Write-Host "存在未满足的必需项，请先修复。" -ForegroundColor Red
    exit 1
}
Write-Host "环境自检通过。" -ForegroundColor Green
exit 0
