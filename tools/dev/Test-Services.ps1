<#
.SYNOPSIS
    构建并测试全部 .NET 服务与 Python 服务，输出真实结果。

.DESCRIPTION
    本机环境有三处非显而易见的要求（详见 docs/engineering/ENVIRONMENT.md）：
      1. 必须用仓库内置 SDK（.tools/dotnet），系统未安装；
      2. DOTNET_CLI_HOME / TEMP 必须指向可写目录，否则 MSBuild 直接崩溃；
      3. 运行已编译产物还需要 DOTNET_ROOT。
    这个脚本把这些一次性处理好，让 CI 与人工执行得到同样结果。
#>
[CmdletBinding()]
param([switch]$SkipTests)

$ErrorActionPreference = "Stop"
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dotnetRoot = Join-Path $repoRoot ".tools\dotnet"
$dotnetExe = Join-Path $dotnetRoot "dotnet.exe"
$cliHome = Join-Path $repoRoot ".tools\dotnet-home"
$tempDir = Join-Path $repoRoot ".tools\tmp\msbuild-temp"

if (-not (Test-Path $dotnetExe)) { throw "未找到仓库内置 .NET SDK：$dotnetExe" }

$env:DOTNET_CLI_HOME = $cliHome
$env:DOTNET_ROOT = $dotnetRoot
$env:DOTNET_SKIP_FIRST_TIME_EXPERIENCE = "1"
$env:DOTNET_CLI_TELEMETRY_OPTOUT = "1"
$env:TEMP = $tempDir
$env:TMP = $tempDir
$env:PATH = "$dotnetRoot;$env:PATH"
New-Item -ItemType Directory -Force -Path $cliHome, $tempDir | Out-Null

$failed = $false
function Invoke-Step([string]$Name, [scriptblock]$Body) {
    Write-Host ""
    Write-Host "=== $Name ===" -ForegroundColor Cyan
    & $Body
    if ($LASTEXITCODE -ne 0) {
        Write-Host "FAILED: $Name (exit $LASTEXITCODE)" -ForegroundColor Red
        $script:failed = $true
    }
    else {
        Write-Host "OK: $Name" -ForegroundColor Green
    }
}

Invoke-Step "word-bridge build" { & $dotnetExe build (Join-Path $repoRoot "services\word-bridge\WordBridge.csproj") --nologo -v q }
Invoke-Step "word-agent-host build" { & $dotnetExe build (Join-Path $repoRoot "services\host\WordAgentHost.csproj") --nologo -v q }

if (-not $SkipTests) {
    Invoke-Step "word-bridge tests build" {
        # 先清理：ProjectReference 的 deps.json 在增量构建后可能缺失（MSB3030）。
        Remove-Item (Join-Path $repoRoot "services\word-bridge\tests\bin"), (Join-Path $repoRoot "services\word-bridge\tests\obj") -Recurse -Force -ErrorAction SilentlyContinue
        & $dotnetExe build (Join-Path $repoRoot "services\word-bridge\tests\WordBridge.Tests.csproj") --nologo -v q
    }

    Write-Host ""
    Write-Host "=== word-bridge tests ===" -ForegroundColor Cyan
    $exe = Get-ChildItem (Join-Path $repoRoot "services\word-bridge\tests\bin") -Recurse -Filter "WordBridge.Tests.exe" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($exe) {
        & $exe.FullName
        if ($LASTEXITCODE -ne 0) { $failed = $true }
    }
    else {
        Write-Host "未找到测试可执行文件" -ForegroundColor Red
        $failed = $true
    }

    Write-Host ""
    Write-Host "=== pdf-analyzer tests ===" -ForegroundColor Cyan
    Push-Location (Join-Path $repoRoot "services\pdf-analyzer")
    & "D:\miniforge3\python.exe" run_tests.py
    if ($LASTEXITCODE -ne 0) { $failed = $true }
    Pop-Location
}

Write-Host ""
if ($failed) {
    Write-Host "存在失败项。" -ForegroundColor Red
    exit 1
}
Write-Host "全部通过。" -ForegroundColor Green
