# 用仓库内置 SDK 构建 .NET 项目（自动设置必需环境变量）
#
# 为什么需要这个包装：本机 %USERPROFILE%\.dotnet 与 %TEMP% 对构建进程不可写，
# 直接调用 dotnet build 会以 UnauthorizedAccessException 失败，看起来像代码问题。
#
# 用法：
#   tools/dev/Invoke-Dotnet.ps1 build services/host/WordAgentHost.csproj
#   tools/dev/Invoke-Dotnet.ps1 publish services/word-bridge/WordBridge.csproj -c Release
[CmdletBinding()]
param(
    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]]$Arguments
)

$ErrorActionPreference = "Stop"
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dotnetRoot = Join-Path $repoRoot ".tools\dotnet"
$dotnetExe = Join-Path $dotnetRoot "dotnet.exe"
$cliHome = Join-Path $repoRoot ".tools\dotnet-home"
$tempDir = Join-Path $repoRoot ".tools\tmp\msbuild-temp"

if (-not (Test-Path $dotnetExe)) {
    throw "未找到仓库内置 .NET SDK：$dotnetExe"
}

New-Item -ItemType Directory -Force -Path $cliHome, $tempDir | Out-Null

$env:DOTNET_CLI_HOME = $cliHome
$env:DOTNET_ROOT = $dotnetRoot
$env:DOTNET_SKIP_FIRST_TIME_EXPERIENCE = "1"
$env:DOTNET_CLI_TELEMETRY_OPTOUT = "1"
$env:TEMP = $tempDir
$env:TMP = $tempDir
$env:PATH = "$dotnetRoot;$env:PATH"

# 用 & 直接调用而不是拼字符串：ValueFromRemainingArguments 已经给出了正确的参数数组，
# 再拼一次会把带空格的路径拆开，dotnet 报 MSB1008（只能指定一个项目）。
& $dotnetExe @Arguments
exit $LASTEXITCODE
