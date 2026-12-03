<#
.SYNOPSIS
    构建可分发的安装包：dist-package/ + dist-package-<版本>.zip。

.DESCRIPTION
    产物布局（与 Install.ps1 的 "package 布局" 一一对应）：

        dist-package/
          VERSION                     产品版本（唯一来源：根 package.json）
          BUILD-INFO.json             构建时间、各组件来源与版本、体积
          SHA256SUMS.txt              逐文件校验和
          manifest.xml                已改写的加载项清单（SourceLocation 指向安装端口）
          addin/                      加载项静态文件（vite build 产物）
          gateway/                    Gateway（默认：单文件 SEA exe；可回退 bundle）
          bridge/                     Word Bridge（.NET self-contained win-x64）
          host/                       WordAgentHost（.NET self-contained win-x64）
          pdf-analyzer/               PDF Analyzer（PyInstaller 单文件 exe，或 Python 源码回退）
          tools/serve-addin.mjs       加载项静态 HTTPS 服务
          security/                   Set-Acl.ps1 等安装期安全脚本
          installer/                  Install.ps1 / Uninstall.ps1 / lib

    打包方式的取舍（都经过本机实测，不是纸面选择）：

      * .NET：self-contained win-x64（约 106MB/服务）。理由：目标机不一定装了 .NET 运行时，
        framework-dependent 的包在干净 VM 上会直接启动失败。代价是体积；
        需要小体积时用 -FrameworkDependent，并在 README 里说明运行时前提。
      * Gateway：Node SEA（node.exe + 注入 bundle，约 90MB）优先。
        SEA 是 Node 20+ 的官方能力，产物不依赖目标机的 node。
        若 SEA 步骤失败（postject 需要联网获取），自动回退为 "bundle + 目标机 Node 20+"，
        并在 BUILD-INFO.json 的 mode 字段如实记录。
      * PDF Analyzer：PyInstaller onefile（约 76MB）优先。
        本机 Python 默认没有 PyInstaller，脚本会装到 .tools 下（不污染系统环境）。
        装不上则回退为 "Python 源码 + requirements.txt"。

.PARAMETER OutputDir
    输出目录，默认 <repo>\dist-package。

.PARAMETER SkipDotnet
    跳过 .NET 发布（复用已有 publish 目录，节省时间）。

.PARAMETER SkipPython
    跳过 PyInstaller，强制使用 Python 源码回退方案。

.PARAMETER FrameworkDependent
    .NET 改为 framework-dependent 发布（体积小，但目标机必须装 .NET 10 运行时）。

.PARAMETER NoZip
    只产出目录，不压缩。

.PARAMETER NoTests
    构建前不跑测试（默认会跑，避免把坏包发出去）。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File installer\Build-Package.ps1

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File installer\Build-Package.ps1 -SkipDotnet -SkipPython -NoZip
#>
[CmdletBinding()]
param(
    [string]$OutputDir,
    [switch]$SkipDotnet,
    [switch]$SkipPython,
    [switch]$FrameworkDependent,
    [switch]$NoZip,
    [switch]$NoTests,
    [int]$AddinPort = 3443
)

$ErrorActionPreference = 'Stop'

$libPath = Join-Path $PSScriptRoot 'lib\Common.ps1'
if (-not (Test-Path -LiteralPath $libPath)) {
    throw ('安装器缺少公共模块：' + $libPath)
}
. $libPath

$repoRoot = Get-RepoRoot
if (-not $OutputDir) { $OutputDir = Join-Path $repoRoot 'dist-package' }
$OutputDir = [System.IO.Path]::GetFullPath($OutputDir)

$version = Get-ProductVersion -RepoRoot $repoRoot
$startedAt = Get-Date

<#
    构建互斥锁。
    实测教训：两个 Build-Package 同时跑会互相删除 dist-package 与 .tools/tmp/pyi-package，
    表现为 PyInstaller 报 "找不到 PYZ-00.pyz"、Compress-Archive 报 "gateway 目录不存在"——
    看起来像脚本 bug，实际是并发覆盖。这里用命名 Mutex 让第二个实例立刻失败并说明原因，
    而不是让它去破坏第一个实例的产物。
#>
$buildMutex = New-Object System.Threading.Mutex($false, 'GlobalWordAgent-BuildPackage')
$hasBuildLock = $false
try {
    $hasBuildLock = $buildMutex.WaitOne(0)
} catch [System.Threading.AbandonedMutexException] {
    # 上一个构建进程被强杀，互斥体已被放弃：可以安全接管。
    $hasBuildLock = $true
}
if (-not $hasBuildLock) {
    $buildMutex.Dispose()
    throw '已有另一个 Build-Package 在运行。并发打包会互相删除产物，请等待其结束后重试。'
}

$logFile = Initialize-InstallerLog
Write-Banner ('Word Agent 打包 ' + $version)
Write-Detail ('仓库根目录：' + $repoRoot)
Write-Detail ('输出目录：' + $OutputDir)
Write-Detail ('构建日志：' + $logFile)

$buildInfo = [ordered]@{
    product    = 'Word Agent'
    version    = $version
    builtAt    = $startedAt.ToString('o')
    builtBy    = $env:USERNAME
    node       = $null
    dotnet     = $null
    python     = $null
    components = [ordered]@{}
    notes      = @()
}

# ---------------------------------------------------------------------------
# 工具定位
# ---------------------------------------------------------------------------

<#
    pnpm 在这台机器上只有 pnpm.cmd（PowerShell 执行策略禁止运行 pnpm.ps1）。
    直接写 pnpm 会命中 .ps1 并抛 SecurityError，所以显式走 cmd /c。
#>
<#
    运行外部原生命令并返回退出码。

    为什么必须走 cmd /c 而不是直接 &：
    Windows PowerShell 5.1 在 $ErrorActionPreference='Stop' 下会把原生程序写到 stderr 的
    任何一行当成终止性错误（即使退出码是 0）。node / dotnet / pip / PyInstaller 都会往
    stderr 打进度信息，直接调用会让"成功的构建"被当成失败抛出。
    经 cmd 把 2>&1 合并后，PowerShell 只看到 stdout，退出码才是唯一判据。
#>
function Invoke-Native {
    param(
        [Parameter(Mandatory = $true)][string]$CommandLine,
        [string]$WorkingDirectory
    )
    $pushed = $false
    if ($WorkingDirectory) {
        Push-Location $WorkingDirectory
        $pushed = $true
    }
    try {
        $output = & cmd /c ($CommandLine + ' 2>&1')
        $exitCode = $LASTEXITCODE
        foreach ($line in @($output)) { Write-Host ('     ' + $line) }
        return $exitCode
    } finally {
        if ($pushed) { Pop-Location }
    }
}

function Invoke-Pnpm {
    param(
        [Parameter(Mandatory = $true)][string[]]$Arguments,
        [Parameter(Mandatory = $true)][string]$WorkingDirectory
    )
    $command = 'pnpm ' + ($Arguments -join ' ')
    Write-Detail ('> ' + $command)
    Push-Location $WorkingDirectory
    try {
        # 先把输出收进变量再逐行 Write-Host。
        # 若直接 & cmd ... 让输出走管道，函数返回值会和输出一起被调用方捕获成数组，
        # 于是 $code -ne 0 永远为真（数组与标量比较），表现为"测试明明通过却报失败"。
        $output = & cmd /c ($command + ' 2>&1')
        $exitCode = $LASTEXITCODE
        foreach ($line in @($output)) { Write-Host ('     ' + $line) }
        return $exitCode
    } finally {
        Pop-Location
    }
}

$dotnetExe = Join-Path $repoRoot '.tools\dotnet\dotnet.exe'
if (-not (Test-Path -LiteralPath $dotnetExe)) {
    $onPath = Get-Command -Name 'dotnet.exe' -ErrorAction SilentlyContinue
    if ($onPath) { $dotnetExe = $onPath.Source }
}

<#
    调用 .NET SDK。
    三个环境变量是必需的（ENVIRONMENT.md 第 2 节）：本机 %USERPROFILE%\.dotnet 与 %TEMP%
    对构建进程不可写，不设置会以 UnauthorizedAccessException 失败，看起来像代码问题。
#>
function Invoke-DotnetPublish {
    param(
        [Parameter(Mandatory = $true)][string]$Project,
        [Parameter(Mandatory = $true)][string]$Destination,
        [bool]$SelfContained = $true
    )
    $env:DOTNET_CLI_HOME = Join-Path $repoRoot '.tools\dotnet-home'
    $env:DOTNET_ROOT = Join-Path $repoRoot '.tools\dotnet'
    $env:DOTNET_SKIP_FIRST_TIME_EXPERIENCE = '1'
    $env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
    $env:TEMP = Join-Path $repoRoot '.tools\tmp\msbuild-temp'
    $env:TMP = $env:TEMP
    $env:PATH = $env:DOTNET_ROOT + ';' + $env:PATH
    New-Item -ItemType Directory -Force -Path $env:DOTNET_CLI_HOME, $env:TEMP | Out-Null

    # 版本参数必须先拼成变量再放进数组。
    # 直接写 @( '-p:Version=' + $version, ... ) 时，PowerShell 会把逗号当作数组分隔符先于 +
    # 求值，结果是 '-p:Version=' 和 '0.1.0' 两个元素，dotnet 把后者当成第二个项目并报 MSB1008。
    $versionArg = '-p:Version=' + $version
    $arguments = @(
        'publish', $Project,
        '-c', 'Release',
        '-r', 'win-x64',
        '--nologo',
        '-o', $Destination,
        $versionArg,
        '--self-contained', [string]$SelfContained
    )
    $commandLine = '"' + $dotnetExe + '" ' + ($arguments -join ' ')
    Write-Detail ('> dotnet ' + ($arguments -join ' '))
    $exitCode = Invoke-Native -CommandLine $commandLine
    if ($exitCode -ne 0) { throw ('dotnet publish 失败：' + $Project) }
}

$esbuildExe = $null
$esbuildCandidate = Get-ChildItem -Path (Join-Path $repoRoot 'node_modules\.pnpm') -Recurse -Filter 'esbuild.exe' -ErrorAction SilentlyContinue |
    Sort-Object FullName -Descending | Select-Object -First 1
if ($esbuildCandidate) { $esbuildExe = $esbuildCandidate.FullName }

# ---------------------------------------------------------------------------
# 0. 前置检查
# ---------------------------------------------------------------------------

Write-Section '0. 前置检查'

$node = Get-NodeRuntimeInfo
if (-not $node.Found) { throw '未找到 node.exe，无法构建' }
$buildInfo.node = $node.Version
Write-Ok ('Node ' + $node.Version)

if (-not $esbuildExe) {
    Write-Warn '未找到 esbuild.exe；Gateway 将回退为 tsc 产物 + 目标机 Node'
} else {
    Write-Ok ('esbuild ' + $esbuildExe)
}

if ($dotnetExe -and (Test-Path -LiteralPath $dotnetExe)) {
    $dotnetVersion = (& $dotnetExe --version) 2>&1
    $buildInfo.dotnet = ([string]$dotnetVersion).Trim()
    Write-Ok ('.NET SDK ' + $buildInfo.dotnet)
} else {
    Write-Warn '未找到 dotnet；.NET 组件将失败'
}

$pythonExe = $env:WORDAGENT_PYTHON
if (-not $pythonExe) {
    $candidates = @(
        'D:\miniforge3\python.exe',
        (Join-Path $env:LOCALAPPDATA 'Programs\Python\Python313\python.exe'),
        (Join-Path $env:LOCALAPPDATA 'Programs\Python\Python312\python.exe')
    )
    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate) { $pythonExe = $candidate; break }
    }
    if (-not $pythonExe) {
        $onPath = Get-Command -Name 'python.exe' -ErrorAction SilentlyContinue
        if ($onPath) { $pythonExe = $onPath.Source }
    }
}
if ($pythonExe -and (Test-Path -LiteralPath $pythonExe)) {
    $buildInfo.python = ([string]((& $pythonExe --version) 2>&1)).Trim()
    Write-Ok ('Python ' + $buildInfo.python + '（' + $pythonExe + '）')
} else {
    Write-Warn '未找到 Python；PDF Analyzer 只能以源码形式打包'
}

# ---------------------------------------------------------------------------
# 1. 测试
# ---------------------------------------------------------------------------

if ($NoTests) {
    Write-Section '1. 测试（已跳过 -NoTests）'
} else {
    Write-Section '1. 测试（避免把坏包发出去）'
    $code = Invoke-Pnpm -Arguments @('--filter', '@word-agent/gateway', 'run', 'test') -WorkingDirectory $repoRoot
    if ($code -ne 0) { throw 'Gateway 测试失败，终止打包' }
    Write-Ok 'Gateway 测试通过'
}

# ---------------------------------------------------------------------------
# 2. TypeScript 构建
# ---------------------------------------------------------------------------

Write-Section '2. 构建 TypeScript 包'

foreach ($filter in @('@word-agent/protocol', '@word-agent/intel', '@word-agent/engine', '@word-agent/tools')) {
    $code = Invoke-Pnpm -Arguments @('--filter', $filter, 'run', 'build') -WorkingDirectory $repoRoot
    if ($code -ne 0) { throw ('构建失败：' + $filter) }
    Write-Ok $filter
}

$code = Invoke-Pnpm -Arguments @('--filter', '@word-agent/addin', 'run', 'build') -WorkingDirectory $repoRoot
if ($code -ne 0) { throw '加载项构建失败' }
Write-Ok '@word-agent/addin（vite build）'

$code = Invoke-Pnpm -Arguments @('--filter', '@word-agent/gateway', 'run', 'build') -WorkingDirectory $repoRoot
if ($code -ne 0) { throw 'Gateway 构建失败' }
Write-Ok '@word-agent/gateway（tsc）'

# ---------------------------------------------------------------------------
# 3. 输出目录
# ---------------------------------------------------------------------------

Write-Section '3. 准备输出目录'

if (Test-Path -LiteralPath $OutputDir) {
    Write-Detail ('清理旧产物 ' + $OutputDir)
    Remove-Item -LiteralPath $OutputDir -Recurse -Force -ErrorAction SilentlyContinue
    if (Test-Path -LiteralPath $OutputDir) {
        # 上一轮产物可能被杀软/索引器短暂占用（实测遇到过 gateway\ 目录被锁）。
        # 与其让整个打包失败，不如改名后继续：旧目录留待下次清理。
        $stale = $OutputDir + '.stale-' + (Get-Date -Format 'yyyyMMdd-HHmmss')
        Write-Warn ('旧产物被占用，改名为 ' + $stale + ' 后继续')
        Move-Item -LiteralPath $OutputDir -Destination $stale -Force
        $buildInfo.notes += ('上一轮产物被占用，已改名为 ' + (Split-Path -Leaf $stale))
    }
}
New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null

# ---------------------------------------------------------------------------
# 4. 加载项
# ---------------------------------------------------------------------------

Write-Section '4. 打包加载项'

$addinDist = Join-Path $repoRoot 'apps\addin\dist'
if (-not (Test-Path -LiteralPath $addinDist)) { throw ('加载项产物不存在：' + $addinDist) }
$addinTarget = Join-Path $OutputDir 'addin'
Copy-Item -Path $addinDist -Destination $addinTarget -Recurse -Force
$addinSize = (Get-ChildItem -LiteralPath $addinTarget -Recurse -File | Measure-Object Length -Sum).Sum
$buildInfo.components['addin'] = [ordered]@{
    mode  = 'vite-dist'
    files = @(Get-ChildItem -LiteralPath $addinTarget -Recurse -File).Count
    bytes = $addinSize
}
Write-Ok ('addin ' + [math]::Round($addinSize / 1KB, 1) + ' KB')

# ---------------------------------------------------------------------------
# 5. Gateway
# ---------------------------------------------------------------------------

Write-Section '5. 打包 Gateway'

$gatewayTarget = Join-Path $OutputDir 'gateway'
New-Item -ItemType Directory -Force -Path $gatewayTarget | Out-Null
$gatewayMode = 'bundle-node'
$gatewayEntry = Join-Path $PSScriptRoot 'package\gateway-sea-entry.mjs'

if ($esbuildExe -and (Test-Path -LiteralPath $gatewayEntry)) {
    $bundlePath = Join-Path $gatewayTarget 'gateway.cjs'
    # CJS 而不是 ESM：Node SEA 的注入入口按 CommonJS 执行，
    # ESM bundle 会以 "Cannot use import statement outside a module" 失败（本机实测）。
    $esbuildLine = '"' + $esbuildExe + '" "' + $gatewayEntry + '" --bundle --platform=node --format=cjs --target=node20 --outfile="' + $bundlePath + '" --log-level=warning'
    $esbuildExit = Invoke-Native -CommandLine $esbuildLine
    if ($esbuildExit -ne 0) { throw 'esbuild 打包 Gateway 失败' }
    Write-Ok ('bundle ' + [math]::Round((Get-Item $bundlePath).Length / 1KB, 1) + ' KB')

    $seaConfig = Join-Path $gatewayTarget 'sea-config.json'
    $blobPath = Join-Path $gatewayTarget 'gateway-sea.blob'
    Write-JsonFile -Path $seaConfig -Object ([ordered]@{
        main                          = 'gateway.cjs'
        output                        = 'gateway-sea.blob'
        disableExperimentalSEAWarning = $true
        useSnapshot                   = $false
        useCodeCache                  = $false
    })
    $seaExit = Invoke-Native -CommandLine 'node --experimental-sea-config sea-config.json' -WorkingDirectory $gatewayTarget

    if ($seaExit -eq 0 -and (Test-Path -LiteralPath $blobPath)) {
        $exePath = Join-Path $gatewayTarget 'gateway.exe'
        Copy-Item -LiteralPath (Get-Command node.exe).Source -Destination $exePath -Force
        # postject 需要联网获取；失败时回退，不让整个打包挂掉。
        $injectExit = Invoke-Native -CommandLine 'npx --yes postject gateway.exe NODE_SEA_BLOB gateway-sea.blob --sentinel-fuse NODE_SEA_FUSE_fce680ab2cc467b6e072b8b5df1996b2' -WorkingDirectory $gatewayTarget
        if ($injectExit -eq 0 -and (Test-Path -LiteralPath $exePath)) {
            $gatewayMode = 'node-sea'
            Write-Ok ('SEA ' + [math]::Round((Get-Item $exePath).Length / 1MB, 1) + ' MB')
        } else {
            Remove-Item -LiteralPath $exePath -Force -ErrorAction SilentlyContinue
            Write-Warn 'postject 注入失败，回退为 bundle + 目标机 Node'
            $buildInfo.notes += 'Gateway SEA 注入失败（postject 不可用），已回退为 bundle 模式'
        }
    } else {
        Write-Warn 'SEA 配置生成失败，回退为 bundle + 目标机 Node'
        $buildInfo.notes += 'Gateway SEA 配置生成失败，已回退为 bundle 模式'
    }
    Remove-Item -LiteralPath $blobPath, $seaConfig -Force -ErrorAction SilentlyContinue
} else {
    Write-Warn '缺少 esbuild 或入口文件，Gateway 直接使用 tsc 产物'
    $gatewayMode = 'tsc-dist'
}

if ($gatewayMode -ne 'node-sea') {
    $gatewayDist = Join-Path $repoRoot 'apps\gateway\dist'
    Copy-Item -Path (Join-Path $gatewayDist '*') -Destination $gatewayTarget -Recurse -Force
    Write-JsonFile -Path (Join-Path $gatewayTarget 'run.json') -Object ([ordered]@{
        mode         = $gatewayMode
        command      = 'node'
        args         = @('server.js')
        requiresNode = '>=20'
    })
}

$gatewaySize = (Get-ChildItem -LiteralPath $gatewayTarget -Recurse -File | Measure-Object Length -Sum).Sum
$buildInfo.components['gateway'] = [ordered]@{
    mode  = $gatewayMode
    files = @(Get-ChildItem -LiteralPath $gatewayTarget -Recurse -File).Count
    bytes = $gatewaySize
}
Write-Ok ('gateway 模式 ' + $gatewayMode + '，' + [math]::Round($gatewaySize / 1MB, 1) + ' MB')

# ---------------------------------------------------------------------------
# 6. .NET 服务
# ---------------------------------------------------------------------------

Write-Section '6. 打包 .NET 服务'

$selfContained = -not $FrameworkDependent
$dotnetMode = 'self-contained-win-x64'
if (-not $selfContained) { $dotnetMode = 'framework-dependent-win-x64' }

foreach ($service in @(
    @{ Name = 'bridge'; Project = (Join-Path $repoRoot 'services\word-bridge\WordBridge.csproj') },
    @{ Name = 'host'; Project = (Join-Path $repoRoot 'services\host\WordAgentHost.csproj') }
)) {
    $target = Join-Path $OutputDir $service.Name
    $existing = Join-Path $repoRoot ('services\' + $service.Name + '\bin\Release\net10.0\win-x64\publish')
    New-Item -ItemType Directory -Force -Path $target | Out-Null
    if ($SkipDotnet -and (Test-Path -LiteralPath $existing)) {
        Write-Detail ('复用已有发布产物 ' + $existing)
        Copy-Item -Path (Join-Path $existing '*') -Destination $target -Recurse -Force
    } else {
        if (-not $dotnetExe -or -not (Test-Path -LiteralPath $dotnetExe)) { throw '缺少 dotnet，无法发布 .NET 服务' }
        Invoke-DotnetPublish -Project $service.Project -Destination $target -SelfContained $selfContained
    }
    $size = (Get-ChildItem -LiteralPath $target -Recurse -File | Measure-Object Length -Sum).Sum
    $buildInfo.components[$service.Name] = [ordered]@{
        mode  = $dotnetMode
        files = @(Get-ChildItem -LiteralPath $target -Recurse -File).Count
        bytes = $size
    }
    Write-Ok ($service.Name + ' ' + [math]::Round($size / 1MB, 1) + ' MB（' + $dotnetMode + '）')
}

# ---------------------------------------------------------------------------
# 7. PDF Analyzer
# ---------------------------------------------------------------------------

Write-Section '7. 打包 PDF Analyzer'

$pdfTarget = Join-Path $OutputDir 'pdf-analyzer'
New-Item -ItemType Directory -Force -Path $pdfTarget | Out-Null
$pdfSource = Join-Path $repoRoot 'services\pdf-analyzer'
$pdfMode = 'python-source'

$pyiTarget = Join-Path $repoRoot '.tools\tmp\pyinstaller-probe'
$pyiAvailable = $false
if (-not $SkipPython -and $pythonExe) {
    $env:PYTHONPATH = $pyiTarget
    $probeLine = '"' + $pythonExe + '" -c "import PyInstaller; print(PyInstaller.__version__)"'
    $probeExit = Invoke-Native -CommandLine $probeLine
    if ($probeExit -eq 0) {
        $pyiAvailable = $true
        Write-Detail 'PyInstaller 可用'
    } else {
        Write-Detail 'Python 环境无 PyInstaller，尝试安装到 .tools（不污染系统环境）'
        $pipLine = '"' + $pythonExe + '" -m pip install --target "' + $pyiTarget + '" --no-input --disable-pip-version-check pyinstaller'
        $pipExit = Invoke-Native -CommandLine $pipLine
        if ($pipExit -eq 0) {
            $env:PYTHONPATH = $pyiTarget
            $probeExit2 = Invoke-Native -CommandLine $probeLine
            if ($probeExit2 -eq 0) {
                $pyiAvailable = $true
                Write-Detail ('已安装 PyInstaller -> ' + $pyiTarget)
            }
        }
    }
}

if ($pyiAvailable) {
    # PyInstaller 需要绝对导入的启动脚本：直接以 pdf_analyzer/__main__.py 为入口，
    # 相对导入（from .server import main）在冻结环境里没有父包，会 ImportError。
    $launcher = Join-Path $repoRoot '.tools\tmp\wa_pdf_analyzer_entry.py'
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $launcher) | Out-Null
    $launcherLines = @(
        'import sys',
        'from pdf_analyzer.server import main',
        "if __name__ == '__main__':",
        '    sys.exit(main())',
        ''
    )
    [System.IO.File]::WriteAllLines($launcher, $launcherLines, (New-Object System.Text.UTF8Encoding($false)))

    $pyiWork = Join-Path $repoRoot '.tools\tmp\pyi-package'
    Remove-Item -LiteralPath $pyiWork -Recurse -Force -ErrorAction SilentlyContinue
    $pyiArgs = @(
        '-m', 'PyInstaller', '--noconfirm', '--clean', '--onefile',
        '--name', 'wordagent-pdf-analyzer',
        '--distpath', (Join-Path $pyiWork 'dist'),
        '--workpath', (Join-Path $pyiWork 'build'),
        '--specpath', $pyiWork,
        '--paths', $pdfSource,
        '--hidden-import', 'pymupdf',
        $launcher
    )
    $pyiLine = '"' + $pythonExe + '" ' + ($pyiArgs -join ' ')
    $pyiExit = Invoke-Native -CommandLine $pyiLine -WorkingDirectory $pdfSource
    $pyiExe = Join-Path $pyiWork 'dist\wordagent-pdf-analyzer.exe'
    if ($pyiExit -eq 0 -and (Test-Path -LiteralPath $pyiExe)) {
        Copy-Item -LiteralPath $pyiExe -Destination (Join-Path $pdfTarget 'wordagent-pdf-analyzer.exe') -Force
        $pdfMode = 'pyinstaller-onefile'
        Write-Ok ('PyInstaller onefile ' + [math]::Round((Get-Item $pyiExe).Length / 1MB, 1) + ' MB')
    } else {
        Write-Warn 'PyInstaller 构建失败，回退为 Python 源码'
        $buildInfo.notes += 'PyInstaller 构建失败，PDF Analyzer 回退为源码 + requirements'
    }
}

if ($pdfMode -ne 'pyinstaller-onefile') {
    $sourceCopy = Join-Path $pdfTarget 'src'
    New-Item -ItemType Directory -Force -Path $sourceCopy | Out-Null
    Copy-Item -Path (Join-Path $pdfSource 'pdf_analyzer') -Destination $sourceCopy -Recurse -Force
    Get-ChildItem -LiteralPath $sourceCopy -Recurse -Directory -Filter '__pycache__' -ErrorAction SilentlyContinue |
        Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
    $requirements = @(
        '# PDF Analyzer 运行时依赖（源码模式）',
        'PyMuPDF>=1.24',
        ''
    )
    [System.IO.File]::WriteAllLines((Join-Path $pdfTarget 'requirements.txt'), $requirements, (New-Object System.Text.UTF8Encoding($false)))
    Write-JsonFile -Path (Join-Path $pdfTarget 'run.json') -Object ([ordered]@{
        mode           = 'python-source'
        command        = 'python'
        args           = @('-m', 'pdf_analyzer')
        env            = [ordered]@{ PYTHONPATH = 'src' }
        requirements   = 'requirements.txt'
        requiresPython = '>=3.10'
    })
    $buildInfo.notes += 'PDF Analyzer 以源码分发：目标机需要 Python 3.10+ 与 pymupdf（见 pdf-analyzer/requirements.txt）'
}

$pdfSize = (Get-ChildItem -LiteralPath $pdfTarget -Recurse -File | Measure-Object Length -Sum).Sum
$buildInfo.components['pdf-analyzer'] = [ordered]@{
    mode  = $pdfMode
    files = @(Get-ChildItem -LiteralPath $pdfTarget -Recurse -File).Count
    bytes = $pdfSize
}
Write-Ok ('pdf-analyzer 模式 ' + $pdfMode + '，' + [math]::Round($pdfSize / 1MB, 1) + ' MB')

# ---------------------------------------------------------------------------
# 8. 工具、安全脚本、安装器
# ---------------------------------------------------------------------------

Write-Section '8. 打包工具与安装器'

$toolsTarget = Join-Path $OutputDir 'tools'
New-Item -ItemType Directory -Force -Path $toolsTarget | Out-Null
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'package\serve-addin.mjs') -Destination $toolsTarget -Force
Write-Ok 'tools/serve-addin.mjs'

$securityTarget = Join-Path $OutputDir 'security'
New-Item -ItemType Directory -Force -Path $securityTarget | Out-Null
Copy-Item -Path (Join-Path $PSScriptRoot 'security\*') -Destination $securityTarget -Recurse -Force
Write-Ok 'security/'

$installerTarget = Join-Path $OutputDir 'installer'
New-Item -ItemType Directory -Force -Path $installerTarget | Out-Null
foreach ($file in @('Install.ps1', 'Uninstall.ps1', 'README.md', 'SECURITY-CHECKLIST.md')) {
    $source = Join-Path $PSScriptRoot $file
    if (Test-Path -LiteralPath $source) { Copy-Item -LiteralPath $source -Destination $installerTarget -Force }
}
if (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'lib')) {
    Copy-Item -Path (Join-Path $PSScriptRoot 'lib') -Destination $installerTarget -Recurse -Force
}
Write-Ok 'installer/'

# ---------------------------------------------------------------------------
# 9. 清单与版本
# ---------------------------------------------------------------------------

Write-Section '9. 清单与版本号'

$manifestSource = Join-Path $repoRoot 'apps\addin\manifest.xml'
if (-not (Test-Path -LiteralPath $manifestSource)) { throw ('找不到加载项清单：' + $manifestSource) }
[xml]$manifest = Get-Content -LiteralPath $manifestSource -Raw -Encoding UTF8
$ns = New-Object System.Xml.XmlNamespaceManager($manifest.NameTable)
$ns.AddNamespace('o', 'http://schemas.microsoft.com/office/appforoffice/1.1')
$versionNode = $manifest.SelectSingleNode('//o:Version', $ns)
if ($versionNode) { $versionNode.InnerText = $version }
$baseUrl = 'https://localhost:' + $AddinPort
foreach ($node in $manifest.SelectNodes('//*[@DefaultValue]')) {
    $value = $node.GetAttribute('DefaultValue')
    if ($value -match '^https://localhost:\d+/') {
        $suffix = $value.Substring($value.IndexOf('/', 8))
        $node.SetAttribute('DefaultValue', $baseUrl + $suffix)
    }
}
$manifest.Save((Join-Path $OutputDir 'manifest.xml'))
Write-Ok ('manifest.xml 版本 ' + $version + '，SourceLocation ' + $baseUrl)

# VERSION 文件同时是"打包布局"的判据：Install.ps1 靠它区分 dist-package 与仓库布局。
[System.IO.File]::WriteAllText((Join-Path $OutputDir 'VERSION'), $version, (New-Object System.Text.UTF8Encoding($false)))
Write-Ok ('VERSION ' + $version)

# ---------------------------------------------------------------------------
# 10. 构建信息与校验和
# ---------------------------------------------------------------------------

Write-Section '10. 构建信息与校验和'

$totalBytes = (Get-ChildItem -LiteralPath $OutputDir -Recurse -File | Measure-Object Length -Sum).Sum
$buildInfo.totalBytes = $totalBytes
$buildInfo.fileCount = @(Get-ChildItem -LiteralPath $OutputDir -Recurse -File).Count
$buildInfo.durationSeconds = [math]::Round(((Get-Date) - $startedAt).TotalSeconds, 1)
$buildInfo.addinPort = $AddinPort
$buildInfo.dotnetMode = $dotnetMode
Write-JsonFile -Path (Join-Path $OutputDir 'BUILD-INFO.json') -Object $buildInfo -Depth 8

# 校验和清单：安装前可用来核对包是否被篡改（代码签名见 SECURITY-CHECKLIST.md 的未完成项）。
$hashLines = New-Object System.Collections.ArrayList
foreach ($file in @(Get-ChildItem -LiteralPath $OutputDir -Recurse -File | Sort-Object FullName)) {
    if ($file.Name -eq 'SHA256SUMS.txt') { continue }
    $relative = $file.FullName.Substring($OutputDir.Length + 1)
    [void]$hashLines.Add((Get-FileSha256 -Path $file.FullName) + '  ' + $relative)
}
[System.IO.File]::WriteAllLines((Join-Path $OutputDir 'SHA256SUMS.txt'), $hashLines, (New-Object System.Text.UTF8Encoding($false)))
Write-Ok ('SHA256SUMS.txt ' + $hashLines.Count + ' 个文件')

Write-Host ''
Write-Host '组件体积：' -ForegroundColor Cyan
foreach ($name in $buildInfo.components.Keys) {
    $component = $buildInfo.components[$name]
    Write-Host ('  ' + $name.PadRight(16) + $component.mode.PadRight(30) + [math]::Round($component.bytes / 1MB, 1) + ' MB')
}
Write-Host ('  ' + '合计'.PadRight(14) + [math]::Round($totalBytes / 1MB, 1) + ' MB / ' + $buildInfo.fileCount + ' 个文件')

# ---------------------------------------------------------------------------
# 11. 压缩
# ---------------------------------------------------------------------------

$zipPath = $null
if (-not $NoZip) {
    Write-Section '11. 压缩分发包'
    $zipPath = Join-Path $repoRoot ('dist-package-' + $version + '.zip')
    if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }

    # 用 .NET 的 ZipFile 而不是 Compress-Archive：
    # 1) Compress-Archive 在 Windows PowerShell 5.1 上对 300MB / 700 文件的目录很慢，
    #    且遇到被杀软/索引器短暂占用的 DLL 会直接抛 UnauthorizedAccessError（实测遇到）；
    # 2) .NET 版支持重试，且不会把目录本身打成顶层条目，解压即得到安装源结构。
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zipAttempts = 3
    for ($attempt = 1; $attempt -le $zipAttempts; $attempt++) {
        try {
            [System.IO.Compression.ZipFile]::CreateFromDirectory(
                $OutputDir, $zipPath,
                [System.IO.Compression.CompressionLevel]::Optimal,
                $false)
            break
        } catch {
            if ($attempt -eq $zipAttempts) { throw ('压缩失败（已重试 ' + $zipAttempts + ' 次）：' + $_.Exception.Message) }
            Write-Warn ('压缩被占用，2 秒后重试（' + $attempt + '/' + $zipAttempts + '）：' + $_.Exception.Message)
            if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force -ErrorAction SilentlyContinue }
            Start-Sleep -Seconds 2
        }
    }
    $zipSize = (Get-Item $zipPath).Length
    Write-Ok ($zipPath + '  ' + [math]::Round($zipSize / 1MB, 1) + ' MB')
}

Write-Host ''
Write-Banner ('打包完成 ' + $version)
Write-Ok ('目录 ' + $OutputDir)
if ($zipPath) { Write-Ok ('压缩包 ' + $zipPath) }
if (@($buildInfo.notes).Count -gt 0) {
    Write-Host ''
    Write-Warn '打包注意事项：'
    foreach ($note in $buildInfo.notes) { Write-Detail ('- ' + $note) }
}
Write-Log 'info' ('打包完成 ' + $version)
$buildMutex.ReleaseMutex()
$buildMutex.Dispose()
exit 0
