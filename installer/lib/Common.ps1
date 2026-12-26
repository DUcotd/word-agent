<#
.SYNOPSIS
    Word Agent 安装器公共模块：日志、步骤与回滚、前置检查、证书、配置读写。

.DESCRIPTION
    由 Install.ps1 / Uninstall.ps1 / security/Set-Acl.ps1 以点源方式引用。

    三条硬约束来自本机实测（docs/engineering/ENVIRONMENT.md）：
    1. 系统只有 Windows PowerShell 5.1 —— 不使用 ?? / ?. / 三元运算符 / -AsHashtable；
    2. 所有 .ps1 必须带 UTF-8 BOM，否则中文变乱码并触发"字符串缺少终止符"语法错误；
    3. 不依赖任何第三方模块或 NuGet 包，保证离线可运行。

    回滚模型：
    任何产生副作用的步骤都必须登记一条 journal 记录（kind + 参数）。
    回滚 = 倒序撤销 journal。这里刻意不保存 scriptblock 闭包——安装进程可能被强杀，
    只有落盘的 journal 才能在下次运行 -Rollback 时还原现场。
#>

$ErrorActionPreference = 'Stop'

# 安装器自身版本。与产品版本分开：安装脚本的修复不应该改动产品版本号。
$script:InstallerVersion = '1.0.0'

$script:Journal = New-Object System.Collections.ArrayList
$script:JournalPath = $null
$script:LogPath = $null

# ---------------------------------------------------------------------------
# 输出
# ---------------------------------------------------------------------------

function Write-Banner {
    param([Parameter(Mandatory = $true)][string]$Text)
    Write-Host ''
    Write-Host ('=' * 72) -ForegroundColor DarkGray
    Write-Host $Text -ForegroundColor White
    Write-Host ('=' * 72) -ForegroundColor DarkGray
}

function Write-Section {
    param([Parameter(Mandatory = $true)][string]$Text)
    Write-Host ''
    Write-Host $Text -ForegroundColor Cyan
}

function Write-Step {
    param([Parameter(Mandatory = $true)][string]$Text)
    Write-Host ('  -> ' + $Text) -ForegroundColor Cyan
}

function Write-Detail {
    param([Parameter(Mandatory = $true)][string]$Text)
    Write-Host ('     ' + $Text) -ForegroundColor DarkGray
}

function Write-Ok {
    param([Parameter(Mandatory = $true)][string]$Text)
    Write-Host ('  [OK] ' + $Text) -ForegroundColor Green
}

function Write-Warn {
    param([Parameter(Mandatory = $true)][string]$Text)
    Write-Host ('  [警告] ' + $Text) -ForegroundColor Yellow
}

function Write-Fail {
    param([Parameter(Mandatory = $true)][string]$Text)
    Write-Host ('  [失败] ' + $Text) -ForegroundColor Red
}

function Write-Planned {
    param([Parameter(Mandatory = $true)][string]$Text)
    Write-Host ('  [WhatIf] ' + $Text) -ForegroundColor DarkYellow
}

# ---------------------------------------------------------------------------
# 日志文件
# ---------------------------------------------------------------------------

<#
    安装日志与产品日志分开：安装日志写 %TEMP%，因为安装失败时目标目录可能正是要清理的对象。
    用 .NET 直接写而不是 Add-Content -Encoding UTF8，是为了不写 BOM——
    日志会被别的工具按行读取，行首 BOM 会被当成内容。
#>
function Initialize-InstallerLog {
    param([string]$Path)

    if (-not $Path) {
        $Path = Join-Path $env:TEMP ('wordagent-install-' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '.log')
    }
    $script:LogPath = $Path
    $dir = Split-Path -Parent $Path
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Force -Path $dir | Out-Null
    }
    return $Path
}

function Write-Log {
    param(
        [Parameter(Mandatory = $true)][string]$Level,
        [Parameter(Mandatory = $true)][string]$Message
    )
    if (-not $script:LogPath) { return }
    $line = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff') + ' [' + $Level + '] ' + $Message
    try {
        [System.IO.File]::AppendAllText(
            $script:LogPath,
            $line + [Environment]::NewLine,
            (New-Object System.Text.UTF8Encoding($false)))
    } catch {
        # 日志写不进去不能影响安装本身
    }
}

# ---------------------------------------------------------------------------
# Journal / 回滚
# ---------------------------------------------------------------------------

function Initialize-Journal {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [switch]$Load
    )
    $script:JournalPath = $Path
    $script:Journal.Clear()
    if ($Load -and (Test-Path -LiteralPath $Path)) {
        $raw = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
        if ($raw -and $raw.Trim().Length -gt 0) {
            $parsed = ConvertFrom-Json -InputObject $raw
            foreach ($entry in @($parsed)) {
                if ($null -ne $entry) { [void]$script:Journal.Add($entry) }
            }
        }
    }
}

function Save-Journal {
    if (-not $script:JournalPath) { return }
    if ($script:Journal.Count -eq 0) {
        if (Test-Path -LiteralPath $script:JournalPath) {
            Remove-Item -LiteralPath $script:JournalPath -Force -ErrorAction SilentlyContinue
        }
        return
    }
    $dir = Split-Path -Parent $script:JournalPath
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Force -Path $dir | Out-Null
    }
    $json = ConvertTo-Json -InputObject @($script:Journal) -Depth 6
    # 配置文件一律 UTF-8 无 BOM：Node 的 JSON.parse 遇到 BOM 会直接抛错。
    [System.IO.File]::WriteAllText($script:JournalPath, $json, (New-Object System.Text.UTF8Encoding($false)))
}

function Add-JournalEntry {
    # 不限定 [hashtable]：从磁盘读回的 journal 是 ConvertFrom-Json 产生的 PSCustomObject，
    # 两种形态都要能写入。
    param([Parameter(Mandatory = $true)]$Entry)
    [void]$script:Journal.Add($Entry)
    Save-Journal
    Write-Log 'journal' ('记录回滚点：' + ($Entry.kind) + ' ' + ($Entry | ConvertTo-Json -Compress -Depth 4))
}

function Get-JournalCount {
    return $script:Journal.Count
}

<#
    撤销一条 journal。按 kind 分派而不是执行闭包，这样 journal 可以从磁盘重建。
    每条撤销都尽力而为：单条失败只告警，继续撤销其余条目——
    否则一条失败会让后面本该清理的东西全部残留。
#>
function Undo-JournalEntry {
    param([Parameter(Mandatory = $true)]$Entry)

    $kind = [string]$Entry.kind
    try {
        switch ($kind) {
            'dir' {
                if (Test-Path -LiteralPath $Entry.path) {
                    Remove-Item -LiteralPath $Entry.path -Recurse -Force -ErrorAction Stop
                    Write-Detail ('已删除目录 ' + $Entry.path)
                }
            }
            'file' {
                if (Test-Path -LiteralPath $Entry.path) {
                    Remove-Item -LiteralPath $Entry.path -Force -ErrorAction Stop
                    Write-Detail ('已删除文件 ' + $Entry.path)
                }
            }
            'regvalue' {
                if (Test-Path -LiteralPath $Entry.key) {
                    Remove-ItemProperty -LiteralPath $Entry.key -Name $Entry.name -Force -ErrorAction SilentlyContinue
                    Write-Detail ('已移除注册表值 ' + $Entry.key + '\' + $Entry.name)
                }
            }
            'regkey' {
                if (Test-Path -LiteralPath $Entry.key) {
                    Remove-Item -LiteralPath $Entry.key -Recurse -Force -ErrorAction SilentlyContinue
                    Write-Detail ('已移除注册表项 ' + $Entry.key)
                }
            }
            'shortcut' {
                if (Test-Path -LiteralPath $Entry.path) {
                    Remove-Item -LiteralPath $Entry.path -Force -ErrorAction Stop
                    Write-Detail ('已删除快捷方式 ' + $Entry.path)
                }
            }
            'cert' {
                $storePath = 'Cert:\CurrentUser\' + $Entry.store
                $found = Get-ChildItem -Path $storePath -ErrorAction SilentlyContinue |
                    Where-Object { $_.Thumbprint -eq $Entry.thumbprint }
                if ($found) {
                    Remove-Item -LiteralPath ('Cert:\CurrentUser\' + $Entry.store + '\' + $Entry.thumbprint) -Force -ErrorAction SilentlyContinue
                    Write-Detail ('已移除证书 ' + $Entry.thumbprint + '（' + $Entry.store + '）')
                }
            }
            'note' {
                Write-Detail ('回滚说明：' + $Entry.text)
            }
            default {
                Write-Warn ('未知的 journal 类型：' + $kind)
            }
        }
    } catch {
        Write-Warn ('撤销 ' + $kind + ' 失败：' + $_.Exception.Message)
        Write-Log 'warn' ('撤销 ' + $kind + ' 失败：' + $_.Exception.Message)
    }
}

function Invoke-JournalRollback {
    param([switch]$KeepJournal)

    if ($script:Journal.Count -eq 0) {
        Write-Detail '没有需要回滚的步骤。'
        return
    }
    Write-Section ('回滚（共 ' + $script:Journal.Count + ' 步，倒序执行）')
    for ($i = $script:Journal.Count - 1; $i -ge 0; $i--) {
        Undo-JournalEntry -Entry $script:Journal[$i]
    }
    $script:Journal.Clear()
    if (-not $KeepJournal) { Save-Journal }
}

<#
    执行一个"有副作用"的步骤。
    -WhatIf 时不执行，只列出动作——这就是验收要求的"列出将执行的动作"。
    失败时直接抛出，由调用方的 try/catch 统一触发回滚，避免半成品安装。
#>
function Invoke-Step {
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][scriptblock]$Action,
        [hashtable]$Journal,
        [switch]$Optional
    )

    if ($WhatIfPreference) {
        Write-Planned $Name
        Write-Log 'whatif' $Name
        return
    }

    Write-Step $Name
    Write-Log 'step' $Name
    try {
        & $Action
    } catch {
        if ($Optional) {
            Write-Warn ('可选步骤失败（继续）：' + $_.Exception.Message)
            Write-Log 'warn' ('可选步骤失败 ' + $Name + '：' + $_.Exception.Message)
            return
        }
        Write-Log 'error' ('步骤失败 ' + $Name + '：' + $_.Exception.Message)
        throw
    }
    if ($Journal) { Add-JournalEntry -Entry $Journal }
}

# ---------------------------------------------------------------------------
# 路径
# ---------------------------------------------------------------------------

function Get-RepoRoot {
    # 本文件位于 <repo>\installer\lib\Common.ps1；点源时 $PSScriptRoot 指向本文件所在目录。
    return (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))
}

function Get-DefaultStateDir {
    # 与 Gateway / Bridge / Analyzer 共用同一个状态目录（见 services/host/ServiceCatalog.cs）。
    if ($env:WORDAGENT_STATE_DIR) { return $env:WORDAGENT_STATE_DIR }
    $local = $env:LOCALAPPDATA
    if (-not $local) { $local = Join-Path $env:USERPROFILE 'AppData\Local' }
    return (Join-Path $local 'WordAgent')
}

function Get-DefaultAppDir {
    return (Join-Path (Get-DefaultStateDir) 'app')
}

function Get-DefaultRegistryRoot {
    # Office 2016+ 统一使用 16.0；开发者侧载入口（Phase 0 已实测可用）。
    return 'HKCU:\SOFTWARE\Microsoft\Office\16.0\WEF\Developer'
}

function Get-DefaultStartMenuDir {
    return (Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Word Agent')
}

function Get-AutostartKeyPath {
    return 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run'
}

# ---------------------------------------------------------------------------
# 版本
# ---------------------------------------------------------------------------

<#
    版本号唯一来源是仓库根 package.json。
    子包 package.json 刻意不参与：否则一旦某个包漏改就会出现"安装包说 0.1.0、
    加载项清单说 0.0.9"这类无法自证的版本漂移。
#>
function Get-ProductVersion {
    param([Parameter(Mandatory = $true)][string]$RepoRoot)

    $pkgPath = Join-Path $RepoRoot 'package.json'
    if (-not (Test-Path -LiteralPath $pkgPath)) {
        throw ('找不到根 package.json：' + $pkgPath)
    }
    $pkg = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $pkgPath -Raw -Encoding UTF8)
    $version = [string]$pkg.version
    if (-not $version -or $version.Trim().Length -eq 0) {
        throw '根 package.json 缺少 version 字段'
    }
    return $version.Trim()
}

# ---------------------------------------------------------------------------
# 前置条件
# ---------------------------------------------------------------------------

<#
    探测 Word 安装与版本。
    先查 App Paths（机器级 + 用户级，覆盖 Click-to-Run 的两种安装位置），
    再退回 PATH 解析。只读注册表，不改任何东西。
#>
function Get-WordInstallInfo {
    $info = [ordered]@{
        Installed      = $false
        ExePath        = $null
        FileVersion    = $null
        ProductName    = $null
        ClickToRun     = $false
        MeetsMinimum   = $false
        Message        = $null
    }

    $candidates = New-Object System.Collections.ArrayList
    foreach ($hive in @('HKLM:', 'HKCU:')) {
        $key = $hive + '\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE'
        if (Test-Path -LiteralPath $key) {
            $value = (Get-ItemProperty -LiteralPath $key -ErrorAction SilentlyContinue).'(default)'
            if ($value) { [void]$candidates.Add($value) }
        }
    }
    $onPath = Get-Command -Name 'WINWORD.EXE' -ErrorAction SilentlyContinue
    if ($onPath) { [void]$candidates.Add($onPath.Source) }

    foreach ($candidate in $candidates) {
        $path = $candidate
        if ($path -and -not (Test-Path -LiteralPath $path)) { continue }
        if (-not $path) { continue }
        $info.Installed = $true
        $info.ExePath = $path
        try {
            $fileInfo = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($path)
            $info.FileVersion = $fileInfo.FileVersion
            $info.ProductName = $fileInfo.ProductName
            # Word 的 FileVersion 形如 16.0.20326.20318，主版本 16 表示 Office 2016 及以后。
            if ($fileInfo.FileMajorPart -ge 16) {
                $info.MeetsMinimum = $true
            }
        } catch {
            $info.Message = '无法读取 WINWORD.EXE 版本：' + $_.Exception.Message
        }
        break
    }

    $c2r = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
    if ($c2r -and $c2r.VersionToReport) {
        $info.ClickToRun = $true
        if (-not $info.FileVersion) { $info.FileVersion = [string]$c2r.VersionToReport }
    }

    if (-not $info.Installed) {
        $info.Message = '未找到 WINWORD.EXE。Word Agent 是 Word 加载项，必须安装 Word 2016 或更高版本。'
    } elseif (-not $info.MeetsMinimum) {
        $info.Message = '检测到 Word，但主版本低于 16（WordApi 1.1 不可用）。'
    }
    return $info
}

function Get-NodeRuntimeInfo {
    $info = [ordered]@{
        Found   = $false
        Path    = $null
        Version = $null
        Major   = 0
        Message = $null
    }
    $cmd = Get-Command -Name 'node.exe' -ErrorAction SilentlyContinue
    if (-not $cmd) {
        $info.Message = '未找到 node.exe。打包后的 Gateway 与加载项宿主服务需要 Node 20 或更高版本。'
        return $info
    }
    $info.Found = $true
    $info.Path = $cmd.Source
    try {
        $raw = & $cmd.Source --version 2>&1
        $text = ([string]$raw).Trim()
        if ($text.StartsWith('v')) { $text = $text.Substring(1) }
        $info.Version = $text
        $parts = $text.Split('.')
        if ($parts.Length -ge 1) { $info.Major = [int]$parts[0] }
    } catch {
        $info.Message = '无法执行 node --version：' + $_.Exception.Message
    }
    if ($info.Found -and $info.Major -lt 20) {
        $info.Message = 'Node 版本过低（需要 >= 20，当前 ' + $info.Version + '）。'
    }
    return $info
}

function Test-Administrator {
    $identity = [System.Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object System.Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
}

# ---------------------------------------------------------------------------
# 证书
# ---------------------------------------------------------------------------

<#
    生成本地 HTTPS 证书并导出 PFX。

    与 tools/dev/New-DevCert.ps1 同一套逻辑，但目标路径与用途不同（安装到产品目录、
    供打包后的静态服务器使用），因此不直接调用开发脚本——开发脚本不出现在安装包里。

    只导出 PFX 不导出 PEM：Windows PowerShell 5.1 的 RSACng 没有
    ExportPkcs8PrivateKey / ExportRSAPrivateKey，拿不到 PEM 私钥；
    Node 的 tls 原生支持 PKCS#12，用 { pfx, passphrase } 等价。
#>
function New-LocalHttpsCertificate {
    param(
        [Parameter(Mandatory = $true)][string]$PfxPath,
        [Parameter(Mandatory = $true)][string]$PfxPassword,
        [string]$Subject = 'CN=localhost',
        [string[]]$DnsNames = @('localhost', '127.0.0.1'),
        [int]$ValidYears = 2,
        [switch]$Force
    )

    $existing = Get-ChildItem -Path 'Cert:\CurrentUser\My' -ErrorAction SilentlyContinue |
        Where-Object { $_.Subject -eq $Subject -and $_.NotAfter -gt (Get-Date).AddDays(30) } |
        Select-Object -First 1

    $created = $false
    if ($existing -and -not $Force) {
        $cert = $existing
        Write-Detail ('复用已有证书 ' + $cert.Thumbprint)
    } else {
        if ($existing) {
            Remove-Item -LiteralPath ('Cert:\CurrentUser\My\' + $existing.Thumbprint) -Force -ErrorAction SilentlyContinue
        }
        # 不用反引号续行：Windows PowerShell 5.1 在部分上下文里对反引号续行支持不稳，
        # 统一用括号分组（ENVIRONMENT.md 第 4 节）。
        $certParams = @{
            Subject           = $Subject
            DnsName           = $DnsNames
            CertStoreLocation = 'Cert:\CurrentUser\My'
            NotAfter          = (Get-Date).AddYears($ValidYears)
            KeyAlgorithm      = 'RSA'
            KeyLength         = 2048
            KeyExportPolicy   = 'Exportable'
            KeyUsage          = @('DigitalSignature', 'KeyEncipherment')
            TextExtension     = @('2.5.29.37={text}1.3.6.1.5.5.7.3.1')
        }
        $cert = New-SelfSignedCertificate @certParams
        $created = $true
        Write-Detail ('已生成证书 ' + $cert.Thumbprint)
    }

    $dir = Split-Path -Parent $PfxPath
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Force -Path $dir | Out-Null
    }
    $secure = ConvertTo-SecureString -String $PfxPassword -Force -AsPlainText
    Export-PfxCertificate -Cert $cert -FilePath $PfxPath -Password $secure -Force | Out-Null

    return [pscustomobject]@{
        Thumbprint = $cert.Thumbprint
        Subject    = $cert.Subject
        NotAfter   = $cert.NotAfter
        PfxPath    = $PfxPath
        Created    = $created
    }
}

function Test-CertificateTrusted {
    param([Parameter(Mandatory = $true)][string]$Thumbprint)
    $found = Get-ChildItem -Path 'Cert:\CurrentUser\Root' -ErrorAction SilentlyContinue |
        Where-Object { $_.Thumbprint -eq $Thumbprint }
    return [bool]$found
}

<#
    导入受信任根。
    必须提前告知：这一步会弹 Windows 安全确认对话框，无人值守安装会永久阻塞。
    因此安装器默认不调用它，只有显式 -Trust 才执行。
#>
function Install-TrustedRootCertificate {
    param(
        [Parameter(Mandatory = $true)][string]$Thumbprint,
        [Parameter(Mandatory = $true)][string]$WorkDir
    )
    $cert = Get-ChildItem -Path 'Cert:\CurrentUser\My' |
        Where-Object { $_.Thumbprint -eq $Thumbprint } |
        Select-Object -First 1
    if (-not $cert) { throw ('证书不在 CurrentUser\My 中：' + $Thumbprint) }

    $cerPath = Join-Path $WorkDir ('localhost-' + $Thumbprint + '.cer')
    Export-Certificate -Cert $cert -FilePath $cerPath -Force | Out-Null
    try {
        Import-Certificate -FilePath $cerPath -CertStoreLocation 'Cert:\CurrentUser\Root' | Out-Null
    } finally {
        Remove-Item -LiteralPath $cerPath -Force -ErrorAction SilentlyContinue
    }
}

# ---------------------------------------------------------------------------
# JSON 读写
# ---------------------------------------------------------------------------

<#
    读取 JSON。返回 PSCustomObject（5.1 没有 -AsHashtable）。
#>
function Read-JsonFile {
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $raw = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
    if (-not $raw -or $raw.Trim().Length -eq 0) { return $null }
    return (ConvertFrom-Json -InputObject $raw)
}

<#
    写 JSON 到磁盘。
    必须 UTF-8 无 BOM：Gateway 用 JSON.parse 读 providers.json / secrets.json / sessions.jsonl，
    而 JSON.parse 遇到行首 BOM 会直接抛 "Unexpected token"。
    PowerShell 5.1 的 Set-Content -Encoding UTF8 会写 BOM，所以这里用 .NET API。
#>
function Write-JsonFile {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)]$Object,
        [int]$Depth = 8
    )
    $dir = Split-Path -Parent $Path
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Force -Path $dir | Out-Null
    }
    $json = ConvertTo-Json -InputObject $Object -Depth $Depth
    [System.IO.File]::WriteAllText($Path, $json, (New-Object System.Text.UTF8Encoding($false)))
}

function Get-FileSha256 {
    param([Parameter(Mandatory = $true)][string]$Path)
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
}

# ---------------------------------------------------------------------------
# 进程
# ---------------------------------------------------------------------------

<#
    列出与本产品相关的进程。
    按可执行文件名 + 命令行匹配，而不是只按名字：WordAgentHost 可能被改名安装，
    但它的子进程（node / WordBridge.exe）必须按命令行里的路径识别，避免误杀
    用户自己开的 node 进程。
#>
function Get-WordAgentProcesses {
    # -SkipNode 用于 -WhatIf 预演：Get-CimInstance 首次调用会触发模块自动加载，
    # 而模块加载里的 Set-Alias 会被 -WhatIf 捕获成一屏
    # "What if: Performing the operation Set Alias ..." 噪音，淹没真正的预演输出。
    param(
        [string]$AppDir,
        [switch]$SkipNode
    )

    $names = @('WordAgentHost', 'WordBridge')
    $result = New-Object System.Collections.ArrayList

    foreach ($name in $names) {
        foreach ($p in (Get-Process -Name $name -ErrorAction SilentlyContinue)) {
            [void]$result.Add([pscustomobject]@{
                Id      = $p.Id
                Name    = $p.ProcessName
                Kind    = 'service'
                Command = $null
            })
        }
    }

    if ($SkipNode) { return $result }

    # node / 打包后的 gateway.exe / wordagent-pdf-analyzer.exe：
    # 只有命令行或可执行路径落在本产品目录内才算，避免误杀用户自己的 node 或开发期直接跑在仓库里的 gateway。
    # serve-addin.mjs 是安装后的加载项静态+代理服务入口（安装布局独有），出现即算本产品。
    $needle = 'WordAgent'
    if ($AppDir) { $needle = $AppDir }
    $serviceProcs = Get-CimInstance -ClassName Win32_Process -Filter "Name = 'node.exe' OR Name = 'gateway.exe' OR Name = 'wordagent-pdf-analyzer.exe'" -ErrorAction SilentlyContinue
    foreach ($p in $serviceProcs) {
        $cmd = [string]$p.CommandLine
        $exe = [string]$p.ExecutablePath
        $isNode = ([string]$p.Name -ieq 'node.exe')
        $matchesProduct = (($cmd + ' ' + $exe).IndexOf($needle, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)
        if ($isNode -and $cmd -and $cmd.IndexOf('serve-addin.mjs', [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
            $matchesProduct = $true
        }
        if (-not $matchesProduct) { continue }
        $display = if ($isNode) { 'node' } else { [string]$p.Name }
        [void]$result.Add([pscustomobject]@{
            Id      = [int]$p.ProcessId
            Name    = $display
            Kind    = 'node'
            Command = $cmd
        })
    }

    return $result
}

function Stop-WordAgentProcesses {
    # 参数名不用 -WhatIf：那是 SupportsShouldProcess 的公共参数，
    # 在普通函数上重名会让调用方误以为真的走了 ShouldProcess 语义。
    param(
        [string]$AppDir,
        [switch]$DryRun
    )

    $planOnly = $DryRun -or $WhatIfPreference
    $procs = @(Get-WordAgentProcesses -AppDir $AppDir -SkipNode:$planOnly)
    if ($procs.Count -eq 0) {
        Write-Detail '没有发现运行中的 Word Agent 进程。'
        return 0
    }
    foreach ($proc in $procs) {
        if ($planOnly) {
            Write-Planned ('停止进程 ' + $proc.Name + ' (pid=' + $proc.Id + ')')
            continue
        }
        Write-Detail ('停止 ' + $proc.Name + ' (pid=' + $proc.Id + ')')
        Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
    }
    if (-not $planOnly) {
        Start-Sleep -Milliseconds 800
    }
    return $procs.Count
}

<#
    探测本机加载项静态/代理服务是否在运行（安装后验证用）。
    目标固定为 127.0.0.1 上的自签证书 HTTPS：只在本进程内临时忽略证书校验，读完立即恢复原回调；
    不修改系统信任设置、不走系统代理、不访问任何非回环地址。返回 $true 表示确认是本产品的 addin 服务。
#>
function Test-AddinServerHealth {
    param(
        [int]$Port = 3443,
        [int]$TimeoutMs = 1500
    )
    $previous = [System.Net.ServicePointManager]::ServerCertificateValidationCallback
    try {
        [System.Net.ServicePointManager]::ServerCertificateValidationCallback = { $true }
        $request = [System.Net.WebRequest]::Create(('https://127.0.0.1:' + $Port + '/healthz'))
        $request.Method = 'GET'
        $request.Timeout = $TimeoutMs
        $request.ReadWriteTimeout = $TimeoutMs
        $request.Proxy = $null
        $response = $request.GetResponse()
        try {
            $reader = New-Object System.IO.StreamReader($response.GetResponseStream())
            try { $body = $reader.ReadToEnd() } finally { $reader.Dispose() }
            return ($body -match 'word-agent-addin-server')
        }
        finally {
            $response.Close()
        }
    }
    catch {
        return $false
    }
    finally {
        [System.Net.ServicePointManager]::ServerCertificateValidationCallback = $previous
    }
}
