<#
.SYNOPSIS
    Word Agent 一键安装（用户级，无需管理员）。

.DESCRIPTION
    做六件事，全部可回滚：
      1. 前置检查（Word 是否存在及版本、Node 运行时、安装源完整性）；
      2. 生成本地 HTTPS 证书并导出 PFX 到安装目录；
      3. 复制运行时文件到 %LOCALAPPDATA%\WordAgent\app；
      4. 注册 Office 加载项（HKCU WEF Developer）；
      5. 创建开始菜单快捷方式；
      6. 写入用户配置、收紧目录 ACL、可选启动后台服务。

    为什么不做 MSI：WiX 需要额外工具链与代码签名证书，当前阶段无法自动化验证。
    但目录结构按 MSI 的组件划分组织（app / config / logs / certs），
    升级为 MSI 时只需把"复制文件 + 写注册表 + 建快捷方式"三张表映射过去。

    回滚：每个有副作用的步骤都会写入 journal（%LOCALAPPDATA%\WordAgent\install-journal.json）。
    失败时自动倒序撤销；也可以手动执行 -Rollback 重放。

.PARAMETER InstallDir
    安装目录，默认 %LOCALAPPDATA%\WordAgent\app。

.PARAMETER SourceDir
    安装源目录。默认优先用仓库根的 dist-package（Build-Package.ps1 的产物），
    没有则回退到仓库布局（开发者安装）。

.PARAMETER AddinPort
    加载项静态服务端口，默认 3443。清单里的 SourceLocation 会指向它。

.PARAMETER Trust
    把证书导入受信任根。会弹出 Windows 安全确认，无人值守安装请勿使用。

.PARAMETER Autostart
    注册开机自启（HKCU ...\CurrentVersion\Run）。默认关闭。

.PARAMETER NoStart
    安装完成后不启动 WordAgentHost。默认会启动，实现"打开 Word 即可用"。

.PARAMETER NoAcl
    跳过 ACL 收紧步骤（调试用；正常安装不要跳过）。

.PARAMETER Rollback
    只执行回滚：读取已有 journal 并倒序撤销，不安装任何东西。

.PARAMETER Force
    目标目录已存在且非空时覆盖。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File installer\Install.ps1 -WhatIf

    列出将执行的全部动作，不做任何修改。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File installer\Install.ps1 -Trust -Autostart
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [string]$InstallDir,
    [string]$SourceDir,
    [int]$AddinPort = 3443,
    [switch]$Trust,
    [switch]$Autostart,
    [switch]$NoStart,
    [switch]$NoAcl,
    [switch]$Force,
    [switch]$Rollback,
    [string]$LogPath
)

$ErrorActionPreference = 'Stop'

$libPath = Join-Path $PSScriptRoot 'lib\Common.ps1'
if (-not (Test-Path -LiteralPath $libPath)) {
    throw ('安装器缺少公共模块：' + $libPath)
}
. $libPath

$repoRoot = Get-RepoRoot
$stateDir = Get-DefaultStateDir
if (-not $InstallDir) { $InstallDir = Get-DefaultAppDir }
$InstallDir = [System.IO.Path]::GetFullPath($InstallDir)

$configDir = Join-Path $stateDir 'config'
$configPath = Join-Path $configDir 'user.json'
$installInfoPath = Join-Path $InstallDir 'install.json'
$journalPath = Join-Path $stateDir 'install-journal.json'
$startMenuDir = Get-DefaultStartMenuDir
$shortcutPath = Join-Path $startMenuDir 'Word Agent.lnk'
$regRoot = Get-DefaultRegistryRoot
$runKey = Get-AutostartKeyPath
$pfxPath = Join-Path $InstallDir 'certs\localhost.pfx'
$pfxPassword = 'word-agent-local'
$manifestTarget = Join-Path $InstallDir 'manifest.xml'

$logFile = Initialize-InstallerLog -Path $LogPath

Write-Banner ('Word Agent 安装器 ' + $script:InstallerVersion)
Write-Detail ('安装日志：' + $logFile)
Write-Detail ('仓库根目录：' + $repoRoot)
Write-Detail ('安装目录：' + $InstallDir)
if ($WhatIfPreference) {
    Write-Host ''
    Write-Host '  *** -WhatIf 模式：只列出将执行的动作，不会修改系统 ***' -ForegroundColor Yellow
}
Write-Log 'info' ('安装开始 WhatIf=' + [bool]$WhatIfPreference + ' InstallDir=' + $InstallDir)

# ---------------------------------------------------------------------------
# 只回滚模式
# ---------------------------------------------------------------------------

if ($Rollback) {
    Write-Section '回滚模式'
    Initialize-Journal -Path $journalPath -Load
    if ((Get-JournalCount) -eq 0) {
        Write-Warn ('没有找到可回滚的记录：' + $journalPath)
        exit 0
    }
    if ($WhatIfPreference) {
        # -WhatIf 下只列出将要撤销的动作，绝不真的删文件/删注册表。
        Write-Planned ('将倒序撤销 ' + (Get-JournalCount) + ' 条记录：')
        for ($i = $script:Journal.Count - 1; $i -ge 0; $i--) {
            $entry = $script:Journal[$i]
            Write-Planned ('  ' + $entry.kind + ' ' + $entry.path + $entry.key + $entry.name + $entry.text)
        }
        exit 0
    }
    Invoke-JournalRollback
    Write-Ok '回滚完成。'
    exit 0
}

# ---------------------------------------------------------------------------
# 安装源布局
# ---------------------------------------------------------------------------

<#
    解析安装源。两种布局都支持：
      * 打包布局（dist-package/）：addin / gateway / bridge / host / pdf-analyzer / manifest.xml
      * 仓库布局（开发者安装）：apps/addin/dist、apps/gateway/dist、services/*/bin/...
    这样开发者不必先跑 Build-Package 也能验证安装逻辑。
#>
<# 返回第一个存在的候选路径；全都不存在时返回第一个，便于报错信息指向"期望位置"。 #>
function Resolve-FirstExisting {
    param([Parameter(Mandatory = $true)][string[]]$Candidates)
    foreach ($candidate in $Candidates) {
        if (Test-Path -LiteralPath $candidate) { return $candidate }
    }
    return $Candidates[0]
}

function Resolve-SourceLayout {
    param([Parameter(Mandatory = $true)][string]$Root)

    $layout = [ordered]@{}
    $isPackage = Test-Path -LiteralPath (Join-Path $Root 'VERSION')

    if ($isPackage) {
        $layout.Mode = 'package'
        $layout.Addin = Join-Path $Root 'addin'
        $layout.Gateway = Join-Path $Root 'gateway'
        $layout.Bridge = Join-Path $Root 'bridge'
        $layout.Host = Join-Path $Root 'host'
        $layout.PdfAnalyzer = Join-Path $Root 'pdf-analyzer'
        $layout.Manifest = Join-Path $Root 'manifest.xml'
        $layout.ServeAddin = Join-Path $Root 'tools\serve-addin.mjs'
    } else {
        $layout.Mode = 'repo'
        $layout.Addin = Join-Path $Root 'apps\addin\dist'
        $layout.Gateway = Join-Path $Root 'apps\gateway\dist'
        # 开发者安装时 Release publish 往往不存在，按优先级取第一个存在的目录。
        $layout.Bridge = Resolve-FirstExisting -Candidates @(
            (Join-Path $Root 'services\word-bridge\bin\Release\net10.0\win-x64\publish'),
            (Join-Path $Root 'services\word-bridge\bin\Release\net10.0'),
            (Join-Path $Root 'services\word-bridge\bin\Debug\net10.0')
        )
        $layout.Host = Resolve-FirstExisting -Candidates @(
            (Join-Path $Root 'services\host\bin\Release\net10.0\win-x64\publish'),
            (Join-Path $Root 'services\host\bin\Release\net10.0'),
            (Join-Path $Root 'services\host\bin\Debug\net10.0')
        )
        $layout.PdfAnalyzer = Join-Path $Root 'services\pdf-analyzer'
        $layout.Manifest = Join-Path $Root 'apps\addin\manifest.xml'
        $layout.ServeAddin = Join-Path $Root 'installer\package\serve-addin.mjs'
    }
    return $layout
}

if (-not $SourceDir) {
    $packaged = Join-Path $repoRoot 'dist-package'
    if (Test-Path -LiteralPath (Join-Path $packaged 'VERSION')) {
        $SourceDir = $packaged
    } else {
        $SourceDir = $repoRoot
    }
}
$SourceDir = [System.IO.Path]::GetFullPath($SourceDir)
$layout = Resolve-SourceLayout -Root $SourceDir
$productVersion = Get-ProductVersion -RepoRoot $repoRoot

Write-Detail ('安装源：' + $SourceDir + '（' + $layout.Mode + ' 布局）')
Write-Detail ('产品版本：' + $productVersion)

# ---------------------------------------------------------------------------
# 前置检查
# ---------------------------------------------------------------------------

Write-Section '1. 前置检查'

$blockers = New-Object System.Collections.ArrayList

$word = Get-WordInstallInfo
if ($word.Installed) {
    Write-Ok ('已安装 Word：' + $word.FileVersion + '（' + $word.ExePath + '）')
    if (-not $word.MeetsMinimum) { [void]$blockers.Add($word.Message) }
} else {
    Write-Fail $word.Message
    [void]$blockers.Add($word.Message)
}

$node = Get-NodeRuntimeInfo
if ($node.Found -and $node.Major -ge 20) {
    Write-Ok ('Node 运行时：' + $node.Version + '（' + $node.Path + '）')
} else {
    if ($node.Message) { Write-Fail $node.Message } else { Write-Fail '未找到 Node 运行时' }
    [void]$blockers.Add($node.Message)
}

foreach ($key in @('Addin', 'Gateway', 'Bridge', 'Host', 'PdfAnalyzer', 'ServeAddin')) {
    $path = $layout[$key]
    if (Test-Path -LiteralPath $path) {
        Write-Ok ($key + ' 安装源存在：' + $path)
    } else {
        $msg = $key + ' 安装源缺失：' + $path
        if ($layout.Mode -eq 'repo') {
            $msg = $msg + '（请先运行 installer\Build-Package.ps1，或按 README 构建对应包）'
        }
        Write-Fail $msg
        [void]$blockers.Add($msg)
    }
}

if (Test-Path -LiteralPath $InstallDir) {
    $existing = @(Get-ChildItem -LiteralPath $InstallDir -Force -ErrorAction SilentlyContinue)
    if ($existing.Count -gt 0 -and -not $Force) {
        $msg = '安装目录已存在且非空：' + $InstallDir + '（使用 -Force 覆盖安装，或先运行 Uninstall.ps1）'
        Write-Fail $msg
        [void]$blockers.Add($msg)
    } else {
        Write-Ok ('安装目录可覆盖：' + $InstallDir)
    }
} else {
    Write-Ok ('安装目录将新建：' + $InstallDir)
}

if ($blockers.Count -gt 0) {
    Write-Host ''
    Write-Fail ('前置检查未通过，共 ' + $blockers.Count + ' 项：')
    foreach ($b in $blockers) { Write-Detail ('- ' + $b) }
    Write-Log 'error' ('前置检查未通过：' + ($blockers -join ' | '))
    if (-not $WhatIfPreference) { exit 10 }

    # -WhatIf 的意义是"预演并列出动作"。前置条件不满足时真实安装会中止，
    # 但预演仍应把后续动作完整列出，否则无法用它做验收。这里如实标注而不是静默跳过。
    Write-Warn '-WhatIf：以下动作在真实安装中不会执行（前置检查未通过）。'
}

# ---------------------------------------------------------------------------
# 安装步骤
# ---------------------------------------------------------------------------

Initialize-Journal -Path $journalPath

$hostExe = Join-Path $InstallDir 'host\WordAgentHost.exe'
$installedAt = (Get-Date).ToString('o')
$certResult = $null

try {

    Write-Section '2. 复制运行时文件'

    Invoke-Step -Name ('创建安装目录 ' + $InstallDir) -Journal @{ kind = 'dir'; path = $InstallDir } -Action {
        New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
    }

    foreach ($pair in @(
        @{ Name = 'addin'; Source = $layout.Addin; Target = (Join-Path $InstallDir 'addin') },
        @{ Name = 'gateway'; Source = $layout.Gateway; Target = (Join-Path $InstallDir 'gateway') },
        @{ Name = 'bridge'; Source = $layout.Bridge; Target = (Join-Path $InstallDir 'bridge') },
        @{ Name = 'host'; Source = $layout.Host; Target = (Join-Path $InstallDir 'host') },
        @{ Name = 'pdf-analyzer'; Source = $layout.PdfAnalyzer; Target = (Join-Path $InstallDir 'pdf-analyzer') },
        @{ Name = 'tools'; Source = (Split-Path -Parent $layout.ServeAddin); Target = (Join-Path $InstallDir 'tools') }
    )) {
        $src = $pair.Source
        $dst = $pair.Target
        if (-not (Test-Path -LiteralPath $src)) { continue }
        Invoke-Step -Name ('复制 ' + $pair.Name + ' -> ' + $dst) -Optional -Action {
            New-Item -ItemType Directory -Force -Path $dst | Out-Null
            Copy-Item -Path (Join-Path $src '*') -Destination $dst -Recurse -Force
        }
    }

    Write-Section '3. 本地 HTTPS 证书'

    Invoke-Step -Name ('生成证书并导出 PFX -> ' + $pfxPath) -Journal @{ kind = 'file'; path = $pfxPath } -Action {
        $script:certResult = New-LocalHttpsCertificate -PfxPath $pfxPath -PfxPassword $pfxPassword
        Write-Detail ('指纹 ' + $script:certResult.Thumbprint + '，到期 ' + $script:certResult.NotAfter)
        # 只有"本次新建"的证书才登记回滚：复用已有证书时删掉它会连带破坏
        # 同一台机器上的开发环境（tools/dev/New-DevCert.ps1 生成的正是这张）。
        if ($script:certResult.Created) {
            Add-JournalEntry -Entry @{ kind = 'cert'; store = 'My'; thumbprint = $script:certResult.Thumbprint }
        } else {
            Write-Detail '复用已有证书：回滚时不会删除它'
        }
    }

    if ($Trust) {
        Invoke-Step -Name '把证书导入受信任根（会弹出 Windows 安全确认）' -Optional -Action {
            if ($null -eq $script:certResult) { throw '证书尚未生成，无法导入受信任根' }
            Install-TrustedRootCertificate -Thumbprint $script:certResult.Thumbprint -WorkDir $InstallDir
            Add-JournalEntry -Entry @{ kind = 'cert'; store = 'Root'; thumbprint = $script:certResult.Thumbprint }
        }
    } else {
        Write-Detail '未导入受信任根（默认行为）。任务窗格若显示证书告警，重新运行并加 -Trust。'
    }

    Write-Section '4. 写入清单与用户配置'

    Invoke-Step -Name ('写入加载项清单 ' + $manifestTarget) -Journal @{ kind = 'file'; path = $manifestTarget } -Action {
        $sourceManifest = $layout.Manifest
        if (-not (Test-Path -LiteralPath $sourceManifest)) { throw ('找不到清单：' + $sourceManifest) }
        [xml]$xml = Get-Content -LiteralPath $sourceManifest -Raw -Encoding UTF8

        # 版本与地址必须与本次安装一致：清单里写死的 0.1.0 / 3000 会让
        # "装了新版本但 Word 里还是旧页面"这种问题极难排查。
        $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
        $ns.AddNamespace('o', 'http://schemas.microsoft.com/office/appforoffice/1.1')
        $versionNode = $xml.SelectSingleNode('//o:Version', $ns)
        if ($versionNode) { $versionNode.InnerText = $productVersion }

        $baseUrl = 'https://localhost:' + $AddinPort
        foreach ($attr in @('DefaultValue')) {
            $source = $xml.SelectSingleNode('//o:SourceLocation', $ns)
            if ($source) { $source.SetAttribute($attr, $baseUrl + '/index.html') }
        }
        foreach ($node in $xml.SelectNodes('//*[@DefaultValue]')) {
            $value = $node.GetAttribute('DefaultValue')
            if ($value -match '^https://localhost:\d+/') {
                $suffix = $value.Substring($value.IndexOf('/', 8))
                $node.SetAttribute('DefaultValue', $baseUrl + $suffix)
            }
        }
        $xml.Save($manifestTarget)
        Write-Detail ('SourceLocation -> ' + $baseUrl + '/index.html')
    }

    Invoke-Step -Name ('写入用户配置 ' + $configPath) -Journal @{ kind = 'file'; path = $configPath } -Action {
        $config = [ordered]@{
            version      = $productVersion
            installedAt  = $installedAt
            installDir   = $InstallDir
            stateDir     = $stateDir
            addinUrl     = ('https://localhost:' + $AddinPort)
            addinPort    = $AddinPort
            gatewayUrl   = 'http://127.0.0.1:5178'
            bridgeUrl    = 'http://127.0.0.1:0'
            locale       = 'zh-CN'
            autostart    = [bool]$Autostart
            telemetry    = $false
        }
        Write-JsonFile -Path $configPath -Object $config
    }

    Write-Section '5. 注册 Office 加载项'

    Invoke-Step -Name ('注册加载项到 ' + $regRoot) -Journal @{ kind = 'regvalue'; key = $regRoot; name = 'fbc4d503-3208-4f7e-8e69-8740983ccd00' } -Action {
        if (-not (Test-Path -LiteralPath $regRoot)) {
            New-Item -Path $regRoot -Force | Out-Null
        }
        [xml]$manifestForId = Get-Content -LiteralPath $manifestTarget -Raw -Encoding UTF8
        $ns2 = New-Object System.Xml.XmlNamespaceManager($manifestForId.NameTable)
        $ns2.AddNamespace('o', 'http://schemas.microsoft.com/office/appforoffice/1.1')
        $idNode = $manifestForId.SelectSingleNode('//o:Id', $ns2)
        if (-not $idNode) { throw '清单缺少 <Id> 节点' }
        $addinId = $idNode.InnerText.Trim()
        New-ItemProperty -LiteralPath $regRoot -Name $addinId -Value $manifestTarget -PropertyType String -Force | Out-Null
        Write-Detail ('Id=' + $addinId + ' -> ' + $manifestTarget)
    }

    Write-Section '6. 开始菜单快捷方式'

    Invoke-Step -Name ('创建快捷方式 ' + $shortcutPath) -Journal @{ kind = 'shortcut'; path = $shortcutPath } -Action {
        if (-not (Test-Path -LiteralPath $startMenuDir)) {
            New-Item -ItemType Directory -Force -Path $startMenuDir | Out-Null
        }
        $shell = New-Object -ComObject WScript.Shell
        $shortcut = $shell.CreateShortcut($shortcutPath)
        $shortcut.TargetPath = $hostExe
        $shortcut.Arguments = '--tray'
        $shortcut.WorkingDirectory = (Split-Path -Parent $hostExe)
        $shortcut.Description = 'Word Agent 后台服务（Word Bridge / PDF Analyzer / Gateway / 加载项静态与代理服务）'
        $shortcut.IconLocation = $hostExe
        $shortcut.Save()
    }

    Write-Section '7. 开机自启'

    if ($Autostart) {
        Invoke-Step -Name ('注册开机自启 ' + $runKey) -Journal @{ kind = 'regvalue'; key = $runKey; name = 'WordAgentHost' } -Action {
            $command = '"' + $hostExe + '" --tray'
            New-ItemProperty -LiteralPath $runKey -Name 'WordAgentHost' -Value $command -PropertyType String -Force | Out-Null
            Write-Detail $command
        }
    } else {
        Write-Detail '未注册开机自启（默认关闭，需要时加 -Autostart）。'
    }

    Write-Section '8. 收紧目录 ACL'

    if ($NoAcl) {
        Write-Warn '已跳过 ACL 收紧（-NoAcl）。正式安装不要跳过这一步。'
    } else {
        $setAcl = Join-Path $PSScriptRoot 'security\Set-Acl.ps1'
        Invoke-Step -Name ('收紧 ACL：' + $stateDir) -Optional -Action {
            if (-not (Test-Path -LiteralPath $setAcl)) { throw ('找不到 Set-Acl.ps1：' + $setAcl) }
            & $setAcl -Path $stateDir -Recurse -Confirm:$false | Out-Null
        }
    }

    Write-Section '9. 写入安装记录并启动服务'

    Invoke-Step -Name ('写入安装记录 ' + $installInfoPath) -Journal @{ kind = 'file'; path = $installInfoPath } -Action {
        $info = [ordered]@{
            product       = 'Word Agent'
            version       = $productVersion
            installer     = $script:InstallerVersion
            installedAt   = $installedAt
            installDir    = $InstallDir
            stateDir      = $stateDir
            sourceDir     = $SourceDir
            sourceLayout  = $layout.Mode
            addinPort     = $AddinPort
            certThumbprint = $(if ($null -ne $script:certResult) { $script:certResult.Thumbprint } else { $null })
            certTrusted   = $(if ($null -ne $script:certResult) { Test-CertificateTrusted -Thumbprint $script:certResult.Thumbprint } else { $false })
            autostart     = [bool]$Autostart
            files         = @(Get-ChildItem -LiteralPath $InstallDir -Recurse -File -ErrorAction SilentlyContinue |
                                ForEach-Object { $_.FullName.Substring($InstallDir.Length + 1) })
        }
        Write-JsonFile -Path $installInfoPath -Object $info -Depth 6
        Write-Detail ('记录 ' + @($info.files).Count + ' 个文件')
    }

    if ($NoStart) {
        Write-Detail '未启动后台服务（-NoStart）。'
    } else {
        Invoke-Step -Name '启动 WordAgentHost（后台）' -Optional -Action {
            if (-not (Test-Path -LiteralPath $hostExe)) { throw ('找不到 ' + $hostExe) }
            $arguments = @('--tray')
            # Host 会读取 install.json 的 addinPort；这里同时把端口写进子进程环境，双保险。
            $previousAddinPort = $env:WORDAGENT_ADDIN_PORT
            $env:WORDAGENT_ADDIN_PORT = [string]$AddinPort
            try {
                Start-Process -FilePath $hostExe -ArgumentList $arguments -WorkingDirectory (Split-Path -Parent $hostExe) -WindowStyle Hidden | Out-Null
            }
            finally {
                $env:WORDAGENT_ADDIN_PORT = $previousAddinPort
            }
            # Host 会拉起 Bridge / PDF Analyzer / Gateway / 加载项静态+代理服务；等加载项 HTTPS 就绪再报告结果。
            $addinReady = $false
            for ($attempt = 0; $attempt -lt 20; $attempt++) {
                Start-Sleep -Milliseconds 500
                if (Test-AddinServerHealth -Port $AddinPort) { $addinReady = $true; break }
            }
            if ($addinReady) {
                Write-Detail ('加载项服务已就绪：https://localhost:' + $AddinPort + '/')
            } else {
                Write-Warn ('WordAgentHost 已启动，但 https://127.0.0.1:' + $AddinPort + '/healthz 尚未响应；请查看 ' + (Join-Path $stateDir 'logs') + ' 下的 host/addin 日志。')
            }
            Write-Detail '已启动；日志见 ' + (Join-Path $stateDir 'logs')
        }
    }

    # 安装成功：清空 journal，避免下次 -Rollback 误撤销一次成功安装。
    # -WhatIf 下不能碰磁盘：那会把上一次失败留下的回滚记录删掉。
    if (-not $WhatIfPreference) {
        $script:Journal.Clear()
        Save-Journal
    }

    Write-Host ''
    if ($WhatIfPreference) {
        Write-Banner '预演完成（未修改系统）'
        Write-Ok ('将安装产品版本 ' + $productVersion + ' -> ' + $InstallDir)
    } else {
        Write-Banner '安装完成'
        Write-Ok ('产品版本 ' + $productVersion + ' -> ' + $InstallDir)
    }
    Write-Host ''
    Write-Host '后续步骤：' -ForegroundColor Cyan
    Write-Host '  1. 完全退出并重新打开 Word（加载项注册在 Word 启动时读取）。'
    Write-Host '  2. 打开任意文档 -> 开始选项卡 -> Word Agent -> 打开 Word Agent。'
    if (-not $Trust) {
        Write-Host '  3. 若任务窗格空白或提示证书错误，重新运行本脚本并加 -Trust。' -ForegroundColor Yellow
    }
    Write-Host ''
    Write-Log 'info' '安装完成'
    exit 0

} catch {

    $message = $_.Exception.Message
    Write-Host ''
    Write-Fail ('安装失败：' + $message)
    Write-Log 'error' ('安装失败：' + $message)
    Write-Host ''
    Write-Host '开始回滚已完成的步骤…' -ForegroundColor Yellow
    Invoke-JournalRollback
    Write-Host ''
    Write-Warn ('回滚结束。安装日志：' + $logFile)
    if (Test-Path -LiteralPath $journalPath) {
        Write-Warn ('残留的回滚记录：' + $journalPath + '（可用 -Rollback 重放）')
    }
    exit 20
}
