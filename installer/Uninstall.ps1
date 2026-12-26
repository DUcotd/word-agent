<#
.SYNOPSIS
    Word Agent 卸载（用户级，无需管理员）。

.DESCRIPTION
    卸载顺序刻意与安装相反，并且每一步都先"检测"再"处理"：

      1. 停止所有服务进程（WordAgentHost / WordBridge / 本产品的 node 进程）；
      2. 移除 Office 加载项注册（HKCU WEF Developer）；
      3. 移除开机自启项；
      4. 移除开始菜单快捷方式与开始菜单目录；
      5. 移除证书（默认保留，-RemoveCert 才删）；
      6. 删除程序文件（安装目录）；
      7. 保留用户数据（会话、设置、快照），除非 -PurgeData；
      8. 验证无残留：注册表、目录、进程三项逐条核对。

    为什么默认保留证书：删掉 CurrentUser\My 里的 localhost 证书会影响同机其他开发项目，
    而它对系统的实际影响只是"多一张自签名证书"。真正需要干净卸载时用 -RemoveCert。

.PARAMETER InstallDir
    程序目录，默认 %LOCALAPPDATA%\WordAgent\app。

.PARAMETER PurgeData
    连同用户数据（%LOCALAPPDATA%\WordAgent 下的会话、设置、日志、快照、token）一并删除。

.PARAMETER RemoveCert
    删除安装时生成的 localhost 自签名证书（CurrentUser\My 与 CurrentUser\Root）。

.PARAMETER KeepProcesses
    不停止正在运行的服务进程（仅清理文件时使用；通常不要用）。

.PARAMETER SkipVerify
    跳过最后的"无残留"验证（不建议）。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File installer\Uninstall.ps1 -WhatIf

    列出将执行的卸载动作，不做任何修改。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File installer\Uninstall.ps1 -PurgeData -RemoveCert
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [string]$InstallDir,
    [switch]$PurgeData,
    [switch]$RemoveCert,
    [switch]$KeepProcesses,
    [switch]$SkipVerify,
    [string]$LogPath
)

$ErrorActionPreference = 'Stop'

$libPath = Join-Path $PSScriptRoot 'lib\Common.ps1'
if (-not (Test-Path -LiteralPath $libPath)) {
    throw ('安装器缺少公共模块：' + $libPath)
}
. $libPath

$stateDir = Get-DefaultStateDir
if (-not $InstallDir) { $InstallDir = Get-DefaultAppDir }
$InstallDir = [System.IO.Path]::GetFullPath($InstallDir)

$configPath = Join-Path $stateDir 'config\user.json'
$installInfoPath = Join-Path $InstallDir 'install.json'
$journalPath = Join-Path $stateDir 'install-journal.json'
$startMenuDir = Get-DefaultStartMenuDir
$shortcutPath = Join-Path $startMenuDir 'Word Agent.lnk'
$regRoot = Get-DefaultRegistryRoot
$runKey = Get-AutostartKeyPath
$addinId = 'fbc4d503-3208-4f7e-8e69-8740983ccd00'

$logFile = Initialize-InstallerLog -Path $LogPath

Write-Banner 'Word Agent 卸载器'
Write-Detail ('卸载日志：' + $logFile)
Write-Detail ('程序目录：' + $InstallDir)
Write-Detail ('数据目录：' + $stateDir)
if ($WhatIfPreference) {
    Write-Host ''
    Write-Host '  *** -WhatIf 模式：只列出将执行的动作，不会修改系统 ***' -ForegroundColor Yellow
}
Write-Log 'info' ('卸载开始 WhatIf=' + [bool]$WhatIfPreference)

# 安装记录里的 addin Id / 证书指纹比硬编码更可靠：用户可能装过别的版本。
$installInfo = Read-JsonFile -Path $installInfoPath
if ($installInfo) {
    Write-Detail ('检测到安装记录：版本 ' + $installInfo.version + '，安装于 ' + $installInfo.installedAt)
} else {
    Write-Warn ('未找到安装记录 ' + $installInfoPath + '，按默认布局继续清理。')
}

$issues = New-Object System.Collections.ArrayList

# 安装记录里的 addinPort 用于最后验证加载项服务确实已随进程停止（默认 3443，与 Install.ps1 一致）。
$addinPort = 3443
if ($installInfo -and $installInfo.addinPort) {
    try { $addinPort = [int]$installInfo.addinPort } catch { $addinPort = 3443 }
}

# ---------------------------------------------------------------------------
# 1. 停止进程
# ---------------------------------------------------------------------------

Write-Section '1. 停止服务进程'

if ($KeepProcesses) {
    Write-Warn '已指定 -KeepProcesses，跳过停止进程。'
} else {
    $stopped = Stop-WordAgentProcesses -AppDir $InstallDir
    if ($WhatIfPreference) {
        Write-Log 'whatif' '停止进程'
    } elseif ($stopped -gt 0) {
        Write-Ok ('已停止 ' + $stopped + ' 个进程')
    } else {
        Write-Ok '没有运行中的进程'
    }
}

# ---------------------------------------------------------------------------
# 2. 移除加载项注册
# ---------------------------------------------------------------------------

Write-Section '2. 移除 Office 加载项注册'

if (-not (Test-Path -LiteralPath $regRoot)) {
    Write-Ok ('注册表项不存在，无需清理：' + $regRoot)
} else {
    $props = @((Get-Item -LiteralPath $regRoot).Property)
    $targets = New-Object System.Collections.ArrayList
    foreach ($prop in $props) {
        # 只删指向本产品安装目录的值：同一个键下可能还有别的加载项（其他项目/厂商），
        # 无差别清空会误伤。
        $value = (Get-ItemProperty -LiteralPath $regRoot -Name $prop -ErrorAction SilentlyContinue).$prop
        if ([string]$value -and ([string]$value).IndexOf($InstallDir, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
            [void]$targets.Add($prop)
        }
    }
    if ($targets.Count -eq 0) {
        Write-Ok '没有指向本产品的加载项注册值'
    } else {
        foreach ($name in $targets) {
            if ($WhatIfPreference) {
                Write-Planned ('移除注册表值 ' + $regRoot + '\' + $name)
            } else {
                Remove-ItemProperty -LiteralPath $regRoot -Name $name -Force -ErrorAction SilentlyContinue
                Write-Ok ('已移除 ' + $name)
            }
        }
    }
}

# ---------------------------------------------------------------------------
# 3. 移除开机自启
# ---------------------------------------------------------------------------

Write-Section '3. 移除开机自启'

if (Test-Path -LiteralPath $runKey) {
    $runValue = (Get-ItemProperty -LiteralPath $runKey -Name 'WordAgentHost' -ErrorAction SilentlyContinue).WordAgentHost
    if ($runValue) {
        if ($WhatIfPreference) {
            Write-Planned ('移除注册表值 ' + $runKey + '\WordAgentHost')
        } else {
            Remove-ItemProperty -LiteralPath $runKey -Name 'WordAgentHost' -Force -ErrorAction SilentlyContinue
            Write-Ok '已移除开机自启项'
        }
    } else {
        Write-Ok '没有开机自启项'
    }
} else {
    Write-Ok ('Run 键不存在：' + $runKey)
}

# ---------------------------------------------------------------------------
# 4. 快捷方式
# ---------------------------------------------------------------------------

Write-Section '4. 移除开始菜单快捷方式'

if (Test-Path -LiteralPath $shortcutPath) {
    if ($WhatIfPreference) {
        Write-Planned ('删除快捷方式 ' + $shortcutPath)
    } else {
        Remove-Item -LiteralPath $shortcutPath -Force -ErrorAction SilentlyContinue
        Write-Ok ('已删除 ' + $shortcutPath)
    }
} else {
    Write-Ok '没有开始菜单快捷方式'
}

if (Test-Path -LiteralPath $startMenuDir) {
    $remaining = @(Get-ChildItem -LiteralPath $startMenuDir -Force -ErrorAction SilentlyContinue)
    if ($remaining.Count -eq 0) {
        if ($WhatIfPreference) {
            Write-Planned ('删除空的开始菜单目录 ' + $startMenuDir)
        } else {
            Remove-Item -LiteralPath $startMenuDir -Force -ErrorAction SilentlyContinue
            Write-Ok '已删除空的开始菜单目录'
        }
    } else {
        Write-Warn ('开始菜单目录里还有其他文件，保留：' + $startMenuDir)
    }
}

# ---------------------------------------------------------------------------
# 5. 证书
# ---------------------------------------------------------------------------

Write-Section '5. 证书'

$thumbprint = $null
if ($installInfo -and $installInfo.certThumbprint) { $thumbprint = [string]$installInfo.certThumbprint }

if (-not $RemoveCert) {
    if ($thumbprint) {
        Write-Detail ('保留证书 ' + $thumbprint + '（默认行为；需要删除请加 -RemoveCert）')
    } else {
        Write-Detail '保留证书（默认行为；需要删除请加 -RemoveCert）'
    }
} else {
    $certificates = New-Object System.Collections.ArrayList
    if ($thumbprint) {
        foreach ($store in @('My', 'Root')) {
            $found = Get-ChildItem -Path ('Cert:\CurrentUser\' + $store) -ErrorAction SilentlyContinue |
                Where-Object { $_.Thumbprint -eq $thumbprint }
            if ($found) { [void]$certificates.Add(@{ Store = $store; Thumbprint = $thumbprint }) }
        }
    } else {
        # 没有安装记录时按主题匹配，仅限本产品用的 CN=localhost 自签名证书。
        foreach ($store in @('My', 'Root')) {
            $found = Get-ChildItem -Path ('Cert:\CurrentUser\' + $store) -ErrorAction SilentlyContinue |
                Where-Object { $_.Subject -eq 'CN=localhost' -and $_.Issuer -eq 'CN=localhost' }
            foreach ($cert in $found) {
                [void]$certificates.Add(@{ Store = $store; Thumbprint = $cert.Thumbprint })
            }
        }
    }

    if ($certificates.Count -eq 0) {
        Write-Ok '没有找到本产品的证书'
    } else {
        foreach ($item in $certificates) {
            if ($WhatIfPreference) {
                Write-Planned ('删除证书 ' + $item.Thumbprint + '（' + $item.Store + '）')
            } else {
                Remove-Item -LiteralPath ('Cert:\CurrentUser\' + $item.Store + '\' + $item.Thumbprint) -Force -ErrorAction SilentlyContinue
                Write-Ok ('已删除证书 ' + $item.Thumbprint + '（' + $item.Store + '）')
            }
        }
    }
}

# ---------------------------------------------------------------------------
# 6. 程序文件
# ---------------------------------------------------------------------------

Write-Section '6. 删除程序文件'

if (Test-Path -LiteralPath $InstallDir) {
    if ($WhatIfPreference) {
        Write-Planned ('删除目录 ' + $InstallDir)
    } else {
        Remove-Item -LiteralPath $InstallDir -Recurse -Force -ErrorAction SilentlyContinue
        if (Test-Path -LiteralPath $InstallDir) {
            Write-Fail ('删除失败，仍有文件被占用：' + $InstallDir)
            [void]$issues.Add('程序目录未删除：' + $InstallDir)
        } else {
            Write-Ok ('已删除 ' + $InstallDir)
        }
    }
} else {
    Write-Ok '程序目录不存在，无需删除'
}

# ---------------------------------------------------------------------------
# 7. 用户数据
# ---------------------------------------------------------------------------

Write-Section '7. 用户数据'

$userDataKeep = @('sessions.jsonl', 'providers.json', 'secrets.json', 'config', 'logs', 'tmp', 'snapshots')
if ($PurgeData) {
    Write-Warn '已指定 -PurgeData：将删除全部用户数据（会话、设置、日志、快照、token）。'
    if ($WhatIfPreference) {
        Write-Planned ('删除数据目录 ' + $stateDir)
    } else {
        # 逐个删子项而不是删根：根目录可能被别的会话当作工作目录占用。
        foreach ($item in @(Get-ChildItem -LiteralPath $stateDir -Force -ErrorAction SilentlyContinue)) {
            Remove-Item -LiteralPath $item.FullName -Recurse -Force -ErrorAction SilentlyContinue
        }
        if (Test-Path -LiteralPath $stateDir) {
            Remove-Item -LiteralPath $stateDir -Recurse -Force -ErrorAction SilentlyContinue
        }
        if (Test-Path -LiteralPath $stateDir) {
            Write-Warn ('数据目录仍有残留：' + $stateDir)
            [void]$issues.Add('数据目录未完全删除：' + $stateDir)
        } else {
            Write-Ok ('已删除 ' + $stateDir)
        }
    }
} else {
    foreach ($name in $userDataKeep) {
        $path = Join-Path $stateDir $name
        if (Test-Path -LiteralPath $path) { Write-Detail ('保留 ' + $path) }
    }
    Write-Ok '用户数据已保留（会话、设置、日志、快照、token）'
}

# ---------------------------------------------------------------------------
# 8. 无残留验证
# ---------------------------------------------------------------------------

Write-Section '8. 无残留验证'

if ($SkipVerify) {
    Write-Warn '已指定 -SkipVerify，跳过验证。'
} elseif ($WhatIfPreference) {
    Write-Planned '验证注册表 / 目录 / 进程三项'
} else {
    # (a) 注册表
    $regLeft = @()
    if (Test-Path -LiteralPath $regRoot) {
        foreach ($prop in @((Get-Item -LiteralPath $regRoot).Property)) {
            $value = (Get-ItemProperty -LiteralPath $regRoot -Name $prop -ErrorAction SilentlyContinue).$prop
            if ([string]$value -and ([string]$value).IndexOf($InstallDir, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                $regLeft += ($regRoot + '\' + $prop + ' = ' + $value)
            }
        }
    }
    if ($regLeft.Count -eq 0) {
        Write-Ok '注册表：无指向本产品的加载项注册'
    } else {
        foreach ($item in $regLeft) { Write-Fail ('注册表残留：' + $item) }
        [void]$issues.Add('注册表残留 ' + $regLeft.Count + ' 项')
    }

    $runLeft = $null
    if (Test-Path -LiteralPath $runKey) {
        $runLeft = (Get-ItemProperty -LiteralPath $runKey -Name 'WordAgentHost' -ErrorAction SilentlyContinue).WordAgentHost
    }
    if ($runLeft) {
        Write-Fail ('开机自启残留：' + $runLeft)
        [void]$issues.Add('开机自启残留')
    } else {
        Write-Ok '注册表：无开机自启项'
    }

    # (b) 目录
    if (Test-Path -LiteralPath $InstallDir) {
        Write-Fail ('目录残留：' + $InstallDir)
        [void]$issues.Add('程序目录残留')
    } else {
        Write-Ok ('目录：程序目录已移除')
    }
    if (Test-Path -LiteralPath $shortcutPath) {
        Write-Fail ('快捷方式残留：' + $shortcutPath)
        [void]$issues.Add('快捷方式残留')
    } else {
        Write-Ok '目录：无开始菜单快捷方式'
    }
    if ($PurgeData -and (Test-Path -LiteralPath $stateDir)) {
        Write-Fail ('数据目录残留：' + $stateDir)
        [void]$issues.Add('数据目录残留')
    } elseif (-not $PurgeData -and (Test-Path -LiteralPath $stateDir)) {
        Write-Ok ('目录：用户数据按预期保留在 ' + $stateDir)
    }

    # (c) 进程（含打包后的 gateway.exe / wordagent-pdf-analyzer.exe 与 node serve-addin.mjs）
    $procsLeft = @(Get-WordAgentProcesses -AppDir $InstallDir)
    if ($procsLeft.Count -eq 0) {
        Write-Ok '进程：无 Word Agent 相关进程'
    } else {
        foreach ($proc in $procsLeft) {
            Write-Fail ('进程残留：' + $proc.Name + ' (pid=' + $proc.Id + ')')
        }
        [void]$issues.Add('进程残留 ' + $procsLeft.Count + ' 个')
    }

    # (c2) 加载项静态+代理服务必须随 Host/子进程退出而不可达（否则任务窗格还能被旧服务打开）。
    if ($KeepProcesses) {
        Write-Warn '已指定 -KeepProcesses：跳过加载项服务可达性验证。'
    } elseif (Test-AddinServerHealth -Port $addinPort) {
        Write-Fail ('加载项服务仍在响应：https://127.0.0.1:' + $addinPort + '/healthz')
        [void]$issues.Add('加载项服务残留')
    } else {
        Write-Ok ('服务：https://127.0.0.1:' + $addinPort + '/ 已无加载项服务响应')
    }

    # (d) 安装 journal：卸载成功后不应再留下可回滚记录
    if (Test-Path -LiteralPath $journalPath) {
        Remove-Item -LiteralPath $journalPath -Force -ErrorAction SilentlyContinue
        Write-Detail ('已清除回滚记录 ' + $journalPath)
    }
}

Write-Host ''
if ($WhatIfPreference) {
    Write-Banner '预演完成（未修改系统）'
    exit 0
}
if ($issues.Count -gt 0) {
    Write-Banner '卸载完成，但存在残留'
    foreach ($item in $issues) { Write-Fail $item }
    Write-Host ''
    Write-Host '建议：关闭 Word 后重新运行本脚本；仍失败时手动检查上面的路径。' -ForegroundColor Yellow
    Write-Log 'warn' ('卸载残留：' + ($issues -join ' | '))
    exit 30
}

Write-Banner '卸载完成（已验证无残留）'
Write-Log 'info' '卸载完成，验证通过'
exit 0
