<#
.SYNOPSIS
    把 %LOCALAPPDATA%\WordAgent 的 ACL 收紧到当前用户。

.DESCRIPTION
    对应 development-plan.md 9.2：
      "快照与备份默认 AES-256 加密，密钥保存在 Windows Credential Manager / DPAPI；目录 ACL 仅当前用户。"

    本脚本只做 ACL 这一层（加密不在本脚本范围，见 SECURITY-CHECKLIST.md）。
    目录里放的是：会话正文、Provider 密钥、gateway/bridge token、文档快照、日志。
    默认继承自 %LOCALAPPDATA% 的权限会包含 Administrators 与 SYSTEM，
    多用户机器上还可能被其他标准用户读到——因此必须去继承并只留当前用户。

    实现要点：
      * 用 .NET 的 DirectorySecurity / FileSecurity，不用 icacls：
        icacls 的输出是本地化的，解析失败会静默不生效；.NET API 失败会抛异常。
      * 不删除 SYSTEM 与 Administrators：Windows 的备份/还原、组策略、杀软
        都需要它们；把它们去掉会导致奇怪且难排查的失败（例如系统还原后目录不可读）。
        这与"仅当前用户"的严格解读有偏差，已写入 SECURITY-CHECKLIST.md。
      * 逐个文件处理而不是只设目录：Windows 上 /inheritance:r 只影响目录本身，
        已存在文件会保留继承来的 ACE，必须显式重写。

.PARAMETER Path
    要处理的根目录，默认 %LOCALAPPDATA%\WordAgent。

.PARAMETER Recurse
    递归处理所有子目录与文件。

.PARAMETER Verify
    只验证不修改：打印当前 ACL 中不属于"当前用户 / SYSTEM / Administrators"的条目。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File installer\security\Set-Acl.ps1 -WhatIf

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File installer\security\Set-Acl.ps1 -Verify
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [string]$Path,
    [switch]$Recurse,
    [switch]$Verify
)

$ErrorActionPreference = 'Stop'

$libPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'lib\Common.ps1'
if (Test-Path -LiteralPath $libPath) { . $libPath }

if (-not $Path) {
    if (Get-Command -Name 'Get-DefaultStateDir' -ErrorAction SilentlyContinue) {
        $Path = Get-DefaultStateDir
    } else {
        $local = $env:LOCALAPPDATA
        if (-not $local) { $local = Join-Path $env:USERPROFILE 'AppData\Local' }
        $Path = Join-Path $local 'WordAgent'
    }
}
$Path = [System.IO.Path]::GetFullPath($Path)

# 保留的系统主体：备份还原与组策略需要，去掉会导致难排查的失败。
$systemSids = @(
    'S-1-5-18',      # LOCAL SYSTEM
    'S-1-5-32-544'   # BUILTIN\Administrators
)

$currentUser = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
$currentName = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

Write-Banner 'Word Agent 目录 ACL 收紧'
Write-Detail ('目标目录：' + $Path)
Write-Detail ('当前用户：' + $currentName + ' (' + $currentUser + ')')

if (-not (Test-Path -LiteralPath $Path)) {
    Write-Warn ('目录不存在，无需处理：' + $Path)
    exit 0
}

if ($Verify) {
    Write-Section '验证模式（不修改）'
    $unexpected = New-Object System.Collections.ArrayList
    $targets = @(Get-Item -LiteralPath $Path)
    if ($Recurse) {
        $targets += @(Get-ChildItem -LiteralPath $Path -Recurse -Force -ErrorAction SilentlyContinue)
    }
    foreach ($item in $targets) {
        $acl = Get-Acl -LiteralPath $item.FullName
        foreach ($rule in $acl.Access) {
            $sid = $null
            try { $sid = $rule.IdentityReference.Translate([System.Security.Principal.SecurityIdentifier]).Value } catch { $sid = $null }
            if ($sid -eq $currentUser -or $systemSids -contains $sid) { continue }
            [void]$unexpected.Add(($item.FullName + ' <- ' + $rule.IdentityReference + ' ' + $rule.AccessControlType + ' ' + $rule.FileSystemRights))
        }
        if ($acl.AreAccessRulesProtected -eq $false) {
            [void]$unexpected.Add(($item.FullName + ' <- 仍启用继承'))
        }
    }
    if ($unexpected.Count -eq 0) {
        Write-Ok ('ACL 已收紧：' + @($targets).Count + ' 个对象，无多余主体')
        exit 0
    }
    Write-Fail ('发现 ' + $unexpected.Count + ' 处未收紧的 ACL：')
    foreach ($item in $unexpected) { Write-Detail $item }
    exit 1
}

# ---------------------------------------------------------------------------
# 收紧
# ---------------------------------------------------------------------------

<#
    给单个对象设置 ACL。
    用 SetAccessRuleProtection($true, $false)：
      第一个参数 true  = 去掉继承（不再从父目录继承 ACE）
      第二个参数 false = 不保留已继承的 ACE 副本
    然后清空显式 ACE 并只加当前用户 / SYSTEM / Administrators。
#>
function Set-StrictAcl {
    param(
        [Parameter(Mandatory = $true)][string]$TargetPath,
        [Parameter(Mandatory = $true)][bool]$IsDirectory
    )

    if ($IsDirectory) {
        $acl = New-Object System.Security.AccessControl.DirectorySecurity
        $acl.SetAccessRuleProtection($true, $false)
        foreach ($rule in @($acl.Access)) { [void]$acl.RemoveAccessRule($rule) }
        $acl.AddAccessRule((New-Object System.Security.AccessControl.FileSystemAccessRule(
            $currentUser, 'FullControl', 'ContainerInherit,ObjectInherit', 'None', 'Allow')))
        foreach ($sid in $systemSids) {
            $acl.AddAccessRule((New-Object System.Security.AccessControl.FileSystemAccessRule(
                (New-Object System.Security.Principal.SecurityIdentifier($sid)), 'FullControl', 'ContainerInherit,ObjectInherit', 'None', 'Allow')))
        }
        Set-Acl -LiteralPath $TargetPath -AclObject $acl
    } else {
        $acl = New-Object System.Security.AccessControl.FileSecurity
        $acl.SetAccessRuleProtection($true, $false)
        foreach ($rule in @($acl.Access)) { [void]$acl.RemoveAccessRule($rule) }
        $acl.AddAccessRule((New-Object System.Security.AccessControl.FileSystemAccessRule($currentUser, 'FullControl', 'Allow')))
        foreach ($sid in $systemSids) {
            $acl.AddAccessRule((New-Object System.Security.AccessControl.FileSystemAccessRule(
                (New-Object System.Security.Principal.SecurityIdentifier($sid)), 'FullControl', 'Allow')))
        }
        Set-Acl -LiteralPath $TargetPath -AclObject $acl
    }
}

$directoryCount = 0
$fileCount = 0
$failures = New-Object System.Collections.ArrayList

$directories = @(Get-Item -LiteralPath $Path)
if ($Recurse) {
    $directories += @(Get-ChildItem -LiteralPath $Path -Recurse -Force -Directory -ErrorAction SilentlyContinue)
}

foreach ($dir in $directories) {
    if ($WhatIfPreference) {
        Write-Planned ('收紧目录 ACL ' + $dir.FullName)
        $directoryCount++
        continue
    }
    try {
        Set-StrictAcl -TargetPath $dir.FullName -IsDirectory $true
        $directoryCount++
    } catch {
        [void]$failures.Add($dir.FullName + '：' + $_.Exception.Message)
    }
}

if ($Recurse) {
    foreach ($file in @(Get-ChildItem -LiteralPath $Path -Recurse -Force -File -ErrorAction SilentlyContinue)) {
        if ($WhatIfPreference) {
            $fileCount++
            continue
        }
        try {
            Set-StrictAcl -TargetPath $file.FullName -IsDirectory $false
            $fileCount++
        } catch {
            [void]$failures.Add($file.FullName + '：' + $_.Exception.Message)
        }
    }
}

if ($WhatIfPreference) {
    Write-Planned ('收紧 ' + $directoryCount + ' 个目录、' + $fileCount + ' 个文件的 ACL')
    exit 0
}

Write-Ok ('已收紧 ' + $directoryCount + ' 个目录、' + $fileCount + ' 个文件')
if ($failures.Count -gt 0) {
    Write-Fail ('有 ' + $failures.Count + ' 个对象处理失败：')
    foreach ($item in $failures) { Write-Detail $item }
    exit 1
}
exit 0
