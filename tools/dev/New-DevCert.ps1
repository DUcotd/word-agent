<#
.SYNOPSIS
    生成本地 HTTPS 开发证书（localhost）并导出为 PFX。

.DESCRIPTION
    Word 任务窗格只允许 https 源，因此开发服务器必须用证书启动。

    只导出 PFX 而不导出 PEM 私钥，是因为 Windows PowerShell 5.1 的 RSACng
    不提供 ExportPkcs8PrivateKey / ExportRSAPrivateKey，无法从证书对象取出私钥；
    而 Node 的 tls 原生支持 PKCS#12，Vite 可以直接用 { pfx, passphrase }。

    关于“受信任根”：导入 Root 存储会触发 Windows 安全确认弹窗，无人值守时会永久阻塞，
    因此默认不自动导入，只打印手动步骤；需要时显式传 -Trust。

.PARAMETER Force
    已存在证书时强制重新生成。

.PARAMETER Trust
    尝试导入 Cert:\CurrentUser\Root（会弹窗，需人工确认）。
#>
[CmdletBinding()]
param(
    [switch]$Force,
    [switch]$Trust
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$certDir = Join-Path $repoRoot 'certs'
$subject = 'CN=localhost'

New-Item -ItemType Directory -Force -Path $certDir | Out-Null

$existing = Get-ChildItem Cert:\CurrentUser\My |
    Where-Object { $_.Subject -eq $subject -and $_.NotAfter -gt (Get-Date).AddDays(30) } |
    Select-Object -First 1

if ($existing -and -not $Force) {
    Write-Host "复用已有证书（使用 -Force 重新生成）" -ForegroundColor Yellow
    $cert = $existing
}
else {
    if ($existing) {
        Remove-Item "Cert:\CurrentUser\My\$($existing.Thumbprint)" -Force -ErrorAction SilentlyContinue
    }
    $cert = New-SelfSignedCertificate -Subject $subject -DnsName 'localhost', '127.0.0.1' -CertStoreLocation 'Cert:\CurrentUser\My' -NotAfter (Get-Date).AddYears(2) -KeyAlgorithm RSA -KeyLength 2048 -KeyExportPolicy Exportable -KeyUsage DigitalSignature, KeyEncipherment -TextExtension @('2.5.29.37={text}1.3.6.1.5.5.7.3.1')
    Write-Host "已生成证书" -ForegroundColor Green
}

$pfxPath = Join-Path $certDir 'localhost.pfx'
$secure = ConvertTo-SecureString -String 'word-agent-dev' -Force -AsPlainText
Export-PfxCertificate -Cert $cert -FilePath $pfxPath -Password $secure -Force | Out-Null

Write-Host ""
Write-Host "已导出：$pfxPath  (口令 word-agent-dev)" -ForegroundColor Cyan
Write-Host "Thumbprint: $($cert.Thumbprint)" -ForegroundColor Cyan
Write-Host ""

$inRoot = Get-ChildItem Cert:\CurrentUser\Root | Where-Object { $_.Thumbprint -eq $cert.Thumbprint }
if ($inRoot) {
    Write-Host "受信任根：已存在，Word 可直接加载任务窗格。" -ForegroundColor Green
}
elseif ($Trust) {
    Write-Host "正在导入受信任根，如弹出安全确认请选择“是”..." -ForegroundColor Yellow
    $cerPath = Join-Path $certDir 'localhost.cer'
    Export-Certificate -Cert $cert -FilePath $cerPath -Force | Out-Null
    Import-Certificate -FilePath $cerPath -CertStoreLocation 'Cert:\CurrentUser\Root' | Out-Null
    Remove-Item $cerPath -Force -ErrorAction SilentlyContinue
    Write-Host "已导入受信任根。" -ForegroundColor Green
}
else {
    Write-Host "受信任根：未导入。" -ForegroundColor Yellow
    Write-Host "  Word 侧载时若任务窗格空白/证书告警，请任选其一：" -ForegroundColor Yellow
    Write-Host "  1) 重新运行本脚本并加 -Trust（会弹安全确认，需点“是”）" -ForegroundColor Yellow
    Write-Host "  2) 双击 certs/localhost.pfx，安装到“受信任的根证书颁发机构”" -ForegroundColor Yellow
}
