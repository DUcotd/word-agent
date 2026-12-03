# 本地开发证书

`certs/` 下的证书**只用于本机开发**，已在 `.gitignore` 中排除，不会进入版本库。

| 文件 | 用途 |
|---|---|
| `localhost.pfx` | 唯一产物。Vite 通过 `{ pfx, passphrase }` 直接加载；口令 `word-agent-dev` |

## 为什么不导出 PEM 私钥

Windows PowerShell 5.1 的 `RSACng` 没有 `ExportPkcs8PrivateKey` / `ExportRSAPrivateKey`，
无法从证书对象取出私钥写出 PEM。Node 的 `tls` 原生支持 PKCS#12，所以直接用 PFX 更稳。

## 生成

```powershell
powershell -ExecutionPolicy Bypass -File tools/dev/New-DevCert.ps1
```

## 让 Word 信任（二选一）

自动导入会触发 Windows 安全确认弹窗，因此默认不执行：

```powershell
powershell -ExecutionPolicy Bypass -File tools/dev/New-DevCert.ps1 -Trust
```

或手动双击 `certs/localhost.pfx`，安装到 **当前用户 → 受信任的根证书颁发机构**。

## 注意

- 证书有效期 2 年，到期重新生成即可。
- 生产部署不使用自签名证书，见 Phase 6 安装包计划。
