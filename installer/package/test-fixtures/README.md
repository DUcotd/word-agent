# serve-addin 测试夹具

- `test-cert.pem` / `test-key.pem`：**仅用于自动化测试**的自签证书与私钥（CN=localhost，SAN=DNS:localhost, IP:127.0.0.1），
  供 `installer/package/serve-addin.test.mjs` 与 `apps/addin/src/bridge/mixedContent.test.ts` 启动真实 HTTPS 服务验证反向代理。
- 这对密钥不用于任何真实安装或部署；安装器使用 `Install.ps1` 现生成并导出到 `<InstallDir>\certs\localhost.pfx` 的证书。
- 重新生成（可选，OpenSSL 3）：

  ```powershell
  # 需要一份最小 openssl.cnf：distinguished_name=dn, x509_extensions=v3, [dn] CN=localhost,
  # [v3] subjectAltName=DNS:localhost,IP:127.0.0.1, basicConstraints=CA:FALSE,
  # keyUsage=digitalSignature,keyEncipherment, extendedKeyUsage=serverAuth
  openssl req -x509 -newkey rsa:2048 -nodes -keyout test-key.pem -out test-cert.pem -days 3650 -config <openssl.cnf>
  ```
- CLI 冒烟用例优先使用开发证书 `certs/localhost.pfx`（口令 `word-agent-dev`）；该文件不存在时自动跳过该用例并说明原因。
