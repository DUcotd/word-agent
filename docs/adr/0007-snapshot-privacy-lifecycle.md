# ADR-0007 快照隐私生命周期

- 状态：Accepted
- 日期：2026-12-02

## 决策

- 快照默认 AES-256-GCM 加密；密钥经 DPAPI 派生后保存到 Windows Credential Manager，不落配置文件。
- 快照目录 ACL 仅当前用户，禁止继承 Everyone。
- 默认保留 7 天（可配置 1–30 天，可关闭持久化）。
- 磁盘上限默认 2GB，超限按最旧优先清理并提示用户。
- 事务提交 / 回滚成功 / 崩溃恢复完成后清理对应临时文件。
- 提供一键清除，并验证清除后不可恢复读取。
- **禁止**用 SaveAs / SaveAs2 做无副作用备份（会改变文档路径/文件名）。

## 后果

- 备份优先 getFileAsync(Compressed)；COM SaveCopyAs 需 Phase 0 验证无副作用后才启用。
