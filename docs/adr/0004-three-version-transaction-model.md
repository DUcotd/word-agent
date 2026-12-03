# ADR-0004 事务三版本模型

- 状态：Accepted
- 日期：2026-12-02

## 问题

只用一个 version 时，Agent 自己的合法修改会让后续步骤误判为“文档被外部修改”，
导致计划频繁失效；而完全不做版本检查又会改到过期内容上。

## 决策

事务维护 baseVersion / expectedCurrentVersion / observedVersion。

- 每步执行前：observedVersion 必须等于 expectedCurrentVersion，否则暂停并要求重新计划。
- 当前事务成功修改并验证后：expectedCurrentVersion ← observedVersion。
- 不依赖 Word 编辑事件做判断，事件只用于提示。

## 后果

- 只有**非预期**变化才打断任务。
- 所有重试沿用同一 operationKey，避免重复插入/删除。
- COM 超时进入 Unknown → Reconciling，禁止盲目重试或切换适配器。
