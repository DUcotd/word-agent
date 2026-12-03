# ADR-0002 两级文档身份

- 状态：Accepted
- 日期：2026-12-02

## 问题

早期设计把 documentId 作为所有写操作的前置条件，导致 COM Bridge 不可用时连基础编辑都无法进行。

## 决策

拆成两层：

1. **OfficeDocumentSession**（始终存在）：sessionId、officeDocumentId、documentHash、
   baseVersion / expectedCurrentVersion / observedVersion、fullName、readOnly。
2. **ComDocumentBinding**（可选）：status ∈ {unbound, bound, ambiguous, unavailable}。

写操作前置条件：OfficeDocumentSession 有效 + observedVersion === expectedCurrentVersion + readOnly === false。

## 后果

- COM 工具在绑定失败时从工具列表**移除**，而不是报错阻塞。
- 只有 COM 命令携带 comDocumentId。
- 多实例无法唯一确定时返回 409 AmbiguousDocument，绝不写入。
