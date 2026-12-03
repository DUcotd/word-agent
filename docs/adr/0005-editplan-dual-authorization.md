# ADR-0005 EditPlan 双授权

- 状态：Accepted
- 日期：2026-12-02

## 决策

- **Edit 模式** → PlanAuthorization(exact-plan, planHash)。操作、参数、保护区域、前置条件
  任一变化都产生新 planHash，必须重新确认。
- **Agent 模式** → ScopeAuthorization(task-scope)：allowedTools / allowedNodeIds /
  allowedPageRange / riskCeiling(≤medium) / maxOperations / maxChangedNodes / expiresAt。
  范围内可自主调整计划，越界或触及高风险工具必须重新授权。

planHash 刻意**排除** status、authorization、approvedAt —— 状态流转不应使已批准计划失效。

## 后果

- 两种模式不共用授权语义，避免“过度打扰”或“越权”。
- 自主调整仍生成新 EditPlan 并记录，保证可审计。
