import { describe, expect, it } from "vitest";
import type { PolicyDecision } from "@word-agent/protocol";
import {
  BudgetExceededError,
  DocumentChangedError,
  DuplicateOperationError,
  EngineError,
  PolicyDeniedError,
  TransactionNotFoundError,
  TransactionStateError,
} from "./errors.js";

describe("引擎错误类型", () => {
  it("TransactionStateError 带 from/to 与稳定 code", () => {
    const error = new TransactionStateError("Executing", "Committed");
    expect(error).toBeInstanceOf(EngineError);
    expect(error).toBeInstanceOf(TransactionStateError);
    expect(error.code).toBe("TransactionStateError");
    expect(error.from).toBe("Executing");
    expect(error.to).toBe("Committed");
    expect(error.name).toBe("TransactionStateError");
    expect(error.message).toContain("Executing");
  });

  it("TransactionStateError 支持自定义说明", () => {
    const error = new TransactionStateError("Prepared", "Executing", "事务卡住了");
    expect(error.message).toBe("事务卡住了");
  });

  it("PolicyDeniedError 保留完整决策对象", () => {
    const decision: PolicyDecision = {
      allow: false,
      requiresConfirmation: false,
      riskLevel: "high",
      reason: "命中保护区域",
      code: "DenyProtectedRegion",
      allowedScope: {},
    };
    const error = new PolicyDeniedError(decision);
    expect(error.code).toBe("PolicyDenied");
    expect(error.decision).toBe(decision);
    expect(error.message).toContain("DenyProtectedRegion");
    expect(error.message).toContain("命中保护区域");
  });

  it("BudgetExceededError 带维度、上限与实际值", () => {
    const error = new BudgetExceededError("tokens", 1000, 1200);
    expect(error.code).toBe("BudgetExceeded");
    expect(error.dimension).toBe("tokens");
    expect(error.limit).toBe(1000);
    expect(error.actual).toBe(1200);
    expect(error.message).toContain("1000");
  });

  it("DocumentChangedError 带预期与实际版本", () => {
    const error = new DocumentChangedError("v1", "v2");
    expect(error.code).toBe("DocumentChanged");
    expect(error.expectedVersion).toBe("v1");
    expect(error.observedVersion).toBe("v2");
  });

  it("DuplicateOperationError 带事务与幂等键", () => {
    const error = new DuplicateOperationError("tx_1", "op-1");
    expect(error.code).toBe("DuplicateOperation");
    expect(error.txId).toBe("tx_1");
    expect(error.operationKey).toBe("op-1");
    expect(error.message).toContain("op-1");
  });

  it("TransactionNotFoundError 带事务 ID", () => {
    const error = new TransactionNotFoundError("tx_missing");
    expect(error.code).toBe("TransactionNotFound");
    expect(error.txId).toBe("tx_missing");
    expect(error.name).toBe("TransactionNotFoundError");
  });
});
