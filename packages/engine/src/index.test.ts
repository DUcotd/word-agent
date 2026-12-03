import { describe, expect, it } from "vitest";
import * as engine from "./index.js";

describe("engine 包出口", () => {
  it("导出契约要求的全部公共符号", () => {
    for (const name of [
      "TransactionStateError",
      "PolicyDeniedError",
      "BudgetExceededError",
      "CapabilityRegistry",
      "PolicyEngine",
      "TransactionManager",
      "ToolRouter",
      "DEFAULT_ROUTES",
      "AgentLoop",
      "DEFAULT_SETTINGS",
      "validateSettings",
      "resolveProviderCapability",
    ]) {
      expect(engine, name).toHaveProperty(name);
    }
  });

  it("只导出具名符号，没有 default export", () => {
    expect((engine as Record<string, unknown>).default).toBeUndefined();
  });
});
