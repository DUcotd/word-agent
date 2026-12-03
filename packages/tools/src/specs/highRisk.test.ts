import { describe, expect, it } from "vitest";
import { HIGH_RISK_TOOLS, isHighRiskTool } from "@word-agent/protocol";
import { TOOL_SPECS } from "../index.js";

/**
 * 高风险清单必须与真实工具集一致。
 *
 * 之前这份清单里七条有六条是**从未实现的工具名**
 * （replace_all / apply_style_bulk / modify_references / modify_toc /
 * insert_field / accept_all_revisions）。后果有两层：
 *
 * 1. 看起来有七条保护，实际只有 delete_range 一条生效；
 * 2. 未来真有人加一个叫 replace_all 的中风险工具，它会"自动获得保护"，
 *    维护者看到清单里已有名字就不会再想一遍——这是一条静默的错误安全感。
 */

describe("HIGH_RISK_TOOLS 与真实工具集", () => {
  const real = new Set(TOOL_SPECS.map((s) => s.name));

  it("清单里没有不存在的工具名", () => {
    const phantom = HIGH_RISK_TOOLS.filter((name) => !real.has(name));
    expect(phantom).toEqual([]);
  });

  it("每个 riskLevel=high 的工具都在清单里", () => {
    const highRiskSpecs = TOOL_SPECS.filter((s) => s.riskLevel === "high").map((s) => s.name);
    const missing = highRiskSpecs.filter((name) => !HIGH_RISK_TOOLS.includes(name));
    expect(missing).toEqual([]);
  });

  it("清单里每个工具确实存在且确实是 high（不能把低风险工具误列）", () => {
    for (const name of HIGH_RISK_TOOLS) {
      const spec = TOOL_SPECS.find((s) => s.name === name);
      expect(spec, name).toBeDefined();
      expect(spec!.riskLevel, name).toBe("high");
    }
  });

  it("isHighRiskTool 与清单一致", () => {
    for (const spec of TOOL_SPECS) {
      expect(isHighRiskTool(spec.name), spec.name).toBe(spec.riskLevel === "high");
    }
  });

  it("删除类工具确实被标为高风险（最危险的不可逆操作）", () => {
    expect(isHighRiskTool("delete_range")).toBe(true);
  });
});
