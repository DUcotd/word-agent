import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { zhCN } from "../i18n/zh-CN.js";
import { enUS } from "../i18n/en-US.js";

/**
 * 「界面上显示的说明」与「Markdown 报告里的说明」必须一致。
 *
 * 第五十三轮给 Markdown 报告加了「结论意味着什么」，但诊断页的界面
 * 只显示一个徽章——同样的结论，两处信息量不同。
 * 用户平时看的是界面，导出报告才看 Markdown；界面缺了那句话，
 * 就等于那句话没写。
 *
 * 这条守卫锁住：三种结论在**两种语言**里都有解释，且互不相同。
 */

const here = dirname(fileURLToPath(import.meta.url));
const panel = readFileSync(resolve(here, "../diagnostics/DiagnosticsPanel.tsx"), "utf8");

describe("诊断结论在界面上必须带解释", () => {
  it("界面确实引用了三种结论的说明键", () => {
    for (const key of ["diag.meaning.go", "diag.meaning.conditional", "diag.meaning.noGo"]) {
      expect(panel).toContain(key);
    }
  });

  it("三种说明在中英文里都存在且非空", () => {
    for (const dict of [zhCN, enUS]) {
      for (const key of ["diag.meaning.go", "diag.meaning.conditional", "diag.meaning.noGo"]) {
        const value = (dict as Record<string, string>)[key];
        expect(typeof value).toBe("string");
        expect((value ?? "").length).toBeGreaterThan(10);
      }
    }
  });

  it("三种说明互不相同（不能复制粘贴同一句）", () => {
    for (const dict of [zhCN, enUS]) {
      const values = ["diag.meaning.go", "diag.meaning.conditional", "diag.meaning.noGo"].map(
        (key) => (dict as Record<string, string>)[key],
      );
      expect(new Set(values).size).toBe(3);
    }
  });

  it("说明里给出可执行的下一步，而不只是描述状态", () => {
    // "可以正常使用" / "建议先在副本上操作" / "不建议在真实文档上使用"
    expect(zhCN["diag.meaning.conditional"]).toMatch(/副本|试/);
    expect(zhCN["diag.meaning.noGo"]).toMatch(/不建议|降级|测试文档/);
    expect(enUS["diag.meaning.conditional"]).toMatch(/copy|try/i);
    expect(enUS["diag.meaning.noGo"]).toMatch(/Do not|fallback/i);
  });

  it("降级方案也要在界面上显示（之前只在 Markdown 里）", () => {
    expect(panel).toContain("verdict.degradations");
  });
});
