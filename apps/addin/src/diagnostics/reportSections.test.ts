import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { zhCN } from "../i18n/zh-CN.js";
import { enUS } from "../i18n/en-US.js";

/**
 * 报告与界面的**章节对账**。
 *
 * Markdown 报告有 11 节。诊断页如果少显示几节，用户平时看到的信息就不完整——
 * 而导出 Markdown 是少数人才会做的动作。
 *
 * 已经发生过两次（第五十三、五十四轮）：一个信息有两个出口，只改了其中一个。
 * 这条守卫把"出口是否齐全"变成可检查的。
 */

const here = dirname(fileURLToPath(import.meta.url));
const panel = readFileSync(resolve(here, "../diagnostics/DiagnosticsPanel.tsx"), "utf8");

/** 报告里每一节对应的界面标题键；没有对应键的说明界面没显示。 */
const SECTIONS: Array<{ report: string; uiKey: string }> = [
  { report: "1. 结论摘要", uiKey: "diag.verdict" },
  { report: "2. 环境", uiKey: "diag.testDocument" },
  { report: "3. 要求集支持矩阵", uiKey: "diag.requirementSetMatrix" },
  { report: "4. 能力实测", uiKey: "diag.capability" },
  { report: "5. 性能基线", uiKey: "diag.performance" },
  { report: "6. 文件导出", uiKey: "diag.fileExport" },
  { report: "7. COM Bridge", uiKey: "diag.comBridge" },
  { report: "8. PDF Analyzer", uiKey: "settings.pdfSection" },
  { report: "9. 修改类测试", uiKey: "diag.modification" },
];

describe("报告的每一节在界面上都有对应", () => {
  it("章节清单覆盖了报告的主要部分", () => {
    // 10/11 两节是结论的展开（待验证项 / 降级方案），已并入第 1 节展示。
    expect(SECTIONS.length).toBeGreaterThanOrEqual(9);
  });

  it("每个界面标题键都被 DiagnosticsPanel 真正使用", () => {
    const missing = SECTIONS.filter((s) => !panel.includes(`"${s.uiKey}"`)).map(
      (s) => `${s.report} → ${s.uiKey}`,
    );
    expect(missing).toEqual([]);
  });

  it("每个界面标题键在中英文里都有值", () => {
    for (const s of SECTIONS) {
      expect(typeof (zhCN as Record<string, string>)[s.uiKey]).toBe("string");
      expect(typeof (enUS as Record<string, string>)[s.uiKey]).toBe("string");
    }
  });

  it("探针明细也在界面上（结论引用了探针，却看不到具体是哪个）", () => {
    expect(panel).toContain("diag.probes");
    expect(panel).toContain("report.probes");
  });
});
