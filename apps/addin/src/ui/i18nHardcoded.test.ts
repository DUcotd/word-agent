import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 面���组件里不该出现硬编码中文。
 *
 * 英文用户在这一栏里看到"读取历史失败：xxx"时，整条错误链都白做了——
 * 他知道出错了，但不知道发生了什么。这类字符串不会报错，
 * 只会在 ⌘/Ctrl 切换到 English 时突然暴露。
 *
 * 扫描范围是**所有用户可见的界面**，包括诊断页——
 * 用户是在出问题的时候才会打开诊断页，那时他最需要看懂上面写了什么。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

const TARGETS = [
  "App.tsx",
  "ui/ChatPanel.tsx",
  "ui/SettingsPanel.tsx",
  "ui/EditPlanCard.tsx",
  "ui/ToolTrace.tsx",
  "ui/OperationLog.tsx",
  "ui/DocumentMap.tsx",
  "ui/ConversationList.tsx",
  "ui/DiffView.tsx",
  "ui/ReadinessCheck.tsx",
  // planDiff / planImpact 的纯逻辑已迁到 @word-agent/engine（内核默认文案为 zh-CN）；
  // 界面的 i18n 绑定集中在 ui/planMessages.ts，这里改为扫描这份薄适配层。
  "ui/planMessages.ts",
  "ui/errorHints.ts",
  // 诊断页是用户"出问题时才会打开"的页面。英文用户在这页看到全中文，
  // 等于在最需要帮助的时刻失去了帮助。
  "diagnostics/DiagnosticsPanel.tsx",
  // M3：编排与文案迁入控制器后，控制器同样属于用户可见界面链路。
  // 新增文案仍必须走 t()；中文模型上下文只在 chatController 的例外清单中保留。
  "controllers/chatController.ts",
  "controllers/planController.ts",
  "controllers/operationLogController.ts",
  "controllers/settingsController.ts",
  "controllers/diagnosticsController.ts",
  "controllers/appController.ts",
  "controllers/conversationController.ts",
];

/**
 * 允许保留中文的位置，每一条都要写清原因。
 * 不写原因就加进来，等于把守卫关掉。
 */
const ALLOWED: Array<{ file: string; contains: string; why: string }> = [
  {
    file: "controllers/chatController.ts",
    contains: "段落数：",
    why: "拼接的是发给模型的文档上下文（同行还包含文档版本），不是界面文字",
  },
];

/** 去掉块注释与整行注释——注释里当然可以写中文。 */
function stripComments(source: string): string {
  return source
    .replace(/\/\*[\s\S]*?\*\//g, "")
    .split("\n")
    .map((line) => (/^\s*\/\//.test(line) ? "" : line))
    .join("\n");
}

const CJK = /[\u4e00-\u9fff]/;

describe("面向用户的组件不硬编码中文", () => {
  it("所有中文字面量都走 i18n（或已在例外清单里说明原因）", () => {
    const offenders: string[] = [];

    for (const rel of TARGETS) {
      const source = stripComments(readFileSync(resolve(srcRoot, rel), "utf8"));
      source.split("\n").forEach((line, index) => {
        if (!CJK.test(line)) return;
        if (/\bt\(/.test(line)) return; // 走 i18n 的行
        if (/^\s*(import|export \*|export type)/.test(line)) return;
        const allowed = ALLOWED.some((entry) => entry.file === rel && line.includes(entry.contains));
        if (allowed) return;
        offenders.push(`${rel}:${index + 1}: ${line.trim().slice(0, 80)}`);
      });
    }

    expect(offenders).toEqual([]);
  });

  it("例外清单里每一条都写了原因", () => {
    for (const entry of ALLOWED) {
      expect(entry.why.trim().length, entry.contains).toBeGreaterThan(5);
    }
  });

  it("守卫本身有效：故意查一个中文词会命中", () => {
    // 防止正则写错导致永远通过。
    expect(CJK.test("读取历史失败")).toBe(true);
    expect(CJK.test("Failed to read history")).toBe(false);
  });
});
