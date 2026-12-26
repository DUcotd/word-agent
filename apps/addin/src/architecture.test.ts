import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync } from "node:fs";
import { dirname, join, relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * M3 架构边界守卫。
 *
 * 组件只负责渲染与调用 controller/hook；真正碰 Office.js、Gateway/SSE、Bridge/PDF、
 * IndexedDB、文件下载的代码集中在 controllers/ 与原有服务模块。
 * 这条守卫检查「值导入」而不是注释里的字眼：`import type` 只用于类型标注，是允许的。
 */
const here = dirname(fileURLToPath(import.meta.url));

function walk(dir: string, out: string[] = []): string[] {
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) walk(full, out);
    else if (/\.tsx$/.test(entry.name) && !/\.test\.tsx$/.test(entry.name)) out.push(full);
  }
  return out;
}

function stripComments(source: string): string {
  return source.replace(/\/\*[\s\S]*?\*\//g, "").split("\n").map((line) => (/^\s*\/\//.test(line) ? "" : line)).join("\n");
}

const uiFiles = walk(resolve(here, "ui"));
const entryFiles = [resolve(here, "App.tsx"), resolve(here, "diagnostics/DiagnosticsPanel.tsx")];
const componentFiles = [...uiFiles, ...entryFiles];

/** 允许组件做值导入的模块：React/Fluent/i18n/协议纯类型 + 自己的 controller。 */
const FORBIDDEN_IMPORT = [/\/office\//, /\/gateway\//, /\/bridge\//, /\/pdf\//, /\/agent\//, /\/state\/sessionStore(?:\.[jt]s)?$/, /\/state\/settings(?:\.[jt]s)?$/, /\/diagnostics\/(?:probes|report|collector)(?:\.[jt]s)?$/];

function valueImports(source: string): Array<{ spec: string; line: string }> {
  const result: Array<{ spec: string; line: string }> = [];
  for (const line of source.split("\n")) {
    // 只检查值导入：import type / export type 是纯类型，不携带运行时依赖。
    if (/^\s*import\s+type\b/.test(line) || /^\s*export\s+type\b/.test(line)) continue;
    const m = /^\s*import\s+(?:[^"']*?\s+from\s+)?["']([^"']+)["']/.exec(line);
    if (m?.[1]) result.push({ spec: m[1], line: line.trim() });
    // 动态 import()（例如 App 的 React.lazy 分包）只允许指向本地界面模块。
    for (const d of line.matchAll(/import\(\s*["']([^"']+)["']\s*\)/g)) {
      if (d[1]) result.push({ spec: d[1], line: line.trim() });
    }
  }
  return result;
}

describe("M3 架构边界：组件不直接碰 IO", () => {
  it("界面组件只做值导入：不直接 import Office/Gateway/Bridge/PDF/会话/Agent 实现", () => {
    const offenders: string[] = [];
    for (const file of componentFiles) {
      const source = stripComments(readFileSync(file, "utf8"));
      for (const imp of valueImports(source)) {
        if (FORBIDDEN_IMPORT.some((pattern) => pattern.test(imp.spec))) {
          offenders.push(`${relative(here, file).replace(/\\/g, "/")} -> ${imp.spec}`);
        }
      }
    }
    expect(offenders).toEqual([]);
  });

  it("界面组件里没有直接调用 Office/Word、fetch、IndexedDB、存储或客户端构造", () => {
    const patterns: Array<[string, RegExp]> = [
      ["Office.* 调用", /\bOffice\.[A-Za-z]/],
      ["Word.* 调用", /\bWord\.[A-Za-z]/],
      ["fetch 调用", /\bfetch\b/],
      ["IndexedDB", /\bindexedDB\b/],
      ["localStorage/sessionStorage", /\b(?:localStorage|sessionStorage)\b/],
      ["new GatewayClient/BridgeClient/PdfAnalyzerClient", /new\s+(?:GatewayClient|BridgeClient|PdfAnalyzerClient)\b/],
    ];
    const offenders: string[] = [];
    for (const file of componentFiles) {
      const source = stripComments(readFileSync(file, "utf8"));
      for (const [label, pattern] of patterns) {
        if (pattern.test(source)) offenders.push(`${relative(here, file).replace(/\\/g, "/")}: ${label}`);
      }
    }
    expect(offenders).toEqual([]);
  });

  it("每个数据面板都通过自己的 controller 取数/操作", () => {
    const expectations: Array<[string, RegExp]> = [
      ["ui/ChatPanel.tsx", /useChatController\s*\(/],
      ["ui/EditPlanCard.tsx", /usePlanCardController\s*\(/],
      ["ui/OperationLog.tsx", /useOperationLogController\s*\(/],
      ["ui/SettingsPanel.tsx", /useSettingsController\s*\(/],
      ["ui/ConversationList.tsx", /conversationController\b/],
      ["diagnostics/DiagnosticsPanel.tsx", /useDiagnosticsController\s*\(/],
    ];
    const missing = expectations.filter(([rel, pattern]) => !pattern.test(readFileSync(resolve(here, rel), "utf8"))).map(([rel]) => rel);
    expect(missing).toEqual([]);
  });
});

describe("M3 编排落在 controllers（不是只把代码挪到注释里）", () => {
  function readController(name: string): string {
    return stripComments(readFileSync(resolve(here, `controllers/${name}.ts`), "utf8"));
  }

  it("chatController 负责网关对话、工具循环、文档会话持久化与定位", () => {
    const src = readController("chatController");
    expect(src).toMatch(/runToolLoop\s*\(/);
    expect(src).toMatch(/checkGatewayConnection\s*\(/);
    expect(src).toMatch(/createSession\s*\(/);
    expect(src).toMatch(/appendMessage\s*\(/);
    expect(src).toMatch(/revealParagraph\s*\(/);
  });

  it("planController 负责执行、撤销与操作记录落盘，且隐私开关原样传下去", () => {
    const src = readController("planController");
    expect(src).toMatch(/executePlan\s*\(\s*authorized,\s*ctx,/);
    expect(src).toMatch(/persistSnapshots:\s*state\.settings\.persistSnapshots/);
    expect(src).toMatch(/undoDocument\s*\(/);
    expect(src).toMatch(/appendOperation\s*\(/);
  });

  it("operationLogController 负责撤销/重做与快照恢复", () => {
    const src = readController("operationLogController");
    expect(src).toMatch(/undoDocument\s*\(/);
    expect(src).toMatch(/redoDocument\s*\(/);
    expect(src).toMatch(/restoreWithBackup\s*\(/);
  });

  it("settingsController 负责真实客户端探活与保存", () => {
    const src = readController("settingsController");
    expect(src).toMatch(/new GatewayClient\s*\(/);
    expect(src).toMatch(/new BridgeClient\s*\(/);
    expect(src).toMatch(/new PdfAnalyzerClient\s*\(/);
    expect(src).toMatch(/fetch\s*\(/);
  });

  it("diagnosticsController 负责运行探针、投递与导出报告", () => {
    const src = readController("diagnosticsController");
    expect(src).toMatch(/runDiagnostics\s*\(/);
    expect(src).toMatch(/deliverPhase0Report\s*\(/);
    expect(src).toMatch(/exportPhase0Report\s*\(/);
  });

  it("conversationController 独占会话列表 IndexedDB 读写", () => {
    const src = readController("conversationController");
    expect(src).toMatch(/listSessions\s*\(/);
    expect(src).toMatch(/loadOperations\s*\(/);
    expect(src).toMatch(/deleteSession\s*\(/);
  });

  it("appController 独占启动会话、文档索引与设置读回", () => {
    const src = readController("appController");
    expect(src).toMatch(/loadSettingsWithStatus\s*\(/);
    expect(src).toMatch(/createSessionResilient\s*\(/);
    expect(src).toMatch(/indexFromDocxFile\s*\(/);
    expect(src).toMatch(/revealParagraph\s*\(/);
  });
});
