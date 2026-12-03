#!/usr/bin/env node
/**
 * 守卫体检：给每个静态守卫喂一个已知坏例子，看它抓不抓得到。
 *
 * 为什么需要这个脚本：第六十三、六十四轮连续发现两个守卫**自己**有洞——
 * 它们一直显示绿色，而实际什么都没检查。
 *
 * 一个从没失败过的守卫，和没有守卫是同一件事。
 *
 * 用法：pnpm guard:probe
 * 退出码非 0 表示某个守卫没能抓到它应该抓的坏例子。
 */

import { execFileSync } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";

const repoRoot = process.cwd();
const pnpm = process.platform === "win32" ? "pnpm.cmd" : "pnpm";

/** 每个用例：改一个文件，然后跑一个守卫，期望它失败。 */
const CASES = [
  {
    guard: "src/agent/truncationDisclosure.test.ts",
    label: "截断披露：删掉 appliedTruncated",
    file: "apps/addin/src/agent/toolExecutor.ts",
    mutate: (t) => t.replace("appliedTruncated: applied.length > 100,", ""),
  },
  {
    guard: "src/agent/knownFields.test.ts",
    label: "未知标志：执行层不再读 protectedRegionsKnown",
    file: "apps/addin/src/agent/planExecutor.ts",
    mutate: (t) => t.replace(/!plan\.protectedRegionsKnown/g, "false"),
  },
  {
    guard: "src/agent/undoCallSites.test.ts",
    label: "撤销调用点：不再处理 truncated",
    file: "apps/addin/src/agent/planExecutor.ts",
    mutate: (t) => t.replace(/result\.truncated/g, "false"),
  },
  {
    guard: "src/devDocs.test.ts",
    label: "用户文档：工具数量写错",
    file: "docs/engineering/HOW-TO-USE.md",
    mutate: (t) => t.replace(/27 个工具/g, "31 个工具"),
  },
  {
    guard: "src/agent/silentCatch.test.ts",
    label: "空 catch：插入一个没有注释的空块",
    file: "apps/addin/src/agent/planExecutor.ts",
    mutate: (t) => t + "\nfunction __probe() { try { return 1; } catch { } }\n",
  },
  {
    guard: "src/agent/schemaContract.test.ts",
    label: "schema 契约：layout 归一化不再映射 keepWithNext",
    file: "apps/addin/src/agent/toolExecutor.ts",
    mutate: (t) => t.replace('if (typeof input.keepWithNext === "boolean") out.keepNext = input.keepWithNext;', ""),
  },
  {
    guard: "src/ui/i18nHardcoded.test.ts",
    label: "硬编码中文：界面里插一句中文",
    file: "apps/addin/src/ui/ToolTrace.tsx",
    mutate: (t) => t + "\nconst __probeLabel = \"这是一个硬编码的中文标签\";\n",
  },
  {
    guard: "src/diagnostics/reportSections.test.ts",
    label: "报告章节对账：界面删掉要求集矩阵标题",
    file: "apps/addin/src/diagnostics/DiagnosticsPanel.tsx",
    mutate: (t) => t.replace('t("diag.requirementSetMatrix")', 't("diag.capability")'),
  },
  {
    guard: "src/ui/enumLabels.test.ts",
    label: "枚举标签：删掉一个事务状态的中文",
    file: "apps/addin/src/i18n/zh-CN.ts",
    mutate: (t) => t.replace(/\n\s*"state\.PartiallyApplied":\s*"[^"]*",/, ""),
  },
  {
    guard: "src/ui/errorHintsCoverage.test.ts",
    label: "错误建议：删掉 AdapterFailure 的用户提示",
    file: "apps/addin/src/i18n/zh-CN.ts",
    mutate: (t) => t.replace(/\n\s*"err\.AdapterFailure":\s*"[^"]*",/, ""),
  },
  {
    guard: "src/ui/errorSurfaces.test.ts",
    label: "错误出口：工具轨迹不再显示建议",
    file: "apps/addin/src/ui/ToolTrace.tsx",
    mutate: (t) => t.replace("errorHintKeyOf(entry.result?.error?.code)", "null"),
  },
  {
    guard: "src/agent/truncationDisclosure.test.ts",
    label: "截断字段：nextStart 改成常量（不再指向真实下标）",
    file: "apps/addin/src/agent/toolExecutor.ts",
    mutate: (t) => t.replace("nextStart: consumedEnd", "nextStart: 0"),
  },
  {
    guard: "src/office/emptyPatch.test.ts",
    label: "空补丁：format_text 不再拒绝空 patch",
    file: "apps/addin/src/office/writer.ts",
    mutate: (t) => t.replace("if (!hasAnyField) {", "if (false) {"),
  },
  {
    guard: "src/office/emptyChecks.test.ts",
    label: "空校验：缩进函数不再拒绝空 patch",
    file: "apps/addin/src/office/writer.ts",
    mutate: (t) => t.replace("if (count === 0) {", "if (false) {"),
  },
  {
    guard: "src/agent/promptRules.test.ts",
    label: "系统提示：删掉 truncated 的读法说明",
    file: "apps/addin/src/agent/agentClient.ts",
    mutate: (t) => t.replace("读取类工具可能返回 truncated", "读取类工具可能返回部分结果"),
  },
  {
    guard: "src/agent/metadataPreserved.test.ts",
    label: "裁剪保留：不再保护元信息字段",
    file: "apps/addin/src/agent/contextBudget.ts",
    mutate: (t) => t.replace("if (MUST_KEEP_KEYS.has(key)) {", "if (false) {"),
  },
  {
    guard: "src/agent/conclusionsPreserved.test.ts",
    label: "结论保留：warnings 不在保留名单里",
    file: "apps/addin/src/agent/contextBudget.ts",
    mutate: (t) => t.replace(/\n\s{2}"warnings",\n\s{2}"verification",/, ""),
  },
  {
    guard: "src/agent/structuralConflict.test.ts",
    label: "结构性冲突：执行层不再拦截删除混排",
    file: "apps/addin/src/agent/planExecutor.ts",
    mutate: (t) => t.replace("if (hasStructural && mutating.length > 1) {", "if (false) {"),
  },
  {
    guard: "src/state/operationPersistence.test.ts",
    label: "操作记录持久化：清除全部时漏掉 operations",
    file: "apps/addin/src/state/sessionStore.ts",
    mutate: (t) => {
      const block = /export async function purgeAllSessions[\s\S]{0,700}?\n\}/;
      return t.replace(block, (m) => m.replace("await tx.objectStore(OPERATIONS).clear();", ""));
    },
  },
  {
    guard: "src/state/runModePersistence.test.ts",
    label: "模式持久化：切换模式不再写进设置",
    file: "apps/addin/src/ui/ChatPanel.tsx",
    mutate: (t) => t.replace("runModeDefault: mode", "runModeDefault: state.settings.runModeDefault"),
  },
  {
    guard: "src/state/settingsLoad.test.ts",
    label: "设置读回：App 挂载时不再读取设置",
    file: "apps/addin/src/App.tsx",
    mutate: (t) => t.replace("loadSettingsWithStatus()", "({ settings: state.settings, status: 'ok' as const })"),
  },
  {
    guard: "src/ui/failurePersistence.test.ts",
    label: "失败落库：catch 分支不再记录助手消息",
    file: "apps/addin/src/ui/ChatPanel.tsx",
    mutate: (t) => {
      const block = /\} catch \(error\) \{([\s\S]*?)\} finally \{/;
      return t.replace(block, (m) => m.replace(/\n\s*await persistAssistantFailure\([^;]*;/, ""));
    },
  },
  {
    guard: "src/bridge/wiringAccounted.test.ts",
    label: "Bridge 交代：删掉 undoRecord 的「有意不接线」说明",
    file: "apps/addin/src/bridge/client.ts",
    // 只改 undoRecord 那一处（第一处"有意不接线"属于它），换成无意义短语。
    mutate: (t) => t.replace("**有意不接线**：服务端 README 第 191 行说明", "服务端 README 第 191 行说明"),
  },
  {
    guard: "src/bridge/wiring.test.ts",
    label: "Bridge 接线：执行器不再检查原文档是否被改动",
    file: "apps/addin/src/agent/toolExecutor.ts",
    mutate: (t) => t.replace("saved.documentPathUnchanged", "true"),
  },
  {
    guard: "src/pdf/responseShape.test.ts",
    label: "响应类型：marginConfidence 退回成 number",
    file: "apps/addin/src/pdf/client.ts",
    mutate: (t) =>
      t.replace(
        /marginConfidence\?: \{ top\?: string; left\?: string; right\?: string; bottom\?: string \};/,
        "marginConfidence?: number;",
      ),
  },
  {
    guard: "src/ui/logFields.test.ts",
    label: "操作记录：不再读取 verification",
    file: "apps/addin/src/ui/OperationLog.tsx",
    mutate: (t) => t.replace("entry.verification && !entry.verification.passed", "false"),
  },
  {
    guard: "src/agent/planResultSurfaces.test.ts",
    label: "计划结果：执行层不再带出 warnings",
    file: "apps/addin/src/agent/planExecutor.ts",
    mutate: (t) => t.replace("warnings: result.warnings", "warnings: undefined"),
  },
  {
    guard: "src/ui/toolResultSurfaces.test.ts",
    label: "结果出口：工具轨迹不再渲染 warnings",
    file: "apps/addin/src/ui/ToolTrace.tsx",
    // 让 warnings 渲染块的条件永远为假（等价于删掉这块 UI）。
    mutate: (t) => t.replace("entry.result.warnings.length > 0 &&", "false &&"),
  },
  {
    guard: "src/office/sessionBootstrap.test.ts",
    label: "会话建立：又回去用 Word 读桌面专有属性",
    file: "apps/addin/src/office/session.ts",
    /*
     * 复原第七次「一打开侧栏就 GeneralException」的写法：
     * 在第一次 Word 调用里 load fullName / isReadOnly（WordApiDesktop 1.4）。
     * 守卫必须抓到，否则下次重构又会把它加回来。
     */
    mutate: (t) =>
      t.replace(
        "const paragraphs = context.document.body.paragraphs;",
        'const paragraphs = context.document.body.paragraphs;\n    const doc = context.document;\n    doc.load(["fullName", "isReadOnly"]);',
      ),
  },
  {
    guard: "src/office/sessionBootstrap.test.ts",
    label: "失败文案：丢掉失败阶段前缀",
    file: "apps/addin/src/office/indexFailure.ts",
    mutate: (t) => t.replace("const where = stage ? t(\"banner.indexFailedStage\", { stage }) : \"\";", 'const where = "";'),
  },
  {
    guard: "src/office/docxFile.test.ts",
    label: "自解 docx：空段落不再占位（anchorId 全线偏移）",
    file: "apps/addin/src/office/docxFile.ts",
    mutate: (t) => t.replace("|<w:p\\/>/g", "/g"),
  },
  {
    guard: "src/gateway/providerSetup.test.ts",
    label: "模型服务表单：空密钥也会覆盖已保存的密钥",
    file: "apps/addin/src/gateway/client.ts",
    mutate: (t) =>
      t.replace(
        "if (input.apiKey && input.apiKey.trim().length > 0) body.apiKey = input.apiKey.trim();",
        "body.apiKey = (input.apiKey ?? \"\").trim();",
      ),
  },
  {
    guard: "src/ui/modelServiceForm.test.ts",
    label: "模型服务表单：保存按钮改成只写本地设置",
    file: "apps/addin/src/ui/SettingsPanel.tsx",
    mutate: (t) => t.replace("const result = await client.saveProvider({", "const result = { ok: true } as never; void ({"),
  },
  {
    guard: "src/ui/modelServiceForm.test.ts",
    label: "设置页层级：高级设置不再折叠，全部平铺回来",
    file: "apps/addin/src/ui/SettingsPanel.tsx",
    mutate: (t) => t.replace("        openItems={openSections}", "        defaultOpenItems={[]}"),
  },
  {
    guard: "src/ui/modelServiceForm.test.ts",
    label: "设置页层级：折叠区一进来就全展开",
    file: "apps/addin/src/ui/SettingsPanel.tsx",
    mutate: (t) => t.replace('useState<string[]>([])', 'useState<string[]>(["advanced", "services"])'),
  },
  {
    guard: "src/agent/anchorAndTimeline.test.ts",
    label: "锚点解析：退回只认段落前缀",
    file: "apps/addin/src/agent/toolExecutor.ts",
    mutate: (t) => t.replace('const match = /^(p|t|fld|bm|sec)_(\\d+)$/i.exec(normalised);', 'const match = /^(p)_(\\d+)$/.exec(normalised);'),
  },
  {
    guard: "src/agent/anchorAndTimeline.test.ts",
    label: "聊天顺序：工具卡片又堆回列表末尾",
    file: "apps/addin/src/ui/ChatPanel.tsx",
    mutate: (t) =>
      t.replace(
        "const traces = state.toolTrace.filter((trace) => trace.bubbleId === entry.id);",
        "const traces = state.toolTrace.filter((trace) => trace.bubbleId === entry.id && false);",
      ),
  },
  {
    guard: "src/agent/indexFirstReads.test.ts",
    label: "只读工具：get_document_info 又回去读 Word",
    file: "apps/addin/src/agent/toolExecutor.ts",
    mutate: (t) => t.replace("if (fromIndex) {", "if (false) {"),
  },
  {
    guard: "src/office/docxFile.test.ts",
    label: "结构解析：表格不再解析（数量恒为 0）",
    file: "apps/addin/src/office/docxFile.ts",
    mutate: (t) => t.replace("const tables = [...xml.matchAll(/<w:tbl>[\\s\\S]*?<\\/w:tbl>/g)].map((match) => {", "const tables = [].map((match) => {"),
  },
];

function runGuard(guardPath) {
  try {
    execFileSync(pnpm, ["--filter", "@word-agent/addin", "exec", "vitest", "run", guardPath], {
      cwd: repoRoot,
      stdio: "pipe",
      shell: process.platform === "win32",
    });
    return 0;
  } catch (error) {
    return error.status ?? 1;
  }
}

console.log("守卫体检：给每个守卫喂一个已知坏例子\n");
let failed = 0;
for (const testCase of CASES) {
  const full = join(repoRoot, testCase.file);
  const original = readFileSync(full, "utf8");
  const mutated = testCase.mutate(original);
  if (mutated === original) {
    console.log("  ?  " + testCase.label + " —— 变异没有生效（代码已变），跳过");
    continue;
  }
  try {
    writeFileSync(full, mutated);
    const code = runGuard(testCase.guard);
    if (code === 0) {
      console.log("  ✗  " + testCase.label + " —— 守卫没抓到，说明它有洞");
      failed += 1;
    } else {
      console.log("  ✓  " + testCase.label + " —— 守卫抓到了");
    }
  } finally {
    writeFileSync(full, original);
  }
}

console.log("");
if (failed > 0) {
  console.log(failed + " 个守卫抓不到它该抓的东西。");
  process.exit(1);
}
console.log("全部守卫都抓到了对应的坏例子。");