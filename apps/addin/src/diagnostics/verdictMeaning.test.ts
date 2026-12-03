import { describe, expect, it } from "vitest";
import { buildReport, renderMarkdown } from "./report.js";
import type { CapabilityRecord } from "@word-agent/protocol";
import type { FileExportResult, ModificationTestResult } from "./report.js";

/**
 * 报告是给人看的，不是给机器看的。
 *
 * 一条结论如果只有 "Conditional" 这三个字，用户不知道：
 * - 这算能用还是不能用？
 * - 我现在该做什么？
 *
 * 所以每个结论都必须配一句人话。这一条在真实反馈里最容易被忽略——
 * 写报告的人知道 Conditional 是什么意思，读报告的人不知道。
 */

const REQUIRED_IDS = [
  "Word.Range.pages",
  "Word.Page",
  "Word.Document.windows",
  "Word.Window.view",
  "Word.Document.undo",
  "Office.getFile.Pdf",
  "Office.getFile.Compressed",
] as const;

const available: CapabilityRecord[] = REQUIRED_IDS.map((id) => ({
  id,
  status: "available",
  source: "requirement-set",
  detail: "ok",
  observedAt: "2026-12-02T00:00:00.000Z",
}));

const okExports: FileExportResult[] = [
  { kind: "pdf", ok: true, byteSize: 1000, pageCount: 3, durationMs: 10 },
  { kind: "compressed", ok: true, byteSize: 2000, sliceCount: 5, durationMs: 20 },
];

const passing: ModificationTestResult[] = [
  { id: "m1", executed: true, documentFileName: "t.docx", passed: true, detail: "ok", reversible: true },
];

function report(overrides: Partial<Parameters<typeof buildReport>[0]> = {}) {
  return buildReport({
    probeVersion: "0.1.0",
    environment: {
      host: "Word",
      platform: "PC",
      officeVersion: "16.0",
      wordBuild: "1",
      osVersion: "Windows 11",
      userAgent: "ua",
      locale: "zh-CN",
      testDocument: { fileName: "t.docx", readOnly: false, confirmedIsolated: true },
    },
    requirementSets: {},
    capabilities: available,
    probes: [],
    performance: [],
    fileExports: okExports,
    comBridge: null,
    pdfAnalyzer: null,
    modificationTests: passing,
    ...overrides,
  });
}

describe("结论必须配人话", () => {
  it("Go 时说明「可以正常使用」", () => {
    const md = renderMarkdown(report());
    expect(md).toContain("**Go**");
    expect(md).toContain("可以正常使用");
  });

  it("Conditional 时说明「建议先在副本上操作」", () => {
    const md = renderMarkdown(
      report({
        capabilities: available.map((c) => (c.id === "Word.Page" ? { ...c, status: "unverified" as const } : c)),
      }),
    );
    expect(md).toContain("**Conditional**");
    expect(md).toContain("副本");
  });

  it("No-Go 时明确说「不建议在真实文档上使用」", () => {
    const md = renderMarkdown(
      report({
        capabilities: available.map((c) => (c.id === "Word.Page" ? { ...c, status: "unavailable" as const } : c)),
      }),
    );
    expect(md).toContain("**No-Go**");
    expect(md).toContain("不建议在真实文档上使用");
  });

  it("三种结论的说明互不相同（不能复制粘贴同一句）", () => {
    const go = renderMarkdown(report());
    const cond = renderMarkdown(
      report({
        capabilities: available.map((c) => (c.id === "Word.Page" ? { ...c, status: "unverified" as const } : c)),
      }),
    );
    const noGo = renderMarkdown(
      report({
        capabilities: available.map((c) => (c.id === "Word.Page" ? { ...c, status: "unavailable" as const } : c)),
      }),
    );
    expect(go).not.toBe(cond);
    expect(cond).not.toBe(noGo);
  });
});
