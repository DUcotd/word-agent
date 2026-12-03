import { describe, expect, it } from "vitest";
import type { CapabilityRecord } from "@word-agent/protocol";
import {
  buildEnvironment,
  buildReport,
  deriveVerdict,
  renderJson,
  renderMarkdown,
  REPORT_SCHEMA_VERSION,
  type FileExportResult,
  type ModificationTestResult,
  type Phase0Report,
  type ProbeResult,
} from "../diagnostics/report.js";

function cap(id: string, status: CapabilityRecord["status"], detail = "d"): CapabilityRecord {
  return { id: id as CapabilityRecord["id"], status, source: "runtime-probe", detail, observedAt: "2026-12-02T00:00:00.000Z" };
}

const ALL_AVAILABLE: CapabilityRecord[] = [
  cap("Word.Range.pages", "available"),
  cap("Word.Page", "available"),
  cap("Word.Document.windows", "available"),
  cap("Word.Window.view", "available"),
  cap("Word.Document.undo", "available"),
  cap("Office.getFile.Pdf", "available"),
  cap("Office.getFile.Compressed", "available"),
];

/*
 * 修改类测试的"全部通过"基线。
 *
 * 为什么要显式传：修改类测试没跑时不能给 go——"改了会不会坏文档"
 * 正是这个产品最该验证的事，没验证就只能是 conditional。
 */
const PASSING_MODIFICATIONS: ModificationTestResult[] = [
  { id: "m1", executed: true, documentFileName: "t.docx", passed: true, detail: "ok", reversible: true },
];

const OK_EXPORTS: FileExportResult[] = [
  { kind: "pdf", ok: true, byteSize: 1000, pageCount: 3, durationMs: 100 },
  { kind: "compressed", ok: true, byteSize: 2000, durationMs: 50 },
];

describe("deriveVerdict", () => {
  it("全部可用且修改类测试都通过时 Go", () => {
    /*
     * 注意：光"能力全部可用"不够。修改类测试没跑时不能给 go——
     * "改了会不会坏文档"正是这个产品最该验证的事。
     */
    const verdict = deriveVerdict({
      capabilities: ALL_AVAILABLE,
      probes: [],
      fileExports: OK_EXPORTS,
      modificationTests: [
        { id: "m1", executed: true, documentFileName: "t.docx", passed: true, detail: "ok", reversible: true },
      ],
    });
    expect(verdict.goNoGo).toBe("go");
    expect(verdict.blockers).toEqual([]);
    expect(verdict.pendingVerification).toEqual([]);
  });

  it("必需能力 unavailable → No-Go 并给出降级方案", () => {
    const capabilities = ALL_AVAILABLE.map((c) =>
      c.id === "Word.Range.pages" ? cap("Word.Range.pages", "unavailable", "ItemNotFound") : c,
    );
    const verdict = deriveVerdict({ capabilities, probes: [], fileExports: OK_EXPORTS });
    expect(verdict.goNoGo).toBe("no-go");
    expect(verdict.blockers[0]).toContain("Range.pages");
    expect(verdict.degradations[0]).toContain("PDF");
  });

  it("必需能力 unverified → Conditional 而不是 Go（不允许把未验证说成通过）", () => {
    const capabilities = ALL_AVAILABLE.map((c) =>
      c.id === "Word.Document.undo" ? cap("Word.Document.undo", "unverified", "仅存在性检查") : c,
    );
    const verdict = deriveVerdict({ capabilities, probes: [], fileExports: OK_EXPORTS });
    expect(verdict.goNoGo).toBe("conditional");
    expect(verdict.blockers).toEqual([]);
    expect(verdict.pendingVerification[0]).toContain("Document.undo");
  });

  it("version-dependent 视为能力缺失（阻塞）", () => {
    const capabilities = ALL_AVAILABLE.map((c) =>
      c.id === "Word.Page" ? cap("Word.Page", "version-dependent", "需要 2502+") : c,
    );
    const verdict = deriveVerdict({ capabilities, probes: [], fileExports: OK_EXPORTS });
    expect(verdict.goNoGo).toBe("no-go");
  });

  it("探针失败但没带错误码时也要记入（之前会被完全丢弃）", () => {
    /*
     * 旧逻辑要求 probe.errorCode 存在才记录。没带错误码的失败被静默丢弃，
     * 于是报告既没有 blocker 也没有 pending，最后推导出「go」——
     * 一份说"全部可用"的报告，而其中某项根本没测成。
     */
    const verdict = deriveVerdict({
      capabilities: ALL_AVAILABLE,
      probes: [
        {
          id: "p1",
          name: "Document.undo 运行时调用",
          method: "runtime-call",
          status: "unavailable",
          detail: "调用返回 GeneralException",
          durationMs: 12,
        },
      ],
      fileExports: OK_EXPORTS,
    });
    expect(verdict.goNoGo).toBe("conditional");
    expect(verdict.pendingVerification.join("\n")).toContain("Document.undo");
  });

  it("unverified 与 version-dependent 的探针同样记入", () => {
    const base = {
      id: "p",
      method: "requirement-set" as const,
      detail: "仅存在性检查",
      durationMs: 3,
    };
    const verdict = deriveVerdict({
      capabilities: ALL_AVAILABLE,
      probes: [
        { ...base, id: "a", name: "探针A", status: "unverified" },
        { ...base, id: "b", name: "探针B", status: "version-dependent" },
      ],
      fileExports: OK_EXPORTS,
    });
    expect(verdict.pendingVerification.join("\n")).toContain("探针A");
    expect(verdict.pendingVerification.join("\n")).toContain("探针B");
  });

  it("available 的探针不产生噪音", () => {
    const verdict = deriveVerdict({
      capabilities: ALL_AVAILABLE,
      probes: [
        { id: "p", name: "探针", method: "requirement-set", status: "available", detail: "ok", durationMs: 1 },
      ],
      fileExports: OK_EXPORTS,
      modificationTests: PASSING_MODIFICATIONS,
    });
    expect(verdict.goNoGo).toBe("go");
    expect(verdict.pendingVerification).toEqual([]);
  });

  it("缺少探测记录 → 待验证", () => {
    const capabilities = ALL_AVAILABLE.filter((c) => c.id !== "Word.Page");
    const verdict = deriveVerdict({ capabilities, probes: [], fileExports: OK_EXPORTS });
    expect(verdict.goNoGo).toBe("conditional");
    expect(verdict.pendingVerification.some((p) => p.includes("Word.Page"))).toBe(true);
  });

  it("导出失败但带错误码时算有效结论（进入降级而不是阻塞）", () => {
    const exports: FileExportResult[] = [
      { kind: "pdf", ok: false, errorCode: "GeneralException", errorMessage: "不支持", durationMs: 10 },
      { kind: "compressed", ok: true, byteSize: 1, durationMs: 1 },
    ];
    const verdict = deriveVerdict({
      capabilities: ALL_AVAILABLE,
      probes: [],
      fileExports: exports,
      modificationTests: PASSING_MODIFICATIONS,
    });
    expect(verdict.goNoGo).toBe("go");
    expect(verdict.degradations.some((d) => d.includes("pdf"))).toBe(true);
  });

  it("导出失败且没有错误码 → 待验证（无法归因）", () => {
    const exports: FileExportResult[] = [
      { kind: "pdf", ok: false, durationMs: 10 },
      { kind: "compressed", ok: true, byteSize: 1, durationMs: 1 },
    ];
    const verdict = deriveVerdict({ capabilities: ALL_AVAILABLE, probes: [], fileExports: exports });
    expect(verdict.goNoGo).toBe("conditional");
    expect(verdict.pendingVerification.some((p) => p.includes("缺少错误码"))).toBe(true);
  });

  it("未执行导出 → 待验证", () => {
    const verdict = deriveVerdict({ capabilities: ALL_AVAILABLE, probes: [], fileExports: [] });
    // 两种导出各一条，加上"修改类测试未执行"一条。
    expect(verdict.pendingVerification.filter((p) => p.includes("未执行")).length).toBe(3);
    expect(verdict.pendingVerification.some((p) => p.includes("修改类测试"))).toBe(true);
  });

  it("探针失败带错误码时进入待验证清单", () => {
    const probes: ProbeResult[] = [
      { id: "Word.Page", name: "Word.Page", method: "runtime-call", status: "unavailable", detail: "失败", errorCode: "ItemNotFound", durationMs: 5 },
    ];
    const verdict = deriveVerdict({ capabilities: ALL_AVAILABLE, probes, fileExports: OK_EXPORTS });
    expect(verdict.pendingVerification.some((p) => p.includes("ItemNotFound"))).toBe(true);
  });
});

function sampleReport(overrides: Partial<Parameters<typeof buildReport>[0]> = {}): Phase0Report {
  return buildReport({
    generatedAt: "2026-12-02T10:00:00.000Z",
    probeVersion: "0.1.0",
    environment: {
      host: "Word",
      platform: "PC",
      officeVersion: "16.0.20326.20318",
      wordBuild: "20326.20318",
      osVersion: "Windows 11",
      userAgent: "test-agent",
      locale: "zh-CN",
      testDocument: { fileName: "C:\\docs\\thesis.docx", readOnly: false, confirmedIsolated: true },
    },
    requirementSets: { "WordApi.1.1": { supported: true, version: "1.1" } },
    capabilities: ALL_AVAILABLE,
    probes: [],
    performance: [{ id: "first-paint", label: "首屏", durationMs: 320, sampleCount: 1 }],
    fileExports: OK_EXPORTS,
    comBridge: null,
    pdfAnalyzer: null,
    // 默认给"已跑且通过"，这样基线报告才是 go。
    // 修改类测试未执行时结论应为 conditional——那条由 verdict.test.ts 单独覆盖。
    modificationTests: PASSING_MODIFICATIONS,
    ...overrides,
  });
}

describe("buildReport", () => {
  it("固定 schemaVersion 为 1.0", () => {
    expect(sampleReport().schemaVersion).toBe("1.0");
    expect(REPORT_SCHEMA_VERSION).toBe("1.0");
  });

  it("包含 schema 要求的全部顶层字段", () => {
    const report = sampleReport();
    const required = [
      "schemaVersion",
      "generatedAt",
      "probeVersion",
      "environment",
      "requirementSets",
      "capabilities",
      "probes",
      "performance",
      "fileExports",
      "comBridge",
      "pdfAnalyzer",
      "modificationTests",
      "verdict",
    ];
    for (const key of required) expect(report).toHaveProperty(key);
  });

  it("verdict 由 capabilities 推导，不由调用方传入", () => {
    expect(sampleReport().verdict.goNoGo).toBe("go");
    const noGo = sampleReport({ capabilities: [cap("Word.Page", "unavailable")] });
    expect(noGo.verdict.goNoGo).toBe("no-go");
  });

  it("generatedAt 缺省时自动填充 ISO 时间", () => {
    const report = buildReport({
      probeVersion: "0.1.0",
      environment: sampleReport().environment,
      requirementSets: {},
      capabilities: [],
      probes: [],
      performance: [],
      fileExports: [],
      comBridge: null,
      pdfAnalyzer: null,
      modificationTests: [],
    });
    expect(Number.isNaN(Date.parse(report.generatedAt))).toBe(false);
  });
});

describe("buildEnvironment", () => {
  it("映射 HostDiagnostics 字段", () => {
    const env = buildEnvironment({
      host: {
        host: "Word",
        platform: "PC",
        officeVersion: "16.0.1.2",
        wordBuild: "1.2",
        requirementSets: {},
        locale: "zh-CN",
      },
      userAgent: "ua",
      locale: "zh-CN",
      testDocument: { fileName: "a.docx", readOnly: true, confirmedIsolated: false },
    });
    expect(env).toMatchObject({
      host: "Word",
      platform: "PC",
      officeVersion: "16.0.1.2",
      wordBuild: "1.2",
      osVersion: null,
      userAgent: "ua",
      locale: "zh-CN",
    });
    expect(env.testDocument.confirmedIsolated).toBe(false);
  });
});

describe("renderMarkdown", () => {
  it("章节顺序符合 PHASE0-REPORT-SCHEMA", () => {
    const md = renderMarkdown(sampleReport());
    const headings = md
      .split("\n")
      .filter((line) => /^## \d+\. /.test(line))
      .map((line) => line.replace(/^## /, ""));
    expect(headings).toEqual([
      "1. 结论摘要",
      "2. 环境",
      "3. 要求集支持矩阵",
      "4. 能力实测",
      "5. 性能基线",
      "6. 文件导出（PDF / Compressed 快照）",
      "7. COM Bridge",
      "8. PDF Analyzer",
      "9. 修改类测试",
      "10. 待验证项",
      "11. 降级方案",
    ]);
  });

  it("结论摘要展示 Go/No-Go/Conditional", () => {
    expect(renderMarkdown(sampleReport())).toContain("**Go**");
    expect(renderMarkdown(sampleReport({ capabilities: [cap("Word.Page", "unavailable")] }))).toContain("**No-Go**");
  });

  it("修改类测试章节带独立测试文档声明", () => {
    expect(renderMarkdown(sampleReport())).toContain("仅在独立测试文档");
  });

  it("测试文档文件名出现在报告中", () => {
    expect(renderMarkdown(sampleReport())).toContain("thesis.docx");
  });

  it("未探测的 COM Bridge 明确标注未探测而不是留空白", () => {
    expect(renderMarkdown(sampleReport())).toContain("未探测");
  });

  it("状态使用中文标签（已验证/不支持/待验证/依赖版本）", () => {
    const md = renderMarkdown(
      sampleReport({
        capabilities: [
          cap("Word.Page", "available"),
          cap("Word.Range.pages", "unavailable"),
          cap("Word.Document.undo", "unverified"),
          cap("Word.Window.view", "version-dependent"),
        ],
      }),
    );
    expect(md).toContain("已验证");
    expect(md).toContain("不支持");
    expect(md).toContain("待验证");
    expect(md).toContain("依赖版本");
  });

  it("表格中的竖线被转义，避免破坏 Markdown 表格", () => {
    const md = renderMarkdown(
      sampleReport({ capabilities: [cap("Word.Page", "available", "a | b")] }),
    );
    expect(md).toContain("a \\| b");
  });

  it("修改类测试结果按执行/跳过分别展示", () => {
    const md = renderMarkdown(
      sampleReport({
        modificationTests: [
          { id: "append", executed: true, documentFileName: "t.docx", passed: true, detail: "ok", reversible: true },
          { id: "undo", executed: false, skippedReason: "未确认", documentFileName: "t.docx", passed: null, detail: "undo", reversible: true },
        ],
      }),
    );
    expect(md).toContain("| append |");
    expect(md).toContain("未判定");
    expect(md).toContain("跳过：未确认");
  });

  it("性能样本为空时给出明确说明", () => {
    expect(renderMarkdown(sampleReport({ performance: [] }))).toContain("未采集到性能样本");
  });

  it("Compressed 完整性表在存在 integrity 时渲染", () => {
    const md = renderMarkdown(
      sampleReport({
        fileExports: [
          {
            kind: "compressed",
            ok: true,
            byteSize: 1,
            durationMs: 1,
            integrity: {
              images: true,
              fields: true,
              equations: false,
              tables: true,
              comments: false,
              revisions: false,
              unsavedContent: true,
            },
          },
        ],
      }),
    );
    expect(md).toContain("Compressed 快照完整性");
    expect(md).toContain("| 公式 | 否 |");
  });
});

describe("renderJson", () => {
  it("输出可解析的 JSON 且与报告一致", () => {
    const report = sampleReport();
    const parsed = JSON.parse(renderJson(report)) as Phase0Report;
    expect(parsed.schemaVersion).toBe("1.0");
    expect(parsed.verdict.goNoGo).toBe(report.verdict.goNoGo);
    expect(parsed.capabilities).toHaveLength(report.capabilities.length);
  });

  it("缩进 2 空格便于 diff", () => {
    expect(renderJson(sampleReport())).toContain('\n  "schemaVersion": "1.0"');
  });
});
