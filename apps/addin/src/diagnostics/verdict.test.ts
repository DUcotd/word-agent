import { describe, expect, it } from "vitest";
import type { CapabilityRecord } from "@word-agent/protocol";
import { deriveVerdict } from "./report.js";
import type { FileExportResult, ProbeResult } from "./report.js";

/**
 * 诊断报告是**唯一一处直接回答"这个产品在我这台机器上能不能用"的地方**。
 * 它最容易犯的错不是算错，而是**漏算**：
 * 某个探测失败了、或者压根没做，报告却推导出「go」。
 *
 * 这里锁住两条口径：
 * 1. 任何非 available 的探针都必须出现在结论里（不管有没有错误码）；
 * 2. 服务类探针（COM Bridge / PDF Analyzer）必须参与判定——
 *    它们是 undo / 页数 / 留白测量的降级路径，坏了却报"全部可用"最容易误导人。
 */

/*
 * 这些 id 是协议里的能力标识（CapabilityId 联合类型）。
 * 用 `as const` 保留字面量类型，否则会被放宽成 string 而通不过类型检查——
 * 那正好说明"能力 id 拼错"在编译期就能被抓到，是件好事。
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

const probe = (over: Partial<ProbeResult>): ProbeResult => ({
  id: "p",
  name: "探针",
  method: "runtime-call",
  status: "available",
  detail: "ok",
  durationMs: 1,
  ...over,
});

describe("deriveVerdict：不许漏算", () => {
  it("基线：能力全部可用 + 修改类测试通过 → go", () => {
    const verdict = deriveVerdict({
      capabilities: available,
      probes: [],
      fileExports: okExports,
      modificationTests: [
        { id: "m1", executed: true, documentFileName: "t.docx", passed: true, detail: "ok", reversible: true },
      ],
    });
    expect(verdict.goNoGo).toBe("go");
  });

  it("修改类测试没跑时不能给 go（「改了会不会坏文档」没验证）", () => {
    const verdict = deriveVerdict({ capabilities: available, probes: [], fileExports: okExports });
    expect(verdict.goNoGo).toBe("conditional");
    expect(verdict.pendingVerification.join("\n")).toContain("修改类测试");
  });

  it("修改类测试真的失败了 → no-go（不是「待验证」）", () => {
    const verdict = deriveVerdict({
      capabilities: available,
      probes: [],
      fileExports: okExports,
      modificationTests: [
        { id: "m1", executed: true, documentFileName: "t.docx", passed: false, detail: "删除后段落数不对", reversible: false },
      ],
    });
    expect(verdict.goNoGo).toBe("no-go");
    expect(verdict.blockers.join("\n")).toContain("删除后段落数不对");
  });

  it("修改类测试执行了但没判定 → 待验证（不能算通过）", () => {
    const verdict = deriveVerdict({
      capabilities: available,
      probes: [],
      fileExports: okExports,
      modificationTests: [
        { id: "m1", executed: true, documentFileName: "t.docx", passed: null, detail: "未比对", reversible: true },
      ],
    });
    expect(verdict.goNoGo).toBe("conditional");
    expect(verdict.pendingVerification.join("\n")).toContain("未判定");
  });

  it("探针 unavailable 但没带错误码 → 仍然记入（不能静默丢弃）", () => {
    const verdict = deriveVerdict({
      capabilities: available,
      probes: [probe({ name: "Document.undo 运行时", status: "unavailable", detail: "调用抛异常" })],
      fileExports: okExports,
    });
    expect(verdict.goNoGo).toBe("conditional");
    expect(verdict.pendingVerification.join("\n")).toContain("Document.undo 运行时");
    expect(verdict.pendingVerification.join("\n")).toContain("调用抛异常");
  });

  it("unverified / version-dependent 同样记入", () => {
    const verdict = deriveVerdict({
      capabilities: available,
      probes: [
        probe({ id: "a", name: "探针A", status: "unverified" }),
        probe({ id: "b", name: "探针B", status: "version-dependent" }),
      ],
      fileExports: okExports,
    });
    const text = verdict.pendingVerification.join("\n");
    expect(text).toContain("探针A");
    expect(text).toContain("探针B");
  });

  it("available 的探针不制造噪音", () => {
    const verdict = deriveVerdict({
      capabilities: available,
      probes: [probe({ name: "正常探针" })],
      fileExports: okExports,
      modificationTests: [
        { id: "m1", executed: true, documentFileName: "t.docx", passed: true, detail: "ok", reversible: true },
      ],
    });
    expect(verdict.goNoGo).toBe("go");
    expect(verdict.pendingVerification).toEqual([]);
  });

  it("COM Bridge 不可用必须影响结论（它是 undo/页数的降级路径）", () => {
    const verdict = deriveVerdict({
      capabilities: available,
      probes: [
        probe({
          id: "service.ComBridge",
          name: "COM Bridge 服务",
          method: "service-health",
          status: "unavailable",
          detail: "不可达（服务未启动或端口未开放）",
          errorCode: "ComBridgeUnavailable",
        }),
      ],
      fileExports: okExports,
    });
    expect(verdict.goNoGo).not.toBe("go");
    expect(verdict.pendingVerification.join("\n")).toContain("COM Bridge");
  });

  it("PDF Analyzer 不可用必须影响结论（留白测量用不了）", () => {
    const verdict = deriveVerdict({
      capabilities: available,
      probes: [
        probe({
          id: "service.PdfAnalyzer",
          name: "PDF Analyzer 服务",
          method: "service-health",
          status: "unavailable",
          detail: "不可达：ECONNREFUSED",
          errorCode: "PdfAnalyzerUnavailable",
        }),
      ],
      fileExports: okExports,
    });
    expect(verdict.goNoGo).not.toBe("go");
    expect(verdict.pendingVerification.join("\n")).toContain("PDF Analyzer");
  });
});
