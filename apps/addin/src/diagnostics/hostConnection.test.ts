import { afterEach, expect, it, vi } from "vitest";
import { createPlaceholderSession } from "../office/session.js";
import { runDiagnostics } from "./probes.js";
import { deriveVerdict, OFFICE_CONNECTION_PROBE_ID } from "./report.js";

afterEach(() => vi.unstubAllGlobals());

it("reports one Office connection failure and still checks auxiliary services", async () => {
  const wordRun = vi.fn();
  vi.stubGlobal("Word", { run: wordRun });
  vi.stubGlobal("fetch", vi.fn(async () => Response.json({ ok: true, version: "test" })));
  const issue = { code: "OfficeScriptMissing", message: "Office.js failed to load." } as const;
  const result = await runDiagnostics({
    host: { host: "unknown", platform: "unknown", officeVersion: "0.0.0.0", requirementSets: {} },
    officeIssue: issue,
    session: createPlaceholderSession({ fullName: null, readOnly: false }),
    testDocument: { fileName: "sample.docx", readOnly: false, confirmedIsolated: true },
    firstPaintMs: 1,
    pdfAnalyzer: { baseUrl: "http://127.0.0.1:5180", token: "" },
    runModification: true,
  });

  expect(wordRun).not.toHaveBeenCalled();
  expect(result.requirementSets).toEqual({});
  expect(result.fileExports).toEqual([]);
  expect(result.modificationTests).toEqual([]);
  expect(result.warnings).toEqual([]);
  expect(result.pdfAnalyzer?.reachable).toBe(true);
  expect(result.probes).toContainEqual(expect.objectContaining({
    id: OFFICE_CONNECTION_PROBE_ID,
    detail: issue.message,
    errorCode: issue.code,
  }));
  const verdict = deriveVerdict(result);
  expect(verdict.goNoGo).toBe("no-go");
  expect(verdict.blockers).toEqual([issue.message]);
  // 除了 COM Bridge，文档指纹跨端对拍在 Office 连接失败时也必须如实记为待验证（不能静默跳过）。
  expect(verdict.pendingVerification).toHaveLength(2);
  expect(verdict.pendingVerification.join("\n")).toContain("COM Bridge");
  expect(verdict.pendingVerification.join("\n")).toContain("文档指纹跨端对拍");
});
