import { describe, expect, it } from "vitest";
import { createAgentDeps } from "./agentClient.js";

/**
 * 自主模式下写工具是**直接执行**的，没有逐条确认。
 * 因此"保护区域"这一层是它唯一的防线——它绝不能静默失效。
 *
 * 之前的写法是：扫描失败就跳过检查（fail-open）。
 * 意味着用户看不到任何提示，只会发现参考文献被改了。
 * 现在的原则是**保护未知就不写**（fail-closed）。
 */

function deps(overrides: Record<string, unknown>) {
  return createAgentDeps({
    mode: "agent",
    gatewayUrl: "http://127.0.0.1:5178",
    gatewayToken: "t",
    capabilities: null,
    sessionTracker: {
      current: {
        officeDocumentId: "d1",
        expectedCurrentVersion: "v1",
        observedVersion: "v1",
        fullName: "t.docx",
        readOnly: false,
        sessionId: "s1",
        documentHash: "h",
        lastValidatedAt: new Date().toISOString(),
        baseVersion: "v1",
      },
    },
    ...overrides,
  } as never);
}

const writeCall = (anchorId: string) => ({ id: "c1", name: "delete_range", arguments: JSON.stringify({ range: { anchorId } }) });

describe("guardDirectWrite：保护区域 fail-closed", () => {
  it("没有索引时拒绝写入，而不是当作「没有受保护区域」", async () => {
    const d = deps({ index: null });
    const verdict = await d.guardDirectWrite!(writeCall("p_3") as never);
    expect(typeof verdict).toBe("string");
    expect(String(verdict)).toContain("索引尚未建立");
  });

  it("索引查询抛错时拒绝写入，并说明原因", async () => {
    const d = deps({
      index: {
        query: () => {
          throw new Error("索引损坏");
        },
        getNode: () => undefined,
      },
    });
    const verdict = await d.guardDirectWrite!(writeCall("p_3") as never);
    expect(typeof verdict).toBe("string");
    expect(String(verdict)).toContain("索引损坏");
  });

  it("版本不一致时优先拦截（这是更早的一道闸门）", async () => {
    const d = deps({
      sessionTracker: {
        current: {
          officeDocumentId: "d1",
          expectedCurrentVersion: "v1",
          observedVersion: "v2",
          fullName: "t.docx",
          readOnly: false,
          sessionId: "s1",
          documentHash: "h",
          lastValidatedAt: new Date().toISOString(),
          baseVersion: "v1",
        },
      },
      index: null,
    });
    const verdict = await d.guardDirectWrite!(writeCall("p_3") as never);
    expect(String(verdict)).toContain("发生了变化");
  });

  it("索引正常且目标不在保护区时放行", async () => {
    const d = deps({
      index: {
        query: () => [{ anchorId: "p_1", text: "正文段落", type: "paragraph" }],
        getNode: () => undefined,
      },
    });
    const verdict = await d.guardDirectWrite!(writeCall("p_1") as never);
    expect(verdict).toBe(true);
  });
});
