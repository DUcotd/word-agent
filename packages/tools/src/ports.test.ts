import { describe, expect, it } from "vitest";
import type {
  AnchorQuery,
  CapabilityMatrix,
  DocumentNode,
  DocumentSnapshot,
  ToolResult,
} from "@word-agent/protocol";
import { hasCapability, type AdapterRegistry, type AnchorPort, type NodeLookup, type ToolContext } from "./ports.js";

function makeMatrix(available: string[]): CapabilityMatrix {
  const capabilities: CapabilityMatrix["capabilities"] = {};
  for (const id of available) {
    capabilities[id] = { id: id as never, status: "available", source: "runtime-probe", observedAt: new Date(0).toISOString() };
  }
  return {
    host: { host: "Word", platform: "PC", officeVersion: "16.0", requirementSets: {} },
    capabilities,
    probedAt: new Date(0).toISOString(),
    probeVersion: "test",
  };
}

function node(anchorId: string, text: string): DocumentNode {
  return {
    anchorId,
    type: "paragraph",
    parentId: null,
    text,
    textHash: `hash-${text}`,
    styleId: "Normal",
    outlineLevel: null,
    pageIndex: null,
    neighborBeforeHash: null,
    neighborAfterHash: null,
    formatSnapshot: {},
    version: 1,
  };
}

/** 最小 NodeLookup 实现：证明端口可以用结构化对象直接满足，不需要 import intel 的类。 */
class FakeIndex implements NodeLookup {
  private readonly nodes: DocumentNode[];

  constructor(nodes: DocumentNode[]) {
    this.nodes = nodes;
  }

  getNode(anchorId: string): DocumentNode | undefined {
    return this.nodes.find((candidate) => candidate.anchorId === anchorId);
  }

  query(q: { chapterPathPrefix?: string[]; type?: DocumentNode["type"]; textContains?: string; limit?: number }): DocumentNode[] {
    const filtered = this.nodes.filter((candidate) => {
      if (q.type && candidate.type !== q.type) return false;
      if (q.textContains && !candidate.text.includes(q.textContains)) return false;
      return true;
    });
    return q.limit === undefined ? filtered : filtered.slice(0, q.limit);
  }
}

class FakeResolver implements AnchorPort {
  constructor(private readonly index: NodeLookup) {}

  resolveOrThrow(query: AnchorQuery): DocumentNode {
    const found = this.index.getNode(query.anchorIdHint ?? "");
    if (!found) throw new Error("AmbiguousAnchor");
    return found;
  }
}

describe("ToolContext 端口", () => {
  it("NodeLookup / AnchorPort 可用普通对象满足（结构化类型，无 intel 依赖）", () => {
    const index = new FakeIndex([node("p_1", "第一章 引言"), node("p_2", "参考文献")]);
    const resolver = new FakeResolver(index);
    const context: ToolContext = {
      session: {
        sessionId: "s1",
        officeDocumentId: "doc-1",
        documentHash: "h1",
        baseVersion: "v1",
        expectedCurrentVersion: "v1",
        observedVersion: "v1",
        fullName: null,
        readOnly: false,
        lastValidatedAt: new Date(0).toISOString(),
      },
      index,
      resolver,
      capabilities: makeMatrix(["WordApi.1.1"]),
      adapters: { officejs: {} as AdapterRegistry["officejs"] },
    };

    expect(context.index.getNode("p_1")?.text).toBe("第一章 引言");
    expect(context.index.query({ textContains: "参考" }).map((n) => n.anchorId)).toEqual(["p_2"]);
    expect(context.index.query({ limit: 1 })).toHaveLength(1);
    expect(context.index.query({ type: "heading" })).toEqual([]);

    const snapshot = { meta: { version: "v1" } } as DocumentSnapshot;
    const resolved = context.resolver.resolveOrThrow(
      { anchorIdHint: "p_2", chapterPath: [], nodeType: "paragraph", targetText: "参考文献", targetTextHash: "hash-参考文献", documentVersion: "v1" },
      snapshot,
    );
    expect(resolved.anchorId).toBe("p_2");
    expect(() =>
      context.resolver.resolveOrThrow(
        { anchorIdHint: "p_9", chapterPath: [], nodeType: "paragraph", targetText: "x", targetTextHash: "h", documentVersion: "v1" },
        snapshot,
      ),
    ).toThrow("AmbiguousAnchor");
  });

  it("AdapterRegistry 的可选端口确实可省略（COM/PDF 未安装时）", () => {
    const registry: AdapterRegistry = { officejs: {} as AdapterRegistry["officejs"] };
    expect(registry.com).toBeUndefined();
    expect(registry.pdf).toBeUndefined();
    expect(registry.ooxml).toBeUndefined();
  });
});

describe("hasCapability", () => {
  it("只有 available 才算可用", () => {
    const matrix = makeMatrix(["WordApi.1.1"]);
    expect(hasCapability(matrix, "WordApi.1.1")).toBe(true);
    expect(hasCapability(matrix, "ComBridge.health")).toBe(false);
  });

  it("非 available 状态一律 false（失败关闭）", () => {
    const matrix = makeMatrix([]);
    matrix.capabilities["WordApi.1.1"] = {
      id: "WordApi.1.1",
      status: "version-dependent",
      source: "requirement-set",
      observedAt: new Date(0).toISOString(),
    };
    expect(hasCapability(matrix, "WordApi.1.1")).toBe(false);
  });

  it("端口方法返回 ToolResult 形状（错误码在返回值里而不是异常）", async () => {
    const failed: ToolResult<never> = {
      ok: false,
      error: { code: "CapabilityMissing", message: "COM 未安装", retryable: false },
    };
    const port: AdapterRegistry["officejs"] = {
      ...({} as AdapterRegistry["officejs"]),
      getDocumentInfo: async () => failed,
    };
    expect((await port.getDocumentInfo()).error?.code).toBe("CapabilityMissing");
  });
});
