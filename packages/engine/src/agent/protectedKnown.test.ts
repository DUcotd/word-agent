import { describe, expect, it } from "vitest";
import type { ChatMessage, ToolCall, ToolSpec } from "@word-agent/protocol";
import { runToolLoop, type LoopEvent, type ToolLoopDeps } from "./toolLoop.js";

/**
 * 「保护区扫描失败」不能显示成「没有保护区」。
 *
 * 计划卡片上「保护区域：无」是一句承诺：这份文档没有需要特殊保护的地方。
 * 而扫描失败时的空数组只是"我们不知道"——两者显示成同一句话，
 * 用户就会以为参考文献区不受保护风险，从而放心批准。
 *
 * 这一轮把 protectedRegionsKnown 加进 EditPlan，让这两种情况在卡片上分开。
 */

const SPECS = new Map<string, ToolSpec>([
  [
    "write_doc",
    {
      name: "write_doc",
      version: "1.0.0",
      description: "写",
      inputSchema: { type: "object", required: ["anchorIds"] },
      requires: [],
      sideEffect: "write",
      supportsDryRun: true,
      riskLevel: "low",
    },
  ],
]);

const IDENTITY = { documentId: "d1", baseVersion: "v1", expectedCurrentVersion: "v1" };

type TestCtx = { host: { host: string; platform: string; officeVersion: string } };

function deps(overrides: Partial<ToolLoopDeps<TestCtx>> = {}): ToolLoopDeps<TestCtx> {
  const call: ToolCall = { id: "c1", name: "write_doc", arguments: JSON.stringify({ anchorIds: ["p_1"] }) };
  let round = 0;
  return {
    specs: SPECS,
    execution: {
      async execute() {
        return { ok: true, data: {} };
      },
      isMutating(_tool, spec) {
        return spec ? spec.sideEffect !== "read" : true;
      },
    },
    async *streamRound() {
      round += 1;
      const result =
        round === 1
          ? { text: "", toolCalls: [call], finishReason: "tool_calls" as const }
          : { text: "结束", toolCalls: [], finishReason: "stop" as const };
      yield { type: "round", result };
    },
    async makeContext() {
      return { host: { host: "Word", platform: "PC", officeVersion: "16.0" } };
    },
    async planIdentity() {
      return IDENTITY;
    },
    ...overrides,
  } as ToolLoopDeps<TestCtx>;
}

async function collect(gen: AsyncGenerator<LoopEvent>): Promise<LoopEvent[]> {
  const out: LoopEvent[] = [];
  for await (const event of gen) out.push(event);
  return out;
}

const MESSAGES: ChatMessage[] = [{ role: "user", content: "改格式" }];

function planOf(events: LoopEvent[]) {
  const event = events.find((e) => e.type === "plan");
  return event && event.type === "plan" ? event.plan : null;
}

describe("计划卡片必须区分「无保护区」与「无法确认」", () => {
  it("扫描成功且为空 → protectedRegionsKnown = true", async () => {
    const plan = planOf(
      await collect(runToolLoop({ messages: MESSAGES, mode: "edit" }, deps({ protectedRegions: async () => [] }))),
    );
    expect(plan?.protectedRegionsKnown).toBe(true);
    expect(plan?.protectedRegions).toEqual([]);
  });

  it("扫描抛错 → protectedRegionsKnown = false（不能显示成「无」）", async () => {
    const plan = planOf(
      await collect(
        runToolLoop(
          { messages: MESSAGES, mode: "edit" },
          deps({
            protectedRegions: async () => {
              throw new Error("索引损坏");
            },
          }),
        ),
      ),
    );
    expect(plan?.protectedRegionsKnown).toBe(false);
  });

  it("没有提供扫描函数 → 同样视为无法确认", async () => {
    const plan = planOf(await collect(runToolLoop({ messages: MESSAGES, mode: "edit" }, deps())));
    expect(plan?.protectedRegionsKnown).toBe(false);
  });

  it("扫描成功且有保护区 → 已知且列出类型", async () => {
    const plan = planOf(
      await collect(
        runToolLoop(
          { messages: MESSAGES, mode: "edit" },
          deps({ protectedRegions: async () => [{ type: "references", reason: "参考文献区" }] }),
        ),
      ),
    );
    expect(plan?.protectedRegionsKnown).toBe(true);
    expect(plan?.protectedRegions).toHaveLength(1);
  });
});
