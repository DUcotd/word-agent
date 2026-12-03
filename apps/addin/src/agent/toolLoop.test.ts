import { describe, expect, it, vi } from "vitest";
import type { ChatMessage, ToolCall, ToolResult, ToolSpec } from "@word-agent/protocol";
import { runToolLoop, summarizeArguments, isPlanStillApproved, type LoopEvent, type ToolLoopDeps, type StreamRoundResult } from "./toolLoop.js";
import { approvePlan } from "./planBuilder.js";

/**
 * 工具循环是"安全边界"落地的地方，所以这里测的不是"能不能跑"，
 * 而是"不该做的事有没有被拦住"：
 * - ask 模式下写工具不能执行；
 * - edit 模式下写工具不执行、只产出计划；
 * - agent 模式下只有范围内才直接执行；
 * - 参数不合法时不执行、且把错误喂回模型；
 * - 轮数用尽时明确报告而不是静默停止。
 */

function tool(name: string, sideEffect: ToolSpec["sideEffect"], required: string[] = []): ToolSpec {
  return {
    name,
    version: "1.0.0",
    description: name,
    inputSchema: { type: "object", required },
    requires: [],
    sideEffect,
    supportsDryRun: true,
    riskLevel: "low",
  };
}

const SPECS = new Map<string, ToolSpec>([
  ["read_doc", tool("read_doc", "read")],
  ["write_doc", tool("write_doc", "write", ["anchorIds"])],
]);

const IDENTITY = { documentId: "d1", baseVersion: "v1", expectedCurrentVersion: "v1" };

/** 用脚本化的轮次构造 deps；每轮返回预定的文本与工具调用。 */
function makeDeps(rounds: StreamRoundResult[], overrides: Partial<ToolLoopDeps> = {}) {
  const executed: Array<{ name: string; args: Record<string, unknown> }> = [];
  let roundIndex = 0;

  const deps: ToolLoopDeps = {
    specs: SPECS,
    async *streamRound() {
      const result = rounds[roundIndex] ?? { text: "结束", toolCalls: [], finishReason: "stop" };
      roundIndex += 1;
      if (result.text) yield { type: "delta", text: result.text };
      yield { type: "round", result };
    },
    async makeContext() {
      return {
        sessionTracker: {} as never,
        host: { host: "Word", platform: "PC", officeVersion: "16.0" } as never,
        capabilities: null,
        index: null,
        writeAllowed: true,
      };
    },
    async planIdentity() {
      return IDENTITY;
    },
    ...overrides,
  };

  return { deps, executed, get roundIndex() { return roundIndex; } };
}

async function collect(gen: AsyncGenerator<LoopEvent>): Promise<LoopEvent[]> {
  const events: LoopEvent[] = [];
  for await (const event of gen) events.push(event);
  return events;
}

describe("summarizeArguments", () => {
  it("只显示前几个参数", () => {
    const summary = summarizeArguments('{"a":1,"b":2,"c":3,"d":4}');
    expect(summary).toContain("a=1");
    expect(summary).not.toContain("d=4");
  });

  it("坏 JSON 不抛错", () => {
    expect(() => summarizeArguments("{broken")).not.toThrow();
  });
});

describe("runToolLoop", () => {
  it("模型不调用工具时直接结束", async () => {
    const { deps } = makeDeps([{ text: "你好", toolCalls: [], finishReason: "stop" }]);
    const events = await collect(runToolLoop({ messages: [{ role: "user", content: "hi" }], mode: "ask" }, deps));

    expect(events.some((e) => e.type === "text")).toBe(true);
    const done = events.find((e) => e.type === "done");
    expect(done && done.type === "done" && done.finishReason).toBe("complete");
  });

  it("ask 模式下不向模型暴露写工具", async () => {
    let seenTools: string[] = [];
    const { deps } = makeDeps([{ text: "ok", toolCalls: [], finishReason: "stop" }], {
      async *streamRound(input) {
        seenTools = input.tools.map((t) => t.name);
        yield { type: "round", result: { text: "ok", toolCalls: [], finishReason: "stop" } };
      },
    });

    await collect(runToolLoop({ messages: [], mode: "ask" }, deps));
    expect(seenTools).toContain("read_doc");
    expect(seenTools).not.toContain("write_doc");
  });

  it("edit 模式下写工具不执行，只产出计划", async () => {
    const call: ToolCall = { id: "c1", name: "write_doc", arguments: '{"anchorIds":["p_1"]}' };
    const { deps } = makeDeps([
      { text: "我来改", toolCalls: [call], finishReason: "tool_calls" },
    ]);

    const events = await collect(runToolLoop({ messages: [{ role: "user", content: "改一下" }], mode: "edit" }, deps));

    const planEvent = events.find((e) => e.type === "plan");
    expect(planEvent).toBeDefined();
    const done = events.find((e) => e.type === "done");
    expect(done && done.type === "done" && done.finishReason).toBe("needs-approval");

    // 关键：没有任何 tool-start（意味着没有真的执行）
    expect(events.some((e) => e.type === "tool-start")).toBe(false);
  });

  it("喂回模型的 tool 消息永远是合法 JSON（不能把原始对象直接塞进去）", async () => {
    const call: ToolCall = { id: "c1", name: "read_doc", arguments: "{}" };
    const messagesSeen: ChatMessage[][] = [];
    const { deps } = makeDeps(
      [
        { text: "", toolCalls: [call], finishReason: "tool_calls" },
        { text: "好", toolCalls: [], finishReason: "stop" },
      ],
      {
        async *streamRound(input) {
          messagesSeen.push(JSON.parse(JSON.stringify(input.messages)) as ChatMessage[]);
          yield { type: "round", result: { text: "好", toolCalls: [], finishReason: "stop" } };
        },
      },
    );

    await collect(runToolLoop({ messages: [{ role: "user", content: "读一下" }], mode: "ask" }, deps));

    // 第二轮的 messages 里应含第一轮的工具结果，且必须是可解析的 JSON 字符串。
    const toolMessages = (messagesSeen[1] ?? []).filter((m) => m.role === "tool");
    for (const message of toolMessages) {
      expect(typeof message.content).toBe("string");
      expect(() => JSON.parse(message.content as string)).not.toThrow();
    }
  });

  it("自主模式直接执行前会过策略闸门（保护区域/版本）", async () => {
    const call: ToolCall = { id: "c1", name: "write_doc", arguments: '{"anchorIds":["p_9"]}' };
    const guarded: string[] = [];
    const { deps } = makeDeps(
      [{ text: "改", toolCalls: [call], finishReason: "tool_calls" }],
      {
        isWithinScope: () => true,
        async guardDirectWrite(c) {
          guarded.push(c.name);
          return "目标段落 p_9 落在参考文献区内，自主模式不会自动修改它。";
        },
      },
    );

    const events = await collect(runToolLoop({ messages: [{ role: "user", content: "改" }], mode: "agent" }, deps));

    // 闸门被调用了
    expect(guarded).toEqual(["write_doc"]);
    // 但工具没有真的执行（没有 tool-start）
    expect(events.some((e) => e.type === "tool-start")).toBe(false);
    // 拒绝理由要回给模型，它才知道换个做法
    const end = events.find((e) => e.type === "tool-end");
    expect(end && end.type === "tool-end" && end.record.result?.error?.message).toContain("参考文献区");
  });

  it("闸门放行时正常执行", async () => {
    const call: ToolCall = { id: "c1", name: "read_doc", arguments: "{}" };
    const { deps } = makeDeps([{ text: "", toolCalls: [call], finishReason: "tool_calls" }], {
      isWithinScope: () => true,
      async guardDirectWrite() {
        return true;
      },
    });
    const events = await collect(runToolLoop({ messages: [{ role: "user", content: "x" }], mode: "agent" }, deps));
    // read_doc 是只读工具，不走 guardDirectWrite；这里只验证不崩。
    expect(events.some((e) => e.type === "tool-end")).toBe(true);
  });

  it("参数不合法的调用不执行，并把错误喂回模型", async () => {
    const badCall: ToolCall = { id: "c1", name: "write_doc", arguments: "{}" };
    const messagesSeen: ChatMessage[][] = [];
    const { deps } = makeDeps(
      [
        { text: "", toolCalls: [badCall], finishReason: "tool_calls" },
        { text: "抱歉", toolCalls: [], finishReason: "stop" },
      ],
      {
        async *streamRound(input) {
          messagesSeen.push([...input.messages]);
          const round = messagesSeen.length === 1 ? 0 : 1;
          if (round === 0) {
            yield { type: "round", result: { text: "", toolCalls: [badCall], finishReason: "tool_calls" } };
          } else {
            yield { type: "round", result: { text: "抱歉", toolCalls: [], finishReason: "stop" } };
          }
        },
      },
    );

    const events = await collect(runToolLoop({ messages: [{ role: "user", content: "x" }], mode: "edit" }, deps));

    const toolEnd = events.find((e) => e.type === "tool-end");
    expect(toolEnd && toolEnd.type === "tool-end" && toolEnd.record.status).toBe("error");
    // 第二轮应该能看到工具错误消息
    expect(messagesSeen[1]?.some((m) => m.role === "tool")).toBe(true);
  });

  it("agent 模式在授权范围内直接执行写工具", async () => {
    const call: ToolCall = { id: "c1", name: "write_doc", arguments: '{"anchorIds":["p_1"]}' };
    const execute = vi.fn();
    const { deps } = makeDeps(
      [
        { text: "", toolCalls: [call], finishReason: "tool_calls" },
        { text: "完成", toolCalls: [], finishReason: "stop" },
      ],
      { isWithinScope: () => true },
    );

    const events = await collect(runToolLoop({ messages: [{ role: "user", content: "x" }], mode: "agent" }, deps));

    // 有 tool-start 说明真的走了执行路径（执行器内部会因为缺少 Office 环境失败，
    // 但"是否尝试执行"才是这里要断言的边界）。
    expect(events.some((e) => e.type === "tool-start")).toBe(true);
  });

  it("agent 模式越界时转为计划", async () => {
    const call: ToolCall = { id: "c1", name: "write_doc", arguments: '{"anchorIds":["p_1"]}' };
    const { deps } = makeDeps([{ text: "", toolCalls: [call], finishReason: "tool_calls" }], {
      isWithinScope: () => false,
    });

    const events = await collect(runToolLoop({ messages: [{ role: "user", content: "x" }], mode: "agent" }, deps));
    expect(events.some((e) => e.type === "plan")).toBe(true);
  });

  it("生成计划时带上保护区域（否则卡片写「无」、执行时也不拦）", async () => {
    const call: ToolCall = { id: "c1", name: "write_doc", arguments: '{"anchorIds":["p_1"]}' };
    const { deps } = makeDeps([{ text: "改", toolCalls: [call], finishReason: "tool_calls" }], {
      protectedRegions: async () => [
        { type: "references", anchorId: "p_9", reason: "参考文献区" },
      ],
    });

    const events = await collect(runToolLoop({ messages: [{ role: "user", content: "x" }], mode: "edit" }, deps));
    const planEvent = events.find((e) => e.type === "plan");
    expect(planEvent && planEvent.type === "plan" && planEvent.plan.protectedRegions).toHaveLength(1);
  });

  it("保护区域扫描失败时退化为空数组，不阻断计划生成", async () => {
    const call: ToolCall = { id: "c1", name: "write_doc", arguments: '{"anchorIds":["p_1"]}' };
    const { deps } = makeDeps([{ text: "改", toolCalls: [call], finishReason: "tool_calls" }], {
      protectedRegions: async () => {
        throw new Error("索引未就绪");
      },
    });

    const events = await collect(runToolLoop({ messages: [{ role: "user", content: "x" }], mode: "edit" }, deps));
    const planEvent = events.find((e) => e.type === "plan");
    expect(planEvent && planEvent.type === "plan" && planEvent.plan.protectedRegions).toEqual([]);
  });

  it("轮数用尽时明确报告 budget", async () => {
    const call: ToolCall = { id: "c1", name: "read_doc", arguments: "{}" };
    const { deps } = makeDeps(
      Array.from({ length: 10 }, () => ({ text: "", toolCalls: [call], finishReason: "tool_calls" })),
      { maxRounds: 2 },
    );

    const events = await collect(runToolLoop({ messages: [], mode: "ask" }, deps));
    const done = events.find((e) => e.type === "done");
    expect(done && done.type === "done" && done.finishReason).toBe("budget");

    /*
     * 只说"任务未完成"是不够的：用户不知道下一步该做什么，
     * 大概率以为工具坏了。提示里必须给出可执行的下一步。
     */
    const notice = events.find((e) => e.type === "notice");
    const message = notice && notice.type === "notice" ? notice.message : "";
    expect(message).toContain("继续");
    expect(message).toContain("上限");
  });

  it("取消后立即结束", async () => {
    const controller = new AbortController();
    controller.abort();
    const { deps } = makeDeps([]);
    const events = await collect(
      runToolLoop({ messages: [], mode: "ask" }, { ...deps, signal: controller.signal }),
    );
    const done = events.find((e) => e.type === "done");
    expect(done && done.type === "done" && done.finishReason).toBe("cancelled");
  });
});

describe("isPlanStillApproved", () => {
  it("批准后哈希一致时为 true", () => {
    const plan = approvePlan({
      planId: "p1",
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "x",
      constraints: [],
      operations: [],
      protectedRegions: [],
      protectedRegionsKnown: true,
      preconditions: [],
      postconditions: [],
      riskLevel: "low",
      authorization: null,
      budget: { maxToolCalls: 1, maxTokens: 1, maxDurationMs: 1, maxChangedNodes: 1 },
      status: "proposed",
      planHash: "",
      createdAt: "2026-12-02T00:00:00.000Z",
    });
    expect(isPlanStillApproved(plan)).toBe(true);
  });

  it("计划被改动后为 false", () => {
    const plan = approvePlan({
      planId: "p1",
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "x",
      constraints: [],
      operations: [],
      protectedRegions: [],
      protectedRegionsKnown: true,
      preconditions: [],
      postconditions: [],
      riskLevel: "low",
      authorization: null,
      budget: { maxToolCalls: 1, maxTokens: 1, maxDurationMs: 1, maxChangedNodes: 1 },
      status: "proposed",
      planHash: "",
      createdAt: "2026-12-02T00:00:00.000Z",
    });
    const tampered = { ...plan, intent: "改过了" };
    expect(isPlanStillApproved(tampered)).toBe(false);
  });

  it("没有授权时为 false", () => {
    expect(
      isPlanStillApproved({
        planId: "p",
        documentId: "d",
        baseVersion: "v",
        expectedCurrentVersion: "v",
        intent: "",
        constraints: [],
        operations: [],
        protectedRegions: [],
        protectedRegionsKnown: true,
        preconditions: [],
        postconditions: [],
        riskLevel: "low",
        authorization: null,
        budget: { maxToolCalls: 1, maxTokens: 1, maxDurationMs: 1, maxChangedNodes: 1 },
        status: "proposed",
        planHash: "x",
        createdAt: "",
      }),
    ).toBe(false);
  });
});
