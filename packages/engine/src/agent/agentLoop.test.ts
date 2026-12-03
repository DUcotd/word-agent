import { describe, expect, it } from "vitest";
import type {
  ChatMessage,
  ChatRequest,
  EditPlan,
  StreamEvent,
  TaskBudget,
  ToolCall,
  ToolResult,
  ToolSpec,
} from "@word-agent/protocol";
import { AgentLoop, groupByParallelism, type AgentEvent, type LlmClient, type RunMode, type ToolExecutor } from "./agentLoop.js";

const BUDGET: TaskBudget = {
  maxToolCalls: 10,
  maxTokens: 10_000,
  maxDurationMs: 60_000,
  maxChangedNodes: 100,
};

function spec(name: string, sideEffect: ToolSpec["sideEffect"]): ToolSpec {
  return {
    name,
    version: "1.0.0",
    description: name,
    inputSchema: { type: "object" },
    requires: [],
    sideEffect,
    supportsDryRun: sideEffect !== "read",
    riskLevel: "low",
  };
}

/** 按脚本逐轮返回事件的假 LLM：每轮调用 turn 函数拿到该轮的流事件。 */
class ScriptedLlm implements LlmClient {
  readonly requests: ChatRequest[] = [];
  private index = 0;

  constructor(private readonly turns: Array<(request: ChatRequest) => StreamEvent[] | Promise<StreamEvent[]>>) {}

  async *stream(request: ChatRequest, signal: AbortSignal): AsyncIterable<StreamEvent> {
    this.requests.push(request);
    const turn = this.turns[this.index];
    this.index += 1;
    if (!turn) throw new Error("脚本已用尽");
    const events = await turn(request);
    for (const event of events) {
      if (signal.aborted) return;
      yield event;
    }
  }
}

function call(id: string, name: string): ToolCall {
  return { id, name, arguments: "{}" };
}

function delta(requestId: string, text: string): StreamEvent {
  return { type: "delta", requestId, text };
}

function toolCallEvent(requestId: string, toolCall: ToolCall): StreamEvent {
  return { type: "tool-call", requestId, call: toolCall };
}

function doneEvent(requestId: string): StreamEvent {
  return { type: "done", requestId, finishReason: "tool_calls" };
}

class RecordingExecutor implements ToolExecutor {
  readonly executed: string[] = [];
  active = 0;
  maxActive = 0;
  private readonly specs: ToolSpec[];

  constructor(
    specs: ToolSpec[],
    private readonly handler: (toolCall: ToolCall) => Promise<ToolResult> = async () => ({ ok: true, data: {} }),
  ) {
    this.specs = specs;
  }

  async execute(toolCall: ToolCall, signal: AbortSignal): Promise<ToolResult> {
    if (signal.aborted) throw new Error("已取消");
    this.executed.push(toolCall.name);
    this.active += 1;
    this.maxActive = Math.max(this.maxActive, this.active);
    try {
      return await this.handler(toolCall);
    } finally {
      this.active -= 1;
    }
  }

  listTools(_mode: RunMode): ToolSpec[] {
    return this.specs;
  }
}

function makeLoop(
  llm: LlmClient,
  tools: ToolExecutor,
  overrides: { budget?: Partial<TaskBudget>; now?: () => Date } = {},
): AgentLoop {
  let counter = 0;
  return new AgentLoop({
    llm,
    tools,
    budget: { ...BUDGET, ...overrides.budget },
    now: overrides.now,
    idFactory: () => `req_${++counter}`,
    providerId: "test-provider",
    model: "test-model",
  });
}

async function collect(iterable: AsyncIterable<AgentEvent>): Promise<AgentEvent[]> {
  const events: AgentEvent[] = [];
  for await (const event of iterable) events.push(event);
  return events;
}

const NO_ABORT = new AbortController().signal;
const MESSAGES: ChatMessage[] = [{ role: "user", content: "把标题改大" }];

describe("AgentLoop 基本流程", () => {
  it("流式文本逐段透传，无工具调用时以 complete 结束", async () => {
    const llm = new ScriptedLlm([
      (request) => [delta(request.requestId, "好的"), delta(request.requestId, "，已完成")],
    ]);
    const tools = new RecordingExecutor([spec("read_paragraphs", "read")]);
    const events = await collect(makeLoop(llm, tools).run({ mode: "ask", messages: MESSAGES, signal: NO_ABORT }));

    expect(events).toEqual([
      { type: "text", text: "好的" },
      { type: "text", text: "，已完成" },
      { type: "done", finishReason: "complete" },
    ]);
    expect(llm.requests[0]?.tools?.map((tool) => tool.name)).toEqual(["read_paragraphs"]);
  });

  it("有 plan 时先发出 plan-proposed", async () => {
    const llm = new ScriptedLlm([(request) => [delta(request.requestId, "ok")]]);
    const plan = { planId: "plan-1", operations: [] } as unknown as EditPlan;
    const events = await collect(
      makeLoop(llm, new RecordingExecutor([])).run({ mode: "edit", messages: MESSAGES, signal: NO_ABORT, plan }),
    );
    expect(events[0]).toEqual({ type: "plan-proposed", plan });
  });

  it("工具调用后回到模型并最终 complete", async () => {
    const llm = new ScriptedLlm([
      (request) => [toolCallEvent(request.requestId, call("c1", "read_paragraphs")), doneEvent(request.requestId)],
      (request) => [delta(request.requestId, "读取完成")],
    ]);
    const tools = new RecordingExecutor([spec("read_paragraphs", "read")], async () => ({
      ok: true,
      data: { count: 3 },
    }));
    const events = await collect(makeLoop(llm, tools).run({ mode: "ask", messages: MESSAGES, signal: NO_ABORT }));

    expect(tools.executed).toEqual(["read_paragraphs"]);
    expect(events.filter((event) => event.type === "tool-start")).toHaveLength(1);
    expect(events.filter((event) => event.type === "tool-end")).toHaveLength(1);
    expect(events.at(-1)).toEqual({ type: "done", finishReason: "complete" });
  });
});

describe("AgentLoop 并行与串行", () => {
  it("连续只读工具并行执行", async () => {
    const llm = new ScriptedLlm([
      (request) => [
        toolCallEvent(request.requestId, call("c1", "read_paragraphs")),
        toolCallEvent(request.requestId, call("c2", "get_outline")),
        doneEvent(request.requestId),
      ],
      (request) => [delta(request.requestId, "完成")],
    ]);
    const tools = new RecordingExecutor([spec("read_paragraphs", "read"), spec("get_outline", "read")], async () => {
      await new Promise((resolve) => setTimeout(resolve, 5));
      return { ok: true, data: {} };
    });
    await collect(makeLoop(llm, tools).run({ mode: "ask", messages: MESSAGES, signal: NO_ABORT }));
    expect(tools.maxActive).toBe(2);
  });

  it("写工具串行执行，不与其他调用重叠", async () => {
    const llm = new ScriptedLlm([
      (request) => [
        toolCallEvent(request.requestId, call("c1", "format_text")),
        toolCallEvent(request.requestId, call("c2", "format_paragraph")),
        doneEvent(request.requestId),
      ],
      (request) => [delta(request.requestId, "完成")],
    ]);
    const tools = new RecordingExecutor(
      [spec("format_text", "write"), spec("format_paragraph", "write")],
      async () => {
        await new Promise((resolve) => setTimeout(resolve, 5));
        return { ok: true, changedNodes: ["a1"] };
      },
    );
    await collect(makeLoop(llm, tools).run({ mode: "edit", messages: MESSAGES, signal: NO_ABORT }));
    expect(tools.maxActive).toBe(1);
    expect(tools.executed).toEqual(["format_text", "format_paragraph"]);
  });

  it("未知工具按写工具处理（失败关闭）", () => {
    const batches = groupByParallelism(
      [call("c1", "read_paragraphs"), call("c2", "mystery"), call("c3", "get_outline")],
      new Map([
        ["read_paragraphs", spec("read_paragraphs", "read")],
        ["get_outline", spec("get_outline", "read")],
      ]),
    );
    expect(batches.map((batch) => batch.parallel)).toEqual([true, false, true]);
    expect(batches[0]?.calls.map((c) => c.name)).toEqual(["read_paragraphs"]);
    expect(batches[1]?.calls.map((c) => c.name)).toEqual(["mystery"]);
  });

  it("groupByParallelism 对空输入返回空批次", () => {
    expect(groupByParallelism([], new Map())).toEqual([]);
  });
});

describe("AgentLoop 预算", () => {
  it("工具调用数超预算：发出 budget-exceeded 并以 budget 结束", async () => {
    const llm = new ScriptedLlm([
      (request) => [
        toolCallEvent(request.requestId, call("c1", "format_text")),
        toolCallEvent(request.requestId, call("c2", "format_text")),
        doneEvent(request.requestId),
      ],
    ]);
    const tools = new RecordingExecutor([spec("format_text", "write")], async () => ({ ok: true }));
    const events = await collect(
      makeLoop(llm, tools, { budget: { maxToolCalls: 1 } }).run({ mode: "edit", messages: MESSAGES, signal: NO_ABORT }),
    );

    expect(tools.executed).toEqual(["format_text"]);
    expect(events.some((event) => event.type === "budget-exceeded")).toBe(true);
    expect(events.at(-1)).toEqual({ type: "done", finishReason: "budget" });
  });

  it("token 预算超限立即停止，不再发起工具调用", async () => {
    const llm = new ScriptedLlm([
      (request) => [
        { type: "usage", requestId: request.requestId, promptTokens: 80, completionTokens: 80 },
        toolCallEvent(request.requestId, call("c1", "format_text")),
        doneEvent(request.requestId),
      ],
    ]);
    const tools = new RecordingExecutor([spec("format_text", "write")]);
    const events = await collect(
      makeLoop(llm, tools, { budget: { maxTokens: 100 } }).run({ mode: "edit", messages: MESSAGES, signal: NO_ABORT }),
    );

    expect(tools.executed).toEqual([]);
    const exceeded = events.find((event) => event.type === "budget-exceeded");
    expect(exceeded).toMatchObject({ type: "budget-exceeded" });
    expect((exceeded as { reason: string }).reason).toContain("token");
    expect(events.at(-1)).toEqual({ type: "done", finishReason: "budget" });
  });

  it("时长超预算：发出 budget-exceeded", async () => {
    let current = 0;
    const llm = new ScriptedLlm([
      (request) => {
        current = 120_000;
        return [delta(request.requestId, "慢")];
      },
    ]);
    const events = await collect(
      makeLoop(llm, new RecordingExecutor([]), { budget: { maxDurationMs: 1000 }, now: () => new Date(current) }).run({
        mode: "ask",
        messages: MESSAGES,
        signal: NO_ABORT,
      }),
    );
    const exceeded = events.find((event) => event.type === "budget-exceeded");
    expect((exceeded as { reason: string }).reason).toContain("时长");
    expect(events.at(-1)).toEqual({ type: "done", finishReason: "budget" });
  });

  it("改动节点数超预算：发出 budget-exceeded", async () => {
    const llm = new ScriptedLlm([
      (request) => [toolCallEvent(request.requestId, call("c1", "format_text")), doneEvent(request.requestId)],
    ]);
    const tools = new RecordingExecutor([spec("format_text", "write")], async () => ({
      ok: true,
      changedNodes: ["a1", "a2", "a3"],
    }));
    const events = await collect(
      makeLoop(llm, tools, { budget: { maxChangedNodes: 2 } }).run({ mode: "edit", messages: MESSAGES, signal: NO_ABORT }),
    );
    const exceeded = events.find((event) => event.type === "budget-exceeded");
    expect((exceeded as { reason: string }).reason).toContain("改动节点");
    expect(events.at(-1)).toEqual({ type: "done", finishReason: "budget" });
  });
});

describe("AgentLoop 取消", () => {
  it("进入前已取消：不发起任何工具调用，以 cancelled 结束", async () => {
    const controller = new AbortController();
    controller.abort();
    const llm = new ScriptedLlm([]);
    const tools = new RecordingExecutor([spec("format_text", "write")]);
    const events = await collect(makeLoop(llm, tools).run({ mode: "edit", messages: MESSAGES, signal: controller.signal }));

    expect(events).toEqual([{ type: "done", finishReason: "cancelled" }]);
    expect(llm.requests).toHaveLength(0);
    expect(tools.executed).toEqual([]);
  });

  it("流中途取消：已收到的 tool-call 不再执行，以 cancelled 结束", async () => {
    const controller = new AbortController();
    // 手写 LLM：先吐出一个 tool-call，再取消，最后才结束流——模拟用户在模型
    // 返回工具调用与执行之间点了取消。
    const llm: LlmClient = {
      async *stream(request) {
        yield toolCallEvent(request.requestId, call("c1", "format_text"));
        controller.abort();
        yield doneEvent(request.requestId);
      },
    };
    const tools = new RecordingExecutor([spec("format_text", "write")]);
    const events = await collect(makeLoop(llm, tools).run({ mode: "edit", messages: MESSAGES, signal: controller.signal }));

    expect(tools.executed).toEqual([]);
    expect(events.at(-1)).toEqual({ type: "done", finishReason: "cancelled" });
  });

  it("第一个写工具后取消：第二个工具不再执行", async () => {
    const controller = new AbortController();
    const llm = new ScriptedLlm([
      (request) => [
        toolCallEvent(request.requestId, call("c1", "format_text")),
        toolCallEvent(request.requestId, call("c2", "format_text")),
        doneEvent(request.requestId),
      ],
    ]);
    const tools = new RecordingExecutor([spec("format_text", "write")], async () => {
      controller.abort();
      return { ok: true };
    });
    const events = await collect(makeLoop(llm, tools).run({ mode: "edit", messages: MESSAGES, signal: controller.signal }));

    expect(tools.executed).toEqual(["format_text"]);
    expect(events.at(-1)).toEqual({ type: "done", finishReason: "cancelled" });
  });
});

describe("AgentLoop 错误处理", () => {
  it("工具抛异常转成 ToolResult 错误，循环继续", async () => {
    const llm = new ScriptedLlm([
      (request) => [toolCallEvent(request.requestId, call("c1", "format_text")), doneEvent(request.requestId)],
      (request) => [delta(request.requestId, "已处理失败")],
    ]);
    const tools = new RecordingExecutor([spec("format_text", "write")], async () => {
      throw new Error("adapter down");
    });
    const events = await collect(makeLoop(llm, tools).run({ mode: "edit", messages: MESSAGES, signal: NO_ABORT }));
    const toolEnd = events.find((event) => event.type === "tool-end") as Extract<AgentEvent, { type: "tool-end" }>;
    expect(toolEnd.result.ok).toBe(false);
    expect(toolEnd.result.error?.message).toBe("adapter down");
    expect(events.at(-1)).toEqual({ type: "done", finishReason: "complete" });
  });

  it("不可重试的流错误直接以 error 结束", async () => {
    const llm = new ScriptedLlm([
      (request) => [
        { type: "error", requestId: request.requestId, code: "auth", message: "密钥无效", retryable: false },
      ],
    ]);
    const events = await collect(makeLoop(llm, new RecordingExecutor([])).run({ mode: "ask", messages: MESSAGES, signal: NO_ABORT }));
    expect(events[0]).toEqual({ type: "error", message: "密钥无效", retryable: false });
    expect(events.at(-1)).toEqual({ type: "done", finishReason: "error" });
  });

  it("可重试的流错误也以 error 结束（重试属于上层编排）", async () => {
    const llm = new ScriptedLlm([
      (request) => [{ type: "error", requestId: request.requestId, code: "rate", message: "限流", retryable: true }],
    ]);
    const events = await collect(makeLoop(llm, new RecordingExecutor([])).run({ mode: "ask", messages: MESSAGES, signal: NO_ABORT }));
    expect(events.at(-1)).toEqual({ type: "done", finishReason: "error" });
  });

  it("LLM 抛异常时转成可重试错误事件", async () => {
    const llm = new ScriptedLlm([
      () => {
        throw new Error("网络中断");
      },
    ]);
    const events = await collect(makeLoop(llm, new RecordingExecutor([])).run({ mode: "ask", messages: MESSAGES, signal: NO_ABORT }));
    expect(events[0]).toEqual({ type: "error", message: "网络中断", retryable: true });
    expect(events.at(-1)).toEqual({ type: "done", finishReason: "error" });
  });

  it("start 事件被忽略，不影响输出", async () => {
    const llm = new ScriptedLlm([
      (request) => [{ type: "start", requestId: request.requestId, model: "m" }, delta(request.requestId, "hi")],
    ]);
    const events = await collect(makeLoop(llm, new RecordingExecutor([])).run({ mode: "ask", messages: MESSAGES, signal: NO_ABORT }));
    expect(events).toEqual([{ type: "text", text: "hi" }, { type: "done", finishReason: "complete" }]);
  });
});
