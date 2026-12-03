/**
 * Agent Loop：多轮 Function Calling 的驱动器。
 *
 * 关键约束来自计划 4.2.1 / 4.2.2：
 * - 写工具串行、只读工具可并行——并行写操作会让事务与版本校验失去意义；
 * - 预算四维（轮数 / token / 时长 / 改动节点数）任一超限立即停止；
 * - 取消后不得再发起新的工具调用（已提交给 Word 的操作由事务状态机接管）。
 *
 * 这里刻意不做任何“智能重试”：错误语义由 ToolResult 承载，重试策略属于上层编排。
 */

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

export interface LlmClient {
  stream(request: ChatRequest, signal: AbortSignal): AsyncIterable<StreamEvent>;
}

export interface ToolExecutor {
  execute(call: ToolCall, signal: AbortSignal): Promise<ToolResult>;
  listTools(mode: RunMode): ToolSpec[];
}

export type RunMode = "ask" | "edit" | "agent";

export interface AgentLoopDeps {
  llm: LlmClient;
  tools: ToolExecutor;
  budget: TaskBudget;
  now?: () => Date;
  idFactory?: () => string;
  /** 以下为可选扩展：ChatRequest 需要供应商与模型标识，缺省时用占位值。 */
  providerId?: string;
  model?: string;
  temperature?: number;
  maxTokens?: number;
}

export type AgentEvent =
  | { type: "text"; text: string }
  | { type: "tool-start"; call: ToolCall }
  | { type: "tool-end"; call: ToolCall; result: ToolResult }
  | { type: "plan-proposed"; plan: EditPlan }
  | { type: "budget-exceeded"; reason: string }
  | { type: "error"; message: string; retryable: boolean }
  | { type: "done"; finishReason: "complete" | "cancelled" | "budget" | "error" };

export interface AgentRunInput {
  mode: RunMode;
  messages: ChatMessage[];
  signal: AbortSignal;
  plan?: EditPlan;
}

interface BudgetUsage {
  toolCalls: number;
  tokens: number;
  changedNodes: number;
}

/** 预算检查结果：超限时返回人类可读原因，供 budget-exceeded 事件使用。 */
interface BudgetViolation {
  reason: string;
}

export class AgentLoop {
  private readonly deps: AgentLoopDeps;
  private readonly now: () => Date;
  private readonly idFactory: () => string;

  constructor(deps: AgentLoopDeps) {
    this.deps = deps;
    this.now = deps.now ?? (() => new Date());
    this.idFactory = deps.idFactory ?? (() => `req_${Math.random().toString(36).slice(2, 10)}`);
  }

  /**
   * 执行一次任务。
   *
   * 返回 AsyncIterable 而不是 Promise：UI 需要逐 token 渲染、逐工具刷新 Trace，
   * 一次性返回会让首字延迟等于整个任务时长。
   */
  async *run(input: AgentRunInput): AsyncIterable<AgentEvent> {
    const { mode, signal, plan } = input;
    const startedAt = this.now().getTime();
    const usage: BudgetUsage = { toolCalls: 0, tokens: 0, changedNodes: 0 };
    const messages: ChatMessage[] = [...input.messages];

    if (plan) {
      // 计划先于任何工具调用暴露给 UI：用户必须在写入前看到要改什么。
      yield { type: "plan-proposed", plan };
    }

    const tools = this.deps.tools.listTools(mode);

    while (true) {
      if (signal.aborted) {
        yield { type: "done", finishReason: "cancelled" };
        return;
      }

      const violation = this.checkBudget(usage, startedAt);
      if (violation) {
        yield { type: "budget-exceeded", reason: violation.reason };
        yield { type: "done", finishReason: "budget" };
        return;
      }

      const request: ChatRequest = {
        requestId: this.idFactory(),
        providerId: this.deps.providerId ?? "unspecified",
        model: this.deps.model ?? "unspecified",
        messages: [...messages],
        tools: tools.map((tool) => ({
          name: tool.name,
          description: tool.description,
          parameters: tool.inputSchema,
        })),
        stream: true,
      };
      if (this.deps.temperature !== undefined) request.temperature = this.deps.temperature;
      if (this.deps.maxTokens !== undefined) request.maxTokens = this.deps.maxTokens;

      const pendingCalls: ToolCall[] = [];
      let assistantText = "";
      let streamFailed = false;

      try {
        for await (const event of this.deps.llm.stream(request, signal)) {
          if (signal.aborted) {
            yield { type: "done", finishReason: "cancelled" };
            return;
          }
          switch (event.type) {
            case "delta":
              assistantText += event.text;
              yield { type: "text", text: event.text };
              break;
            case "tool-call":
              pendingCalls.push(event.call);
              break;
            case "usage":
              usage.tokens += event.promptTokens + event.completionTokens;
              break;
            case "error":
              yield { type: "error", message: event.message, retryable: event.retryable };
              if (!event.retryable) {
                yield { type: "done", finishReason: "error" };
                return;
              }
              streamFailed = true;
              break;
            case "done":
            case "start":
            default:
              break;
          }
          if (streamFailed) break;
        }
      } catch (error) {
        if (signal.aborted) {
          yield { type: "done", finishReason: "cancelled" };
          return;
        }
        yield { type: "error", message: errorMessage(error), retryable: true };
        yield { type: "done", finishReason: "error" };
        return;
      }

      if (streamFailed) {
        yield { type: "done", finishReason: "error" };
        return;
      }

      // 流结束后立刻复查预算：模型可能一轮就把 token 预算烧完，
      // 继续执行工具只会白跑一批写操作。
      const streamViolation = this.checkBudget(usage, startedAt);
      if (streamViolation) {
        yield { type: "budget-exceeded", reason: streamViolation.reason };
        yield { type: "done", finishReason: "budget" };
        return;
      }

      if (assistantText.length > 0) {
        messages.push({ role: "assistant", content: assistantText, toolCalls: pendingCalls });
      }

      if (pendingCalls.length === 0) {
        yield { type: "done", finishReason: "complete" };
        return;
      }

      const byId = new Map(tools.map((tool) => [tool.name, tool]));
      let aborted = false;

      for (const batch of groupByParallelism(pendingCalls, byId)) {
        if (signal.aborted) {
          aborted = true;
          break;
        }
        if (batch.parallel) {
          // 只读工具并行：读取不改变文档状态，并行能把往返次数从 N 降到 1。
          for (const call of batch.calls) yield { type: "tool-start", call };
          let exhausted = false;
          const results = await Promise.all(
            batch.calls.map(async (call) => {
              if (usage.toolCalls >= this.deps.budget.maxToolCalls) {
                return { call, result: null as ToolResult | null };
              }
              usage.toolCalls += 1;
              return { call, result: await this.executeSafely(call, signal) };
            }),
          );
          for (const { call, result } of results) {
            if (!result) {
              exhausted = true;
              continue;
            }
            yield { type: "tool-end", call, result };
            this.applyUsage(usage, result);
            messages.push(toolMessage(call, result));
          }
          if (exhausted) {
            yield { type: "budget-exceeded", reason: `工具调用数已达预算上限 ${this.deps.budget.maxToolCalls}` };
            yield { type: "done", finishReason: "budget" };
            return;
          }
        } else {
          for (const call of batch.calls) {
            if (signal.aborted) {
              aborted = true;
              break;
            }
            if (usage.toolCalls >= this.deps.budget.maxToolCalls) {
              yield { type: "budget-exceeded", reason: `工具调用数已达预算上限 ${this.deps.budget.maxToolCalls}` };
              yield { type: "done", finishReason: "budget" };
              return;
            }
            yield { type: "tool-start", call };
            usage.toolCalls += 1;
            const result = await this.executeSafely(call, signal);
            yield { type: "tool-end", call, result };
            this.applyUsage(usage, result);
            messages.push(toolMessage(call, result));
          }
          if (aborted) break;
        }

        const afterBatch = this.checkBudget(usage, startedAt);
        if (afterBatch) {
          yield { type: "budget-exceeded", reason: afterBatch.reason };
          yield { type: "done", finishReason: "budget" };
          return;
        }
      }

      if (aborted || signal.aborted) {
        yield { type: "done", finishReason: "cancelled" };
        return;
      }
    }
  }

  private checkBudget(usage: BudgetUsage, startedAt: number): BudgetViolation | null {
    const budget: TaskBudget = this.deps.budget;
    if (usage.toolCalls > budget.maxToolCalls) {
      return { reason: `工具调用数 ${usage.toolCalls} 超过预算 ${budget.maxToolCalls}` };
    }
    if (usage.tokens > budget.maxTokens) {
      return { reason: `token 用量 ${usage.tokens} 超过预算 ${budget.maxTokens}` };
    }
    const elapsed = this.now().getTime() - startedAt;
    if (elapsed > budget.maxDurationMs) {
      return { reason: `执行时长 ${elapsed}ms 超过预算 ${budget.maxDurationMs}ms` };
    }
    if (usage.changedNodes > budget.maxChangedNodes) {
      return { reason: `改动节点数 ${usage.changedNodes} 超过预算 ${budget.maxChangedNodes}` };
    }
    return null;
  }

  private applyUsage(usage: BudgetUsage, result: ToolResult): void {
    usage.changedNodes += result.changedNodes?.length ?? 0;
  }

  /** 工具异常不能炸掉整个循环：转成 ToolResult 让模型看到失败并自行调整。 */
  private async executeSafely(call: ToolCall, signal: AbortSignal): Promise<ToolResult> {
    try {
      return await this.deps.tools.execute(call, signal);
    } catch (error) {
      return {
        ok: false,
        error: {
          code: signal.aborted ? "Cancelled" : "Internal",
          message: errorMessage(error),
          retryable: false,
        },
      };
    }
  }
}

interface ToolBatch {
  parallel: boolean;
  calls: ToolCall[];
}

/**
 * 把一轮内的调用切成“可并行段”和“必须串行段”。
 *
 * 只把**连续**的只读调用合并成并行段：读取顺序在语义上可能相互依赖
 * （例如先读大纲再读某一节），跨过写操作并行会破坏这个顺序。
 */
export function groupByParallelism(calls: ToolCall[], byName: Map<string, ToolSpec>): ToolBatch[] {
  const batches: ToolBatch[] = [];
  let currentReads: ToolCall[] = [];

  const flush = (): void => {
    if (currentReads.length > 0) {
      batches.push({ parallel: true, calls: currentReads });
      currentReads = [];
    }
  };

  for (const call of calls) {
    const spec = byName.get(call.name);
    const isRead = spec ? spec.sideEffect === "read" : false; // 未知工具按写工具处理（失败关闭）
    if (isRead) {
      currentReads.push(call);
      continue;
    }
    flush();
    batches.push({ parallel: false, calls: [call] });
  }
  flush();
  return batches;
}

function toolMessage(call: ToolCall, result: ToolResult): ChatMessage {
  return {
    role: "tool",
    name: call.name,
    toolCallId: call.id,
    content: JSON.stringify({ ok: result.ok, data: result.data, error: result.error, warnings: result.warnings }),
  };
}

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}
