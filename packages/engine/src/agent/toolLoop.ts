/**
 * 工具调用循环：把"模型要调工具"变成"工具真的执行了，并把结果喂回模型"。
 *
 * 这是 ChatGPT for Word 式体验的核心：用户说一句话，模型可能连续调用多个工具
 * （先读文档、再定位、再改格式），每一步的结果都要回到对话里，直到模型给出最终答复。
 *
 * 安全边界（这是本文件最重要的部分）：
 * - **只读工具**在 ask/edit/agent 三种模式下都可直接执行，不需要确认；
 * - **写工具**在 edit 模式下不直接执行，而是收集成 EditPlan 交给用户批准；
 * - **写工具**在 agent 模式下若在已授权范围内则直接执行，越界同样转成计划待批准；
 * - 循环有硬上限，防止模型在两个工具之间来回打转把预算烧光。
 *
 * 内核化（M2）之后，工具执行本身不再由本文件静态 import：
 * 真正的 Office 适配器通过 ToolLoopDeps.execution 端口注入，
 * 上下文类型由调用方以泛型 Ctx 指定，运行时不依赖 React/Office.js。
 */

import {
  toolErr,
  type ChatMessage,
  type EditPlan,
  type ProtectedRegion,
  type ToolCall,
  type ToolResult,
  type ToolSpec,
} from "@word-agent/protocol";
import { buildEditPlan, hashPlan, isExecutableCall, parseToolArguments, type BuildPlanInput } from "../plan/planBuilder.js";
import { compactToolResult, type TruncationInfo } from "../context/contextBudget.js";
import type { InjectionScanResult } from "@word-agent/intel";
import { isPlanStillApproved } from "../plan/authorization.js";

export { isPlanStillApproved } from "../plan/authorization.js";

/** 循环运行模式。 */
export type LoopMode = "ask" | "edit" | "agent";

/**
 * 工具执行端口：由 addin 的薄包装注入真实的 executeTool / isMutatingTool。
 *
 * 泛型 Ctx 默认 unknown；addin 使用 ToolLoopDeps<ToolExecutionContext> 即可获得类型检查。
 */
export interface ToolExecutionPort<Ctx = unknown> {
  execute(tool: string, args: Record<string, unknown>, ctx: Ctx, spec: ToolSpec | undefined): Promise<ToolResult>;
  /** 该工具是否会修改文档；不能因为 spec 缺失就默认只读（失败关闭）。 */
  isMutating(tool: string, spec: ToolSpec | undefined): boolean;
}

/**
 * 工具循环自己生成、需要展示给用户的文案端口。
 *
 * 默认实现保留迁移前的中文文案（行为等价，i18n 接入留 M3）；
 * addin 可以传入基于 t() 的 Partial 覆盖，内核不新增用户文案。
 */
export interface ToolLoopMessages {
  /** 防御性拦截：ask 模式下模型仍冒险调用写工具。 */
  askWriteDenied(): string;
  /** 工具参数不可执行且没有更具体原因时的兜底。 */
  invalidArguments(): string;
  /** 生成计划时既没有模型文本也没有用户消息时的默认意图。 */
  defaultPlanIntent(): string;
  /** 轮数用尽时的提示（必须给出可执行的下一步）。 */
  budgetExhausted(maxRounds: number): string;
}

/** 默认文案：与迁移前 addin toolLoop 中的硬编码中文逐字一致。 */
export const DEFAULT_TOOL_LOOP_MESSAGES: ToolLoopMessages = {
  askWriteDenied: () => "问答模式不允许修改文档",
  invalidArguments: () => "参数不合法",
  defaultPlanIntent: () => "修改文档",
  budgetExhausted: (maxRounds) =>
    "已达到工具调用轮数上限（" + maxRounds + " 轮），任务还没做完。" +
    "可以直接说「继续」，我会接着往下做；如果是很大的任务，拆成几步分别交代会更稳。",
};

/** 一次工具调用的记录，直接对应 UI 的 Tool Trace 卡片。 */
export interface ToolCallRecord {
  callId: string;
  name: string;
  argumentsSummary: string;
  mutating: boolean;
  status: "pending" | "running" | "ok" | "error" | "planned";
  result?: ToolResult;
  durationMs?: number;
  /**
   * 结果被上下文预算裁剪的信息。
   *
   * UI 据此提示"结果被截断"——没有它，用户会以为"AI 只找到 40 处引用"，
   * 而实际是裁剪造成的。模型也能从 content 里的 _truncated 看到同样的事实。
   */
  truncated?: TruncationInfo;
  /**
   * 结果中检测到的提示注入尝试。
   *
   * 这是**给用户看的**，不是给模型看的（模型那份在 content 的 injectionWarning 里）。
   * 用户有权知道"我的文档里藏着一段让 AI 删库的文本"——
   * 那可能意味着文档来源不可信，而不仅仅是这次对话有风险。
   */
  injection?: InjectionScanResult;
}

/** 循环产出的事件。UI 逐条消费，不需要理解内部状态。 */
export type LoopEvent =
  | { type: "text"; text: string }
  | { type: "tool-start"; record: ToolCallRecord }
  | { type: "tool-end"; record: ToolCallRecord }
  | { type: "plan"; plan: EditPlan }
  | { type: "notice"; level: "info" | "warning"; message: string }
  | { type: "done"; finishReason: "complete" | "needs-approval" | "budget" | "cancelled" | "error"; error?: { code: string; message: string } };

/** 单轮流式响应的抽象。由 Gateway 客户端实现。 */
export interface StreamRoundResult {
  /** 本轮模型输出的文本增量（已累积）。 */
  text: string;
  /** 本轮模型请求调用的工具。 */
  toolCalls: ToolCall[];
  /** 结束原因。 */
  finishReason: string;
}

export interface ToolLoopDeps<Ctx = unknown> {
  /** 发起一轮对话并流式返回。调用方负责真正的 HTTP。 */
  streamRound(input: { messages: ChatMessage[]; tools: ToolSpec[] }): AsyncIterable<
    { type: "delta"; text: string } | { type: "round"; result: StreamRoundResult } | { type: "error"; message: string; code?: string }
  >;
  /** 工具上下文工厂：每轮重新取，保证版本号是最新的。 */
  makeContext(): Promise<Ctx>;
  /** 工具定义查找（全集：用于判定"这个工具是否存在"）。 */
  specs: Map<string, ToolSpec>;
  /** 工具执行与读写分类端口（addin 注入 executeTool / isMutatingTool）。 */
  execution: ToolExecutionPort<Ctx>;
  /**
   * 本轮真正暴露给模型的工具（已按模式与能力过滤）。
   *
   * 为什么与 specs 分开：specs 要保留全集，否则 executePlan 回放旧计划时
   * 会因为"找不到 spec"而拒绝执行一个本来合法的操作；
   * 而暴露列表必须收缩，否则模型会去调这台机器上根本不可能成功的工具。
   * 不传时退化为"按模式过滤 specs"，保持既有调用方（含单测）的行为不变。
   */
  exposedTools?: ToolSpec[];
  /** 计划构建所需的文档身份。 */
  planIdentity(): Promise<{ documentId: string; baseVersion: string; expectedCurrentVersion: string }>;
  /**
   * 本次计划要保护的区域（参考文献区、目录等）。
   *
   * 为什么由 deps 提供而不是在 buildEditPlan 里算：
   * 保护区域来自**当前文档的实际结构**（参考文献区在第几段），
   * 而 toolLoop 是纯逻辑、不碰 Word 对象模型。
   * 不传时计划里 protectedRegions 为空——那时策略引擎第 6 步不会触发，
   * 用户看到的"保护区域：无"也就是真的没有保护。
   */
  protectedRegions?(): Promise<ProtectedRegion[]>;
  /** Agent 模式下判断某次写调用是否在授权范围内。 */
  isWithinScope?(call: ToolCall): boolean;
  /**
   * Agent 模式直接执行前的最后一道策略检查。
   *
   * 为什么必须单独有它：isWithinScope 只看"工具白名单 + 风险上限 + 操作预算"，
   * 那是**范围**判定，不是**安全**判定。它不知道参考文献区在第几段，
   * 也不知道文档版本有没有变。
   *
   * 结果是：自主模式下直接执行的写操作完全绕过了 PolicyEngine 的
   * 保护区域与版本闸门——而 Edit 模式（走 executePlan）是有的。
   * 同一条写操作，换个模式就少了一层检查，这正是最危险的形态。
   *
   * 返回 true 表示放行；返回字符串表示拒绝理由（直接展示给用户）。
   */
  guardDirectWrite?(call: ToolCall): Promise<true | string>;
  /** 最大工具轮数，默认 64（不再用 8 轮卡住长任务）。 */
  maxRounds?: number;
  /** 取消信号。 */
  signal?: AbortSignal;
  /** 可选文案覆盖（未提供的键沿用 DEFAULT_TOOL_LOOP_MESSAGES）。 */
  messages?: Partial<ToolLoopMessages>;
}

/** 参数摘要：UI 里只显示关键信息，避免长 JSON 撑爆侧栏。 */
export function summarizeArguments(raw: string, maxLength = 60): string {
  const args = parseToolArguments(raw);
  const entries = Object.entries(args).slice(0, 3);
  const rendered = entries.map(([k, v]) => {
    const text = typeof v === "string" ? v : JSON.stringify(v);
    const trimmed = text.length > 24 ? text.slice(0, 24) + "…" : text;
    return k + "=" + trimmed;
  });
  const joined = rendered.join(", ");
  return joined.length > maxLength ? joined.slice(0, maxLength) + "…" : joined;
}

/**
 * 运行工具循环。
 *
 * 返回 AsyncIterable 而不是 Promise：UI 需要在每个工具开始/结束时立刻更新，
 * 等整个循环结束再渲染会让用户以为卡住了。
 */
export async function* runToolLoop<Ctx = unknown>(
  input: { messages: ChatMessage[]; mode: LoopMode },
  deps: ToolLoopDeps<Ctx>,
): AsyncGenerator<LoopEvent, void, undefined> {
  const maxRounds = deps.maxRounds ?? 64;
  const messages: ChatMessage[] = [...input.messages];
  const plannedCalls: ToolCall[] = [];
  let planIntent = "";
  const text: ToolLoopMessages = { ...DEFAULT_TOOL_LOOP_MESSAGES, ...(deps.messages ?? {}) };

  for (let round = 0; round < maxRounds; round += 1) {
    if (deps.signal?.aborted) {
      yield { type: "done", finishReason: "cancelled" };
      return;
    }

    const tools =
      deps.exposedTools !== undefined
        ? deps.exposedTools
        : [...deps.specs.values()].filter((spec) => {
            if (spec.sideEffect === "read") return true;
            return input.mode !== "ask";
          });

    let roundResult: StreamRoundResult | null = null;
    let streamError: { code: string; message: string } | null = null;

    for await (const event of deps.streamRound({ messages, tools })) {
      if (event.type === "delta") {
        yield { type: "text", text: event.text };
      } else if (event.type === "error") {
        streamError = { code: event.code ?? "ModelError", message: event.message };
      } else if (event.type === "round") {
        roundResult = event.result;
      }
    }

    if (deps.signal?.aborted || roundResult?.finishReason === "cancelled") {
      yield { type: "done", finishReason: "cancelled" };
      return;
    }

    if (streamError) {
      yield { type: "notice", level: "warning", message: streamError.message };
      yield { type: "done", finishReason: "error", error: streamError };
      return;
    }

    if (!roundResult) {
      yield { type: "done", finishReason: "error" };
      return;
    }

    // 模型没有要求调用工具 → 这一轮就是最终答复。
    if (roundResult.toolCalls.length === 0) {
      yield { type: "done", finishReason: "complete" };
      return;
    }

    // 记录助手的工具调用意图，供下一轮上下文使用。
    messages.push({
      role: "assistant",
      content: roundResult.text,
      toolCalls: roundResult.toolCalls,
    });

    const ctx = await deps.makeContext();

    for (const call of roundResult.toolCalls) {
      const spec = deps.specs.get(call.name);
      const mutating = deps.execution.isMutating(call.name, spec);
      const record: ToolCallRecord = {
        callId: call.id,
        name: call.name,
        argumentsSummary: summarizeArguments(call.arguments),
        mutating,
        status: "pending",
      };

      // 1) 参数不可执行：直接告诉模型，不要让它以为成功。
      const executable = isExecutableCall(call, deps.specs);
      if (!executable.ok) {
        record.status = "error";
        record.result = toolErr("SchemaValidation", executable.reason ?? text.invalidArguments());
        yield { type: "tool-end", record };
        messages.push({
          role: "tool",
          toolCallId: call.id,
          name: call.name,
          content: compactToolResult({ ok: false, error: record.result.error }).content,
        });
        continue;
      }

      // 2) 只读：直接执行。
      if (!mutating) {
        record.status = "running";
        yield { type: "tool-start", record };
        const started = Date.now();
        const result = await deps.execution.execute(call.name, parseToolArguments(call.arguments), ctx, spec);
        record.durationMs = Date.now() - started;
        record.result = result;
        record.status = result.ok ? "ok" : "error";

        /*
         * 先裁剪再 yield：UI 要在"工具结束"那一刻就知道结果被截断了，
         * 否则用户看到 40 条搜索结果会以为文档里真的只有 40 处。
         */
        const compacted = compactToolResult(result);
        if (compacted.truncation.truncated) record.truncated = compacted.truncation;
        if (compacted.injection.findings.length > 0) record.injection = compacted.injection;
        yield { type: "tool-end", record };

        messages.push({
          role: "tool",
          toolCallId: call.id,
          name: call.name,
          content: compacted.content,
        });
        continue;
      }

      // 3) 写操作。
      //    ask 模式：根本不该出现写工具（上面已过滤），防御性拒绝。
      if (input.mode === "ask") {
        record.status = "error";
        record.result = toolErr("PolicyDenied", text.askWriteDenied());
        yield { type: "tool-end", record };
        messages.push({
          role: "tool",
          toolCallId: call.id,
          name: call.name,
          content: compactToolResult({ ok: false, error: record.result.error }).content,
        });
        continue;
      }

      //    agent 模式且在授权范围内：直接执行。
      const inScope = input.mode === "agent" && (deps.isWithinScope?.(call) ?? false);
      if (inScope) {
        /*
         * 范围通过 ≠ 安全检查通过。
         *
         * 这里补的是 PolicyEngine 的保护区域与版本闸门——
         * Edit 模式走 executePlan 时本来就有，自主模式却漏了。
         */
        if (deps.guardDirectWrite) {
          const guard = await deps.guardDirectWrite(call);
          if (guard !== true) {
            record.status = "error";
            record.result = toolErr("PolicyDenied", guard);
            yield { type: "tool-end", record };
            messages.push({
              role: "tool",
              toolCallId: call.id,
              name: call.name,
              content: compactToolResult({ ok: false, error: record.result.error }).content,
            });
            continue;
          }
        }

        record.status = "running";
        yield { type: "tool-start", record };
        const started = Date.now();
        const result = await deps.execution.execute(call.name, parseToolArguments(call.arguments), ctx, spec);
        record.durationMs = Date.now() - started;
        record.result = result;
        record.status = result.ok ? "ok" : "error";

        /*
         * 先裁剪再 yield：UI 要在"工具结束"那一刻就知道结果被截断了，
         * 否则用户看到 40 条搜索结果会以为文档里真的只有 40 处。
         */
        const compacted = compactToolResult(result);
        if (compacted.truncation.truncated) record.truncated = compacted.truncation;
        if (compacted.injection.findings.length > 0) record.injection = compacted.injection;
        yield { type: "tool-end", record };

        messages.push({
          role: "tool",
          toolCallId: call.id,
          name: call.name,
          content: compacted.content,
        });
        continue;
      }

      //    edit 模式（或 agent 越界）：收集成计划，等用户批准。
      record.status = "planned";
      yield { type: "tool-end", record };
      plannedCalls.push(call);
      planIntent = planIntent || roundResult.text.trim();
    }

    // 有写操作被拦下 → 生成本轮的 EditPlan 并结束，等用户决定。
    if (plannedCalls.length > 0) {
      const identity = await deps.planIdentity();
      /*
       * 保护区域必须在**生成计划时**就填进去，而不是等执行时才查。
       *
       * 用户在计划卡片上看到"保护区域：参考文献区"才会放心点批准；
       * 如果卡片写"无"、执行时却按参考文献区拒绝，用户会觉得系统在乱拦。
       * 反过来（卡片写了、执行时不查）更糟——承诺了保护却什么都没做。
       */
      let protectedRegions: ProtectedRegion[] = [];
      /*
       * 扫描失败不阻断计划生成，但**必须让用户知道**"我们没能确认保护区"。
       * 否则计划卡片会显示「保护区域：无」——用户以为这份文档没有需要保护的区域，
       * 于是放心批准，而实际是"不知道"。
       */
      let protectedRegionsKnown = true;
      if (deps.protectedRegions) {
        try {
          protectedRegions = await deps.protectedRegions();
        } catch {
          protectedRegions = [];
          protectedRegionsKnown = false;
        }
      } else {
        // 没有提供扫描函数 = 这一层根本没做，同样不能声称"没有保护区"。
        protectedRegionsKnown = false;
      }
      const planInput: BuildPlanInput = {
        ...identity,
        intent: planIntent || input.messages[input.messages.length - 1]?.content?.toString() || text.defaultPlanIntent(),
        calls: plannedCalls,
        specs: deps.specs,
        protectedRegions,
        protectedRegionsKnown,
      };
      const plan = buildEditPlan(planInput);
      yield { type: "plan", plan };
      yield { type: "done", finishReason: "needs-approval" };
      return;
    }
  }

  /*
   * 轮数用尽：明确告诉用户，而不是静默停止。
   *
   * 只说"任务未完成"是不够的——用户不知道下一步该做什么，
   * 大概率会以为工具坏了。所以要给出可执行的下一步。
   */
  yield {
    type: "notice",
    level: "warning",
    message: text.budgetExhausted(maxRounds),
  };
  yield { type: "done", finishReason: "budget" };
}
