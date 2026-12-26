/**
 * 把 Gateway 的流式事件聚合成"一轮"结果，供工具循环消费。
 *
 * 为什么需要这层聚合：Gateway 是按 delta 粒度推事件的（text 增量、tool-call 增量），
 * 而工具循环关心的是"这一轮模型说了什么、要调哪些工具"。把聚合放在这里，
 * 循环本身就能保持简单的同步语义，也便于单测。
 *
 * 工具调用的 arguments 是**分片到达**的（OpenAI 兼容协议如此），
 * 必须按 index 拼接而不是整段替换，否则会得到一堆残缺的 JSON。
 */

import type { StreamEvent, ToolCall } from "@word-agent/protocol";
import type { StreamRoundResult } from "../agent/toolLoop.js";

/** 按 index 累积中的工具调用。 */
interface PendingCall {
  id: string;
  name: string;
  argumentChunks: string[];
}

/** 一轮对话的聚合器。 */
export class RoundAggregator {
  private text = "";
  private readonly pending = new Map<number, PendingCall>();
  private finishReason = "stop";

  /**
   * 消费一个流事件。
   *
   * tool-call 事件里 `call.arguments` 是增量片段；index 从 id 无法可靠推断，
   * 因此按出现顺序编号——OpenAI 兼容实现保证同一轮内 index 递增且稳定。
   */
  accept(event: StreamEvent): void {
    if (event.type === "delta") {
      this.text += event.text;
      return;
    }
    if (event.type === "tool-call") {
      const index = this.resolveIndex(event.call);
      const existing = this.pending.get(index);
      if (!existing) {
        this.pending.set(index, {
          id: event.call.id,
          name: event.call.name,
          argumentChunks: [event.call.arguments],
        });
      } else {
        // id/name 可能在后续分片里重复出现，以首个非空值为准。
        if (!existing.id && event.call.id) existing.id = event.call.id;
        if (!existing.name && event.call.name) existing.name = event.call.name;
        if (event.call.arguments) existing.argumentChunks.push(event.call.arguments);
      }
      return;
    }
    if (event.type === "done") {
      this.finishReason = event.finishReason;
    }
  }

  /** 同名同 id 的重复分片归到同一个 index；新 id 分配下一个序号。 */
  private resolveIndex(call: ToolCall): number {
    for (const [index, pending] of this.pending) {
      if (pending.id === call.id && call.id) return index;
    }
    if (this.pending.size === 0) return 0;
    // 有 id 但没见过 → 新调用；无 id 则归到最后一次调用（分片续传）。
    if (!call.id) {
      return Math.max(...this.pending.keys());
    }
    return Math.max(...this.pending.keys()) + 1;
  }

  /** 产出本轮结果。arguments 已拼接完成。 */
  finish(): StreamRoundResult {
    const toolCalls: ToolCall[] = [...this.pending.entries()]
      .sort(([a], [b]) => a - b)
      .map(([, pending]) => ({
        id: pending.id || `call_${Math.random().toString(36).slice(2, 8)}`,
        name: pending.name,
        arguments: pending.argumentChunks.join(""),
      }))
      .filter((call) => call.name.length > 0);

    return {
      text: this.text,
      toolCalls,
      finishReason: this.finishReason,
    };
  }

  /** 已累积的文本，供 UI 在流式过程中增量渲染。 */
  get accumulatedText(): string {
    return this.text;
  }
}

/** 把工具定义转成 Gateway 需要的 tools 数组。 */
export function toGatewayTools(
  specs: Array<{ name: string; description: string; inputSchema: unknown }>,
): Array<{ name: string; description: string; parameters: unknown }> {
  return specs.map((spec) => ({
    name: spec.name,
    description: spec.description,
    parameters: spec.inputSchema,
  }));
}
