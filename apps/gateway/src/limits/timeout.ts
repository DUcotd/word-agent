/**
 * 请求级超时与取消注册表。
 *
 * 为什么集中管理：取消信号必须由 /v1/chat 创建、由 /v1/chat/cancel 触发、由连接断开兜底，
 * 三处共享同一份 AbortController，否则会出现"取消成功但上游仍在跑"的泄漏。
 */

import { GatewayError } from "../errors.ts";

export interface ActiveRequest {
  requestId: string;
  controller: AbortController;
  startedAt: number;
  /** 取消原因；用于日志与 StreamEvent.error 的 message。 */
  cancelReason?: string;
  /**
   * 这一条注册的"代号"。
   *
   * 为什么需要：同一个 requestId 可以被重复注册（客户端重试、超时重发）。
   * 新请求会把旧请求 abort 掉并**顶替**它在表里的位置，但旧请求的
   * finally 随后仍会执行 `release(requestId)`——如果 release 只按 id 删，
   * 删掉的就是**新请求**的条目：新请求从此无法被取消，也永远不会被清理。
   *
   * 有了代号，release 只在"表里这条还是我自己"时才删。
   */
  token: number;
}

export interface CancelOutcome {
  found: boolean;
  reason?: string;
}

/** 正在执行的对话请求注册表。 */
export class RequestRegistry {
  private readonly active = new Map<string, ActiveRequest>();
  /** 单调递增的注册代号，用来区分"同 id 的不同次注册"。 */
  private nextToken = 1;

  /** 注册请求；同 id 重复注册会取消旧请求，避免客户端重试造成双份上游计费。 */
  register(requestId: string): ActiveRequest {
    const existing = this.active.get(requestId);
    if (existing) {
      existing.cancelReason = "superseded";
      existing.controller.abort(new Error("superseded"));
    }
    const entry: ActiveRequest = {
      requestId,
      controller: new AbortController(),
      startedAt: Date.now(),
      token: this.nextToken++,
    };
    this.active.set(requestId, entry);
    return entry;
  }

  /** 按 id 取消；未找到返回 found=false，让调用方返回 404 而不是假装成功。 */
  cancel(requestId: string, reason = "cancelled-by-client"): CancelOutcome {
    const entry = this.active.get(requestId);
    if (!entry) return { found: false };
    entry.cancelReason = reason;
    entry.controller.abort(new Error(reason));
    return { found: true, reason };
  }

  /**
   * 请求结束（成功/失败/取消）后清理；必须放在 finally。
   *
   * 传 entry 时只在"表里这条还是我自己"时才删——否则旧请求结束会把
   * 顶替它的新请求一起从取消表里抹掉。只传 id 时按 id 删除（兼容旧调用）。
   */
  release(requestId: string, entry?: ActiveRequest): void {
    if (entry) {
      const current = this.active.get(requestId);
      if (current && current.token !== entry.token) return;
    }
    this.active.delete(requestId);
  }

  /** 当前在途请求数，用于 /health 与测试断言。 */
  get size(): number {
    return this.active.size;
  }

  /** 是否仍在执行。 */
  has(requestId: string): boolean {
    return this.active.has(requestId);
  }

  /** 取消全部在途请求，进程退出时调用。 */
  cancelAll(reason = "gateway-shutdown"): void {
    for (const entry of this.active.values()) {
      entry.cancelReason = reason;
      entry.controller.abort(new Error(reason));
    }
    this.active.clear();
  }
}

/**
 * 给一个异步流程套上总超时。
 * 超时抛 GatewayError("RequestTimeout")，而不是让上游 Promise 永远挂着。
 */
export function withRequestTimeout<T>(work: (signal: AbortSignal) => Promise<T>, timeoutMs: number, signal: AbortSignal): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    if (signal.aborted) {
      reject(new GatewayError("Cancelled", "请求已取消"));
      return;
    }
    const timer = setTimeout(() => {
      cleanup();
      reject(new GatewayError("RequestTimeout", `请求超时（>${timeoutMs}ms）`, { retryable: true }));
    }, timeoutMs);
    timer.unref?.();
    const onAbort = (): void => {
      cleanup();
      reject(new GatewayError("Cancelled", "请求已取消"));
    };
    const cleanup = (): void => {
      clearTimeout(timer);
      signal.removeEventListener("abort", onAbort);
    };
    signal.addEventListener("abort", onAbort, { once: true });
    work(signal).then(
      (value) => {
        cleanup();
        resolve(value);
      },
      (error: unknown) => {
        cleanup();
        reject(error);
      },
    );
  });
}
