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
}

export interface CancelOutcome {
  found: boolean;
  reason?: string;
}

/** 正在执行的对话请求注册表。 */
export class RequestRegistry {
  private readonly active = new Map<string, ActiveRequest>();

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

  /** 请求结束（成功/失败/取消）后清理；必须放在 finally。 */
  release(requestId: string): void {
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
