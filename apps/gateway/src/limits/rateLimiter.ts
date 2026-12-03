/**
 * 令牌桶限流。
 *
 * 为什么是令牌桶而不是固定窗口：加载项会在用户发消息时突发若干请求（先探测再对话），
 * 固定窗口会在窗口边界一次性放行 2 倍流量；令牌桶既允许突发又能限制持续速率。
 */

export interface RateLimitDecision {
  allowed: boolean;
  /** 建议的重试等待毫秒数；allowed=true 时为 0。 */
  retryAfterMs: number;
  /** 当前剩余令牌（向下取整），便于调试。 */
  remaining: number;
}

export interface TokenBucketOptions {
  capacity: number;
  refillPerSec: number;
  now?: () => number;
}

export class TokenBucket {
  private readonly capacity: number;
  private readonly refillPerSec: number;
  private readonly now: () => number;
  private tokens: number;
  private lastRefill: number;

  constructor(options: TokenBucketOptions) {
    this.capacity = Math.max(1, options.capacity);
    this.refillPerSec = Math.max(0.001, options.refillPerSec);
    this.now = options.now ?? (() => Date.now());
    this.tokens = this.capacity;
    this.lastRefill = this.now();
  }

  /** 尝试消费一个令牌；不阻塞、不排队。 */
  tryConsume(cost = 1): RateLimitDecision {
    const current = this.now();
    const elapsedSec = Math.max(0, (current - this.lastRefill) / 1000);
    this.lastRefill = current;
    this.tokens = Math.min(this.capacity, this.tokens + elapsedSec * this.refillPerSec);
    if (this.tokens >= cost) {
      this.tokens -= cost;
      return { allowed: true, retryAfterMs: 0, remaining: Math.floor(this.tokens) };
    }
    const deficit = cost - this.tokens;
    const retryAfterMs = Math.ceil((deficit / this.refillPerSec) * 1000);
    return { allowed: false, retryAfterMs, remaining: Math.floor(this.tokens) };
  }
}
