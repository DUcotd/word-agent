/**
 * 真实 Word 宿主适配器：通过本地 HTTP 调用侧载的诊断/测试加载项执行用例。
 *
 * 为什么不用 mock 兜底：benchmark 的价值全在"真机结果"。宿主不存在时唯一诚实的结论是
 * skipped: "no-word-host"——把它变成"通过"会让报告彻底失去意义（计划 8.6）。
 *
 * 宿主协议（由 apps/addin 诊断页实现，Phase 0 起）：
 *   GET  {base}/health          → { ok: true, wordVersion?: string }
 *   POST {base}/bench/run       → { passed, observed, baseline, toolCalls?, ... }
 */

import type {
  CaseDefinition,
  CaseOutcome,
  RunContext,
  TargetAdapter,
  TargetAvailability,
} from "../types.ts";

export interface WordHostAdapterOptions {
  /** 宿主根地址，例如 http://127.0.0.1:5199；缺省读 WAI_BENCH_HOST_URL。 */
  baseUrl?: string;
  /** 宿主鉴权 token；缺省读 WAI_BENCH_HOST_TOKEN。 */
  token?: string;
  fetchImpl?: typeof fetch;
  /** 健康检查超时；宿主卡住时不能拖死整个 runner。 */
  healthTimeoutMs?: number;
}

export class WordHostAdapter implements TargetAdapter {
  readonly name = "word-host";
  private readonly baseUrl: string | null;
  private readonly token: string | null;
  private readonly fetchImpl: typeof fetch;
  private readonly healthTimeoutMs: number;

  constructor(options: WordHostAdapterOptions = {}) {
    this.baseUrl = (options.baseUrl ?? process.env.WAI_BENCH_HOST_URL ?? "").replace(/\/+$/, "") || null;
    this.token = options.token ?? process.env.WAI_BENCH_HOST_TOKEN ?? null;
    this.fetchImpl = options.fetchImpl ?? fetch;
    this.healthTimeoutMs = options.healthTimeoutMs ?? 5_000;
  }

  /** 探测宿主是否真的可用；任何失败都返回 no-word-host，而不是让用例逐个失败。 */
  async availability(): Promise<TargetAvailability> {
    if (!this.baseUrl) {
      return {
        available: false,
        code: "no-word-host",
        reason:
          "未配置 Word 宿主（环境变量 WAI_BENCH_HOST_URL 为空）。benchmark 需要真实 Word 中运行的加载项，当前环境无法执行用例。",
      };
    }
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(new Error("health-timeout")), this.healthTimeoutMs);
    timer.unref?.();
    try {
      const response = await this.fetchImpl(`${this.baseUrl}/health`, {
        method: "GET",
        headers: this.headers(),
        signal: controller.signal,
      });
      if (!response.ok) {
        return {
          available: false,
          code: "no-word-host",
          reason: `宿主健康检查返回 HTTP ${response.status}`,
        };
      }
      const body = (await response.json()) as { ok?: boolean };
      if (body.ok !== true) {
        return { available: false, code: "no-word-host", reason: "宿主健康检查未返回 ok=true" };
      }
      return { available: true };
    } catch (error) {
      return {
        available: false,
        code: "no-word-host",
        reason: `无法连接 Word 宿主：${(error as Error).message}`,
      };
    } finally {
      clearTimeout(timer);
    }
  }

  /** 在真实宿主中执行单个用例。宿主返回的 passed/observed 原样采用，不做任何"补正"。 */
  async run(definition: CaseDefinition, context: RunContext): Promise<CaseOutcome> {
    if (!this.baseUrl) {
      throw Object.assign(new Error("未配置 Word 宿主"), { code: "CapabilityMissing" });
    }
    const response = await this.fetchImpl(`${this.baseUrl}/bench/run`, {
      method: "POST",
      headers: { ...this.headers(), "content-type": "application/json" },
      body: JSON.stringify({
        case: definition,
        documentPath: context.documentPath,
        timeoutMs: context.timeoutMs,
      }),
      signal: context.signal,
    });
    if (!response.ok) {
      const text = await response.text().catch(() => "");
      throw Object.assign(new Error(`宿主执行失败（HTTP ${response.status}）：${text.slice(0, 200)}`), {
        code: "AdapterError",
      });
    }
    const body = (await response.json()) as Partial<CaseOutcome>;
    return {
      passed: body.passed === true,
      observed: body.observed ?? {},
      baseline: body.baseline ?? {},
      ...(body.errorCode ? { errorCode: body.errorCode } : {}),
      ...(body.errorMessage ? { errorMessage: body.errorMessage } : {}),
      ...(typeof body.toolCalls === "number" ? { toolCalls: body.toolCalls } : {}),
      ...(typeof body.humanInterventions === "number" ? { humanInterventions: body.humanInterventions } : {}),
      ...(body.verification ? { verification: body.verification } : {}),
      ...(body.notes ? { notes: body.notes } : {}),
    };
  }

  private headers(): Record<string, string> {
    const headers: Record<string, string> = { accept: "application/json" };
    if (this.token) headers["x-wai-token"] = this.token;
    return headers;
  }
}
