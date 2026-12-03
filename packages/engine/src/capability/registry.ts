/**
 * 能力注册表：所有“能不能用”的结论都必须来自运行时探测。
 *
 * 设计要点（计划 4.3.1）：
 * - 未注册的能力不会出现在矩阵里，未探测过的能力一律视为不可用（失败关闭）；
 * - 探测必须并发，否则一个慢 API 会拖慢整个诊断页；
 * - 单项探测抛异常不能中断整轮探测，否则一个不稳定 API 会掩盖其他能力的真实状态。
 */

import type { CapabilityId, CapabilityMatrix, CapabilityRecord, HostDiagnostics } from "@word-agent/protocol";

/** 单个能力的探测函数：返回结论而不是抛异常，异常也会被注册表兜住。 */
export type CapabilityProber = () => Promise<{ status: CapabilityRecord["status"]; detail?: string; error?: string }>;

/** 未显式指定探测脚本版本时的默认值，用于跨版本比较诊断报告。 */
const DEFAULT_PROBE_VERSION = "0.1.0";

interface Registration {
  readonly prober: CapabilityProber;
  readonly source: CapabilityRecord["source"];
}

export interface CapabilityRegistryOptions {
  /** 探测脚本版本，写入 CapabilityMatrix.probeVersion。 */
  probeVersion?: string;
}

export class CapabilityRegistry {
  private readonly registrations = new Map<CapabilityId, Registration>();
  private readonly probeVersion: string;

  constructor(opts?: CapabilityRegistryOptions) {
    this.probeVersion = opts?.probeVersion ?? DEFAULT_PROBE_VERSION;
  }

  /**
   * 注册一个能力的探测方式。
   *
   * 重复注册同一能力时后注册者生效：允许诊断页在“要求集声明探测”之后
   * 用“实际调用探测”覆盖，从而得到更强的结论。
   */
  register(id: CapabilityId, prober: CapabilityProber, source: CapabilityRecord["source"] = "runtime-probe"): void {
    this.registrations.set(id, { prober, source });
  }

  /** 已注册的能力 ID（按注册顺序），用于诊断页展示“尚未探测”的缺口。 */
  registeredIds(): CapabilityId[] {
    return [...this.registrations.keys()];
  }

  /**
   * 并发探测所有已注册能力。
   *
   * 用 allSettled 语义而非 all：单个探测抛异常只会让该项变成 unavailable，
   * 其余能力仍然得到真实结论。这对 Phase 0 的能力矩阵至关重要。
   */
  async probeAll(host: HostDiagnostics): Promise<CapabilityMatrix> {
    const entries = [...this.registrations.entries()];
    const records = await Promise.all(entries.map(async ([id, registration]) => this.probeOne(id, registration)));
    const capabilities: Record<string, CapabilityRecord> = {};
    for (const record of records) capabilities[record.id] = record;
    return {
      host,
      capabilities,
      probedAt: new Date().toISOString(),
      probeVersion: this.probeVersion,
    };
  }

  /** 未探测过、或探测结论不是 available 的能力一律返回 false。 */
  isAvailable(matrix: CapabilityMatrix, id: CapabilityId): boolean {
    return matrix.capabilities[id]?.status === "available";
  }

  /** 按 requires 过滤工具/规则，缺任一能力即剔除。 */
  filterByCapabilities<T extends { requires: CapabilityId[] }>(matrix: CapabilityMatrix, items: T[]): T[] {
    return items.filter((item) => item.requires.every((id) => this.isAvailable(matrix, id)));
  }

  private async probeOne(id: CapabilityId, registration: Registration): Promise<CapabilityRecord> {
    const startedAt = Date.now();
    const observedAt = new Date().toISOString();
    try {
      const outcome = await registration.prober();
      const record: CapabilityRecord = {
        id,
        status: outcome.status,
        source: registration.source,
        observedAt,
        probeMs: Date.now() - startedAt,
      };
      if (outcome.detail !== undefined) record.detail = outcome.detail;
      if (outcome.error !== undefined) record.error = outcome.error;
      return record;
    } catch (error) {
      return {
        id,
        status: "unavailable",
        source: registration.source,
        observedAt,
        probeMs: Date.now() - startedAt,
        error: error instanceof Error ? error.message : String(error),
      };
    }
  }
}
