/**
 * 用户设置与 Provider 能力合并。
 *
 * 设置校验刻意做成“宽进严出”：缺失字段用默认值补齐，类型或范围错误则整条拒绝。
 * 理由是设置来自持久化存储与 UI 表单，历史版本缺字段是常态，
 * 但一个非法的 maxTokens 会让后续所有请求失败，必须当场拦下。
 */

import type { ProviderCapability } from "@word-agent/protocol";

/** 运行模式与 Agent Loop 的 RunMode 同构，这里单独声明以免设置层依赖 agent 模块。 */
export type SettingsRunMode = "ask" | "edit" | "agent";

export interface Settings {
  gatewayUrl: string;
  providerId: string;
  model: string;
  temperature: number;
  maxTokens: number;
  locale: "zh-CN" | "en-US";
  runModeDefault: SettingsRunMode;
  snapshotRetentionDays: number;
  snapshotDiskLimitMb: number;
  persistSnapshots: boolean;
  telemetry: boolean;
}

/** 默认值对应计划 4.7.5 / 9.2：快照保留 7 天、磁盘上限 2GB、默认不上传遥测。 */
export const DEFAULT_SETTINGS: Settings = {
  gatewayUrl: "http://127.0.0.1:8787",
  providerId: "openai-compatible",
  model: "gpt-4o-mini",
  temperature: 0.2,
  maxTokens: 4096,
  locale: "zh-CN",
  runModeDefault: "edit",
  snapshotRetentionDays: 7,
  snapshotDiskLimitMb: 2048,
  persistSnapshots: true,
  telemetry: false,
};

type FieldRule =
  | { kind: "nonEmptyString" }
  | { kind: "url" }
  | { kind: "number"; min: number; max: number }
  | { kind: "integer"; min: number; max: number }
  | { kind: "boolean" }
  | { kind: "enum"; values: readonly string[] };

const FIELD_RULES: Record<keyof Settings, FieldRule> = {
  gatewayUrl: { kind: "url" },
  providerId: { kind: "nonEmptyString" },
  model: { kind: "nonEmptyString" },
  temperature: { kind: "number", min: 0, max: 2 },
  maxTokens: { kind: "integer", min: 1, max: 1_000_000 },
  locale: { kind: "enum", values: ["zh-CN", "en-US"] },
  runModeDefault: { kind: "enum", values: ["ask", "edit", "agent"] },
  snapshotRetentionDays: { kind: "integer", min: 1, max: 30 },
  snapshotDiskLimitMb: { kind: "integer", min: 0, max: 10_240 },
  persistSnapshots: { kind: "boolean" },
  telemetry: { kind: "boolean" },
};

/**
 * 校验并补全设置。
 *
 * 返回的错误信息带上字段路径，UI 可以直接定位到出错输入框；
 * 这是“校验失败要能解释”的产品要求，不是纯技术细节。
 */
export function validateSettings(input: unknown): { ok: true; value: Settings } | { ok: false; errors: string[] } {
  if (typeof input !== "object" || input === null || Array.isArray(input)) {
    return { ok: false, errors: ["设置必须是对象"] };
  }
  const raw = input as Record<string, unknown>;
  const errors: string[] = [];
  const value: Record<string, unknown> = { ...DEFAULT_SETTINGS };

  for (const [key, rule] of Object.entries(FIELD_RULES) as Array<[keyof Settings, FieldRule]>) {
    if (!(key in raw) || raw[key] === undefined) continue; // 缺失即用默认值
    const candidate = raw[key];
    const problem = checkField(rule, candidate);
    if (problem) {
      errors.push(`${key}: ${problem}`);
      continue;
    }
    value[key] = candidate;
  }

  if (errors.length > 0) return { ok: false, errors };
  return { ok: true, value: value as unknown as Settings };
}

function checkField(rule: FieldRule, candidate: unknown): string | null {
  switch (rule.kind) {
    case "nonEmptyString":
      if (typeof candidate !== "string") return "必须是字符串";
      if (candidate.trim().length === 0) return "不能为空";
      return null;
    case "url":
      if (typeof candidate !== "string") return "必须是字符串";
      if (!/^https?:\/\/[^\s]+$/i.test(candidate)) return "必须是 http(s) URL";
      return null;
    case "number":
      if (typeof candidate !== "number" || !Number.isFinite(candidate)) return "必须是有限数字";
      if (candidate < rule.min || candidate > rule.max) return `必须在 ${rule.min}..${rule.max} 之间`;
      return null;
    case "integer":
      if (typeof candidate !== "number" || !Number.isInteger(candidate)) return "必须是整数";
      if (candidate < rule.min || candidate > rule.max) return `必须在 ${rule.min}..${rule.max} 之间`;
      return null;
    case "boolean":
      if (typeof candidate !== "boolean") return "必须是布尔值";
      return null;
    case "enum":
      if (typeof candidate !== "string") return "必须是字符串";
      if (!rule.values.includes(candidate)) return `必须是 ${rule.values.join(" / ")} 之一`;
      return null;
    default:
      return "未知校验规则";
  }
}

const CAPABILITY_FIELDS = [
  "streaming",
  "functionCalling",
  "parallelToolCalls",
  "structuredOutput",
  "visionInput",
  "contextWindow",
  "maxOutputTokens",
  "reasoningParams",
  "strictToolSchema",
] as const satisfies ReadonlyArray<keyof ProviderCapability>;

/**
 * 合并“声明能力”与“实测能力”。
 *
 * 优先级：用户手动覆盖 > 实测 > 声明。
 * 用户覆盖优先是因为计划 4.3.2 明确允许手动修正——某些代理网关的响应
 * 与真实能力不一致，只有用户知道真相。providerId/model 属于身份字段，永不被探测结果改写。
 */
export function resolveProviderCapability(declared: ProviderCapability, probed?: Partial<ProviderCapability>): ProviderCapability {
  if (!probed) return { ...declared };

  const userOverride = declared.source === "user-override";
  const merged: ProviderCapability = { ...declared };

  let applied = false;
  for (const field of CAPABILITY_FIELDS) {
    const next = probed[field];
    if (next === undefined) continue;
    applied = true;
    if (userOverride) continue;
    // 逐字段赋值而非整体展开，避免把 probing 带来的未声明字段（如 providerId）写进来。
    (merged as unknown as Record<string, unknown>)[field] = next;
  }

  if (applied && !userOverride) merged.source = "probed";
  if (probed.verifiedAt !== undefined) merged.verifiedAt = probed.verifiedAt;

  // 输出上限不可能超过上下文窗口；探测数据偶有矛盾，这里做一次防御性收敛。
  if (merged.contextWindow > 0 && merged.maxOutputTokens > merged.contextWindow) {
    merged.maxOutputTokens = merged.contextWindow;
  }

  return merged;
}
