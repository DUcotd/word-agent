/**
 * Provider 记录与入参校验。
 *
 * 为什么把密钥从记录里拆出去：providers.json 需要能安全地展示、导出、排查，
 * 而 secrets.json 是唯一含明文密钥的文件（ACL 收紧）。两者靠 id 关联。
 */

import { z } from "zod";
import type { ProviderCapability } from "@word-agent/protocol";

/** 落盘的 Provider 记录（**不含密钥**）。 */
export interface ProviderRecord {
  id: string;
  label: string;
  /** OpenAI 兼容根地址，例如 https://api.openai.com/v1 或 http://127.0.0.1:11434/v1。 */
  baseUrl: string;
  /** 默认模型；请求可以覆盖。 */
  model: string;
  /** 声明的能力档案；探测后由 probe 结果覆盖 source=probed 的字段。 */
  capability: ProviderCapability;
  /** 是否本地模型（本地模型不需要数据外发授权）。 */
  isLocal: boolean;
  enabled: boolean;
  /** 附加请求头（例如某些网关需要自定义头），值同样只允许非敏感字段。 */
  headers: Record<string, string>;
  createdAt: string;
  updatedAt: string;
}

/** 对外的 Provider 视图：附加 hasSecret，但绝不返回密钥本身。 */
export interface ProviderView extends ProviderRecord {
  hasSecret: boolean;
  /**
   * 本次更新清除了原有密钥（因为服务地址变了）。
   *
   * 界面必须据此提示用户"请为新地址重新填写密钥"——
   * 静默清掉会让下一次对话以 SecretMissing 失败，而用户不知道发生了什么。
   */
  keyRevoked?: boolean;
}

const capabilityOverrideSchema = z
  .object({
    streaming: z.boolean().optional(),
    functionCalling: z.boolean().optional(),
    parallelToolCalls: z.boolean().optional(),
    structuredOutput: z.boolean().optional(),
    visionInput: z.boolean().optional(),
    contextWindow: z.number().int().positive().optional(),
    maxOutputTokens: z.number().int().positive().optional(),
    reasoningParams: z.record(z.unknown()).optional(),
    strictToolSchema: z.boolean().optional(),
  })
  .strict();

const headerNamePattern = /^[A-Za-z0-9-]{1,64}$/;

/**
 * 新建/更新 Provider 的入参。
 * 显式禁止 Authorization 头：密钥只能通过 apiKey 字段走 SecretStore，
 * 否则密钥会随 providers.json 一起落盘并进入日志。
 */
export const providerInputSchema = z
  .object({
    id: z
      .string()
      .min(1)
      .max(64)
      .regex(/^[A-Za-z0-9][A-Za-z0-9_-]*$/, "id 只允许字母、数字、下划线和短横线"),
    label: z.string().min(1).max(120),
    baseUrl: z
      .string()
      .min(1)
      .refine((value) => {
        try {
          const url = new URL(value);
          return url.protocol === "https:" || url.protocol === "http:";
        } catch {
          return false;
        }
      }, "baseUrl 必须是 http(s) URL"),
    model: z.string().min(1).max(200),
    apiKey: z.string().min(1).max(4096).optional(),
    isLocal: z.boolean().optional(),
    enabled: z.boolean().optional(),
    headers: z
      .record(z.string().max(1024))
      .refine(
        (headers) => Object.keys(headers).every((name) => headerNamePattern.test(name) && name.toLowerCase() !== "authorization"),
        "headers 只允许普通头名，Authorization 必须用 apiKey 字段",
      )
      .optional(),
    capability: capabilityOverrideSchema.optional(),
  })
  .strict();

export type ProviderInput = z.infer<typeof providerInputSchema>;

/** 默认能力档案：全部 fail-closed（未探测即视为不支持），符合计划 4.3.2。 */
export function defaultCapability(input: { providerId: string; model: string; now: string }): ProviderCapability {
  return {
    providerId: input.providerId,
    model: input.model,
    streaming: false,
    functionCalling: false,
    parallelToolCalls: false,
    structuredOutput: false,
    visionInput: false,
    contextWindow: 0,
    maxOutputTokens: 0,
    reasoningParams: {},
    strictToolSchema: false,
    verifiedAt: input.now,
    source: "declared",
  };
}

/** 把用户声明的覆盖项合并到默认档案上；用户覆盖优先，source 标为 user-override。 */
export function applyCapabilityOverride(
  base: ProviderCapability,
  override: ProviderInput["capability"],
): ProviderCapability {
  if (!override) return base;
  const merged: ProviderCapability = { ...base };
  for (const [key, value] of Object.entries(override)) {
    if (value === undefined) continue;
    (merged as unknown as Record<string, unknown>)[key] = value;
  }
  merged.source = "user-override";
  return merged;
}
