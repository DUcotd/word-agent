/**
 * 工具定义与工具结果。模型只看到语义工具，不感知底层适配器。
 */

import type { CapabilityId } from "./capability.js";
import type { VerificationResult } from "./verification.js";

export type SideEffect = "read" | "write" | "layout";

export interface JsonSchema {
  type?: string;
  properties?: Record<string, JsonSchema>;
  required?: string[];
  items?: JsonSchema;
  enum?: unknown[];
  description?: string;
  default?: unknown;
  additionalProperties?: boolean | JsonSchema;
  minimum?: number;
  maximum?: number;
  oneOf?: JsonSchema[];
  anyOf?: JsonSchema[];
  [key: string]: unknown;
}

/** 暴露给模型的工具描述（可序列化，无函数）。 */
export interface ToolSpec {
  name: string;
  version: string;
  description: string;
  inputSchema: JsonSchema;
  requires: CapabilityId[];
  sideEffect: SideEffect;
  /** 是否支持 dryRun（写工具必须支持）。 */
  supportsDryRun: boolean;
  /** 风险等级，供 Policy Engine 使用。 */
  riskLevel: "low" | "medium" | "high";
  /** 首选适配器，仅用于路由与诊断，不暴露给模型。 */
  preferredAdapter?: AdapterId;
}

export type AdapterId = "officejs" | "ooxml" | "com" | "pdf";

export interface ToolError {
  code: ToolErrorCode;
  message: string;
  retryable: boolean;
  requiresReconcile?: boolean;
  detail?: unknown;
}

export type ToolErrorCode =
  | "CapabilityMissing"
  | "UnknownResult"
  | "PolicyDenied"
  | "AmbiguousAnchor"
  | "TargetNotFound"
  | "DocumentChanged"
  | "DocumentReadOnly"
  | "SchemaValidation"
  | "AdapterFailure"
  | "Timeout"
  | "Cancelled"
  | "Internal";

export interface ToolResult<T = unknown> {
  ok: boolean;
  data?: T;
  changedNodes?: string[];
  undoToken?: string;
  warnings?: string[];
  error?: ToolError;
  /** 写工具返回的验证结果。 */
  verification?: VerificationResult;
  /** 执行该工具的适配器，用于 Tool Trace。 */
  adapter?: AdapterId;
  durationMs?: number;
}

export function toolOk<T>(data: T, extra: Partial<ToolResult<T>> = {}): ToolResult<T> {
  return { ok: true, data, ...extra };
}

export function toolErr(code: ToolErrorCode, message: string, extra: Partial<ToolError> = {}): ToolResult<never> {
  return { ok: false, error: { code, message, retryable: false, ...extra } };
}

/** 路由候选：Tool Router 按顺序尝试，但仅在**确认未修改**时才允许切换适配器。 */
export interface RoutePlan {
  tool: string;
  candidates: AdapterId[];
  reason: string;
}
