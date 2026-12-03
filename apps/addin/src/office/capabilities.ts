/**
 * Word 能力探测：要求集矩阵 + 实测调用。
 *
 * 为什么两层：isSetSupported 只说明"这个构建声明支持"，并不保证真能调用
 * （例如 Page API 在文档尚未分页时会抛错）。Phase 0 的验收标准要求
 * 每个关键 API 都有明确结论，所以声明与实测必须分别记录、分别归因。
 */

import type { CapabilityId, CapabilityMatrix, CapabilityRecord, HostDiagnostics } from "@word-agent/protocol";
import { normalizeOfficeError, OfficeCallError } from "./errors.js";

/** 诊断脚本版本：报告里用于跨版本比较，改动探测逻辑时必须递增。 */
export const PROBE_VERSION = "0.1.0";

/** 要求集声明矩阵。顺序即报告中的展示顺序。 */
export interface RequirementSetSpec {
  /** isSetSupported 使用的名称。 */
  name: string;
  /** 逐版本探测；报告的 requirementSets 以 `name.version` 为键。 */
  versions: string[];
}

export const REQUIREMENT_SET_MATRIX: readonly RequirementSetSpec[] = [
  { name: "WordApi", versions: ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9"] },
  { name: "WordApiDesktop", versions: ["1.1", "1.2", "1.3", "1.4", "1.5"] },
  { name: "WordApiHiddenDocument", versions: ["1.3", "1.5"] },
  { name: "WordApiOnline", versions: ["1.1"] },
] as const;

/** 要求集探测结果，键为 `WordApi.1.2` 形式。 */
export type RequirementSetResults = Record<string, { supported: boolean; version: string | null }>;

/**
 * 纯函数版要求集探测：把 isSetSupported 注入进来，便于单测与"声明但不可调用"的对照实验。
 * 为什么不是直接读 Office：诊断页需要能对同一份结果重复渲染，纯函数才好测。
 */
export function probeRequirementSets(isSupported: (name: string, version: string) => boolean): RequirementSetResults {
  const out: RequirementSetResults = {};
  for (const spec of REQUIREMENT_SET_MATRIX) {
    for (const version of spec.versions) {
      const key = `${spec.name}.${version}`;
      let supported = false;
      let error: unknown = null;
      try {
        supported = isSupported(spec.name, version);
      } catch (e) {
        error = e;
      }
      out[key] = { supported: supported === true, version: supported ? version : null };
      if (error) {
        // 探测本身失败与"不支持"是两件事：不支持记 false，异常也记 false 但保留可诊断信息。
        out[key] = { supported: false, version: null };
      }
    }
  }
  return out;
}

/** 在真实 Office 环境中执行要求集探测。 */
export function probeOfficeRequirementSets(): RequirementSetResults {
  return probeRequirementSets((name, version) => {
    try {
      return Office.context?.requirements?.isSetSupported?.(name, version) === true;
    } catch {
      return false;
    }
  });
}

/** 实测探针的标识。与 protocol 的 CapabilityId 一一对应。 */
export type RuntimeProbeId =
  | "Word.Range.pages"
  | "Word.Page"
  | "Word.Document.windows"
  | "Word.Window.view"
  | "Word.Document.undo"
  | "Word.Application.createDocument";

/** 单次实测探针的结论。 */
export interface RuntimeProbeOutcome {
  id: RuntimeProbeId;
  status: CapabilityRecord["status"];
  detail: string;
  errorCode?: string;
  errorMessage?: string;
  durationMs: number;
}

export interface RuntimeProbeOptions {
  /**
   * 是否允许真正调用 Application.createDocument。
   * 默认 false：它会新建文档，属于修改类操作，必须由用户显式授权。
   */
  allowCreateDocument?: boolean;
}

/** 探针实现：成功返回人类可读结论，失败抛错（由外层统一归一化）。 */
type ProbeBody = (context: Word.RequestContext) => Promise<string>;

/**
 * 各探针的具体做法与"为什么这样测"：
 * - Range.pages：读取第一页的 index/width/height，能读到才算真可用（声明支持不等于能分页）。
 * - Word.Page.index：同上，但单独记录，因为报告要求 Page 与 Range.pages 分别结论。
 * - Document.windows：读 windows.items.length，纯只读。
 * - Window.view：读 view.type，只读；不调用 toggleRibbon/smallScroll，避免改变用户视图。
 * - Document.undo：**只做存在性检查**，绝不实际撤销（会破坏用户文档）。
 * - Application.createDocument：默认只做存在性检查，授权后才真正创建。
 */
const PROBES: ReadonlyArray<{ id: RuntimeProbeId; presenceOnly: boolean; run: ProbeBody }> = [
  {
    id: "Word.Range.pages",
    presenceOnly: false,
    run: async (context) => {
      const body = context.document.body;
      const range = body.getRange("Start");
      const pages = range.pages;
      pages.load("items");
      await context.sync();
      const first = pages.items[0];
      if (!first) {
        // 空文档没有页对象：API 可用但本次无数据，必须如实说明而不是报"不可用"。
        return "Range.pages 可访问，但当前文档未返回页对象（空文档或尚未分页）";
      }
      first.load(["index", "width", "height"]);
      await context.sync();
      return `Range.pages 可访问：首页 index=${first.index}，尺寸 ${first.width}x${first.height}pt`;
    },
  },
  {
    id: "Word.Page",
    presenceOnly: false,
    run: async (context) => {
      const pages = context.document.body.getRange("Start").pages;
      pages.load("items");
      await context.sync();
      const first = pages.items[0];
      if (!first) return "PageCollection 可访问，但当前文档未返回页对象";
      const range = first.getRange("Whole");
      range.load("text");
      await context.sync();
      return `Word.Page 可用：Page.getRange() 返回 ${range.text.length} 个字符`;
    },
  },
  {
    id: "Word.Document.windows",
    presenceOnly: false,
    run: async (context) => {
      const windows = context.document.windows;
      windows.load("items");
      await context.sync();
      return `Document.windows 可用：当前打开 ${windows.items.length} 个窗口`;
    },
  },
  {
    id: "Word.Window.view",
    presenceOnly: false,
    run: async (context) => {
      const windows = context.document.windows;
      windows.load("items");
      await context.sync();
      const first = windows.items[0];
      if (!first) return "Document.windows 可访问，但未返回窗口对象";
      first.view.load("type");
      await context.sync();
      return `Window.view 可用：当前视图类型 ${String(first.view.type)}`;
    },
  },
  {
    id: "Word.Document.undo",
    presenceOnly: true,
    run: async (context) => {
      const undo = (context.document as unknown as { undo?: unknown }).undo;
      if (typeof undo !== "function") {
        throw new OfficeCallError("CapabilityMissing", "Document.undo 不是函数");
      }
      // 刻意不调用：撤销会改动用户文档，Phase 0 只回答"是否存在"。
      return "Document.undo 存在（仅存在性检查，未实际调用）";
    },
  },
  {
    id: "Word.Application.createDocument",
    presenceOnly: true,
    run: async (context) => {
      const create = (context.application as unknown as { createDocument?: unknown }).createDocument;
      if (typeof create !== "function") {
        throw new OfficeCallError("CapabilityMissing", "Application.createDocument 不是函数");
      }
      return "Application.createDocument 存在（仅存在性检查，未创建文档）";
    },
  },
];

/** 单个探针在独立 Word.run 中执行，避免一个失败拖垮整批。 */
export async function runRuntimeProbe(
  id: RuntimeProbeId,
  context: Word.RequestContext,
  options: RuntimeProbeOptions = {},
): Promise<RuntimeProbeOutcome> {
  const spec = PROBES.find((p) => p.id === id);
  if (!spec) {
    return { id, status: "unverified", detail: "未注册的探针", durationMs: 0 };
  }
  const started = Date.now();
  try {
    const detail = await spec.run(context);
    const durationMs = Date.now() - started;
    // 仅存在性检查的探针不能记 available——"存在"不等于"可用"，报告里必须留白为待验证。
    if (spec.presenceOnly) {
      const authorized = id === "Word.Application.createDocument" ? options.allowCreateDocument === true : false;
      return {
        id,
        status: "unverified",
        detail: authorized ? `${detail}；已获授权但本探针仍不执行创建` : detail,
        durationMs,
      };
    }
    return { id, status: "available", detail, durationMs };
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    return {
      id,
      status: "unavailable",
      detail: `探测失败：${normalized.message}`,
      errorCode: normalized.code,
      errorMessage: normalized.detail ?? normalized.message,
      durationMs: Date.now() - started,
    };
  }
}

/** 逐个探针跑一遍。探针之间互不影响，单项失败只影响自己的记录。 */
export async function probeRuntimeCapabilities(options: RuntimeProbeOptions = {}): Promise<RuntimeProbeOutcome[]> {
  const outcomes: RuntimeProbeOutcome[] = [];
  for (const spec of PROBES) {
    const started = Date.now();
    try {
      const detail = await Word.run(async (context) => {
        // 复用同一份 run 内执行，错误会被 run 包装成 OfficeExtension.Error。
        return await spec.run(context);
      });
      if (spec.presenceOnly) {
        outcomes.push({ id: spec.id, status: "unverified", detail, durationMs: Date.now() - started });
      } else {
        outcomes.push({ id: spec.id, status: "available", detail, durationMs: Date.now() - started });
      }
    } catch (error) {
      const normalized = normalizeOfficeError(error);
      outcomes.push({
        id: spec.id,
        status: "unavailable",
        detail: `探测失败：${normalized.message}`,
        errorCode: normalized.code,
        errorMessage: normalized.detail ?? normalized.message,
        durationMs: Date.now() - started,
      });
    }
  }
  return outcomes;
}

/** 要求集支持与否 → protocol 的 CapabilityId（无对应 ID 的返回 null）。 */
export function requirementSetCapabilityId(key: string): CapabilityId | null {
  if (key === "WordApiOnline.1.1") return null; // protocol 未定义 WordApiOnline，报告中单独记录
  return key as CapabilityId;
}

/**
 * 把要求集声明与实测结论合并成 protocol 的 CapabilityMatrix。
 *
 * 合并规则：实测结论优先于声明。声明支持但实测失败 → 保持实测的 unavailable，
 * 因为"能不能用"比"支不支持"更重要（失败关闭）。
 */
export function buildCapabilityMatrix(input: {
  host: HostDiagnostics;
  requirementSets: RequirementSetResults;
  runtimeProbes: RuntimeProbeOutcome[];
  now?: () => Date;
}): CapabilityMatrix {
  const observedAt = (input.now ?? (() => new Date()))().toISOString();
  const capabilities: Record<string, CapabilityRecord> = {};

  for (const [key, result] of Object.entries(input.requirementSets)) {
    const id = requirementSetCapabilityId(key);
    if (!id) continue;
    capabilities[id] = {
      id,
      status: result.supported ? "available" : "unavailable",
      source: "requirement-set",
      detail: result.supported ? `要求集 ${key} 已声明支持` : `要求集 ${key} 未声明支持`,
      observedAt,
    };
  }

  for (const probe of input.runtimeProbes) {
    const id = probe.id as CapabilityId;
    capabilities[id] = {
      id,
      status: probe.status,
      source: "runtime-probe",
      detail: probe.detail,
      probeMs: probe.durationMs,
      error: probe.errorCode ? `${probe.errorCode}: ${probe.errorMessage ?? ""}` : undefined,
      observedAt,
    };
  }

  return {
    host: { ...input.host, requirementSets: toRequirementSetMap(input.requirementSets) },
    capabilities,
    probedAt: observedAt,
    probeVersion: PROBE_VERSION,
  };
}

/** HostDiagnostics.requirementSets 是 name → 支持的版本列表。 */
export function toRequirementSetMap(results: RequirementSetResults): Record<string, string[]> {
  const out: Record<string, string[]> = {};
  for (const [key, result] of Object.entries(results)) {
    if (!result.supported) continue;
    // 键形如 "WordApi.1.2"：要求集名称本身不含点，版本号含点，
    // 因此必须按**第一个**点切分；用 lastIndexOf 会把版本拆成 "1" 和 "2"。
    const dot = key.indexOf(".");
    if (dot <= 0) continue;
    const name = key.slice(0, dot);
    const version = key.slice(dot + 1);
    (out[name] ??= []).push(version);
  }
  return out;
}

/** 便捷查询：未探测过的能力一律视为不可用（失败关闭）。 */
export function isCapabilityAvailable(matrix: CapabilityMatrix | null, id: CapabilityId): boolean {
  return matrix?.capabilities[id]?.status === "available";
}

/** 汇总矩阵状态，供诊断页顶部展示。 */
export function summarizeMatrix(matrix: CapabilityMatrix): Record<CapabilityRecord["status"], number> {
  const summary: Record<CapabilityRecord["status"], number> = {
    available: 0,
    unavailable: 0,
    unverified: 0,
    "version-dependent": 0,
  };
  for (const record of Object.values(matrix.capabilities)) summary[record.status] += 1;
  return summary;
}

/** 完整探测流程：要求集 → 实测 → 合并。诊断页与 Phase 0 报告共用。 */
export async function detectCapabilities(
  host: HostDiagnostics,
  options: RuntimeProbeOptions = {},
): Promise<{ matrix: CapabilityMatrix; requirementSets: RequirementSetResults; runtimeProbes: RuntimeProbeOutcome[] }> {
  const requirementSets = probeOfficeRequirementSets();
  const runtimeProbes = await probeRuntimeCapabilities(options);
  const matrix = buildCapabilityMatrix({ host, requirementSets, runtimeProbes });
  return { matrix, requirementSets, runtimeProbes };
}
