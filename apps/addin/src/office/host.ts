/**
 * Office.js 宿主启动与诊断信息采集。
 *
 * 为什么单独一层：任务窗格里 Office.onReady 必须在任何 Word.run 之前完成，
 * 而 diagnostics 只能在 onReady 之后读取。把所有"启动顺序"约束收敛到本文件，
 * UI 与诊断页就只面对一个普通对象。
 */

import type { HostDiagnostics } from "@word-agent/protocol";
import { t } from "../i18n/index.js";
import { normalizeOfficeError, OfficeCallError } from "./errors.js";

export interface OfficeHostError {
  code: "OfficeScriptMissing" | "OfficeNotReady" | "NotWordHost";
  message: string;
}

/** 宿主信息 + 只读状态，UI 头部与诊断报告都用这一份。 */
export interface OfficeHostInfo {
  host: string;
  platform: string;
  officeVersion: string;
  /** Word 内部版本号；WordApiDesktop 可用性主要看它。 */
  wordBuild: string | null;
  /** 本地路径或 URL，未保存文档为 null。 */
  fullName: string | null;
  readOnly: boolean;
  /** Office.context.diagnostics 拿不到时的兜底文案。 */
  diagnosticsAvailable: boolean;
  locale: string;
  userAgent: string;
  /** 非 Word 宿主时为 false，UI 需要显示明确错误而不是静默失败。 */
  isWord: boolean;
  /** onReady 失败时的错误，不抛出，让 UI 仍然可以渲染错误页。 */
  readyError?: OfficeHostError;
}

const FALLBACK: OfficeHostInfo = {
  host: "unknown",
  platform: "unknown",
  officeVersion: "0.0.0.0",
  wordBuild: null,
  fullName: null,
  readOnly: true,
  diagnosticsAvailable: false,
  locale: "zh-CN",
  userAgent: "",
  isWord: false,
};

const OFFICE_CONNECTION_MESSAGES = {
  OfficeScriptMissing: "app.officeScriptMissing",
  OfficeNotReady: "app.officeNotReady",
  NotWordHost: "app.notInWord",
} as const;

export function describeOfficeConnectionIssue(host: OfficeHostInfo): OfficeHostError | null {
  if (host.isWord) return null;
  const code = host.readyError?.code ?? "NotWordHost";
  return { code, message: t(OFFICE_CONNECTION_MESSAGES[code]) };
}

function readDiagnostics(): { host: string; platform: string; version: string } | null {
  try {
    const diag = Office.context?.diagnostics;
    if (!diag) return null;
    return {
      host: String(diag.host ?? ""),
      platform: String(diag.platform ?? ""),
      version: String(diag.version ?? ""),
    };
  } catch {
    return null;
  }
}

/**
 * 把 "16.0.20326.20318" 拆成 wordBuild。
 * Word 的 diagnostics.version 已经是 16.0.<build>.<revision> 形式，
 * 直接整串即 build 号（去掉前面的 16.0.），供 WordApiDesktop 版本判定使用。
 */
export function extractWordBuild(officeVersion: string): string | null {
  const m = /^(\d+)\.(\d+)\.(\d+)\.(\d+)$/.exec(officeVersion.trim());
  if (!m) return null;
  return `${m[3]}.${m[4]}`;
}

/** 把 diagnostics 转成 protocol 的 HostDiagnostics（能力矩阵与报告都用它）。 */
export function toHostDiagnostics(info: OfficeHostInfo): HostDiagnostics {
  return {
    host: info.host,
    platform: info.platform,
    officeVersion: info.officeVersion,
    wordBuild: info.wordBuild ?? undefined,
    requirementSets: {},
    locale: info.locale,
    isReadOnly: info.readOnly,
    fullName: info.fullName,
  };
}

/** Office.onReady 回调实际给出的信息（@types/office-js 没有导出 OfficeInfo 类型）。 */
export interface OfficeReadyInfo {
  host: Office.HostType;
  platform: Office.PlatformType;
}

/**
 * Office.js 脚本本身是否加载成功。
 *
 * 为什么单独判断：`Office.onReady` 只有在 office.js **加载成功**之后才存在。
 * 如果 CDN 被墙或断网，脚本标签会静默失败（控制台一条 404，用户看不到），
 * 而我们会在 `waitForOfficeReady` 里干等 15 秒——用户面对一片空白，
 * 以为加载项坏了。直接判"脚本没来"能立刻给出可操作的提示。
 */
function officeScriptLoaded(): boolean {
  return typeof globalThis.Office?.onReady === "function";
}

/** When the primary script fails, try Microsoft's other CDN before giving up. */
async function tryOfficeScriptFallback(timeoutMs: number): Promise<void> {
  if (officeScriptLoaded() || typeof document === "undefined") return;
  const primary = document.getElementById("wa-office-script");
  if (!primary) return;

  // Office.js derives the URLs of its runtime scripts from its script tag.
  primary.remove();
  const fallback = document.createElement("script");
  fallback.src = "https://appsforoffice.microsoft.com/lib/1/hosted/office.js";
  await new Promise<void>((resolve) => {
    const finish = () => {
      clearTimeout(timer);
      fallback.onload = null;
      fallback.onerror = null;
      if (!officeScriptLoaded()) fallback.remove();
      resolve();
    };
    const timer = setTimeout(finish, timeoutMs);
    fallback.onload = finish;
    fallback.onerror = finish;
    document.head.append(fallback);
  });
}

/** 等待 Office.onReady，超时后返回降级信息而不是永久挂起（浏览器内调试必需）。 */
function waitForOfficeReady(timeoutMs: number): Promise<OfficeReadyInfo | null> {
  return new Promise((resolve) => {
    let settled = false;
    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      resolve(null);
    }, timeoutMs);

    /*
     * 脚本根本没加载时立刻返回，不等满超时。
     *
     * 等待 15 秒的唯一效果是让用户多盯 15 秒白屏；而这种情况的
     * 处理方式与"在浏览器里调试"完全相同（显示非 Word 提示），
     * 所以没有理由等。
     */
    if (!officeScriptLoaded()) {
      settled = true;
      clearTimeout(timer);
      resolve(null);
      return;
    }

    try {
      Office.onReady((info) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        resolve(info);
      }).catch(() => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        resolve(null);
      });
    } catch {
      settled = true;
      clearTimeout(timer);
      resolve(null);
    }
  });
}

/** 文档的宿主级事实：路径与只读状态。 */
export interface DocumentFacts {
  fullName: string | null;
  readOnly: boolean;
}

/**
 * 读取文档 URL 与只读状态；Office.js 这两项在某些宿主会抛错，必须单独 try/catch。
 *
 * 导出是因为这两个事实**不该再通过 Word.run 去取**：
 * `Word.Document.fullName` 与 `Word.Document.isReadOnly` 都属于 WordApiDesktop 1.4，
 * 只有 Windows 桌面版特定版本才有。把它们放进会话建立的必经路径，
 * 等于让整篇文档的索引能力去依赖一个可选 API 集——一旦不支持，
 * 抛出的还是零信息量的 GeneralException。
 * `Office.context.document` 提供同样的事实，且不需要任何 sync。
 */
export function readDocumentFacts(): DocumentFacts {
  let fullName: string | null = null;
  let readOnly = true;
  try {
    const url = Office.context?.document?.url;
    fullName = typeof url === "string" && url.length > 0 ? url : null;
  } catch {
    fullName = null;
  }
  try {
    readOnly = Office.context?.document?.mode !== Office.DocumentMode.ReadWrite;
  } catch {
    readOnly = true;
  }
  return { fullName, readOnly };
}

/**
 * 启动 Office 宿主。永不抛出：失败时返回带 readyError 的信息对象，
 * 让 UI 可以显示"当前不在 Word 中"而不是白屏。
 */
export async function bootstrapOffice(options: { timeoutMs?: number } = {}): Promise<OfficeHostInfo> {
  const timeoutMs = options.timeoutMs ?? 15_000;
  await tryOfficeScriptFallback(Math.min(8_000, timeoutMs));
  const ready = await waitForOfficeReady(timeoutMs);

  if (!ready) {
    return {
      ...FALLBACK,
      userAgent: typeof navigator !== "undefined" ? navigator.userAgent : "",
      locale: typeof navigator !== "undefined" ? navigator.language : "zh-CN",
      readyError: officeScriptLoaded()
        ? { code: "OfficeNotReady", message: `Office.onReady 在 ${timeoutMs}ms 内未完成，可能不在 Word 宿主中` }
        : {
            code: "OfficeScriptMissing",
            message:
              "Office.js 没有加载成功。请检查到微软 Office.js CDN 的网络和代理设置，然后重新打开 Word 加载项。",
          },
    };
  }

  const diag = readDiagnostics();
  const facts = readDocumentFacts();
  const officeVersion = diag?.version ?? "0.0.0.0";

  return {
    host: diag?.host || String(ready.host ?? "unknown"),
    platform: diag?.platform || String(ready.platform ?? "unknown"),
    officeVersion,
    wordBuild: extractWordBuild(officeVersion),
    fullName: facts.fullName,
    readOnly: facts.readOnly,
    diagnosticsAvailable: diag !== null,
    locale: typeof navigator !== "undefined" ? navigator.language : "zh-CN",
    userAgent: typeof navigator !== "undefined" ? navigator.userAgent : "",
    isWord: (diag?.host ?? String(ready.host ?? "")) === "Word",
  };
}

/**
 * 在 Word.run 中执行一段批处理，把错误统一归一化。
 * 所有 office/ 下的调用都经由此函数，保证错误码不会在不同模块间漂移。
 */
export async function runInWord<T>(batch: (context: Word.RequestContext) => Promise<T>): Promise<T> {
  try {
    return await Word.run(batch);
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    throw new OfficeCallError(normalized.code, normalized.message, normalized.detail);
  }
}

/** 测量一次异步操作的耗时，供性能基线使用。 */
export async function measure<T>(fn: () => Promise<T>): Promise<{ value: T; durationMs: number; error?: string }> {
  const start = Date.now();
  try {
    const value = await fn();
    return { value, durationMs: Date.now() - start };
  } catch (error) {
    return { value: undefined as unknown as T, durationMs: Date.now() - start, error: normalizeOfficeError(error).message };
  }
}

/** 启动总耗时（用于 Phase 0 首屏基线），由 main.tsx 记录。 */
export const hostTiming = { bootstrapStartedAt: 0, bootstrapFinishedAt: 0, startedAt: Date.now() };
