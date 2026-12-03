/**
 * 任务窗格设置。
 *
 * 与 @word-agent/engine 的 Settings 结构保持一致（INTERFACES 3.6），但 addin 不 import engine，
 * 因此在此重复声明一份本地结构——两边字段名必须逐字相同，否则 lead 接线时会类型不兼容。
 *
 * 安全约束：API Key 只允许存内存或 sessionStorage，绝不进 localStorage、绝不进日志。
 */

export type RunMode = "ask" | "edit" | "agent";

export interface Settings {
  gatewayUrl: string;
  providerId: string;
  model: string;
  temperature: number;
  maxTokens: number;
  locale: "zh-CN" | "en-US";
  runModeDefault: RunMode;
  /**
   * 是否允许把执行前快照写到 Gateway 磁盘。
   *
   * 保留天数与磁盘上限**不在这里**：它们由 Gateway 自己的配置决定
   * （任务窗格没有文件系统，改不了也读不到）。之前这里还留着那两字段，
   * 用户改了会以为生效，实际什么都没发生。
   */
  persistSnapshots: boolean;
}

/**
 * 默认 Gateway 地址。
 *
 * 必须与 apps/gateway/src/config.ts 的 DEFAULT_PORT 一致：
 * 之前这里是 8787（一个从未被任何服务监听的端口），用户装完直接用会一直报
 * "无法连接 Gateway"，而错误信息里只有端口号，完全看不出是默认值写错了。
 */
export const DEFAULT_SETTINGS: Settings = {
  gatewayUrl: "http://127.0.0.1:5178",
  providerId: "openai-compatible",
  model: "gpt-4o-mini",
  temperature: 0.2,
  maxTokens: 8192,
  locale: "zh-CN",
  runModeDefault: "ask",
  persistSnapshots: true,
};

/** 本地桥地址与 token 的存储键。token 由 tools 生成后写入 localStorage，可手工覆盖。 */
export const STORAGE_KEYS = {
  settings: "wa.settings.v1",
  bridgeUrl: "wa.bridge.url",
  bridgeToken: "wa.bridge.token",
  gatewayToken: "wa.gateway.token",
  pdfUrl: "wa.pdf.url",
  pdfToken: "wa.pdf.token",
  sidebarTab: "wa.ui.tab",
} as const;

export const DEFAULT_BRIDGE_URL = "http://127.0.0.1:5179";

/**
 * PDF Analyzer 默认地址。
 *
 * 与 services/pdf-analyzer 的 `--port` 默认值必须一致（见 pdf/client.ts 的说明）。
 */
export const DEFAULT_PDF_URL = "http://127.0.0.1:5180";

function clamp(value: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, value));
}

/** 校验并归一化设置。非法值回退到默认值而不是抛错——设置面板必须始终可用。 */
export function validateSettings(input: unknown): { ok: true; value: Settings } | { ok: false; errors: string[] } {
  const errors: string[] = [];
  if (typeof input !== "object" || input === null) {
    return { ok: false, errors: ["设置必须是对象"] };
  }
  const raw = input as Partial<Record<keyof Settings, unknown>>;
  const value: Settings = { ...DEFAULT_SETTINGS };

  if (typeof raw.gatewayUrl === "string" && raw.gatewayUrl.trim().length > 0) value.gatewayUrl = raw.gatewayUrl.trim();
  else if (raw.gatewayUrl !== undefined) errors.push("gatewayUrl 必须是非空字符串");

  if (typeof raw.providerId === "string" && raw.providerId.trim().length > 0) value.providerId = raw.providerId.trim();
  if (typeof raw.model === "string" && raw.model.trim().length > 0) value.model = raw.model.trim();
  else if (raw.model !== undefined) errors.push("model 必须是非空字符串");

  if (typeof raw.temperature === "number" && Number.isFinite(raw.temperature)) {
    value.temperature = clamp(raw.temperature, 0, 2);
  } else if (raw.temperature !== undefined) errors.push("temperature 必须是 0..2 的数字");

  if (typeof raw.maxTokens === "number" && Number.isFinite(raw.maxTokens)) {
    value.maxTokens = Math.round(clamp(raw.maxTokens, 1, 200_000));
  } else if (raw.maxTokens !== undefined) errors.push("maxTokens 必须是正整数");

  if (raw.locale === "zh-CN" || raw.locale === "en-US") value.locale = raw.locale;
  if (raw.runModeDefault === "ask" || raw.runModeDefault === "edit" || raw.runModeDefault === "agent") {
    value.runModeDefault = raw.runModeDefault;
  }
  if (typeof raw.persistSnapshots === "boolean") value.persistSnapshots = raw.persistSnapshots;

  return errors.length > 0 ? { ok: false, errors } : { ok: true, value };
}

/** 安全的 localStorage 读取：Word WebView 在某些策略下会禁用存储。 */
function safeGet(storage: "local" | "session", key: string): string | null {
  try {
    const store = storage === "local" ? window.localStorage : window.sessionStorage;
    return store.getItem(key);
  } catch {
    return null;
  }
}

function safeSet(storage: "local" | "session", key: string, value: string): void {
  try {
    const store = storage === "local" ? window.localStorage : window.sessionStorage;
    store.setItem(key, value);
  } catch {
    // 存储不可用时静默降级为"本次会话有效"，不阻断用户操作。
  }
}

/**
 * 读设置时发生了什么。
 *
 * 为什么要把"为什么回退到默认值"暴露出来：之前这里三种情况都静默返回默认值，
 * 用户看到的是"我明明填过 token，怎么又要填"——而界面一个字都不说。
 *
 * - `empty`：从没保存过（首次使用，正常）
 * - `invalid`：存过，但内容不合法（版本升级、手改坏了）
 * - `unreadable`：存储本身读不到（隐私模式、企业策略禁用 localStorage）
 * - `ok`：正常读回
 */
export type SettingsLoadStatus = "ok" | "empty" | "invalid" | "unreadable";

export interface SettingsLoadResult {
  settings: Settings;
  status: SettingsLoadStatus;
}

export function loadSettingsWithStatus(): SettingsLoadResult {
  let raw: string | null = null;
  try {
    raw = window.localStorage.getItem(STORAGE_KEYS.settings);
  } catch {
    // 存储不可用 ≠ 没存过：用户可能填过，只是这次读不到。
    return { settings: { ...DEFAULT_SETTINGS }, status: "unreadable" };
  }
  if (!raw) return { settings: { ...DEFAULT_SETTINGS }, status: "empty" };
  try {
    const parsed = validateSettings(JSON.parse(raw));
    if (!parsed.ok) return { settings: { ...DEFAULT_SETTINGS }, status: "invalid" };
    /*
     * 旧版本的默认 maxTokens 是 4096；用户没主动改过时应跟随新默认值 8192，
     * 否则升级后仍然只能生成很短的回答，看起来像修复没生效。
     */
    const migrated = { ...parsed.value };
    if (migrated.maxTokens === 4096) migrated.maxTokens = DEFAULT_SETTINGS.maxTokens;
    return { settings: migrated, status: "ok" };
  } catch {
    return { settings: { ...DEFAULT_SETTINGS }, status: "invalid" };
  }
}

export function loadSettings(): Settings {
  return loadSettingsWithStatus().settings;
}

export function saveSettings(settings: Settings): void {
  safeSet("local", STORAGE_KEYS.settings, JSON.stringify(settings));
}

/*
 * 这里**没有** API Key 的存取。
 *
 * 密钥只存在 Gateway 侧（providers.json 里的引用 + secrets.json 里的密文），
 * 任务窗格从来不发它、也不该保存它。之前有一对存取函数和一个只写不读的
 * 输入框——用户填了以为生效，实际一次都没被发出去。
 */

/** 本地桥 token：优先 localStorage（由安装脚本写入），其次允许会话内覆盖。 */
export function loadBridgeToken(): string {
  return safeGet("local", STORAGE_KEYS.bridgeToken) ?? safeGet("session", STORAGE_KEYS.bridgeToken) ?? "";
}

export function saveBridgeToken(token: string): void {
  safeSet("local", STORAGE_KEYS.bridgeToken, token);
}

export function loadBridgeUrl(): string {
  return safeGet("local", STORAGE_KEYS.bridgeUrl) ?? DEFAULT_BRIDGE_URL;
}

export function saveBridgeUrl(url: string): void {
  safeSet("local", STORAGE_KEYS.bridgeUrl, url);
}

export function loadGatewayToken(): string {
  return safeGet("local", STORAGE_KEYS.gatewayToken) ?? "";
}

export function saveGatewayToken(token: string): void {
  safeSet("local", STORAGE_KEYS.gatewayToken, token);
}

/** PDF Analyzer 地址与 token。token 由服务首次启动时生成在 pdf-analyzer.token。 */
export function loadPdfUrl(): string {
  return safeGet("local", STORAGE_KEYS.pdfUrl) ?? DEFAULT_PDF_URL;
}

export function savePdfUrl(url: string): void {
  safeSet("local", STORAGE_KEYS.pdfUrl, url);
}

export function loadPdfToken(): string {
  return safeGet("local", STORAGE_KEYS.pdfToken) ?? safeGet("session", STORAGE_KEYS.pdfToken) ?? "";
}

export function savePdfToken(token: string): void {
  safeSet("local", STORAGE_KEYS.pdfToken, token);
}
