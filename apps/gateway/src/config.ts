/**
 * Gateway 运行配置。
 *
 * 为什么集中在这里：端口、数据目录、超时、限流等参数会同时被 server/routes/providers 使用，
 * 分散读取 process.env 会让测试无法注入确定值，也无法保证"仅监听 127.0.0.1"这一硬约束只写一次。
 */

import { mkdirSync, rmSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";

/** Gateway 版本号，随包版本递增；/health 返回给加载项做兼容性判断。 */
export const GATEWAY_VERSION = "0.1.0";

/** 默认端口（计划 3.1：本地 Gateway 固定端口，便于加载项配置）。 */
export const DEFAULT_PORT = 5178;

/**
 * 强制回环地址。Gateway 只处理模型代理与会话，不持有任何 Word 对象；
 * 一旦监听 0.0.0.0 就等于把用户的 API Key 暴露给局域网，因此这里不提供配置项。
 */
export const LOOPBACK_HOST = "127.0.0.1";

export interface RateLimitConfig {
  /** 桶容量，即允许的瞬时突发请求数。 */
  capacity: number;
  /** 每秒补充的令牌数。 */
  refillPerSec: number;
}

export interface GatewayConfig {
  host: string;
  port: number;
  /** 数据目录：providers.json / secrets.json / sessions.jsonl / logs 的父目录。 */
  dataDir: string;
  /** X-WAI-Token 的存放文件（计划 4.9.5：%LOCALAPPDATA%\\WordAgent\\gateway.token）。 */
  tokenFile: string;
  logDir: string;
  /** 单次对话的整体超时（毫秒）。 */
  requestTimeoutMs: number;
  /** 上游空闲超时：超过该时长没有收到任何字节即判定超时。 */
  idleTimeoutMs: number;
  /** null 表示关闭限流（仅测试或单机调试时使用）。 */
  rateLimit: RateLimitConfig | null;
  /** 远程 Provider 是否必须显式声明 vendorConsent（计划 9.2：数据外发需任务级授权）。 */
  requireVendorConsent: boolean;
  /** 是否收紧新建文件的 ACL 到当前用户。 */
  restrictAcl: boolean;
  /** 是否把结构化日志同时打到 stdout。 */
  logToConsole: boolean;
}

/**
 * 计算默认数据目录。
 * 选择 LOCALAPPDATA 而不是仓库目录，是为了让 token 与密钥不随仓库被复制或提交。
 *
 * 只检查"路径非空"是不够的：在受管/受限环境下 LOCALAPPDATA 存在但**不可写**，
 * 服务会以 EPERM 直接退出，而错误信息只指向 gateway.token，很难定位。
 * 因此这里做一次真实写入探测，失败就按与 Word Bridge 相同的顺序回退，
 * 并把最终目录暴露在 /health 里，避免"看起来装了但启动不了"。
 */
export function defaultDataDir(env: NodeJS.ProcessEnv = process.env): string {
  const candidates: string[] = [];
  const override = env.WORDAGENT_STATE_DIR?.trim();
  if (override) candidates.push(override);

  const localAppData = env.LOCALAPPDATA;
  candidates.push(localAppData && localAppData.trim().length > 0 ? join(localAppData, "WordAgent") : join(homedir(), ".word-agent"));

  const temp = env.TEMP || env.TMP;
  if (temp) candidates.push(join(temp, "WordAgent"));

  for (const dir of candidates) {
    if (isWritableDir(dir)) return dir;
  }
  // 全部不可写时返回首选路径：让启动阶段报出明确错误，而不是悄悄换目录。
  return candidates[candidates.length - 1] ?? join(homedir(), ".word-agent");
}

/** 真实写入探测。只判断"目录存在"发现不了权限问题。 */
function isWritableDir(dir: string): boolean {
  try {
    mkdirSync(dir, { recursive: true });
    const probe = join(dir, ".write-probe");
    writeFileSync(probe, "ok");
    rmSync(probe, { force: true });
    return true;
  } catch {
    return false;
  }
}

function readInt(value: string | undefined, fallback: number): number {
  if (!value) return fallback;
  const parsed = Number.parseInt(value, 10);
  return Number.isFinite(parsed) ? parsed : fallback;
}

function readBool(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  const normalized = value.trim().toLowerCase();
  if (["1", "true", "yes", "on"].includes(normalized)) return true;
  if (["0", "false", "no", "off"].includes(normalized)) return false;
  return fallback;
}

/**
 * 从环境变量解析配置。所有取值都有默认值，缺省即可直接启动。
 * 显式传入 env 而不是直接读 process.env，是为了让测试构造隔离的配置。
 */
export function resolveConfig(env: NodeJS.ProcessEnv = process.env): GatewayConfig {
  const dataDir = env.WAI_GATEWAY_DATA_DIR?.trim() || defaultDataDir(env);
  const tokenFile = env.WAI_GATEWAY_TOKEN_FILE?.trim() || join(dataDir, "gateway.token");
  const logDir = env.WAI_GATEWAY_LOG_DIR?.trim() || join(dataDir, "logs");
  const capacity = readInt(env.WAI_GATEWAY_RATE_CAPACITY, 60);
  const refill = readInt(env.WAI_GATEWAY_RATE_REFILL_PER_SEC, 2);
  return {
    host: LOOPBACK_HOST,
    port: readInt(env.WAI_GATEWAY_PORT ?? env.PORT, DEFAULT_PORT),
    dataDir,
    tokenFile,
    logDir,
    requestTimeoutMs: readInt(env.WAI_GATEWAY_TIMEOUT_MS, 120_000),
    idleTimeoutMs: readInt(env.WAI_GATEWAY_IDLE_TIMEOUT_MS, 60_000),
    rateLimit: capacity > 0 ? { capacity, refillPerSec: Math.max(1, refill) } : null,
    requireVendorConsent: readBool(env.WAI_REQUIRE_VENDOR_CONSENT, true),
    restrictAcl: readBool(env.WAI_RESTRICT_ACL, true),
    logToConsole: readBool(env.WAI_LOG_CONSOLE, false),
  };
}
