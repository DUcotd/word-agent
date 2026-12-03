/**
 * 本地桥安全原语：token 文件、ACL 收紧、Origin 白名单、常量时间比较。
 *
 * 为什么单独成文件：这些函数同时被 server.ts（启动时生成 token）、鉴权钩子和
 * Provider 密钥存储使用，任何一处实现走样都会削弱"仅本机可用"的前提。
 */

import { chmod, mkdir, readFile, writeFile } from "node:fs/promises";
import { randomBytes, timingSafeEqual } from "node:crypto";
import { dirname } from "node:path";
import { execFile } from "node:child_process";
import { promisify } from "node:util";

const execFileAsync = promisify(execFile);

/**
 * Origin 白名单：只接受加载项任务窗格的来源。
 * 通配端口是因为开发期 Vite 端口会变，但主机名必须是 localhost / 127.0.0.1。
 */
const ALLOWED_ORIGIN_PATTERNS: readonly RegExp[] = [
  /^https:\/\/localhost(:\d{1,5})?$/i,
  /^http:\/\/localhost(:\d{1,5})?$/i,
  /^https:\/\/127\.0\.0\.1(:\d{1,5})?$/i,
  /^http:\/\/127\.0\.0\.1(:\d{1,5})?$/i,
];

/**
 * 判断 Origin 是否可信。
 * 没有 Origin 的请求（Node 脚本、健康检查、supervisor）放行：它们不是浏览器，
 * 无法被恶意网页伪造；真正防的是浏览器跨站请求，那一定带 Origin。
 */
export function isOriginAllowed(origin: string | undefined | null): boolean {
  if (!origin) return true;
  return ALLOWED_ORIGIN_PATTERNS.some((pattern) => pattern.test(origin));
}

/** 常量时间比较，避免通过响应时间侧信道逐字节猜 token。 */
export function safeEqual(a: string, b: string): boolean {
  const bufA = Buffer.from(a, "utf8");
  const bufB = Buffer.from(b, "utf8");
  if (bufA.length !== bufB.length) return false;
  return timingSafeEqual(bufA, bufB);
}

export interface AclResult {
  ok: boolean;
  detail?: string;
}

/**
 * 把文件权限收紧到当前用户。
 * Windows 上 chmod 只影响只读位，必须用 icacls 移除继承并只授权当前用户；
 * 失败不抛异常——某些文件系统（FAT、网络盘）不支持 ACL，此时至少记录告警。
 */
export async function restrictFileToCurrentUser(filePath: string): Promise<AclResult> {
  try {
    await chmod(filePath, 0o600);
  } catch (error) {
    return { ok: false, detail: `chmod 失败: ${(error as Error).message}` };
  }
  if (process.platform !== "win32") return { ok: true };
  const user = process.env.USERNAME;
  if (!user) return { ok: false, detail: "缺少 USERNAME，无法收紧 ACL" };
  try {
    await execFileAsync("icacls", [filePath, "/inheritance:r", "/grant:r", `${user}:F`], {
      windowsHide: true,
    });
    return { ok: true };
  } catch (error) {
    return { ok: false, detail: `icacls 失败: ${(error as Error).message}` };
  }
}

export interface EnsureTokenOptions {
  /** 是否在生成后收紧 ACL；测试中关闭以避免调用 icacls。 */
  restrictAcl?: boolean;
}

export interface EnsureTokenResult {
  token: string;
  /** true 表示本次启动新生成（首次启动或文件缺失）。 */
  created: boolean;
  aclWarning?: string;
}

/**
 * 读取 token 文件；不存在则生成并落盘。
 * 为什么不用固定 token：本机任意进程都能访问 127.0.0.1，固定值等于没有鉴权。
 */
export async function ensureToken(tokenFile: string, options: EnsureTokenOptions = {}): Promise<EnsureTokenResult> {
  try {
    const existing = (await readFile(tokenFile, "utf8")).trim();
    if (existing.length >= 16) return { token: existing, created: false };
  } catch {
    // 文件不存在或不可读：走生成流程
  }
  const token = randomBytes(32).toString("hex");
  await mkdir(dirname(tokenFile), { recursive: true });
  await writeFile(tokenFile, `${token}\n`, { encoding: "utf8", mode: 0o600 });
  if (options.restrictAcl === false) return { token, created: true };
  const acl = await restrictFileToCurrentUser(tokenFile);
  return acl.ok ? { token, created: true } : { token, created: true, aclWarning: acl.detail };
}

/** 从请求头读取 X-WAI-Token；大小写不敏感，因为不同客户端会规范化头名。 */
export function readTokenHeader(headers: Record<string, unknown>): string | null {
  const raw = headers["x-wai-token"];
  if (typeof raw === "string" && raw.trim().length > 0) return raw.trim();
  if (Array.isArray(raw) && typeof raw[0] === "string") return raw[0].trim();
  return null;
}
