/**
 * Provider 密钥存储（secrets.json，ACL 仅当前用户）。
 *
 * 为什么单独一个文件：计划 9.2 要求 API Key 不进入前端、不进入日志、不进入 providers.json。
 * 把写入集中在这里，就能在落盘前统一收紧 ACL，并且只在一处调用 restrictFileToCurrentUser。
 */

import { mkdir, readFile, rename, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import { randomBytes } from "node:crypto";
import { restrictFileToCurrentUser } from "../security.ts";

interface SecretsFile {
  version: 1;
  secrets: Record<string, string>;
}

export interface SecretStoreOptions {
  /** 是否收紧 ACL；测试中关闭以避免调用 icacls。 */
  restrictAcl?: boolean;
}

/**
 * 明文密钥仓库。
 * 之所以不做加密：密钥最终要发给上游，本机加密只能防"顺手一看"，
 * 真正的防线是 ACL + 不入日志 + 不出现在 API 响应里；需要更强保护时改接 DPAPI。
 */
export class SecretStore {
  private readonly filePath: string;
  private readonly restrictAcl: boolean;
  private cache: Record<string, string> | null = null;
  private writeChain: Promise<void> = Promise.resolve();

  constructor(filePath: string, options: SecretStoreOptions = {}) {
    this.filePath = filePath;
    this.restrictAcl = options.restrictAcl ?? true;
  }

  /** 读取单个密钥；不存在返回 null。 */
  async get(providerId: string): Promise<string | null> {
    const all = await this.load();
    return all[providerId] ?? null;
  }

  /** 判断是否已保存密钥，用于 Provider 列表展示，不暴露值。 */
  async has(providerId: string): Promise<boolean> {
    return (await this.get(providerId)) !== null;
  }

  /** 写入或覆盖密钥；空字符串视为删除。 */
  async set(providerId: string, secret: string): Promise<void> {
    const all = await this.load();
    if (secret.trim().length === 0) {
      delete all[providerId];
    } else {
      all[providerId] = secret;
    }
    await this.persist(all);
  }

  /** 删除密钥；不存在时静默成功，便于 Provider 删除流程保持幂等。 */
  async delete(providerId: string): Promise<void> {
    const all = await this.load();
    if (!(providerId in all)) return;
    delete all[providerId];
    await this.persist(all);
  }

  /** 返回所有已配置密钥的 Provider id（不含值），用于一致性检查。 */
  async ids(): Promise<string[]> {
    return Object.keys(await this.load());
  }

  private async load(): Promise<Record<string, string>> {
    if (this.cache) return { ...this.cache };
    try {
      const raw = await readFile(this.filePath, "utf8");
      const parsed = JSON.parse(raw) as Partial<SecretsFile>;
      const secrets: Record<string, string> = {};
      for (const [key, value] of Object.entries(parsed.secrets ?? {})) {
        if (typeof value === "string") secrets[key] = value;
      }
      this.cache = secrets;
      return { ...secrets };
    } catch {
      this.cache = {};
      return {};
    }
  }

  private async persist(secrets: Record<string, string>): Promise<void> {
    this.cache = { ...secrets };
    const payload: SecretsFile = { version: 1, secrets };
    // 先写临时文件再 rename：崩溃时不会留下半截 JSON 导致密钥全部丢失。
    const tmp = `${this.filePath}.${randomBytes(4).toString("hex")}.tmp`;
    this.writeChain = this.writeChain.then(async () => {
      await mkdir(dirname(this.filePath), { recursive: true });
      await writeFile(tmp, `${JSON.stringify(payload, null, 2)}\n`, { encoding: "utf8", mode: 0o600 });
      await rename(tmp, this.filePath);
      if (this.restrictAcl) await restrictFileToCurrentUser(this.filePath);
    });
    await this.writeChain;
  }
}
