/**
 * Provider 记录存储（JSON 文件）。
 *
 * 为什么不用 SQLite：Provider 数量是个位数，JSON 便于人工排查与备份；
 * 并发写通过串行化 Promise 链 + 临时文件 rename 保证原子性。
 */

import { mkdir, readFile, rename, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import { randomBytes } from "node:crypto";
import type { ProviderCapability } from "@word-agent/protocol";
import {
  applyCapabilityOverride,
  defaultCapability,
  type ProviderInput,
  type ProviderRecord,
  type ProviderView,
} from "./types.ts";
import type { SecretStore } from "./secrets.ts";

interface ProviderFile {
  version: 1;
  providers: ProviderRecord[];
}

export interface ProviderStoreOptions {
  now?: () => Date;
  secrets: SecretStore;
}

/**
 * Provider 仓库。
 * 所有对外方法返回的都是**副本**，避免调用方改到内部状态导致落盘内容与内存不一致。
 */
export class ProviderStore {
  private readonly filePath: string;
  private readonly secrets: SecretStore;
  private readonly now: () => Date;
  private cache: ProviderRecord[] | null = null;
  private writeChain: Promise<void> = Promise.resolve();

  constructor(filePath: string, options: ProviderStoreOptions) {
    this.filePath = filePath;
    this.secrets = options.secrets;
    this.now = options.now ?? (() => new Date());
  }

  /** 列出全部 Provider（不含密钥），附带 hasSecret。 */
  async list(): Promise<ProviderView[]> {
    const records = await this.load();
    const ids = new Set(await this.secrets.ids());
    return records.map((record) => ({ ...cloneRecord(record), hasSecret: ids.has(record.id) }));
  }

  /** 按 id 读取；不存在返回 null。 */
  async get(id: string): Promise<ProviderView | null> {
    const records = await this.load();
    const found = records.find((record) => record.id === id);
    if (!found) return null;
    return { ...cloneRecord(found), hasSecret: await this.secrets.has(id) };
  }

  /**
   * 新增或更新 Provider。
   * 更新时若未提供 apiKey，则保留原有密钥——避免用户改个模型名就把 Key 清空。
   */
  async upsert(input: ProviderInput): Promise<ProviderView> {
    const records = await this.load();
    const timestamp = this.now().toISOString();
    const index = records.findIndex((record) => record.id === input.id);
    const existing = index >= 0 ? records[index]! : null;
    const baseCapability =
      existing?.capability ?? defaultCapability({ providerId: input.id, model: input.model, now: timestamp });
    const capability: ProviderCapability = applyCapabilityOverride(
      {
        ...baseCapability,
        providerId: input.id,
        model: input.model,
        // 声明的模型变了，旧探测结果不再可信，回落到 declared。
        ...(existing && existing.model !== input.model ? { source: "declared" as const, verifiedAt: timestamp } : {}),
      },
      input.capability,
    );
    const record: ProviderRecord = {
      id: input.id,
      label: input.label,
      baseUrl: input.baseUrl.replace(/\/+$/, ""),
      model: input.model,
      capability,
      isLocal: input.isLocal ?? existing?.isLocal ?? isLocalUrl(input.baseUrl),
      enabled: input.enabled ?? existing?.enabled ?? true,
      headers: input.headers ?? existing?.headers ?? {},
      createdAt: existing?.createdAt ?? timestamp,
      updatedAt: timestamp,
    };
    if (index >= 0) {
      records[index] = record;
    } else {
      records.push(record);
    }
    await this.persist(records);
    if (input.apiKey !== undefined) {
      await this.secrets.set(input.id, input.apiKey);
    }
    return { ...cloneRecord(record), hasSecret: await this.secrets.has(input.id) };
  }

  /** 删除 Provider 及其密钥；返回是否命中。 */
  async remove(id: string): Promise<boolean> {
    const records = await this.load();
    const next = records.filter((record) => record.id !== id);
    if (next.length === records.length) return false;
    await this.persist(next);
    await this.secrets.delete(id);
    return true;
  }

  /** 探测后写回能力档案。source 固定为 probed，保留 verifiedAt 作为可信时间。 */
  async updateCapability(id: string, capability: ProviderCapability): Promise<ProviderView | null> {
    const records = await this.load();
    const index = records.findIndex((record) => record.id === id);
    if (index < 0) return null;
    const record: ProviderRecord = {
      ...records[index]!,
      capability,
      updatedAt: this.now().toISOString(),
    };
    records[index] = record;
    await this.persist(records);
    return { ...cloneRecord(record), hasSecret: await this.secrets.has(id) };
  }

  private async load(): Promise<ProviderRecord[]> {
    if (this.cache) return this.cache.map(cloneRecord);
    try {
      const raw = await readFile(this.filePath, "utf8");
      const parsed = JSON.parse(raw) as Partial<ProviderFile>;
      const providers = Array.isArray(parsed.providers)
        ? parsed.providers.filter(isProviderRecord).map(cloneRecord)
        : [];
      this.cache = providers;
      return providers.map(cloneRecord);
    } catch {
      this.cache = [];
      return [];
    }
  }

  private async persist(records: ProviderRecord[]): Promise<void> {
    this.cache = records.map(cloneRecord);
    const payload: ProviderFile = { version: 1, providers: this.cache };
    const tmp = `${this.filePath}.${randomBytes(4).toString("hex")}.tmp`;
    this.writeChain = this.writeChain.then(async () => {
      await mkdir(dirname(this.filePath), { recursive: true });
      await writeFile(tmp, `${JSON.stringify(payload, null, 2)}\n`, "utf8");
      await rename(tmp, this.filePath);
    });
    await this.writeChain;
  }
}

function cloneRecord(record: ProviderRecord): ProviderRecord {
  return {
    ...record,
    headers: { ...record.headers },
    capability: { ...record.capability, reasoningParams: { ...record.capability.reasoningParams } },
  };
}

function isProviderRecord(value: unknown): value is ProviderRecord {
  if (!value || typeof value !== "object") return false;
  const record = value as Partial<ProviderRecord>;
  return typeof record.id === "string" && typeof record.baseUrl === "string" && typeof record.model === "string";
}

/** 判断是否本地模型端点；本地模型不涉及数据外发，可免 vendorConsent。 */
export function isLocalUrl(baseUrl: string): boolean {
  try {
    const url = new URL(baseUrl);
    return ["localhost", "127.0.0.1", "::1", "[::1]", "0.0.0.0"].includes(url.hostname.toLowerCase());
  } catch {
    return false;
  }
}
