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
 * 读盘时按地址重新判定 isLocal。
 *
 * 为什么不能直接信任落盘值：旧版本把调用方传来的 `isLocal: false` 原样存了下来
 * （`input.isLocal ?? ... ?? isLocalUrl(...)` 的 ?? 短路），于是 127.0.0.1 的本地模型
 * 在 providers.json 里永久标着 isLocal=false。只修 upsert 不够——那份坏记录还躺在盘上，
 * 每次启动都会被读回来，用户必须手动重存一遍 Provider 才能恢复。
 *
 * 这里以地址为准重算：本地就是本地，私有网段保留显式声明，公网一律算远程。
 */
function reconcileIsLocal(record: ProviderRecord): ProviderRecord {
  const derived = isLocalUrl(record.baseUrl) || (record.isLocal === true && isPrivateHost(record.baseUrl));
  return derived === record.isLocal ? record : { ...record, isLocal: derived };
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
    const baseUrl = input.baseUrl.replace(/\/+$/, "");
    /*
     * isLocal 不能由调用方随配置"顺带"声明。
     *
     * 它是**数据外发授权**的开关：标成 local 就免掉了 vendorConsent。
     * 之前 `input.isLocal ?? existing?.isLocal ?? isLocalUrl(...)` 让调用方
     * 可以把任意远程地址标成本地，网关只看到 isLocal=true 就放行。
     *
     * 现在只认地址本身：本地就是本地（127.0.0.1 / localhost / ::1），
     * 远程就是远程。调用方仍可以显式声明（比如局域网内的自建推理服务），
     * 但那必须是**它自己的责任**，且地址变化时要重新确认（见 needsReconsent）。
     */
    /*
     * isLocal 只由**当前地址**决定，不继承任何旧标记。
     *
     * 旧标记跟着走是最危险的一种：Provider 原本指向 127.0.0.1（本地），
     * 用户把地址改成一家云服务商，而 isLocal=true 仍然留在记录里——
     * 网关于是认为"不涉及外发"，跳过了 vendorConsent 检查。
     *
     * 允许显式声明的唯一情形：地址是**私有网段**（局域网内自建推理服务）。
     * 公网地址无论调用方怎么声明都不算本地。
     */
    const record: ProviderRecord = {
      id: input.id,
      label: input.label,
      baseUrl,
      model: input.model,
      capability,
      isLocal: isLocalUrl(baseUrl) || (input.isLocal === true && isPrivateHost(baseUrl)),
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
    const keyRevoked = await this.revokeSecretOnAddressChange(input.id, existing, record);
    if (input.apiKey !== undefined) {
      await this.secrets.set(input.id, input.apiKey);
    }
    return { ...cloneRecord(record), hasSecret: await this.secrets.has(input.id), keyRevoked };
  }

  /**
   * 地址变更时，原有的 API Key 必须失效。
   *
   * 为什么：密钥是**发给某个地址**的凭证。用户把 baseUrl 从自己的服务商
   * 改成另一家（或改成一个中间人地址）时，如果密钥还留着，
   * 下一次请求就会把原服务商的密钥发给新地址——用户完全不知道这件事发生过。
   *
   * 返回 true 表示"密钥已被清除，需要重新填写"。
   */
  private async revokeSecretOnAddressChange(
    id: string,
    previous: ProviderRecord | null,
    next: ProviderRecord,
  ): Promise<boolean> {
    if (!previous) return false;
    if (previous.baseUrl === next.baseUrl) return false;
    /*
     * 地址一变，旧密钥一律作废——即使本次也提供了新密钥：
     * 先删再写，保证不会出现"旧密钥还留在盘上"的中间态。
     */
    await this.secrets.delete(id);
    return true;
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
        ? parsed.providers.filter(isProviderRecord).map(reconcileIsLocal).map(cloneRecord)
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

/**
 * 是否是私有网段地址（局域网内自建推理服务）。
 *
 * 这类地址可以显式声明 isLocal=true：内容没有离开用户自己的网络。
 * 公网地址不行——那正是"外发"的定义。
 */
export function isPrivateHost(baseUrl: string): boolean {
  try {
    const host = new URL(baseUrl).hostname.toLowerCase().replace(/^\[|\]$/g, "");
    if (host === "localhost") return true;
    // IPv6 字面量必须真的含冒号；不能按 fc/fd 前缀判断普通域名——
    // 否则 https://fdic.gov、https://fc.example.com 会被误判为私有网段，
    // 允许声明 isLocal=true 而绕过数据外发确认。
    if (host.includes(":")) {
      return host === "::1" || host === "::" || host.startsWith("fe80:") || /^f[cd][0-9a-f]{2}:/i.test(host);
    }
    const parts = host.split(".").map((part) => Number.parseInt(part, 10));
    if (parts.length !== 4 || parts.some((part) => !Number.isInteger(part) || part < 0 || part > 255)) return false;
    const [a, b] = parts as [number, number, number, number];
    if (a === 10) return true;
    if (a === 127) return true;
    if (a === 192 && b === 168) return true;
    if (a === 172 && b >= 16 && b <= 31) return true;
    if (a === 169 && b === 254) return true;
    return false;
  } catch {
    return false;
  }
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
