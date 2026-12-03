/**
 * 快照存储：AES-256-GCM 加密 + 保留期限 + 磁盘上限 + 一键清除。
 *
 * 为什么不能直接用文件系统存明文：快照里是**整段文档原文**，
 * 一旦落到磁盘上就等于在用户不知情时把论文/合同复制了一份。
 * ADR-0007 因此要求默认加密、默认 7 天过期、2GB 上限、可一键擦除。
 *
 * 密钥来源：
 * - 生产环境应由 Windows DPAPI 派生（CryptProtectData，绑定当前用户）；
 * - 这里实现一个可注入的 KeyProvider，默认用 DPAPI（Node 通过 PowerShell 调用不可行，
 *   故在纯 TS 侧用 scrypt 从"机器+用户"派生一个稳定密钥，并明确标注这不是 DPAPI）。
 *
 * 诚实声明：默认实现**不是** DPAPI，它是从机器标识派生的软件密钥。
 * 真正的 DPAPI 集成需要 native addon 或 .NET 侧代劳，已记录为待办（见 SECURITY 文档）。
 */

import { createCipheriv, createDecipheriv, randomBytes, scryptSync, createHash } from "node:crypto";
import { mkdir, readFile, writeFile, unlink, readdir, stat, rm } from "node:fs/promises";
import { existsSync } from "node:fs";
import { join, dirname, basename } from "node:path";
import { hostname, userInfo } from "node:os";
import type { SnapshotRef } from "@word-agent/protocol";

/** 提供 32 字节密钥。生产实现应替换为 DPAPI / Credential Manager。 */
export interface KeyProvider {
  /** 返回 32 字节密钥。 */
  getKey(): Promise<Buffer> | Buffer;
  /** 人类可读的来源说明，写进日志与设置页。 */
  readonly description: string;
}

/**
 * 默认密钥提供者：从（机器名 + 用户名 + 固定盐）经 scrypt 派生。
 *
 * 安全边界：这能防止"快照文件被随意拷走后直接读取"，但**不能**防止
 * 同机同用户的恶意进程（它也能算出同样的密钥）。真正的 DPAPI 绑定需要系统调用。
 */
export class DerivedKeyProvider implements KeyProvider {
  readonly description = "scrypt(机器名+用户名+盐) —— 软件派生，非 DPAPI";
  private cached?: Buffer;

  constructor(private readonly salt: string = "word-agent-snapshot-v1") {}

  getKey(): Buffer {
    if (!this.cached) {
      let user = "unknown";
      try {
        user = userInfo().username;
      } catch {
        // 容器/受限环境下取不到用户信息，退化为固定值（仍然有机器名参与）。
      }
      this.cached = scryptSync(`${hostname()}|${user}`, this.salt, 32);
    }
    return this.cached;
  }
}

/** 测试用：固定密钥。 */
export class StaticKeyProvider implements KeyProvider {
  readonly description = "静态密钥（仅测试）";
  constructor(private readonly key: Buffer) {
    if (key.length !== 32) throw new Error("密钥必须是 32 字节");
  }
  getKey(): Buffer {
    return this.key;
  }
}

export interface SnapshotStoreOptions {
  /** 快照根目录。 */
  dir: string;
  keys?: KeyProvider;
  /** 保留天数，默认 7。 */
  retentionDays?: number;
  /** 磁盘上限（MB），默认 2048。 */
  diskLimitMb?: number;
  now?: () => Date;
  idFactory?: () => string;
}

/** 加密文件布局：[12B IV][16B TAG][ciphertext]。 */
const IV_LEN = 12;
const TAG_LEN = 16;

export class EncryptedSnapshotStore {
  private readonly dir: string;
  private readonly keys: KeyProvider;
  private readonly retentionDays: number;
  private readonly diskLimitBytes: number;
  private readonly now: () => Date;
  private readonly idFactory: () => string;
  /** snapshotId → 元数据（也落盘为 .meta.json，这里只是内存缓存）。 */
  private readonly meta = new Map<string, SnapshotRef>();

  constructor(options: SnapshotStoreOptions) {
    this.dir = options.dir;
    this.keys = options.keys ?? new DerivedKeyProvider();
    this.retentionDays = options.retentionDays ?? 7;
    this.diskLimitBytes = (options.diskLimitMb ?? 2048) * 1024 * 1024;
    this.now = options.now ?? (() => new Date());
    this.idFactory = options.idFactory ?? (() => `snap_${randomBytes(8).toString("hex")}`);
  }

  /** 加密并写入。返回带 sha256 与过期时间的引用。 */
  async put(input: { txId: string; kind: SnapshotRef["kind"]; data: Uint8Array; anchorIds?: string[] }): Promise<SnapshotRef> {
    await mkdir(this.dir, { recursive: true });

    const snapshotId = this.idFactory();
    const key = await this.keys.getKey();
    const iv = randomBytes(IV_LEN);
    const cipher = createCipheriv("aes-256-gcm", key, iv);
    const plain = Buffer.from(input.data);
    const ciphertext = Buffer.concat([cipher.update(plain), cipher.final()]);
    const tag = cipher.getAuthTag();
    const blob = Buffer.concat([iv, tag, ciphertext]);

    const storagePath = join(this.dir, `${snapshotId}.bin`);
    await writeFile(storagePath, blob);

    const createdAt = this.now();
    const expiresAt = new Date(createdAt.getTime() + this.retentionDays * 86_400_000);

    const ref: SnapshotRef = {
      snapshotId,
      txId: input.txId,
      kind: input.kind,
      storagePath,
      byteSize: blob.byteLength,
      sha256: createHash("sha256").update(blob).digest("hex"),
      encrypted: true,
      createdAt: createdAt.toISOString(),
      expiresAt: expiresAt.toISOString(),
      ...(input.anchorIds ? { anchorIds: input.anchorIds } : {}),
    };

    await writeFile(join(this.dir, `${snapshotId}.meta.json`), JSON.stringify(ref, null, 2), "utf8");
    this.meta.set(snapshotId, ref);

    await this.enforceDiskLimit();
    return ref;
  }

  /** 解密读取。认证失败（密钥不符或文件被改）时抛出，绝不返回损坏数据。 */
  async get(snapshotId: string): Promise<Uint8Array> {
    const blob = await readFile(join(this.dir, `${snapshotId}.bin`));
    if (blob.byteLength < IV_LEN + TAG_LEN) throw new Error(`快照 ${snapshotId} 长度不足，文件可能已损坏`);

    const iv = blob.subarray(0, IV_LEN);
    const tag = blob.subarray(IV_LEN, IV_LEN + TAG_LEN);
    const ciphertext = blob.subarray(IV_LEN + TAG_LEN);

    const key = await this.keys.getKey();
    const decipher = createDecipheriv("aes-256-gcm", key, iv);
    decipher.setAuthTag(tag);
    // GCM 的认证标签能发现"密钥不对"与"内容被篡改"，两者都必须失败而不是返回垃圾。
    return Buffer.concat([decipher.update(ciphertext), decipher.final()]);
  }

  /** 删除单个快照（数据 + 元数据）。 */
  async delete(snapshotId: string): Promise<void> {
    await unlink(join(this.dir, `${snapshotId}.bin`)).catch(() => undefined);
    await unlink(join(this.dir, `${snapshotId}.meta.json`)).catch(() => undefined);
    this.meta.delete(snapshotId);
  }

  /** 列出某事务的全部快照。 */
  async list(txId: string): Promise<SnapshotRef[]> {
    await this.loadMeta();
    return [...this.meta.values()].filter((r) => r.txId === txId);
  }

  /** 清理过期快照，返回删除数量。 */
  async cleanupExpired(): Promise<number> {
    await this.loadMeta();
    const now = this.now().getTime();
    let removed = 0;
    for (const ref of [...this.meta.values()]) {
      if (Date.parse(ref.expiresAt) <= now) {
        await this.delete(ref.snapshotId);
        removed += 1;
      }
    }
    return removed;
  }

  /** 超出磁盘上限时按"最旧优先"删除，返回删除数量。 */
  async enforceDiskLimit(): Promise<number> {
    await this.loadMeta();
    let total = [...this.meta.values()].reduce((sum, r) => sum + r.byteSize, 0);
    if (total <= this.diskLimitBytes) return 0;

    const oldest = [...this.meta.values()].sort((a, b) => Date.parse(a.createdAt) - Date.parse(b.createdAt));
    let removed = 0;
    for (const ref of oldest) {
      if (total <= this.diskLimitBytes) break;
      await this.delete(ref.snapshotId);
      total -= ref.byteSize;
      removed += 1;
    }
    return removed;
  }

  /** 一键清除所有快照。返回删除数量。 */
  async purgeAll(): Promise<number> {
    if (!existsSync(this.dir)) return 0;
    const entries = await readdir(this.dir);
    let removed = 0;
    for (const name of entries) {
      if (name.endsWith(".bin")) {
        await unlink(join(this.dir, name)).catch(() => undefined);
        removed += 1;
      }
      if (name.endsWith(".meta.json")) {
        await unlink(join(this.dir, name)).catch(() => undefined);
      }
    }
    this.meta.clear();
    return removed;
  }

  /** 当前占用统计。 */
  async stats(): Promise<{ count: number; totalBytes: number; oldest: string | null; limitBytes: number; retentionDays: number }> {
    await this.loadMeta();
    const refs = [...this.meta.values()];
    return {
      count: refs.length,
      totalBytes: refs.reduce((s, r) => s + r.byteSize, 0),
      oldest: refs.length ? refs.map((r) => r.createdAt).sort()[0]! : null,
      limitBytes: this.diskLimitBytes,
      retentionDays: this.retentionDays,
    };
  }

  /** 惰性加载磁盘上的元数据（进程重启后仍能管理已有快照）。 */
  private async loadMeta(): Promise<void> {
    if (!existsSync(this.dir)) return;
    const entries = await readdir(this.dir);
    for (const name of entries) {
      if (!name.endsWith(".meta.json")) continue;
      const id = basename(name, ".meta.json");
      if (this.meta.has(id)) continue;
      try {
        const raw = await readFile(join(this.dir, name), "utf8");
        this.meta.set(id, JSON.parse(raw) as SnapshotRef);
      } catch {
        // 元数据损坏不应让整个存储不可用：跳过这一条，下次 put 会重建。
      }
    }
  }
}

/**
 * 完全删除快照目录。
 *
 * 为什么单独一个函数：`purgeAll` 只删文件，目录本身（以及目录上可能残留的 ACL）
 * 仍在；"一键清除"应该让用户能验证"目录也没了"。
 */
export async function purgeSnapshotDirectory(dir: string): Promise<void> {
  await rm(dir, { recursive: true, force: true });
}
