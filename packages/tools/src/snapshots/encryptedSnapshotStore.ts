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
import { mkdir, readFile, writeFile, unlink, readdir, rm, realpath } from "node:fs/promises";
import { existsSync } from "node:fs";
import { basename, join, resolve } from "node:path";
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

  /**
   * @param salt 额外盐值。**默认值只能用于兼容旧快照**：它写在源码里，
   *   任何拿到仓库的人都能算出密钥，唯一的秘密只剩"机器名 + 用户名"——
   *   而这两个恰恰是同一台机器上任何进程都能读到的。
   *   生产环境必须由 Gateway 传入 `secret`（来自用户态密钥文件）。
   * @param secret 额外的进程级秘密（通常是 Gateway 的密钥文件内容）。
   */
  constructor(
    private readonly salt: string = LEGACY_SALT,
    private readonly secret: string = "",
  ) {}

  getKey(): Buffer {
    if (!this.cached) {
      let user = "unknown";
      try {
        user = userInfo().username;
      } catch {
        // 容器/受限环境下取不到用户信息，退化为固定值（仍然有机器名参与）。
      }
      /*
       * 派生材料必须包含**至少一项只有本机进程能拿到的东西**。
       * 之前只有 机器名|用户名 —— 同机任何进程都能算出同一把密钥，
       * "加密落盘"于是只剩防拷贝，挡不住同机读取。
       */
      const material = [hostname(), user, this.salt, this.secret].join("|");
      this.cached = scryptSync(material, SNAPSHOT_KDF_SALT, 32);
    }
    return this.cached;
  }
}

/** 旧版本写死的那段盐，仅为兼容已存在的快照而保留。 */
export const LEGACY_SALT = "word-agent-snapshot-v1";

/** scrypt 的固定内部盐（与用户可见的 salt 分开，避免两者相互抵消）。 */
const SNAPSHOT_KDF_SALT = "word-agent-snapshot-kdf-v2";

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

/**
 * 快照 ID 的合法形态。
 *
 * 为什么必须白名单：`get`/`delete` 收到的 id 会被直接拼进文件路径，
 * 而调用方（HTTP 接口）拿到的是**外部输入**。`../../secrets.json` 这样的 id
 * 会让"删除一份快照"变成"删除快照目录外的任意 .bin/.meta.json 文件"。
 *
 * 服务端自己发行的 id 形如 `snap_1a2b3c4d5e6f7a8b`（idFactory 默认实现）。
 * 这里不要求前缀完全一致（允许注入自定义 idFactory），但只接受
 * 字母数字、下划线与短横线，且不得以点开头——足以排除一切路径穿越。
 */
const SAFE_SNAPSHOT_ID = /^[A-Za-z0-9][A-Za-z0-9_-]{0,127}$/;

/** id 不合法时抛这个，调用方据此返回 404 而不是 500。 */
export class InvalidSnapshotIdError extends Error {
  constructor(readonly snapshotId: string) {
    super(`快照 ID 不合法：${snapshotId.slice(0, 40)}`);
    this.name = "InvalidSnapshotIdError";
  }
}

/**
 * 快照已过期（并已在本次访问中被删除）。
 *
 * 与"不存在"分开是为了让日志能回答"用户说恢复失败，到底是没存过还是过期了"——
 * 对调用方而言两者都是 404，不泄露更多信息。
 */
export class SnapshotExpiredError extends Error {
  constructor(readonly snapshotId: string) {
    super(`快照已过期：${snapshotId.slice(0, 40)}`);
    this.name = "SnapshotExpiredError";
  }
}

export function isValidSnapshotId(id: string): boolean {
  return typeof id === "string" && SAFE_SNAPSHOT_ID.test(id);
}

/**
 * child 是否位于 parent 之内（按路径分段比较，大小写不敏感）。
 *
 * 不用 `child.startsWith(parent)`：`C:\snap` 会匹配到 `C:\snapshot-evil`。
 * 分段比较 + 尾部分隔符是唯一稳妥的写法。
 */
export function isInside(parent: string, child: string): boolean {
  const normalize = (value: string): string[] =>
    resolve(value)
      .replace(/[\\/]+$/, "")
      .split(/[\\/]+/)
      .filter((part) => part.length > 0)
      .map((part) => part.toLowerCase());
  const parentParts = normalize(parent);
  const childParts = normalize(child);
  if (childParts.length <= parentParts.length) return false;
  return parentParts.every((part, index) => childParts[index] === part);
}

export class EncryptedSnapshotStore {
  private readonly dir: string;
  private readonly keys: KeyProvider;
  private readonly retentionDays: number;
  private readonly diskLimitBytes: number;
  private readonly now: () => Date;
  private readonly idFactory: () => string;
  /** snapshotId → 元数据（也落盘为 .meta.json，这里只是内存缓存）。 */
  private readonly meta = new Map<string, SnapshotRef>();
  /**
   * 解析后的快照目录绝对路径（含真实大小写与符号链接解析）。
   *
   * 惰性求值：构造时目录可能还不存在，而 `realpath` 要求路径存在。
   * 每次文件操作前都会重新确认，避免"目录被替换成指向别处的链接"。
   */
  private resolvedDir: string | null = null;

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

    const storagePath = await this.filePathOf(snapshotId, ".bin");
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

    await writeFile(await this.filePathOf(snapshotId, ".meta.json"), JSON.stringify(ref, null, 2), "utf8");
    this.meta.set(snapshotId, ref);

    await this.enforceDiskLimit();
    return ref;
  }

  /** 解密读取。认证失败（密钥不符或文件被改）时抛出，绝不返回损坏数据。 */
  async get(snapshotId: string): Promise<Uint8Array> {
    /*
     * 读取路径也要执行保留期检查。
     *
     * 之前只有 put() 会清理过期快照：一台不常写快照的机器上，
     * 半年后仍能读回半年前的文档正文——"默认 7 天过期"变成了
     * "下次写快照时才过期"，而用户以为它早就没了。
     *
     * 这里只删**这一条**（顺带的），不做全量扫描：读取是热路径，
     * 全量扫描的代价随快照数量线性增长，而全量清理由 cleanupExpired 负责。
     */
    await this.evictIfExpired(snapshotId);
    const blob = await readFile(await this.filePathOf(snapshotId, ".bin"));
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
    /*
     * 删除前同样校验：这里是最危险的一处——一次 unlink 就能删掉目录外的文件。
     * 非法 id 直接抛错，不"静默忽略"：静默会让调用方以为删掉了。
     */
    const bin = await this.filePathOf(snapshotId, ".bin");
    const meta = await this.filePathOf(snapshotId, ".meta.json");
    await unlink(bin).catch(() => undefined);
    await unlink(meta).catch(() => undefined);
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
    const root = await this.ensureResolvedDir();
    const entries = await readdir(this.dir);
    let removed = 0;
    for (const name of entries) {
      /*
       * 只删"我们自己写出来的那两种文件名"。
       *
       * 之前是按后缀匹配（endsWith(".bin")）：只要目录里出现一个
       * `something.bin` 就会被删掉，而它可能根本不是快照。
       * 现在先剥出 id 再校验，删的每一条都能对应到一份真实快照。
       */
      const suffix = name.endsWith(".meta.json") ? ".meta.json" : name.endsWith(".bin") ? ".bin" : null;
      if (!suffix) continue;
      const id = name.slice(0, name.length - suffix.length);
      if (!isValidSnapshotId(id)) continue;
      const target = resolve(this.dir, name);
      if (!isInside(root, target)) continue;
      await unlink(target).catch(() => undefined);
      if (suffix === ".bin") removed += 1;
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

  /**
   * 若这份快照已过期，就删除它（数据 + 元数据），并抛错让调用方得到 404。
   *
   * 元数据优先从内存缓存取，其次读磁盘——进程重启后缓存是空的，
   * 而"重启之后过期快照仍然能读"正是之前的问题。
   */
  private async evictIfExpired(snapshotId: string): Promise<void> {
    const ref = this.meta.get(snapshotId) ?? (await this.readMetaOf(snapshotId));
    if (!ref) return;
    const expiresAt = Date.parse(ref.expiresAt);
    if (!Number.isFinite(expiresAt)) return;
    if (expiresAt > this.now().getTime()) return;
    await this.delete(snapshotId);
    throw new SnapshotExpiredError(snapshotId);
  }

  /** 读取单份快照的元数据；不存在、损坏或 id 非法时返回 null。 */
  private async readMetaOf(snapshotId: string): Promise<SnapshotRef | null> {
    if (!isValidSnapshotId(snapshotId)) return null;
    try {
      const raw = await readFile(await this.filePathOf(snapshotId, ".meta.json"), "utf8");
      const parsed = JSON.parse(raw) as SnapshotRef;
      return typeof parsed?.expiresAt === "string" ? parsed : null;
    } catch {
      return null;
    }
  }

  /**
   * 把 snapshotId 解析成快照目录内的绝对路径。
   *
   * 两道闸门，缺一不可：
   * 1. id 必须是白名单字符（挡住 `../`、绝对路径、NTFS 备用数据流 `a.b:c`）；
   * 2. 解析后的路径必须仍在快照目录内（挡住符号链接/目录被替换的情形）。
   *
   * 只做第 1 条是不够的：目录本身可能是指向别处的符号链接，
   * 那时 `join(dir, id)` 仍在"目录内"，却指向了别的地方。
   */
  private async filePathOf(snapshotId: string, suffix: ".bin" | ".meta.json"): Promise<string> {
    if (!isValidSnapshotId(snapshotId)) throw new InvalidSnapshotIdError(snapshotId);
    const root = await this.ensureResolvedDir();
    const candidate = resolve(this.dir, `${snapshotId}${suffix}`);
    if (!isInside(root, candidate)) {
      throw new InvalidSnapshotIdError(snapshotId);
    }
    return candidate;
  }

  /** 取得（并在必要时创建）快照目录的真实路径。 */
  private async ensureResolvedDir(): Promise<string> {
    await mkdir(this.dir, { recursive: true });
    this.resolvedDir = await realpath(this.dir);
    return this.resolvedDir;
  }

  /** 惰性加载磁盘上的元数据（进程重启后仍能管理已有快照）。 */
  private async loadMeta(): Promise<void> {
    if (!existsSync(this.dir)) return;
    const entries = await readdir(this.dir);
    for (const name of entries) {
      if (!name.endsWith(".meta.json")) continue;
      const id = basename(name, ".meta.json");
      // 磁盘上可能存在不符合命名规则的文件（被手工放进来的、旧版本残留的）。
      // 它们不参与 list/stats，也就不会被 delete/purge 之外的路径碰到。
      if (!isValidSnapshotId(id)) continue;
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
