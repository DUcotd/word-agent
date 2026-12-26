import { describe, expect, it } from "vitest";
import { mkdtemp, rm, readFile, writeFile, readdir } from "node:fs/promises";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";
import { randomBytes } from "node:crypto";
import {
  DerivedKeyProvider,
  EncryptedSnapshotStore,
  StaticKeyProvider,
  isValidSnapshotId,
  purgeSnapshotDirectory,
} from "./encryptedSnapshotStore.js";

/**
 * 快照里存的是文档原文，所以这里的每条测试都在验证"不该被看到的东西看不到"：
 * 落盘是密文、密钥不对读不出来、篡改能被发现、过期会被清、超限会淘汰。
 */

const NOW = new Date("2026-12-02T00:00:00.000Z");

async function makeStore(options: { retentionDays?: number; diskLimitMb?: number; key?: Buffer; now?: () => Date } = {}) {
  const dir = await mkdtemp(join(tmpdir(), "wa-snap-"));
  const store = new EncryptedSnapshotStore({
    dir,
    keys: options.key ? new StaticKeyProvider(options.key) : new StaticKeyProvider(Buffer.alloc(32, 7)),
    retentionDays: options.retentionDays,
    diskLimitMb: options.diskLimitMb,
    now: options.now ?? (() => NOW),
  });
  return { dir, store };
}

describe("加密快照存储", () => {
  it("写入后能原样读回", async () => {
    const { dir, store } = await makeStore();
    try {
      const payload = new TextEncoder().encode("<w:p>正文内容</w:p>");
      const ref = await store.put({ txId: "tx1", kind: "ooxml-fragment", data: payload, anchorIds: ["p1"] });

      expect(ref.encrypted).toBe(true);
      const out = await store.get(ref.snapshotId);
      expect(new TextDecoder().decode(out)).toBe("<w:p>正文内容</w:p>");
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("落盘内容不是明文（这是加密的意义所在）", async () => {
    const { dir, store } = await makeStore();
    try {
      const secret = "这是一段绝不能被明文落盘的论文正文";
      const ref = await store.put({ txId: "tx1", kind: "full-docx", data: new TextEncoder().encode(secret) });

      const raw = await readFile(ref.storagePath);
      // 直接搜 UTF-8 与 UTF-16 两种编码，都不能命中。
      expect(raw.includes(Buffer.from(secret, "utf8"))).toBe(false);
      expect(raw.includes(Buffer.from(secret, "utf16le"))).toBe(false);
      // 也不应包含明显的中文明文片段
      expect(raw.toString("utf8")).not.toContain("论文正文");
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("密钥不对时解密失败而不是返回垃圾", async () => {
    const dir = await mkdtemp(join(tmpdir(), "wa-snap-"));
    try {
      const writer = new EncryptedSnapshotStore({ dir, keys: new StaticKeyProvider(Buffer.alloc(32, 1)) });
      const ref = await writer.put({ txId: "tx1", kind: "full-docx", data: new TextEncoder().encode("secret") });

      const reader = new EncryptedSnapshotStore({ dir, keys: new StaticKeyProvider(Buffer.alloc(32, 2)) });
      await expect(reader.get(ref.snapshotId)).rejects.toThrow();
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("内容被篡改时 GCM 认证失败", async () => {
    const { dir, store } = await makeStore();
    try {
      const ref = await store.put({ txId: "tx1", kind: "ooxml-fragment", data: new TextEncoder().encode("original") });

      const blob = await readFile(ref.storagePath);
      blob[blob.length - 1] ^= 0xff; // 翻转最后一字节
      await writeFile(ref.storagePath, blob);

      await expect(store.get(ref.snapshotId)).rejects.toThrow();
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("每次写入使用不同 IV（相同明文产生不同密文）", async () => {
    const { dir, store } = await makeStore();
    try {
      const data = new TextEncoder().encode("same content");
      const a = await store.put({ txId: "tx1", kind: "ooxml-fragment", data });
      const b = await store.put({ txId: "tx1", kind: "ooxml-fragment", data });

      const blobA = await readFile(a.storagePath);
      const blobB = await readFile(b.storagePath);
      expect(blobA.equals(blobB)).toBe(false);
      expect(blobA.subarray(0, 12).equals(blobB.subarray(0, 12))).toBe(false);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("过期快照被清理", async () => {
    let clock = NOW.getTime();
    const { dir, store } = await makeStore({ retentionDays: 7, now: () => new Date(clock) });
    try {
      const ref = await store.put({ txId: "tx1", kind: "full-docx", data: new Uint8Array([1, 2, 3]) });

      expect(await store.cleanupExpired()).toBe(0);

      clock += 8 * 86_400_000; // 前进 8 天
      expect(await store.cleanupExpired()).toBe(1);
      await expect(store.get(ref.snapshotId)).rejects.toThrow();
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("超出磁盘上限时按最旧优先淘汰", async () => {
    let clock = NOW.getTime();
    // 上限 1MB，每条 400KB，写 4 条必然超限。
    const { dir, store } = await makeStore({ diskLimitMb: 1, now: () => new Date(clock) });
    try {
      const chunk = randomBytes(400 * 1024);
      const refs = [];
      for (let i = 0; i < 4; i += 1) {
        refs.push(await store.put({ txId: `tx${i}`, kind: "full-docx", data: chunk }));
        clock += 1000;
      }

      const stats = await store.stats();
      expect(stats.totalBytes).toBeLessThanOrEqual(1024 * 1024);
      // 最早那条应该被删掉
      await expect(store.get(refs[0]!.snapshotId)).rejects.toThrow();
      // 最新那条还在
      await expect(store.get(refs[3]!.snapshotId)).resolves.toBeDefined();
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("purgeAll 之后磁盘上不再有快照文件", async () => {
    const { dir, store } = await makeStore();
    try {
      await store.put({ txId: "tx1", kind: "full-docx", data: new Uint8Array([1]) });
      await store.put({ txId: "tx2", kind: "ooxml-fragment", data: new Uint8Array([2]) });

      const removed = await store.purgeAll();
      expect(removed).toBe(2);

      const remaining = (await readdir(dir)).filter((n) => n.endsWith(".bin"));
      expect(remaining).toHaveLength(0);
      expect((await store.stats()).count).toBe(0);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("purgeSnapshotDirectory 之后目录本身也不存在", async () => {
    const { dir, store } = await makeStore();
    await store.put({ txId: "tx1", kind: "full-docx", data: new Uint8Array([1]) });
    await purgeSnapshotDirectory(dir);
    await expect(readFile(join(dir, "anything"))).rejects.toThrow();
  });

  it("list 按事务过滤", async () => {
    const { dir, store } = await makeStore();
    try {
      await store.put({ txId: "txA", kind: "ooxml-fragment", data: new Uint8Array([1]) });
      await store.put({ txId: "txA", kind: "ooxml-fragment", data: new Uint8Array([2]) });
      await store.put({ txId: "txB", kind: "full-docx", data: new Uint8Array([3]) });

      expect(await store.list("txA")).toHaveLength(2);
      expect(await store.list("txB")).toHaveLength(1);
      expect(await store.list("txC")).toHaveLength(0);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("进程重启后仍能管理已有快照（元数据从磁盘恢复）", async () => {
    const { dir, store } = await makeStore();
    try {
      const ref = await store.put({ txId: "tx1", kind: "full-docx", data: new TextEncoder().encode("persisted") });

      // 新实例模拟重启：必须沿用同一固定时钟，否则真实时钟早于/晚于 NOW 都会让用例随时间失效
      const reopened = new EncryptedSnapshotStore({ dir, keys: new StaticKeyProvider(Buffer.alloc(32, 7)), now: () => NOW });
      expect(await reopened.list("tx1")).toHaveLength(1);
      const out = await reopened.get(ref.snapshotId);
      expect(new TextDecoder().decode(out)).toBe("persisted");
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});

describe("路径边界", () => {
  /*
   * 快照 ID 会被直接拼进文件路径。持有 Gateway token 的调用方可以任意提交 ID，
   * 所以"ID 是外部输入"这件事必须在这里被当成前提，而不是假设调用方守规矩。
   */
  it("拒绝把 ../ 拼进路径", async () => {
    const { dir, store } = await makeStore();
    const outside = join(dir, "..", "outside.bin");
    await writeFile(outside, "目录外的东西");
    try {
      await expect(store.get("../outside")).rejects.toThrow();
      await expect(store.delete("../outside")).rejects.toThrow();
      // 文件必须还在：拒绝读取/删除不等于"顺手删掉了"。
      await expect(readFile(outside, "utf8")).resolves.toBe("目录外的东西");
    } finally {
      await rm(dir, { recursive: true, force: true });
      await rm(outside, { force: true });
    }
  });

  it("拒绝绝对路径与非法字符", async () => {
    const { dir, store } = await makeStore();
    try {
      for (const id of ["C:/windows/system32/evil", "/etc/passwd", "snap:stream", ".hidden", ""]) {
        await expect(store.get(id), id).rejects.toThrow();
      }
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("purgeAll 只删自己写出来的文件名（不误删目录里的其它文件）", async () => {
    const { dir, store } = await makeStore();
    try {
      await store.put({ txId: "tx1", kind: "full-docx", data: new Uint8Array([1]) });
      // 两种"不是我们写的"文件：后缀不匹配的，以及目录外的。
      await writeFile(join(dir, "notes.txt"), "不是快照");
      const outside = join(dir, "..", `${basename(dir)}-outside.bin`);
      await writeFile(outside, "目录外");

      const removed = await store.purgeAll();
      expect(removed).toBe(1);
      await expect(readFile(join(dir, "notes.txt"), "utf8")).resolves.toBe("不是快照");
      await expect(readFile(outside, "utf8")).resolves.toBe("目录外");
      await rm(outside, { force: true });
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});

describe("保留期在读取时生效", () => {
  /*
   * 之前只有 put() 会清理过期快照：一台不常写快照的机器上，
   * 半年前的文档正文仍然读得回来——"默认 7 天过期"变成了
   * "下次写快照时才过期"，而用户以为它早就没了。
   */
  it("过期后即使不写新快照，读取也会失败并删除文件", async () => {
    let clock = NOW.getTime();
    const { dir, store } = await makeStore({ retentionDays: 7, now: () => new Date(clock) });
    try {
      const ref = await store.put({ txId: "tx1", kind: "full-docx", data: new TextEncoder().encode("过期正文") });
      await expect(store.get(ref.snapshotId)).resolves.toBeDefined();

      clock += 8 * 86_400_000;
      await expect(store.get(ref.snapshotId)).rejects.toThrow();
      // 不只是"拒绝读"，文件本身也要被删掉——否则它还会占着磁盘。
      await expect(readFile(ref.storagePath)).rejects.toThrow();
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("重启后（内存缓存为空）读取同样执行保留期检查", async () => {
    let clock = NOW.getTime();
    const { dir, store } = await makeStore({ retentionDays: 7, now: () => new Date(clock) });
    try {
      const ref = await store.put({ txId: "tx1", kind: "full-docx", data: new TextEncoder().encode("过期正文") });
      clock += 8 * 86_400_000;

      // 新实例 = 进程重启：meta 缓存是空的，只能靠磁盘上的元数据判断。
      const reopened = new EncryptedSnapshotStore({
        dir,
        keys: new StaticKeyProvider(Buffer.alloc(32, 7)),
        retentionDays: 7,
        now: () => new Date(clock),
      });
      await expect(reopened.get(ref.snapshotId)).rejects.toThrow();
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});

describe("密钥提供者", () => {
  it("DerivedKeyProvider 稳定返回 32 字节且同一进程内一致", () => {
    const p = new DerivedKeyProvider();
    const a = p.getKey();
    const b = p.getKey();
    expect(a).toHaveLength(32);
    expect(a.equals(b)).toBe(true);
  });

  it("不同盐产生不同密钥", () => {
    const a = new DerivedKeyProvider("salt-a").getKey();
    const b = new DerivedKeyProvider("salt-b").getKey();
    expect(a.equals(b)).toBe(false);
  });

  it("StaticKeyProvider 拒绝非 32 字节密钥", () => {
    expect(() => new StaticKeyProvider(Buffer.alloc(16))).toThrow();
  });

  it("额外的秘密材料会改变派生结果（默认盐写在源码里，不算秘密）", () => {
    const withoutSecret = new DerivedKeyProvider().getKey();
    const withSecret = new DerivedKeyProvider(undefined, "gateway-token").getKey();
    expect(withoutSecret.equals(withSecret)).toBe(false);
  });

  it("isValidSnapshotId 只接受服务端发行的形态", () => {
    expect(isValidSnapshotId("snap_1a2b3c4d")).toBe(true);
    expect(isValidSnapshotId("snap-1A2b")).toBe(true);
    for (const bad of ["../x", "a/b", "a\\b", ".hidden", "", "a".repeat(200), "snap:ads"]) {
      expect(isValidSnapshotId(bad), bad).toBe(false);
    }
  });
});
