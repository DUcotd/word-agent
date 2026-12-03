import { describe, expect, it, vi } from "vitest";
import { mkdtemp, rm, readdir } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { StaticKeyProvider, EncryptedSnapshotStore } from "../snapshots/encryptedSnapshotStore.js";
import type { SnapshotStore } from "@word-agent/engine";
import type { SnapshotRef } from "@word-agent/protocol";

/**
 * 事务层只认识 SnapshotStore 接口（put/get/delete/list），
 * 加密、保留期限、磁盘上限是存储实现的事。
 *
 * 这组测试验证两件事：
 * 1. EncryptedSnapshotStore 能直接当作 TransactionManager 的 SnapshotStore 注入；
 * 2. 即使写的是密文，事务层拿到的 byteSize / kind / txId 语义仍然正确。
 */

function asTransactionStore(store: EncryptedSnapshotStore): SnapshotStore {
  return {
    put: (input) => store.put(input),
    get: (id) => store.get(id),
    delete: (id) => store.delete(id),
    list: (txId) => store.list(txId),
  };
}

describe("EncryptedSnapshotStore 作为 TransactionManager 的 SnapshotStore", () => {
  it("满足 SnapshotStore 接口形状", async () => {
    const dir = await mkdtemp(join(tmpdir(), "wa-int-"));
    try {
      const encrypted = new EncryptedSnapshotStore({ dir, keys: new StaticKeyProvider(Buffer.alloc(32, 3)) });
      const store: SnapshotStore = asTransactionStore(encrypted);

      const ref: SnapshotRef = await store.put({
        txId: "tx-1",
        kind: "ooxml-fragment",
        data: new TextEncoder().encode("<w:p>before</w:p>"),
        anchorIds: ["p1"],
      });

      expect(ref.txId).toBe("tx-1");
      expect(ref.kind).toBe("ooxml-fragment");
      expect(ref.encrypted).toBe(true);
      expect(ref.byteSize).toBeGreaterThan(0);

      const back = await store.get(ref.snapshotId);
      expect(new TextDecoder().decode(back)).toBe("<w:p>before</w:p>");

      expect(await store.list("tx-1")).toHaveLength(1);
      await store.delete(ref.snapshotId);
      expect(await store.list("tx-1")).toHaveLength(0);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("事务提交后清理快照，磁盘不留残片", async () => {
    const dir = await mkdtemp(join(tmpdir(), "wa-int-"));
    try {
      const encrypted = new EncryptedSnapshotStore({ dir, keys: new StaticKeyProvider(Buffer.alloc(32, 4)) });
      const store = asTransactionStore(encrypted);

      const a = await store.put({ txId: "tx-1", kind: "ooxml-fragment", data: new Uint8Array([1]) });
      const b = await store.put({ txId: "tx-1", kind: "ooxml-fragment", data: new Uint8Array([2]) });

      // 模拟"事务提交成功后清理临时副本"（ADR-0007）
      await store.delete(a.snapshotId);
      await store.delete(b.snapshotId);

      const bins = (await readdir(dir)).filter((n) => n.endsWith(".bin"));
      expect(bins).toHaveLength(0);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("大快照（整篇 docx）也能正确往返", async () => {
    const dir = await mkdtemp(join(tmpdir(), "wa-int-"));
    try {
      const encrypted = new EncryptedSnapshotStore({ dir, keys: new StaticKeyProvider(Buffer.alloc(32, 5)) });
      const store = asTransactionStore(encrypted);

      // 1MB 伪随机内容，验证不会因为分块/缓冲出问题
      const big = new Uint8Array(1024 * 1024);
      for (let i = 0; i < big.length; i += 1) big[i] = (i * 31) % 256;

      const ref = await store.put({ txId: "tx-big", kind: "full-docx", data: big });
      const back = await store.get(ref.snapshotId);

      expect(back.byteLength).toBe(big.byteLength);
      expect(Buffer.from(back).equals(Buffer.from(big))).toBe(true);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
