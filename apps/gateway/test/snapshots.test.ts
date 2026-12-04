import { describe, expect, it, beforeEach, afterEach } from "vitest";
import { readdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { authed, makeGateway, type TestGateway } from "./helpers.ts";

/**
 * 快照路由是"任意失败可回滚"这条验收标准的服务端一半。
 *
 * 重点验证：
 * 1. 加密落盘（明文不出现在文件里）；
 * 2. 客户端不能指定路径（避免任意文件写入）；
 * 3. 一键擦除真的清空；
 * 4. 鉴权与其它路由一致。
 */

/** 一段可识别的"文档内容"，用于验证落盘不是明文。 */
const SECRET_TEXT = "这是绝密的论文正文 ABCDEFG12345";

let gw: TestGateway;

beforeEach(async () => {
  gw = await makeGateway();
  await gw.app.ready();
});

afterEach(async () => {
  await gw?.close();
});

describe("POST /v1/snapshots", () => {
  it("写入成功并返回 SnapshotRef", async () => {
    const res = await gw.app.inject({
      method: "POST",
      url: "/v1/snapshots",
      headers: authed(gw.token),
      payload: { txId: "tx_1", data: Buffer.from(SECRET_TEXT).toString("base64") },
    });
    expect(res.statusCode).toBe(201);
    const body = res.json() as { snapshot: { snapshotId: string; kind: string; byteSize: number; encrypted: boolean } };
    expect(body.snapshot.snapshotId).toBeTruthy();
    expect(body.snapshot.kind).toBe("full-docx");
    expect(body.snapshot.encrypted).toBe(true);
  });

  it("缺 txId 或 data 时返回 400", async () => {
    const noTx = await gw.app.inject({
      method: "POST",
      url: "/v1/snapshots",
      headers: authed(gw.token),
      payload: { data: Buffer.from("x").toString("base64") },
    });
    expect(noTx.statusCode).toBe(400);

    const noData = await gw.app.inject({
      method: "POST",
      url: "/v1/snapshots",
      headers: authed(gw.token),
      payload: { txId: "t" },
    });
    expect(noData.statusCode).toBe(400);
  });

  it("没有 token 时被拒绝", async () => {
    const res = await gw.app.inject({
      method: "POST",
      url: "/v1/snapshots",
      payload: { txId: "tx_1", data: "eA==" },
    });
    expect(res.statusCode).toBe(401);
  });

  it("来自非白名单 Origin 的请求被拒绝", async () => {
    const res = await gw.app.inject({
      method: "POST",
      url: "/v1/snapshots",
      headers: { ...authed(gw.token), origin: "https://evil.example.com" },
      payload: { txId: "tx_1", data: "eA==" },
    });
    expect(res.statusCode).toBe(403);
  });
});

describe("加密落盘", () => {
  it("磁盘上的文件里搜不到明文（这是「默认加密」的唯一可信证据）", async () => {
    await gw.app.inject({
      method: "POST",
      url: "/v1/snapshots",
      headers: authed(gw.token),
      payload: { txId: "tx_enc", data: Buffer.from(SECRET_TEXT).toString("base64") },
    });

    const dir = join(gw.dataDir.path, "snapshots");
    const files = await readdir(dir);
    expect(files.length).toBeGreaterThan(0);

    // 明文可能是 UTF-8 也可能是 UTF-16，两种编码都要搜。
    const needleUtf8 = Buffer.from(SECRET_TEXT, "utf8");
    const needleUtf16 = Buffer.from(SECRET_TEXT, "utf16le");
    for (const name of files) {
      const raw = await readFile(join(dir, name));
      expect(raw.includes(needleUtf8), `${name} 含 UTF-8 明文`).toBe(false);
      expect(raw.includes(needleUtf16), `${name} 含 UTF-16 明文`).toBe(false);
    }
  });

  it("客户端无法指定落盘路径（快照目录由服务端决定）", async () => {
    // 请求体里塞 path 字段：schema 不认它，服务端只按 data 落盘。
    const res = await gw.app.inject({
      method: "POST",
      url: "/v1/snapshots",
      headers: authed(gw.token),
      payload: {
        txId: "tx_path",
        data: Buffer.from("x").toString("base64"),
        path: "C:/Windows/System32/evil.dll",
      },
    });
    expect(res.statusCode).toBe(201);
    const { snapshot } = res.json() as { snapshot: { storagePath: string } };
    // 落盘路径必须仍在快照目录内。
    expect(snapshot.storagePath.replace(/\\/g, "/")).toContain("snapshots");
    expect(snapshot.storagePath).not.toContain("evil.dll");
  });
});

describe("GET /v1/snapshots/:id", () => {
  it("读回的内容与写入一致（解密正确）", async () => {
    const put = await gw.app.inject({
      method: "POST",
      url: "/v1/snapshots",
      headers: authed(gw.token),
      payload: { txId: "tx_2", data: Buffer.from(SECRET_TEXT).toString("base64") },
    });
    const { snapshot } = put.json() as { snapshot: { snapshotId: string } };

    const get = await gw.app.inject({
      method: "GET",
      url: `/v1/snapshots/${snapshot.snapshotId}`,
      headers: authed(gw.token),
    });
    expect(get.statusCode).toBe(200);
    const body = get.json() as { data: string; byteSize: number };
    expect(Buffer.from(body.data, "base64").toString()).toBe(SECRET_TEXT);
    expect(body.byteSize).toBe(Buffer.byteLength(SECRET_TEXT));
  });

  it("不存在的快照返回 404（不泄露文件是否存在）", async () => {
    const res = await gw.app.inject({ method: "GET", url: "/v1/snapshots/nope", headers: authed(gw.token) });
    expect(res.statusCode).toBe(404);
    expect((res.json() as { error: { code: string } }).error.code).toBe("SnapshotNotFound");
  });
});

describe("GET /v1/snapshots?txId=", () => {
  it("按事务列出快照", async () => {
    await gw.app.inject({
      method: "POST",
      url: "/v1/snapshots",
      headers: authed(gw.token),
      payload: { txId: "tx_list", data: Buffer.from("a").toString("base64") },
    });
    const res = await gw.app.inject({ method: "GET", url: "/v1/snapshots?txId=tx_list", headers: authed(gw.token) });
    expect(res.statusCode).toBe(200);
    expect((res.json() as { snapshots: unknown[] }).snapshots).toHaveLength(1);
  });

  it("缺 txId 时返回 400", async () => {
    const res = await gw.app.inject({ method: "GET", url: "/v1/snapshots", headers: authed(gw.token) });
    expect(res.statusCode).toBe(400);
  });
});

describe("DELETE /v1/snapshots", () => {
  it("一键擦除清空全部快照", async () => {
    await gw.app.inject({
      method: "POST",
      url: "/v1/snapshots",
      headers: authed(gw.token),
      payload: { txId: "tx_purge", data: Buffer.from("x").toString("base64") },
    });

    const del = await gw.app.inject({ method: "DELETE", url: "/v1/snapshots", headers: authed(gw.token) });
    expect(del.statusCode).toBe(200);
    expect((del.json() as { removed: number }).removed).toBeGreaterThan(0);

    const stats = await gw.app.inject({ method: "GET", url: "/v1/snapshots/stats", headers: authed(gw.token) });
    expect((stats.json() as { stats: { count: number } }).stats.count).toBe(0);
  });

  it("删除单份快照后它就读不到了", async () => {
    const put = await gw.app.inject({
      method: "POST",
      url: "/v1/snapshots",
      headers: authed(gw.token),
      payload: { txId: "tx_del", data: Buffer.from("x").toString("base64") },
    });
    const { snapshot } = put.json() as { snapshot: { snapshotId: string } };

    const del = await gw.app.inject({
      method: "DELETE",
      url: `/v1/snapshots/${snapshot.snapshotId}`,
      headers: authed(gw.token),
    });
    expect(del.statusCode).toBe(200);

    const get = await gw.app.inject({
      method: "GET",
      url: `/v1/snapshots/${snapshot.snapshotId}`,
      headers: authed(gw.token),
    });
    expect(get.statusCode).toBe(404);
  });
});

describe("快照 ID 边界（路径穿越）", () => {
  /*
   * 持有本机 Gateway token 的调用方可以自由提交快照 ID，而存储层会把它拼进文件路径。
   * 之前没有任何校验：`../../secrets.json` 这样的 ID 能让"删除一份快照"
   * 变成"删除快照目录外的任意 .bin / .meta.json 文件"。
   *
   * 这两条测试守的是"路径穿越在路由层就被拦下"，而不是"删除失败"。
   */
  it("带路径分隔符的 ID 返回 404，且目录外的文件仍然存在", async () => {
    const victim = join(gw.dataDir.path, "victim.bin");
    await writeFile(victim, "不要删我", "utf8");

    for (const id of ["../victim", "..%2Fvictim", "snapshots/../../victim"]) {
      const res = await gw.app.inject({ method: "DELETE", url: `/v1/snapshots/${id}`, headers: authed(gw.token) });
      expect(res.statusCode, `DELETE ${id}`).toBe(404);
    }

    await expect(readFile(victim, "utf8")).resolves.toBe("不要删我");
  });

  it("读取非法 ID 也返回 404（不泄露「形态非法」这种可利用信息）", async () => {
    const res = await gw.app.inject({ method: "GET", url: "/v1/snapshots/..%5Cwindows%5Csystem32", headers: authed(gw.token) });
    expect(res.statusCode).toBe(404);
    expect((res.json() as { error: { code: string } }).error.code).toBe("SnapshotNotFound");
  });
});

describe("GET /v1/snapshots/stats", () => {
  it("返回占用统计（设置页用它展示「已用 X / 上限 Y」）", async () => {
    const res = await gw.app.inject({ method: "GET", url: "/v1/snapshots/stats", headers: authed(gw.token) });
    expect(res.statusCode).toBe(200);
    const { stats } = res.json() as {
      stats: { count: number; totalBytes: number; limitBytes: number; retentionDays: number };
    };
    expect(typeof stats.count).toBe("number");
    expect(stats.limitBytes).toBeGreaterThan(0);
    expect(stats.retentionDays).toBeGreaterThan(0);
  });
});
