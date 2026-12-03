import { describe, expect, it, vi, afterEach } from "vitest";
import { restoreFromSnapshot } from "./snapshot.js";

/**
 * "恢复到执行前"是失败消息里对用户的承诺，所以它必须真的能工作。
 *
 * 关键设计约束：Office.js **没有**用 docx 字节还原当前文档的 API，
 * 因此快照存的是正文 OOXML，恢复走 body.insertOoxml(xml, "Replace")。
 * 这条路径能还原正文，但还原不了页眉页脚/脚注/批注——
 * 所以 UI 必须在确认对话框里写清楚，不能假装是完整还原。
 */

const GATEWAY = { baseUrl: "http://127.0.0.1:5178", token: "t" };

afterEach(() => {
  delete (globalThis as unknown as { Word?: unknown }).Word;
  vi.restoreAllMocks();
});

function stubWord(): { inserted: string[] } {
  const inserted: string[] = [];
  (globalThis as unknown as { Word: unknown }).Word = {
    run: async (batch: (ctx: unknown) => Promise<unknown>) => {
      const context = {
        document: {
          body: {
            insertOoxml: (xml: string) => {
              inserted.push(xml);
              return { value: undefined };
            },
          },
        },
        sync: async () => undefined,
      };
      return batch(context);
    },
  };
  return { inserted };
}

describe("restoreFromSnapshot", () => {
  it("把快照内容写回正文", async () => {
    const xml = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>';
    vi.stubGlobal("fetch", vi.fn(async () => new Response(JSON.stringify({ data: Buffer.from(xml).toString("base64") }), { status: 200 })));
    const { inserted } = stubWord();

    const result = await restoreFromSnapshot({ gateway: GATEWAY, snapshotId: "s1" });
    expect(result.restoredChars).toBe(xml.length);
    expect(inserted).toHaveLength(1);
    expect(inserted[0]).toContain("<w:body>");
  });

  it("拒绝用空快照覆盖正文（那是不可逆的数据丢失）", async () => {
    vi.stubGlobal("fetch", vi.fn(async () => new Response(JSON.stringify({ data: "" }), { status: 200 })));
    stubWord();

    await expect(restoreFromSnapshot({ gateway: GATEWAY, snapshotId: "empty" })).rejects.toThrow(/空/);
  });

  it("快照不存在时抛出可读错误（不静默成功）", async () => {
    vi.stubGlobal("fetch", vi.fn(async () => new Response(JSON.stringify({ error: { code: "SnapshotNotFound" } }), { status: 404 })));
    stubWord();

    await expect(restoreFromSnapshot({ gateway: GATEWAY, snapshotId: "gone" })).rejects.toThrow(/404/);
  });

  it("Word 写入失败时不吞掉异常（用户必须知道恢复没成功）", async () => {
    vi.stubGlobal("fetch", vi.fn(async () => new Response(JSON.stringify({ data: Buffer.from("<w:body/>").toString("base64") }), { status: 200 })));
    (globalThis as unknown as { Word: unknown }).Word = {
      run: async () => {
        throw new Error("Word 忙");
      },
    };

    await expect(restoreFromSnapshot({ gateway: GATEWAY, snapshotId: "s1" })).rejects.toThrow();
  });
});
