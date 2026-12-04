import { describe, expect, it, afterEach, vi } from "vitest";
import { bootstrapOffice } from "./host.js";

/**
 * 启动阶段的失败模式比功能 bug 更伤：
 * 用户打开侧栏看到一片空白，既不知道在加载也不知道已经失败，
 * 只会得出"这个加载项是坏的"这个结论，然后卸载。
 *
 * 这里测的就是那几种情况下能否**快速**给出可读结论。
 */

afterEach(() => {
  vi.unstubAllGlobals();
  delete (globalThis as unknown as { Office?: unknown }).Office;
});

describe("Office.js 未加载", () => {
  it("立刻返回而不是等满超时", async () => {
    // 没有 Office 全局对象 = 脚本没加载成功。
    const started = Date.now();
    const host = await bootstrapOffice({ timeoutMs: 15_000 });
    const elapsed = Date.now() - started;

    expect(host.isWord).toBe(false);
    // 关键断言：不能干等 15 秒。给 1 秒余量足够覆盖 CI 抖动。
    expect(elapsed).toBeLessThan(1_000);
  });

  it("错误码是 OfficeScriptMissing，而不是笼统的 OfficeNotReady", async () => {
    const host = await bootstrapOffice({ timeoutMs: 15_000 });
    expect(host.readyError?.code).toBe("OfficeScriptMissing");
  });

  it("错误消息给出可操作的排查方向（网络/代理）", async () => {
    const host = await bootstrapOffice({ timeoutMs: 15_000 });
    const message = host.readyError?.message ?? "";
    // 用户看到"加载失败"没法行动；看到"检查网络与代理"才知道该做什么。
    expect(message).toMatch(/网络|代理|appsforoffice/);
  });

  it("降级信息里 readOnly 为 true（防止非 Word 环境下误判可写）", async () => {
    const host = await bootstrapOffice({});
    expect(host.readOnly).toBe(true);
    expect(host.fullName).toBeNull();
  });

  it("tries Microsoft's alternate script after the primary script fails", async () => {
    const primary = { remove: vi.fn() };
    const fallback = { src: "", onload: null as (() => void) | null, remove: vi.fn() };
    vi.stubGlobal("document", {
      getElementById: () => primary,
      createElement: () => fallback,
      head: {
        append: () => {
          const info = { host: "Word", platform: "PC" };
          vi.stubGlobal("Office", {
            onReady: (callback: (value: typeof info) => void) => {
              callback(info);
              return Promise.resolve(info);
            },
          });
          fallback.onload?.();
        },
      },
    });

    expect((await bootstrapOffice({ timeoutMs: 100 })).isWord).toBe(true);
    expect(primary.remove).toHaveBeenCalledOnce();
    expect(fallback.src).toBe("https://appsforoffice.microsoft.com/lib/1/hosted/office.js");
    expect(fallback.remove).not.toHaveBeenCalled();
  });
});
