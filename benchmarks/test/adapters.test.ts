import { describe, expect, it } from "vitest";
import { WordHostAdapter } from "../src/adapters/wordHost.ts";

function makeCase() {
  return {
    id: "t-001",
    document: "fixtures/a.docx",
    mode: "Edit" as const,
    task: "任务",
    preconditions: [],
    expect: {},
    postconditions: [],
    metrics: { maxLatencyMs: null, maxToolCalls: null, maxHumanInterventions: null },
    suite: "tool" as const,
    requires: [],
    tags: [],
  };
}

describe("WordHostAdapter.availability", () => {
  it("未配置宿主地址时返回 no-word-host", async () => {
    const adapter = new WordHostAdapter({ baseUrl: "" });
    const availability = await adapter.availability();
    expect(availability.available).toBe(false);
    expect(availability.code).toBe("no-word-host");
    expect(availability.reason).toContain("WAI_BENCH_HOST_URL");
  });

  it("宿主不可达时返回 no-word-host 而不是抛异常", async () => {
    const adapter = new WordHostAdapter({
      baseUrl: "http://127.0.0.1:1",
      fetchImpl: (async () => {
        throw new TypeError("fetch failed");
      }) as typeof fetch,
    });
    const availability = await adapter.availability();
    expect(availability.available).toBe(false);
    expect(availability.code).toBe("no-word-host");
  });

  it("健康检查非 200 时返回 no-word-host", async () => {
    const adapter = new WordHostAdapter({
      baseUrl: "http://127.0.0.1:5199",
      fetchImpl: (async () => new Response("nope", { status: 503 })) as typeof fetch,
    });
    const availability = await adapter.availability();
    expect(availability.available).toBe(false);
    expect(availability.reason).toContain("503");
  });

  it("健康检查 ok=true 时可用", async () => {
    const adapter = new WordHostAdapter({
      baseUrl: "http://127.0.0.1:5199",
      fetchImpl: (async () => new Response(JSON.stringify({ ok: true }), { status: 200 })) as typeof fetch,
    });
    expect(await adapter.availability()).toEqual({ available: true });
  });
});

describe("WordHostAdapter.run", () => {
  it("原样采用宿主返回的 passed 与 observed", async () => {
    const adapter = new WordHostAdapter({
      baseUrl: "http://127.0.0.1:5199",
      fetchImpl: (async () =>
        new Response(JSON.stringify({ passed: false, observed: { n: 44 }, baseline: { n: 45 } }), {
          status: 200,
        })) as typeof fetch,
    });
    const outcome = await adapter.run(makeCase(), {
      signal: new AbortController().signal,
      timeoutMs: 1000,
      documentPath: "D:/bench/fixtures/a.docx",
    });
    expect(outcome.passed).toBe(false);
    expect(outcome.observed.n).toBe(44);
  });

  it("宿主返回非 200 时抛错（由 runner 归类为 adapter-error）", async () => {
    const adapter = new WordHostAdapter({
      baseUrl: "http://127.0.0.1:5199",
      fetchImpl: (async () => new Response("boom", { status: 500 })) as typeof fetch,
    });
    await expect(
      adapter.run(makeCase(), {
        signal: new AbortController().signal,
        timeoutMs: 1000,
        documentPath: "D:/bench/fixtures/a.docx",
      }),
    ).rejects.toThrow(/宿主执行失败/);
  });
});
