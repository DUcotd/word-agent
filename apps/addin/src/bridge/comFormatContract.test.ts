import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * COM 排版的**客户端 ↔ 服务端契约**守卫。
 *
 * 之前侧栏发 `paragraphs`、服务端读 `paragraphFormat`：请求被 400 拒掉，
 * 而界面上看起来只是"排版功能坏了"。契约测试用的是手写 JSON，
 * 所以侧栏发错字段也能通过——这正是这条守卫存在的理由：
 * 它检查的是**侧栏真实发出的字段名**。
 */

const here = dirname(fileURLToPath(import.meta.url));
const read = (rel: string): string => readFileSync(resolve(here, rel), "utf8");

describe("COM 排版契约", () => {
  const client = read("../bridge/client.ts");
  const executor = read("../agent/toolExecutor.ts");
  const server = read("../../../../services/word-bridge/Models/Requests.cs");

  it("客户端发的是契约字段名 paragraphFormat / tableRowFormat", () => {
    expect(client).toMatch(/paragraphFormat/);
    expect(client).toMatch(/tableRowFormat/);
    // 请求体里不能再用历史别名（服务端仍接受，但客户端必须发契约名）。
    expect(client).not.toMatch(/body:\s*\{[^}]*\bparagraphs\b/);
  });

  it("服务端仍然接受历史别名（避免已发布侧栏直接坏掉）", () => {
    expect(server).toMatch(/JsonPropertyName\("paragraphs"\)/);
    expect(server).toMatch(/JsonPropertyName\("tableRows"\)/);
  });

  it("两个别名同时出现时服务端失败关闭", () => {
    expect(server).toMatch(/HasConflictingParagraphAliases/);
    expect(server).toMatch(/HasConflictingTableRowAliases/);
  });

  it("客户端检查服务端的 ok 与 rejected", () => {
    /*
     * 服务端在"部分生效"时返回 ok=false + applied>0 + rejected[...]。
     * 只看 applied 会把"改了一半"当成成功，而用户以为整段排版都调好了。
     */
    expect(executor).toMatch(/result\.rejected/);
    expect(executor).toMatch(/result\.ok\s*!==\s*true/);
  });

  it("响应里带了 rejected 与 observedFingerprint 字段", () => {
    expect(server).toMatch(/JsonPropertyName\("rejected"\)/);
    expect(server).toMatch(/JsonPropertyName\("rejectedCount"\)/);
    expect(server).toMatch(/JsonPropertyName\("observedFingerprint"\)/);
  });

  it("客户端把预览指纹随请求发出去（服务端在写入前核对）", () => {
    expect(client).toMatch(/expectedFingerprint/);
    expect(executor).toMatch(/expectedFingerprint/);
    expect(server).toMatch(/JsonPropertyName\("expectedFingerprint"\)/);
  });

  it("幂等键不再拼时间戳（否则每次重试都是新 key，幂等失效）", () => {
    const comPath = executor.slice(executor.indexOf("async function tryComParagraphLayout"));
    const operationKey = /const operationKey = ([^;]+);/.exec(comPath)?.[1] ?? "";
    expect(operationKey).toContain("stableHash");
    expect(operationKey).not.toContain("Date.now()");
  });

  it("服务端在写入前登记幂等（超时后重试不会写第二次）", () => {
    const endpoints = read("../../../../services/word-bridge/Http/ApiEndpoints.cs");
    const tryBegin = endpoints.indexOf("operations.TryBegin(request.OperationKey)");
    const execute = endpoints.indexOf("var command = new FormatCommand(request);");
    expect(tryBegin).toBeGreaterThan(-1);
    expect(execute).toBeGreaterThan(-1);
    expect(tryBegin).toBeLessThan(execute);
  });
});
