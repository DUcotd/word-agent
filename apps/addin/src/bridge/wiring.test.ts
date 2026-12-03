import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 服务端实现了的端点，客户端必须有调用点。
 *
 * Word Bridge 有 8 个端点，其中三个客户端方法（exportPdf / saveCopy / undoRecord）
 * 在 addin 里**从来没有被调用过**。
 *
 * `saveCopy` 尤其关键：HTTP 契约第 95 行明确写
 *
 * > `documentPathUnchanged` / `documentNameUnchanged` 是 Phase 0 验证
 * > SaveCopyAs 无副作用的关键证据，必须真实读回 Document.FullName 前后对比。
 *
 * 而 addin 从来不调用它 —— 那条"另存副本不会动原文档"的验证链是断的。
 * 根因是能力清单里没有 `ComBridge.saveCopy`，于是没有工具能声明依赖它。
 */

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, "../../../..");

function read(rel: string): string {
  return readFileSync(resolve(repoRoot, rel), "utf8");
}

describe("Bridge 客户端方法与能力清单对账", () => {
  const client = read("apps/addin/src/bridge/client.ts");
  const capability = read("packages/protocol/src/capability.ts");
  const specs = read("packages/tools/src/specs/pageTools.ts") + read("packages/tools/src/specs/readTools.ts");

  it("saveCopy 在能力清单里有对应项", () => {
    /*
     * toContain 够用：能力清单是一个字面量联合类型，
     * 名字出现在里面就等于「声明了这个能力」，没有第二种使用方式。
     */
    expect(capability).toContain("ComBridge.saveCopy");
  });

  it("saveCopy 有工具声明依赖它（否则永远没人调）", () => {
    /*
     * 同理：requires 数组是唯一的声明方式。
     * 「声明了但没人调」由下一条（执行器里有 client.saveCopy）覆盖。
     */
    expect(specs).toContain("ComBridge.saveCopy");
  });

  it("saveCopy 在执行器里有调用点", () => {
    const executor = read("apps/addin/src/agent/toolExecutor.ts");
    expect(executor).toMatch(/client\.saveCopy\(/);
  });

  it("执行器真的检查了「原文档是否被改动」", () => {
    /*
     * 只调用不检查等于白调：那两个字段的全部价值就在于
     * 「另存副本把原文件改了」这件事必须被说出来。
     *
     * 必须匹配**比较形态**（=== false 或 !== true），而不是只查字段名出现过——
     * 第六十七、六十八轮都栽在"字段名出现过就算通过"上。
     */
    const executor = read("apps/addin/src/agent/toolExecutor.ts");
    expect(executor).toMatch(/saved\.documentPathUnchanged\s*===\s*false/);
    expect(executor).toMatch(/saved\.documentNameUnchanged\s*===\s*false/);
  });

  it("saveCopy 的结果类型与契约一致（两个 boolean）", () => {
    const block = /export interface SaveCopyResult \{([\s\S]*?)\n\}/.exec(client)?.[1] ?? "";
    expect(block).toContain("documentPathUnchanged: boolean");
    expect(block).toContain("documentNameUnchanged: boolean");
  });
});