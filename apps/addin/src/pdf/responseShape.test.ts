import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * HTTP 响应类型必须与服务端实际返回的形状一致。
 *
 * `AnalyzeResult.marginConfidence` 被声明成 `number`，
 * 而 pdf-analyzer 返回的是 `{ top, left, right, bottom }` 对象。
 *
 * 类型对不上有两个后果：
 * 1. 想读它的人（如果真有）会被类型骗；
 * 2. 更常见的是**没人敢读**——于是这个字段一直沉默，
 *    连同它承载的重要信息（右/下边距可能高估）一起被丢掉。
 *
 * 这类错误编译器不会报，因为响应是 `as AnalyzeResult` 断言来的。
 */

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, "../../../..");

function read(rel: string): string {
  return readFileSync(resolve(repoRoot, rel), "utf8");
}

describe("PDF Analyzer 的响应类型与服务端一致", () => {
  const client = read("apps/addin/src/pdf/client.ts");
  const server = read("services/pdf-analyzer/pdf_analyzer/analyze.py");

  it("marginConfidence 在客户端是对象，不是数字", () => {
    /*
     * 类型声明是跨行的（{ top?: string; left?: string; … }），
     * 单行正则会截断，所以取声明所在的那一段文本。
     */
    const index = client.indexOf("marginConfidence?");
    expect(index).toBeGreaterThan(-1);
    const block = client.slice(index, index + 200);
    expect(block).not.toMatch(/marginConfidence\?:\s*number/);
    for (const side of ["top", "left", "right", "bottom"]) {
      expect(block).toContain(side);
    }
  });

  it("服务端确实返回这四个方向的字符串", () => {
    // 服务端形如 {"top": "lower-bound", "left": "lower-bound", ...}
    expect(server).toMatch(/marginConfidence["\']?\s*:\s*\{[^}]*"top"/);
    expect(server).toContain("lower-bound");
    expect(server).toContain("upper-bound");
  });

  it("执行器真的把 marginConfidence 传给模型", () => {
    const executor = read("apps/addin/src/agent/toolExecutor.ts");
    expect(executor).toContain("marginConfidence: analyzed.marginConfidence");
    expect(executor).toContain("marginWarning");
  });
});