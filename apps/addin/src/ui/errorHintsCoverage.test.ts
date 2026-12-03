import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync, statSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { zhCN } from "../i18n/zh-CN.js";
import { enUS } from "../i18n/en-US.js";

/**
 * 每个会呈现给用户的错误码，都必须有一句「该怎么办」。
 *
 * 为什么需要这条守卫：错误消息是写给开发者看的（"上游拒绝鉴权（HTTP 401）：invalid_api_key"），
 * 而用户唯一需要知道的是"Key 不对，去设置里换一个"。
 *
 * 第六十六轮审计时发现三个码没有建议：
 *
 * | 码 | 场景 | 用户看到 |
 * |---|---|---|
 * | AdapterFailure | Word 调用失败（最常见） | 一句英文技术描述 |
 * | Cancelled | 用户自己取消 | 同上 |
 * | Internal | 程序内部错误 | 同上 |
 *
 * 前两个是用户最常遇到的，恰恰最缺说明。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");
const repoRoot = resolve(here, "../../../..");

/** 从执行层收集所有会被抛出的错误码。 */
function errorCodes(): Set<string> {
  const codes = new Set<string>();
  const files = [
    join(srcRoot, "agent/toolExecutor.ts"),
    join(srcRoot, "agent/planExecutor.ts"),
    join(srcRoot, "agent/agentClient.ts"),
    join(srcRoot, "office/writer.ts"),
    join(srcRoot, "bridge/client.ts"),
    join(srcRoot, "gateway/client.ts"),
  ];
  for (const file of files) {
    let source: string;
    try {
      source = readFileSync(file, "utf8");
    } catch {
      continue; // 文件不存在就跳过（不让守卫因为路径变动而误报）
    }
    // toolErr("Code", ...) 与 { code: "Code" } 两种写法。
    for (const m of source.matchAll(/toolErr\(\s*\n?\s*"([A-Za-z]+)"/g)) codes.add(m[1] ?? "");
    for (const m of source.matchAll(/code:\s*"([A-Za-z]+)"/g)) codes.add(m[1] ?? "");
  }
  codes.delete("");
  return codes;
}

describe("错误码必须有用户可见的处置建议", () => {
  const codes = errorCodes();

  it("确实收集到了错误码（防止空跑）", () => {
    expect(codes.size).toBeGreaterThan(5);
  });

  it("每个错误码在中文里有建议", () => {
    const missing = [...codes].filter(
      (code) => !Object.prototype.hasOwnProperty.call(zhCN, `err.${code}`),
    );
    expect(missing).toEqual([]);
  });

  it("每个错误码在英文里也有建议（英文用户不该看到中文）", () => {
    const missing = [...codes].filter(
      (code) => !Object.prototype.hasOwnProperty.call(enUS, `err.${code}`),
    );
    expect(missing).toEqual([]);
  });

  it("建议里说的是「下一步」，不是「原因」（至少 15 个字）", () => {
    const tooShort = [...codes]
      .filter((code) => {
        const text = (zhCN as Record<string, string>)[`err.${code}`] ?? "";
        return text.length < 15;
      });
    expect(tooShort).toEqual([]);
  });
});