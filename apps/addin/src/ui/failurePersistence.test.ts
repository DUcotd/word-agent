import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 提问落库了，回答也必须落库——包括失败的回答。
 *
 * 真实症状：用户打开 Word 的历史面板，看到一条「你好」，下面什么都没有。
 * 看起来像 AI 完全没理他，或者像记录坏了。
 *
 * 原因在代码里很清楚：
 *
 *   await appendMessage({ ...userEntry });   // ← 发送时就落库
 *   ...
 *   if (!tracker) { dispatch(...); return; } // ← 直接返回，不落库
 *   ...
 *   } catch (error) { dispatch(...); }        // ← 只改内存，不落库
 *   ...
 *   await appendMessage({ ...assistant });    // ← 只有成功路径落库
 *
 * 于是「用户消息已落库 + 助手消息未落库」这个组合必然出现在每一条失败路径上。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(srcRoot, rel), "utf8");
}

describe("失败路径也要留下助手消息", () => {
  const panel = read("ui/ChatPanel.tsx");

  it("存在统一的失败落库函数", () => {
    expect(panel).toMatch(/async function persistAssistantFailure\(/);
  });

  it("catch 分支调用了它", () => {
    /*
     * 必须匹配调用形态，不只是名字出现——
     * 第六十七、六十八轮都栽在"名字出现过就算通过"上。
     */
    const catchBlock = /\} catch \(error\) \{([\s\S]*?)\} finally \{/.exec(panel)?.[1] ?? "";
    expect(catchBlock).toContain("persistAssistantFailure(");
  });

  it("「tracker 缺失」这条提前 return 也调用了它", () => {
    const guardBlock = /if \(!tracker\) \{([\s\S]*?)\n        \}/.exec(panel)?.[1] ?? "";
    expect(guardBlock).toContain("persistAssistantFailure(");
  });

  it("失败消息带明确前缀，用户能分辨这不是模型的回答", () => {
    expect(panel).toContain("chat.failedPrefix");
  });
});