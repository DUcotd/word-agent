import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 工具返回的「不确定性字段」，系统提示必须解释怎么读。
 *
 * 前八十轮里，我在工具层加了很多"如实披露"的字段：
 *
 * | 字段 | 含义 | 什么时候加的 |
 * |---|---|---|
 * | truncated / remaining / nextStart | 结果不完整 | 第 62 轮 |
 * | samplingWarning | 只分析了一部分 | 第 46 轮 |
 * | marginWarning | 页边距可能高估，结论不可靠 | 第 71 轮 |
 * | warnings | 成功了但你需要知道 | 第 68 轮 |
 * | verification.passed=false | 改了但没改对 | 第 69 轮 |
 *
 * 但**模型不知道这些字段是什么意思**——它只看得到 JSON。
 * 不解释的话，这些字段等于白加：模型会忽略它们，继续把部分结果当全部。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(srcRoot, rel), "utf8");
}

describe("系统提示必须解释不确定性字段", () => {
  const client = read("agent/agentClient.ts");

  /** 系统提示字符串数组那一段（buildInitialMessages 内部）。 */
  const promptBlock = /const system = \[([\s\S]*?)\]\s*\n\s*\.filter/.exec(client)?.[1] ?? "";

  it("确实取到了系统提示（防止空跑）", () => {
    expect(promptBlock.length).toBeGreaterThan(200);
  });

  it("解释了 truncated / remaining / nextStart", () => {
    /*
     * 不能只查关键词：字段名在别的句子里也可能出现（例如"用 nextStart 继续读"）。
     * 必须匹配**解释这些字段含义**的那句话。
     */
    expect(promptBlock).toMatch(/truncated \/ remaining \/ nextStart/);
    expect(promptBlock).toMatch(/表示结果\*\*不完整\*\*|表示结果不完整/);
  });

  it("解释了 marginWarning（页边距可能高估）", () => {
    expect(promptBlock).toContain("marginWarning");
    // 必须给出行动：以用户描述为准。
    expect(promptBlock).toMatch(/以用户描述为准/);
  });

  it("解释了 warnings 与 verification.passed=false 的区别", () => {
    expect(promptBlock).toContain("warnings");
    expect(promptBlock).toContain("verification.passed");
  });

  it("告诉模型结构性改动必须单独成批", () => {
    /*
     * 执行层会拒绝「删除 + 其他修改」的计划（第八十四、八十五轮）。
     * 但如果提示里不写，模型会**一直**生成被拒的计划——
     * 用户看到的是「AI 说它要改，然后弹出请拆成两步」，反复几次就放弃了。
     *
     * 拦截与告知必须成对：只拦不说，等于把失败推给用户。
     */
    expect(promptBlock).toMatch(/移动后面所有段落的位置/);
    expect(promptBlock).toMatch(/单独执行/);
    expect(promptBlock).toContain("delete_range");
  });

  it("提醒了中文排版的单位陷阱", () => {
    expect(promptBlock).toContain("lineSpacingMultiple");
    expect(promptBlock).toContain("firstLineIndentChars");
    // 必须说明"那两个单位是磅"，否则模型不知道为什么不能混用。
    expect(promptBlock).toMatch(/单位是磅/);
  });

  it("三种模式的规则仍然都在（新增内容没挤掉原有的）", () => {
    /*
     * 模式规则来自 modeRule 变量，不在 system 数组字面量里，
     * 所以这条要查整个 buildInitialMessages 函数体。
     */
    /*
     * 不能用 /\n\}/ 收尾：参数类型里有 \n}，会提前截断。
     * 取到下一个 export 为止。
     */
    const builder = /export function buildInitialMessages[\s\S]*?(?=\nexport )/.exec(client)?.[0] ?? "";
    expect(builder).toContain("问答模式");
    expect(builder).toContain("编辑模式");
    expect(builder).toContain("自主模式");
  });
});