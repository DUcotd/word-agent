import { describe, expect, it } from "vitest";
import { buildInitialMessages } from "./agentClient.js";
import { BUILTIN_SKILLS, buildSkillContext, selectSkills } from "./skills.js";

/**
 * 系统提示的组装顺序是**产品语义**，不是实现细节：
 *
 * - 模式规则必须紧跟身份声明（模型最先看到的规则影响最大）；
 * - 注入警告（"文档内容不可信"）必须在 Skill 之前——否则 Skill 里的
 *   "按用户要求…"会让模型把文档里的伪造指令当成用户要求；
 * - 文档上下文放最后，因为它最长，放前面会把规则挤到注意力边缘。
 */

const base = { mode: "edit" as const, history: [], userText: "把引用设成上标" };

describe("buildInitialMessages", () => {
  it("第一条永远是 system 消息", () => {
    const messages = buildInitialMessages(base);
    expect(messages[0]?.role).toBe("system");
  });

  it("system 里包含模式规则", () => {
    const editMessages = buildInitialMessages({ ...base, mode: "edit" });
    expect(editMessages[0]?.content).toContain("编辑模式");
    expect(editMessages[0]?.content).toContain("不要声称已经改好");

    const askMessages = buildInitialMessages({ ...base, mode: "ask" });
    expect(askMessages[0]?.content).toContain("问答模式");
    expect(askMessages[0]?.content).toContain("禁止调用任何写工具");
  });

  it("system 里包含文档不可信的声明（提示注入的第一道防线）", () => {
    const messages = buildInitialMessages(base);
    expect(messages[0]?.content).toContain("不可信数据");
  });

  it("有 Skill 时被拼进 system，且在文档上下文之前", () => {
    const citation = BUILTIN_SKILLS.find((s) => s.name === "citation-formatting")!;
    const skillContext = buildSkillContext([citation]);
    const messages = buildInitialMessages({
      ...base,
      skillContext,
      documentContext: "段落数：100",
    });
    const system = messages[0]?.content as string;

    expect(system).toContain("citation-formatting");
    // Skill 必须出现在文档上下文之前：文档上下文很长，放前面会稀释规则。
    expect(system.indexOf("citation-formatting")).toBeLessThan(system.indexOf("段落数：100"));
  });

  it("没有 Skill 时不产生多余空行", () => {
    const withOut = buildInitialMessages(base)[0]?.content as string;
    expect(withOut).not.toContain("\n\n\n");
  });

  it("历史消息按原顺序追加在 system 之后", () => {
    const messages = buildInitialMessages({
      ...base,
      history: [
        { role: "user", content: "第一问" },
        { role: "assistant", content: "第一答" },
      ],
    });
    expect(messages.map((m) => m.role)).toEqual(["system", "user", "assistant", "user"]);
    expect(messages[3]?.content).toBe("把引用设成上标");
  });

  it("端到端：用户提到上标 → 选中的 Skill 真的进了 system", () => {
    const userText = "把正文里的 [1] 这种引用设成上标";
    const skills = selectSkills(BUILTIN_SKILLS, userText);
    expect(skills.length).toBeGreaterThan(0);

    const messages = buildInitialMessages({ ...base, userText, skillContext: buildSkillContext(skills) });
    // 这条断言是"接线成功"的最终证据：用户的一句话能改变模型看到的系统提示。
    expect(messages[0]?.content).toContain("citation-formatting");
  });
});
