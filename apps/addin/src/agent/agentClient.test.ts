import { describe, expect, it } from "vitest";
import { getToolSpec } from "@word-agent/tools";
import { buildInitialMessages, createAgentDeps } from "./agentClient.js";
import { BUILTIN_SKILLS, buildSkillContext, selectSkills } from "./skills.js";
import type { ToolExecutionContext } from "./toolExecutor.js";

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

describe("createAgentDeps 注入引擎的 execution 端口（M2 接线证据）", () => {
  const host = { host: "Word", platform: "PC", officeVersion: "16.0", fullName: "t.docx", readOnly: false };
  const sessionTracker = { current: { readOnly: false }, refresh: async () => ({}) };

  function makeDeps(mode: "ask" | "edit" | "agent" = "edit") {
    return createAgentDeps({
      gatewayUrl: "http://127.0.0.1:5178",
      gatewayToken: "token",
      providerId: "provider",
      model: "model",
      temperature: 0,
      maxTokens: 128,
      isLocalProvider: true,
      mode,
      signal: new AbortController().signal,
      sessionTracker: sessionTracker as never,
      host: host as never,
      capabilities: null,
      index: null,
    });
  }

  function makeCtx(): ToolExecutionContext {
    return {
      sessionTracker: sessionTracker as never,
      host: host as never,
      capabilities: null,
      index: null,
      writeAllowed: false,
      selection: { id: "sel_1", anchorId: "p_1", text: "选中的正文" } as never,
    } as ToolExecutionContext;
  }

  it("isMutating 按 addin 的 isMutatingTool 判定：写工具/仅视图工具/只读工具与未知工具", () => {
    const { execution } = makeDeps();
    // 写工具：需要计划与批准。
    expect(execution.isMutating("delete_range", getToolSpec("delete_range"))).toBe(true);
    // 仅改变视图的 layout 工具不算写（不能因为 sideEffect=layout 就要求批准）。
    expect(execution.isMutating("goto_page", getToolSpec("goto_page"))).toBe(false);
    expect(execution.isMutating("scroll_window", getToolSpec("scroll_window"))).toBe(false);
    // 只读工具。
    expect(execution.isMutating("search_text", getToolSpec("search_text"))).toBe(false);
    // spec 缺失时按工具名回查全集，而不是默认只读。
    expect(execution.isMutating("delete_range", undefined)).toBe(true);
    expect(execution.isMutating("goto_page", undefined)).toBe(false);
    // 连全集都查不到：失败关闭按写处理（未知工具会先被 isExecutableCall 拒绝）。
    expect(execution.isMutating("no_such_tool", undefined)).toBe(true);
  });

  it("execute 真的调用 addin 的 executeTool（而不是引擎里的空桩）", async () => {
    const { execution } = makeDeps();
    const result = await execution.execute("get_selection", {}, makeCtx(), getToolSpec("get_selection"));
    expect(result.ok).toBe(true);
    expect(result.data).toMatchObject({ text: "选中的正文", isEmpty: false });
  });

  it("未知工具经 addin 执行器返回 CapabilityMissing（证明执行不是空实现）", async () => {
    const { execution } = makeDeps();
    const result = await execution.execute("no_such_tool", {}, makeCtx(), undefined);
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("CapabilityMissing");
    expect(result.error?.message).toContain("未在本版本中提供");
  });

  it("只读模式经 execution.execute 调用真实执行器时，写工具被 writeAllowed 拒绝", async () => {
    const { execution } = makeDeps("ask");
    const result = await execution.execute("delete_range", { range: { startParagraph: 1 } }, makeCtx(), getToolSpec("delete_range"));
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("PolicyDenied");
    expect(result.error?.message).toContain("当前模式不允许修改文档");
  });
});
