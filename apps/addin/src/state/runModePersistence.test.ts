import { describe, expect, it } from "vitest";
import { identifyChatTask } from "@word-agent/engine";
import { validateSettings } from "./settings.js";

describe("One Word conversation", () => {
  it.each([
    ["总结这份文档的结构", "outline"],
    ["找出所有提到“研究方法”的段落", "lookup"],
    ["润色这段", "rewrite"],
    ["Polish the selected text", "rewrite"],
    ["把正文里的 [1] 这类引用设成上标，参考文献区不要动", "citations"],
    ["把正文数字引用设为上标，保留参考文献", "citations"],
    ["把所有一级标题设为加粗", "headings"],
    ["Bold all level-1 headings", "headings"],
  ])("routes %s from the same composer", (prompt, task) => {
    expect(identifyChatTask(prompt).kind).toBe(task);
  });

  it.each(["不要把一级标题设为加粗", "把所有一级标题设为加粗，然后删掉第三章"])(
    "does not treat %s as the single standard formatting task",
    (prompt) => expect(identifyChatTask(prompt).kind).toBe("conversation"),
  );

  it("still reads saved model preferences from settings that carried the removed three-mode switch", () => {
    const settings = validateSettings({ runModeDefault: "agent", providerId: "my-model", model: "model-a", locale: "en-US" });
    expect(settings).toMatchObject({ ok: true, value: { providerId: "my-model", model: "model-a", locale: "en-US" } });
    expect(settings.ok && "runModeDefault" in settings.value).toBe(false);
  });
});
