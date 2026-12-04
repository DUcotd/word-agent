import { afterEach, describe, expect, it, vi } from "vitest";
import { replaceBoundSelection, type SelectionTarget } from "./selectionTarget.js";

function host(relation: string, text = "重复的正文。", readback = "改写后的正文。") {
  const insertion = { text: readback, load: vi.fn() };
  const current = { text, load: vi.fn(), insertText: vi.fn(() => insertion) };
  const compareLocationWith = vi.fn(() => ({ value: relation }));
  const selection = {
    id: "first",
    anchorId: "p_1",
    text: "重复的正文。",
    paragraphText: "重复的正文。",
    range: { compareLocationWith } as unknown as Word.Range,
  } satisfies SelectionTarget;
  const context = { document: { getSelection: () => current }, sync: async () => undefined };
  vi.stubGlobal("Word", { run: (_range: unknown, batch: (context: unknown) => unknown) => batch(context) });
  return { selection, current, insertion };
}

afterEach(() => vi.unstubAllGlobals());

describe("Approved rewrite range", () => {
  it("does not replace identical text if the user has selected the other occurrence", async () => {
    const { selection, current } = host("After");
    await expect(replaceBoundSelection(selection, "改写后的正文。", false)).rejects.toThrow();
    expect(current.insertText).not.toHaveBeenCalled();
  });

  it("does not replace the range when its original content has changed", async () => {
    const { selection, current } = host("Equal", "已手动修改。");
    await expect(replaceBoundSelection(selection, "改写后的正文。", false)).rejects.toThrow();
    expect(current.insertText).not.toHaveBeenCalled();
  });

  it("replaces only the bound range and verifies the returned Word range", async () => {
    const { selection, current, insertion } = host("Equal");
    await expect(replaceBoundSelection(selection, "改写后的正文。", true)).resolves.toMatchObject({ applied: 0 });
    expect(current.insertText).not.toHaveBeenCalled();
    await expect(replaceBoundSelection(selection, "改写后的正文。", false)).resolves.toMatchObject({
      applied: 1, after: "改写后的正文。", verification: { passed: true },
    });
    expect(current.insertText).toHaveBeenCalledWith("改写后的正文。", "Replace");
    expect(insertion.load).toHaveBeenCalledWith("text");
  });
});
