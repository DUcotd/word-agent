import { describe, expect, it } from "vitest";
import * as protocol from "@word-agent/protocol";
import * as intel from "./index.js";

describe("包入口导出", () => {
  it("导出契约要求的全部具名符号", () => {
    const expected = [
      "normalizeText",
      "hashText",
      "sha256Hex",
      "documentFingerprint",
      "AnchorResolver",
      "similarity",
      "createSnapshot",
      "computeChapterPaths",
      "countStructure",
      "DocumentIndex",
      "verifyTextUnchanged",
      "verifyStructure",
      "verifyFormat",
      "validateOoxmlFragment",
      "diffOoxml",
      "diffNodes",
      "budgetContext",
      "validateRulePack",
      "loadRulePack",
    ];
    for (const name of expected) {
      expect(intel).toHaveProperty(name);
      expect(typeof (intel as Record<string, unknown>)[name]).not.toBe("undefined");
    }
  });

  it("不使用 default export", () => {
    expect((intel as Record<string, unknown>)["default"]).toBeUndefined();
  });

  it("哈希/指纹导出就是 @word-agent/protocol 的规范函数（同一引用，非第二份实现）", () => {
    expect(intel.normalizeText).toBe(protocol.normalizeText);
    expect(intel.hashText).toBe(protocol.hashText);
    expect(intel.sha256Hex).toBe(protocol.sha256Hex);
    expect(intel.documentFingerprint).toBe(protocol.documentFingerprint);
  });

  it("documentFingerprint 经 intel 入口输出 doc-fp-v1 规范指纹", () => {
    expect(intel.documentFingerprint({ paragraphCount: 2, firstText: "第一章 绪论", lastText: "本章 小结。" })).toBe(
      "doc-fp-v1:d79d3c2b78ed976c77fd012ecd5ce256b96f94d07ef5a43b025cc7c1d08cd9c6",
    );
    expect(intel.hashText("abc")).toBe("ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad");
  });
});
