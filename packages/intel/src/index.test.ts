import { describe, expect, it } from "vitest";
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
});
