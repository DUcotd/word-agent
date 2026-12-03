import { describe, expect, it } from "vitest";
import { DEFAULT_CITATION_PATTERN, findCitationMatches } from "./citations.js";

/**
 * 引用识别的正确性直接决定"上标会不会误伤正文"。
 * Range.search 需要真实 Word，但"哪些片段算引用"是纯文本问题，可以在这里钉死。
 */
describe("findCitationMatches", () => {
  it("识别单个引用 [1]", () => {
    const matches = findCitationMatches("这是正文[1]，后面还有字。");
    expect(matches).toHaveLength(1);
    expect(matches[0]?.text).toBe("[1]");
    expect(matches[0]?.start).toBe(4);
  });

  it("识别多引用 [1,2] 与区间 [1-3]", () => {
    const matches = findCitationMatches("结论[1,2]与另一处[1-3]均成立。");
    expect(matches.map((m) => m.text)).toEqual(["[1,2]", "[1-3]"]);
  });

  it("识别带空格的写法 [1, 2]", () => {
    const matches = findCitationMatches("参考[1, 2]。");
    expect(matches.map((m) => m.text)).toEqual(["[1, 2]"]);
  });

  it("识别全角逗号与短破折号", () => {
    const matches = findCitationMatches("参考[1，2]与[4–6]。");
    expect(matches.map((m) => m.text)).toEqual(["[1，2]", "[4–6]"]);
  });

  it("不把非数字方括号当引用", () => {
    const matches = findCitationMatches("见附录[附录A]与[注]。");
    expect(matches).toHaveLength(0);
  });

  it("同一段多个引用按出现顺序返回", () => {
    const matches = findCitationMatches("[3]先出现，然后[1]，最后[2]。");
    expect(matches.map((m) => m.text)).toEqual(["[3]", "[1]", "[2]"]);
    // 位置必须精确：Range.search 之后要靠它核对"改的是不是这几个片段"。
    expect(matches.map((m) => m.start)).toEqual([0, 9, 15]);
  });

  it("空文本返回空数组", () => {
    expect(findCitationMatches("")).toEqual([]);
  });

  it("非法正则回退到默认模式而不是抛错", () => {
    // 模型可能给出 "[" 这种不合法正则；此时必须降级而不是让整个工具失败。
    const matches = findCitationMatches("正文[1]。", "[");
    expect(matches.map((m) => m.text)).toEqual(["[1]"]);
  });

  it("零宽匹配不会死循环", () => {
    // "(?=x)" 能匹配但长度为 0；没有防护的话 while 会永远转下去。
    const matches = findCitationMatches("xxxx", "(?=x)");
    expect(matches).toEqual([]);
  });

  it("默认模式是可用的正则源串", () => {
    expect(() => new RegExp(DEFAULT_CITATION_PATTERN, "g")).not.toThrow();
  });

  it("位置区间与文本长度自洽", () => {
    for (const match of findCitationMatches("甲[12]乙[3-4]丙")) {
      expect(match.end - match.start).toBe(match.text.length);
    }
  });
});
