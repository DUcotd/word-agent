import { describe, expect, it } from "vitest";
import { matchStyle, normalizeStyleName, styleCandidates } from "./styles.js";

/**
 * 样式名解析错了，用户看到的是"标题层级被改乱"——这类错误不会报错，只会静默变丑。
 * 因此这里把"宁可失败也不猜"的行为钉死。
 */
const ZH_DOC = ["正文", "标题 1", "标题 2", "标题 3", "副标题", "题注", "页眉", "页脚"];
const EN_DOC = ["Normal", "Heading 1", "Heading 2", "Title", "Subtitle", "Caption"];

describe("normalizeStyleName", () => {
  it("忽略空格与大小写", () => {
    expect(normalizeStyleName("标题 1")).toBe(normalizeStyleName("标题1"));
    expect(normalizeStyleName("Heading 1")).toBe("heading1");
  });
});

describe("styleCandidates", () => {
  it("英文名会带出中文别名", () => {
    expect(styleCandidates("Heading 1")).toContain("标题 1");
  });

  it("中文名会带出英文别名", () => {
    expect(styleCandidates("标题 2")).toContain("Heading 2");
  });

  it("未知样式只返回原样", () => {
    expect(styleCandidates("我的自定义样式")).toEqual(["我的自定义样式"]);
  });
});

describe("matchStyle", () => {
  it("精确匹配优先", () => {
    const result = matchStyle("标题 1", ZH_DOC);
    expect(result.ok).toBe(true);
    if (result.ok) expect(result.name).toBe("标题 1");
  });

  it("忽略空格匹配（模型常写「标题1」）", () => {
    const result = matchStyle("标题1", ZH_DOC);
    expect(result.ok).toBe(true);
    if (result.ok) expect(result.name).toBe("标题 1");
  });

  it("中文文档里用英文名也能解析", () => {
    const result = matchStyle("Heading 1", ZH_DOC);
    expect(result.ok).toBe(true);
    if (result.ok) expect(result.name).toBe("标题 1");
  });

  it("英文文档里用中文名也能解析", () => {
    const result = matchStyle("标题 2", EN_DOC);
    expect(result.ok).toBe(true);
    if (result.ok) expect(result.name).toBe("Heading 2");
  });

  it("不存在的样式明确失败并给出可用列表", () => {
    const result = matchStyle("Heading 9", ZH_DOC);
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.message).toContain("Heading 9");
      expect(result.available).toContain("标题 1");
    }
  });

  it("绝不做模糊匹配（「标题 4」不能落到「标题 3」上）", () => {
    const result = matchStyle("标题 4", ZH_DOC);
    expect(result.ok).toBe(false);
  });

  it("大小写差异仍能命中", () => {
    const result = matchStyle("heading 1", EN_DOC);
    expect(result.ok).toBe(true);
    if (result.ok) expect(result.name).toBe("Heading 1");
  });

  it("可用样式列表被截断到 40 条，避免撑爆上下文", () => {
    const many = Array.from({ length: 200 }, (_, i) => `Style${i}`);
    const result = matchStyle("nope", many);
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.available).toHaveLength(40);
  });
});
