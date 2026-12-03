import { describe, expect, it } from "vitest";
import { loadRulePack, validateRulePack } from "./rulePack.js";

/** 一个最小可用的合法规则包。 */
const validPack = {
  id: "cn-thesis",
  name: "中文论文排版规范",
  version: "1.0.0",
  description: "面向中文学位论文的排版检查规则",
  rules: [
    { id: "heading.font", title: "标题字体", severity: "error", check: "heading.fontFamily", params: { expect: "黑体" } },
    { id: "body.spacing", title: "正文行距", severity: "warning", check: "paragraph.lineSpacing", fix: "set_line_spacing" },
  ],
};

describe("validateRulePack", () => {
  it("合法规则包通过", () => {
    expect(validateRulePack(validPack)).toEqual({ ok: true, errors: [] });
  });

  it("允许预发布版本号", () => {
    expect(validateRulePack({ ...validPack, version: "1.0.0-beta.1" }).ok).toBe(true);
  });

  it("非对象输入失败", () => {
    expect(validateRulePack(null).ok).toBe(false);
    expect(validateRulePack("字符串").ok).toBe(false);
    expect(validateRulePack(undefined).ok).toBe(false);
  });

  it("缺字段失败并给出字段路径", () => {
    const result = validateRulePack({ ...validPack, name: undefined });
    expect(result.ok).toBe(false);
    expect(result.errors.some((e) => e.startsWith("name"))).toBe(true);
  });

  it("版本号格式错误失败", () => {
    const result = validateRulePack({ ...validPack, version: "v1" });
    expect(result.ok).toBe(false);
    expect(result.errors.some((e) => e.includes("语义化版本"))).toBe(true);
  });

  it("规则 id 非 ASCII 标识符失败", () => {
    const result = validateRulePack({
      ...validPack,
      rules: [{ id: "标题字体", title: "标题", severity: "error", check: "x" }],
    });
    expect(result.ok).toBe(false);
    expect(result.errors.some((e) => e.includes("规则 id"))).toBe(true);
  });

  it("severity 非法值失败", () => {
    const result = validateRulePack({
      ...validPack,
      rules: [{ id: "a", title: "标题", severity: "fatal", check: "x" }],
    });
    expect(result.ok).toBe(false);
    expect(result.errors.some((e) => e.includes("severity"))).toBe(true);
  });

  it("空规则列表失败", () => {
    expect(validateRulePack({ ...validPack, rules: [] }).ok).toBe(false);
  });

  it("重复规则 id 失败", () => {
    const result = validateRulePack({
      ...validPack,
      rules: [
        { id: "dup", title: "甲", severity: "error", check: "a" },
        { id: "dup", title: "乙", severity: "info", check: "b" },
      ],
    });
    expect(result.ok).toBe(false);
    expect(result.errors.some((e) => e.includes("重复"))).toBe(true);
  });

  it("标题为空字符串失败", () => {
    const result = validateRulePack({
      ...validPack,
      rules: [{ id: "a", title: "", severity: "error", check: "x" }],
    });
    expect(result.ok).toBe(false);
  });

  it("check 为空字符串失败", () => {
    const result = validateRulePack({
      ...validPack,
      rules: [{ id: "a", title: "标题", severity: "error", check: "" }],
    });
    expect(result.ok).toBe(false);
  });
});

describe("loadRulePack", () => {
  it("合法包返回强类型对象", () => {
    const pack = loadRulePack(validPack);
    expect(pack.id).toBe("cn-thesis");
    expect(pack.rules).toHaveLength(2);
    expect(pack.rules[0]!.params).toEqual({ expect: "黑体" });
    expect(pack.rules[1]!.fix).toBe("set_line_spacing");
  });

  it("可选字段缺失时不产生 undefined 键", () => {
    const pack = loadRulePack({
      ...validPack,
      rules: [{ id: "a", title: "标题", severity: "info", check: "x" }],
    });
    expect("fix" in pack.rules[0]!).toBe(false);
    expect("params" in pack.rules[0]!).toBe(false);
  });

  it("非法包抛出带 code 与明细的错误", () => {
    try {
      loadRulePack({ ...validPack, version: "bad" });
      throw new Error("应当抛错");
    } catch (error) {
      const typed = error as Error & { code?: string; errors?: string[] };
      expect(typed.name).toBe("InvalidRulePackError");
      expect(typed.code).toBe("InvalidRulePack");
      expect(typed.errors?.length).toBeGreaterThan(0);
      expect(typed.message).toContain("规则包校验失败");
    }
  });

  it("重复 id 也走抛错路径", () => {
    expect(() =>
      loadRulePack({
        ...validPack,
        rules: [
          { id: "dup", title: "甲", severity: "error", check: "a" },
          { id: "dup", title: "乙", severity: "error", check: "b" },
        ],
      }),
    ).toThrow(/重复/);
  });
});
