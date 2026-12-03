import { describe, expect, it } from "vitest";
import { normalizeLayoutPatch } from "./toolExecutor.js";

/**
 * 分页属性在三处有三个名字：
 *
 * | schema（给模型看） | OOXML 元素 | COM 属性 |
 * |---|---|---|
 * | keepWithNext | keepNext | KeepWithNext |
 * | keepLinesTogether | keepLines | KeepTogether |
 *
 * 之前对象被直接透传下去：`keepWithNext` 只有 COM 路径认，
 * OOXML 路径静默忽略；`keepLinesTogether` 两条路径都不认。
 * 结果是没有 COM 的用户点"与下段同页"，文档毫无变化，而工具返回成功。
 */

describe("normalizeLayoutPatch", () => {
  it("keepWithNext → keepNext", () => {
    expect(normalizeLayoutPatch({ keepWithNext: true })).toEqual({ keepNext: true });
  });

  it("keepLinesTogether → keepLines", () => {
    expect(normalizeLayoutPatch({ keepLinesTogether: false })).toEqual({ keepLines: false });
  });

  it("pageBreakBefore 与 widowControl 原样保留", () => {
    expect(normalizeLayoutPatch({ pageBreakBefore: true, widowControl: false })).toEqual({
      pageBreakBefore: true,
      widowControl: false,
    });
  });

  it("四个属性一起也能全部归一化", () => {
    expect(
      normalizeLayoutPatch({
        pageBreakBefore: true,
        keepWithNext: true,
        keepLinesTogether: true,
        widowControl: true,
      }),
    ).toEqual({ pageBreakBefore: true, keepNext: true, keepLines: true, widowControl: true });
  });

  it("兼容已经写成内部名的旧调用", () => {
    expect(normalizeLayoutPatch({ keepNext: true, keepLines: true })).toEqual({ keepNext: true, keepLines: true });
  });

  it("内部名不覆盖 schema 名（同时出现时以 schema 名为准）", () => {
    expect(normalizeLayoutPatch({ keepWithNext: true, keepNext: false })).toEqual({ keepNext: true });
  });

  it("没有可识别属性时返回 null（而不是空对象）", () => {
    // 返回空对象会让下游"什么都没做但看起来成功"。
    expect(normalizeLayoutPatch({})).toBeNull();
    expect(normalizeLayoutPatch({ totallyUnknown: true })).toBeNull();
    expect(normalizeLayoutPatch({ keepWithNext: "yes" })).toBeNull();
  });
});
