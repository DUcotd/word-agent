import { describe, expect, it } from "vitest";
import { UNINDEXED_NODE_TYPES, nodeTypeHintOf } from "./search.js";

/**
 * `nodeTypeSchema` 是协议层的完整枚举（10 种），而索引只产出现阶段能读到的类型。
 *
 * 这个差距不会报错：模型按 nodeType=equation 查，得到 0 条，
 * 然后笃定地告诉用户"文档里没有公式"——而真相是这个类型压根不在索引里。
 *
 * 这一层的职责是把"没索引"和"不存在"区分开。
 */

describe("UNINDEXED_NODE_TYPES", () => {
  it("列出索引不会产出的类型", () => {
    expect([...UNINDEXED_NODE_TYPES.keys()].sort()).toEqual(["equation", "image", "revision"]);
  });

  it("每条提示都给出替代方案，而不是只说「不支持」", () => {
    for (const [type, hint] of UNINDEXED_NODE_TYPES) {
      expect(hint.length, type).toBeGreaterThan(10);
      // 必须提到具体该用什么，否则模型仍然不知道怎么办。
      expect(/get_omaths|PDF|审阅|面板|工具/.test(hint), type).toBe(true);
    }
  });
});

describe("nodeTypeHintOf", () => {
  it("公式节点指向 get_omaths（唯一能查公式的工具）", () => {
    expect(nodeTypeHintOf("equation")).toContain("get_omaths");
  });

  it("图片节点说明只能从 PDF 页面分析获得", () => {
    expect(nodeTypeHintOf("image")).toContain("PDF");
  });

  it("已索引的类型不返回提示（避免误导）", () => {
    expect(nodeTypeHintOf("paragraph")).toBeNull();
    expect(nodeTypeHintOf("heading")).toBeNull();
    expect(nodeTypeHintOf("table")).toBeNull();
    expect(nodeTypeHintOf("section")).toBeNull();
    expect(nodeTypeHintOf("bookmark")).toBeNull();
    expect(nodeTypeHintOf("field")).toBeNull();
    expect(nodeTypeHintOf("cell")).toBeNull();
  });

  it("空值不返回提示", () => {
    expect(nodeTypeHintOf(null)).toBeNull();
    expect(nodeTypeHintOf(undefined)).toBeNull();
    expect(nodeTypeHintOf("")).toBeNull();
  });
});
