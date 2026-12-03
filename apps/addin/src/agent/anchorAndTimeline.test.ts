import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parseAnchorId } from "./toolExecutor.js";

/**
 * 锚点解析必须认得**所有**种类，而不是只有段落。
 *
 * 实测问题（用户截图）：模型调 inspect_table 传了 `table:0`，
 * 工具回一句"无法解析锚点 table:0"——因为解析器只写了 /^p_(\d+)$/。
 * 索引里明明有 t_0（表格），但工具不认；模型又不知道锚点长什么样，
 * 只能猜，猜错再猜，一轮对话就这么烧掉了。
 */

describe("parseAnchorId", () => {
  it("认得每一种索引里真实存在的锚点", () => {
    expect(parseAnchorId("p_12")).toEqual({ kind: "paragraph", index: 12 });
    expect(parseAnchorId("t_0")).toEqual({ kind: "table", index: 0 });
    expect(parseAnchorId("fld_1")).toEqual({ kind: "field", index: 1 });
    expect(parseAnchorId("bm_2")).toEqual({ kind: "bookmark", index: 2 });
    expect(parseAnchorId("sec_0")).toEqual({ kind: "section", index: 0 });
  });

  it("单元格锚点不会被误判成表格", () => {
    // t_0r1c2 如果先走表格规则会被截成 t_0，指向整张表而不是那一格。
    expect(parseAnchorId("t_0r1c2")).toEqual({ kind: "cell", index: 0 });
  });

  it("容忍模型常见的几种写法", () => {
    // 这些是同一个意思的不同写法，纠正它们不掩盖歧义；拒绝只会让模型反复重试。
    expect(parseAnchorId("table:0")).toEqual({ kind: "table", index: 0 });
    expect(parseAnchorId("table_3")).toEqual({ kind: "table", index: 3 });
    expect(parseAnchorId("tbl_2")).toEqual({ kind: "table", index: 2 });
    expect(parseAnchorId("paragraph:7")).toEqual({ kind: "paragraph", index: 7 });
    expect(parseAnchorId("P_4")).toEqual({ kind: "paragraph", index: 4 });
  });

  it("真正无效的输入仍然返回 null", () => {
    for (const bad of ["", "  ", "p_abc", "p_1x", "q_1", "table:", "t_"]) {
      expect(parseAnchorId(bad)).toBeNull();
    }
  });

  it("前后空格不影响解析", () => {
    expect(parseAnchorId("  t_2  ")).toEqual({ kind: "table", index: 2 });
  });
});

/**
 * 聊天渲染必须按时间顺序。
 *
 * 实测问题：所有工具卡片统一堆在列表末尾，于是
 * "先说话 → 再查证 → 再总结"在界面上显示成"总结在上、工具在下"。
 * 顺序反了，用户没法据此判断 AI 到底做了什么。
 */
const here = dirname(fileURLToPath(import.meta.url));
const chat = readFileSync(resolve(here, "../ui/ChatPanel.tsx"), "utf8");

describe("工具卡片插回它真正发生的位置", () => {
  it("渲染时按 bubbleId 过滤，而不是整块堆在末尾", () => {
    expect(chat).toMatch(/state\.toolTrace\.filter\(\(trace\) => trace\.bubbleId === entry\.id\)/);
  });

  it("工具调用之后的第一段文字会开新气泡", () => {
    // 不开新气泡的话，后续文字会被追加到调用**之前**那个气泡里，顺序又反了。
    expect(chat).toMatch(/if \(toolRanSinceText\) \{/);
    expect(chat).toMatch(/toolRanSinceText = true;/);
  });

  it("所有气泡都要收尾（不能只 finish 第一个）", () => {
    // 只 finish 第一个的话，后面的气泡永远转圈、按钮永远灰着。
    expect(chat).toMatch(/for \(const bubbleId of bubbleIds\) dispatch\(\{ type: "chat\/finish"/);
  });

  it("落库按气泡分别写，而不是合并成一大段", () => {
    expect(chat).toMatch(/for \(const \[bubbleId, text\] of bubbles\)/);
  });
});
