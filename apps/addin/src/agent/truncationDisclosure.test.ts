import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 「截断必须披露」的结构性守卫。
 *
 * 这类问题已经出现过四次：
 *
 * | 轮次 | 位置 | 被当成全部的"部分" |
 * |---|---|---|
 * | 46 | 留白测量 | 分析了 10/30 页 → "全文没问题" |
 * | 47 | search_text | 命中 25 处只显示 10 处 → "找到 10 处" |
 * | 48 | 参考文献扫描 | 只扫前 5000 节点 → 后面的段落不受保护 |
 * | 61 | read_paragraphs | 只返回 50 段 → "读完了" |
 *
 * 共同形态：**一个被截断的结果被当成完整结果返回**。
 */

const here = dirname(fileURLToPath(import.meta.url));
const source = readFileSync(resolve(here, "./toolExecutor.ts"), "utf8").split("\n");

/** 出现任意一个，就认为这段代码披露了截断。 */
/*
 * 大小写不敏感：字段名可能写成 appliedTruncated（驼峰），也可能写成
 * truncated（全小写）。守卫关心的是"有没有披露"，不是命名风格。
 */
const DISCLOSURE = /truncated|remaining|totalMatches|equationCount|problemCount|appliedCount|ooxmlLength|scannedNodes|\btotal\b|Count|Length/i;

const WINDOW = 40;

/** 哪些行算"截断点"。 */
const TRUNCATION = [
  /\.slice\(0,/,
  /\.slice\(start, start \+ count\)/,
  /Math\.min\([^)]*limit/,
  /MAX_[A-Z_]+/,
];

/**
 * 显式豁免：这些行看起来像截断点，但它们**本身就是**披露或拒绝，
 * 或者上限是"硬拒绝"而不是"静默截断"。每一条都要写清原因。
 */
const EXEMPT: Array<{ match: string; why: string }> = [
  { match: "export const MAX_DELETE_PARAGRAPHS", why: "常量定义，不是截断点" },
  { match: "if (span > MAX_DELETE_PARAGRAPHS)", why: "超限直接拒绝并说明原因，不是静默截断" },
  { match: "一次最多删除", why: "这句就是拒绝理由本身" },
  {
    match: "const count = end !== null ? Math.max(0, Math.min(limit, end - start)) : limit;",
    why: "计算本次要取多少条，不是返回值——截断披露在后面的 return 里",
  },
  {
    match: "const slice = paragraphsAll.slice(start, start + count);",
    why: "局部变量，返回值在后面的 return（含 truncated/remaining/nextStart）",
  },
  {
    match: "? rejected.slice(0, 3)",
    why: "只把前 3 条拒绝原因拼进**错误消息**，同一句用「被拒绝 N 处」披露了总数；这是失败说明，不是把部分结果当成全部",
  },
  {
    match: "          .slice(0, 5)",
    why: "只截断拒绝理由里列出的前 5 段，同一句用「等 N 段」披露了总数；这是拒绝本身，不是把部分结果当成全部",
  },
];

describe("toolExecutor 的每处截断都披露了范围", () => {
  const sites = source
    .map((line, index) => ({ line, index }))
    .filter(({ line }) => TRUNCATION.some((re) => re.test(line)))
    .filter(({ line }) => !/^\s*(\/\/|\*|\/\*)/.test(line))
    .filter(({ line }) => !EXEMPT.some((e) => line.includes(e.match)));

  it("确实存在截断点（防止守卫空跑）", () => {
    expect(sites.length).toBeGreaterThan(0);
  });

  it("每一处附近都能找到披露信号", () => {
    /*
     * 只查"附近有没有这些词"是不够的：**注释里提到 truncated 也会通过**。
     * 第六十三轮发现了同类漏洞（守卫自身有洞），这里是第二个。
     *
     * 收紧为：窗口内必须有一行**实际赋值或属性**，形如
     *   xxx: ...        （对象字面量属性）
     *   xxx = ...       （变量赋值）
     * 且这一行的键名含披露词。纯注释行不算。
     */
    const silent = sites
      .filter(({ index }) => {
        // 披露字段可能写在截断点**前面**（例如 problemCount 在 problems 上一行）。
        const from = Math.max(0, index - 3);
        const window = source.slice(from, Math.min(source.length, index + WINDOW));
        return !window.some((raw) => {
          const line = raw.trim();
          if (line.length === 0) return false;
          if (/^(\/\/|\*|\/\*)/.test(line)) return false; // 注释不算披露
          /*
           * 只检查**键名**，不检查整行。
           *
           * 检查整行会漏掉真正的缺失：`appliedShown: Math.min(applied.length, 100)`
           * 里有 `.length`，会被当成"披露了长度"——而它只是取前 100 条。
           * 键名才是意图的表达。
           */
          const keyed = /^([a-zA-Z_$][\w$]*)\s*[:=]/.exec(line);
          if (!keyed) return false;
          return DISCLOSURE.test(keyed[1] ?? "");
        });
      })
      .map(({ line, index }) => index + 1 + ": " + line.trim().slice(0, 80));

    expect(silent).toEqual([]);
  });

  it("read_paragraphs 明确报告 remaining 与 nextStart", () => {
    /*
     * 查的是**对象字面量里的键**，不是"文本里出现过"。
     * 只 toContain("remaining:") 的话，注释里写一句也算通过。
     */
    const text = source.join("\n");
    expect(text).toMatch(/remaining:\s*paragraphsAll\.length - consumedEnd/);
    expect(text).toMatch(/nextStart:\s*consumedEnd/);
  });

  it("引用上标报告完整总数以及展示用列表是否被截断", () => {
    const block = source.join("\n").split('case "set_superscript":')[1]?.split('case "set_paragraph_layout":')[0];
    expect(block).toMatch(/appliedCount:\s*applied\.length/);
    expect(block).toMatch(/appliedTruncated:\s*applied\.length > 100/);
  });

  it("每条豁免都写了原因（不写原因的豁免等于把守卫关掉）", () => {
    for (const item of EXEMPT) expect(item.why.length).toBeGreaterThan(6);
  });
});
