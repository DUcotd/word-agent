import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { resolve, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { TOOL_SPECS } from "@word-agent/tools";
import { normalizeLayoutPatch } from "./toolExecutor.js";

/**
 * Schema 与实现的契约守卫。
 *
 * 这个测试来自一串真实的 bug：
 * - `search_text` 声明了 `chapterPath` / `nodeType`，执行器完全忽略；
 * - `read_paragraphs` 声明了 `includeFormat` / `range.endParagraph`，同样被忽略；
 * - `read_node` 声明了 `includeOoxml`，从未实现；
 * - `get_outline` 的默认值 spec 写 3、实现写 6。
 *
 * 后果全都一样：模型按 schema 传参，实现不认，模型拿到"看起来正常"的结果，
 * 然后基于缺失的信息做判断。**不会报错**，只会让 AI 看起来有点笨。
 *
 * 这里用静态检查兜住这一类：schema 里出现的每个参数名，执行器源码里必须提到。
 * 它不能证明"实现正确"，但能证明"实现没有视而不见"。
 */

const here = dirname(fileURLToPath(import.meta.url));
const executorSource = readFileSync(resolve(here, "toolExecutor.ts"), "utf8");

/** 系统性参数：由 executeTool 统一处理，不需要每个 case 单独出现。 */
const GLOBAL_ARGS = new Set(["dryRun"]);

describe("schema 参数必须在执行器里被提到", () => {
  it("没有「声明了但没人读」的参数", () => {
    const ignored: string[] = [];

    for (const spec of TOOL_SPECS) {
      const properties = (spec.inputSchema as { properties?: Record<string, unknown> }).properties ?? {};
      for (const key of Object.keys(properties)) {
        if (GLOBAL_ARGS.has(key)) continue;
        /*
         * 检查 args.<key> 或 "<key>" 两种写法：多数代码写 args.x，
         * 但有些地方用字符串键（例如 asRecord(args)["x"]）。
         */
        const mentioned =
          executorSource.includes(`args.${key}`) ||
          executorSource.includes(`"${key}"`) ||
          executorSource.includes(`'${key}'`);
        if (!mentioned) ignored.push(`${spec.name}.${key}`);
      }
    }

    expect(ignored).toEqual([]);
  });

  it("检查本身有效：故意找一个不存在的参数会被判为忽略", () => {
    // 防止这个测试因为写法问题永远通过。
    const fake = "definitelyNotARealParamName";
    expect(executorSource.includes(fake)).toBe(false);
  });
});

describe("嵌套 schema 的字段必须被实现识别", () => {
  /*
   * 顶层参数有守卫（上面那条），但**嵌套对象**没有——
   * 而真正的坑恰好在嵌套里：`layout` 的 schema 写 keepWithNext / keepLinesTogether，
   * 而 OOXML 实现读 keepNext / keepLines。按 schema 传参，一个属性都不会被写入，
   * 工具却返回成功。TypeScript 抓不到，因为它是 `asRecord(args.layout)` 强转。
   *
   * 这里逐字段喂给归一化函数：**schema 里声明的每一个键都必须被识别**。
   */
  it("layoutSchema 的每个字段都能被 normalizeLayoutPatch 识别", () => {
    const layoutSchema = (TOOL_SPECS.find((s) => s.name === "set_paragraph_layout")!.inputSchema as {
      properties: { layout: { properties?: Record<string, unknown> } };
    }).properties.layout;
    const keys = Object.keys(layoutSchema.properties ?? {});
    expect(keys.length).toBeGreaterThan(0);

    const unrecognized = keys.filter((key) => normalizeLayoutPatch({ [key]: true }) === null);
    expect(unrecognized).toEqual([]);
  });

  it("归一化后的名字是内部补丁名（keepNext / keepLines），不是 schema 名", () => {
    // 这一条锁住"映射真的发生了"，而不是碰巧同名。
    expect(normalizeLayoutPatch({ keepWithNext: true })).toEqual({ keepNext: true });
    expect(normalizeLayoutPatch({ keepLinesTogether: true })).toEqual({ keepLines: true });
  });
});

describe("rangeSchema 的每种定位方式都必须在每个使用者里实现", () => {
  /*
   * rangeSchema 声明了三种定位：startParagraph / endParagraph / anchorId。
   * delete_range 曾经只认 startParagraph——模型按锚点传参会收到
   * 「缺少 range.startParagraph」，而 schema 明明告诉它可以这么传。
   *
   * 逐个使用者检查：schema 声明的键，代码里必须出现 `range.<key>`。
   */
  const RANGE_KEYS = ["startParagraph", "endParagraph", "anchorId"];

  /** 取出某个工具的 case 分支源码。 */
  function branchOf(tool: string): string {
    const start = executorSource.indexOf(`case "${tool}": {`);
    if (start < 0) return "";
    const next = executorSource.indexOf(`case "`, start + 10);
    return executorSource.slice(start, next < 0 ? undefined : next);
  }

  const rangeTools = TOOL_SPECS.filter((spec) => {
    const props = (spec.inputSchema as { properties?: Record<string, unknown> }).properties ?? {};
    return "range" in props;
  });

  it("确实找到了使用 range 的工具（防止这个测试空跑）", () => {
    expect(rangeTools.length).toBeGreaterThanOrEqual(2);
  });

  it("每个使用 range 的工具都读了全部三种定位字段", () => {
    /*
     * 允许两种实现方式：
     * 1. 分支里直接读 `range.<key>`；
     * 2. 分支调用共享的 `resolveDeleteRange`（它读全部三种字段）。
     *
     * 为什么允许第 2 种：delete_range 的范围解析被抽成共享函数，
     * 是因为**策略层和执行层必须用同一份解析**——各写一遍正是
     * 「保护检查看 A 范围、删除执行 B 范围」的成因。
     * 抽出去之后分支里自然看不到 range.endParagraph，
     * 但那不代表它没被读；下面的第二条断言直接检查解析器本身。
     */
    const missing: string[] = [];
    for (const spec of rangeTools) {
      const branch = branchOf(spec.name);
      if (branch.includes("resolveDeleteRange(")) continue;
      for (const key of RANGE_KEYS) {
        if (!branch.includes(`range.${key}`)) missing.push(`${spec.name}.${key}`);
      }
    }
    expect(missing).toEqual([]);
  });

  it("共享的范围解析器读了全部三种定位字段", () => {
    const start = executorSource.indexOf("export function resolveDeleteRange");
    expect(start).toBeGreaterThan(-1);
    const body = executorSource.slice(start, start + 1200);
    for (const key of RANGE_KEYS) {
      expect(body.includes(`range.${key}`), `resolveDeleteRange 未读 range.${key}`).toBe(true);
    }
  });
});

describe("默认值与 spec 一致", () => {
  it("get_outline 的 maxDepth 默认 3", () => {
    const spec = TOOL_SPECS.find((s) => s.name === "get_outline")!;
    const depth = (spec.inputSchema as { properties: Record<string, { default?: unknown }> }).properties.maxDepth;
    expect(depth?.default).toBe(3);
    // 实现里也必须是 3
    expect(executorSource).toContain("typeof args.maxDepth === \"number\" ? args.maxDepth : 3");
  });

  it("read_paragraphs 的 limit 默认 50", () => {
    const spec = TOOL_SPECS.find((s) => s.name === "read_paragraphs")!;
    const limit = (spec.inputSchema as { properties: Record<string, { default?: unknown }> }).properties.limit;
    expect(limit?.default).toBe(50);
    expect(executorSource).toContain("typeof args.limit === \"number\" ? args.limit : 50");
  });

  it("search_text 的 limit 默认 20", () => {
    const spec = TOOL_SPECS.find((s) => s.name === "search_text")!;
    const limit = (spec.inputSchema as { properties: Record<string, { default?: unknown }> }).properties.limit;
    expect(limit?.default).toBe(20);
  });
});
