import { describe, expect, it } from "vitest";
import { TOOL_SPECS } from "./registry.js";
import { checkSemantics, jsonSchemaToZod, validateToolInput } from "./validate.js";

interface Case {
  valid: unknown;
  invalid: unknown;
  /** 期望在错误信息里出现的片段（字段路径或原因关键字）。 */
  errorHint: string;
}

/**
 * 每个工具一组合法/非法输入。
 *
 * 非法用例刻意各不相同：只测“少传必填字段”会漏掉枚举、边界、正则、语义互斥等真实失败模式。
 */
const CASES: Record<string, Case> = {
  get_document_info: { valid: {}, invalid: { unexpected: true }, errorHint: "Unrecognized key" },
  get_outline: { valid: { maxDepth: 2 }, invalid: { maxDepth: 0 }, errorHint: "maxDepth" },
  read_paragraphs: {
    valid: { range: { startParagraph: 0, endParagraph: 5 }, limit: 10 },
    invalid: { range: { startParagraph: 5, endParagraph: 1 } },
    errorHint: "endParagraph",
  },
  read_node: { valid: { anchorId: "p_1", includeOoxml: true }, invalid: {}, errorHint: "anchorId" },
  search_text: { valid: { query: "引言" }, invalid: { query: 123 }, errorHint: "query" },
  get_selection: { valid: {}, invalid: { anchorId: "p_1" }, errorHint: "Unrecognized key" },
  // source 参数已移除：来源由可用能力自动决定并如实标注。
  get_page_count: { valid: {}, invalid: { source: "pdf" }, errorHint: "Unrecognized key" },
  get_page_of_node: { valid: { anchorId: "p_1" }, invalid: { anchorId: 7 }, errorHint: "anchorId" },
  inspect_layout: { valid: { anchorIds: ["p_1", "p_2"] }, invalid: { anchorIds: "p_1" }, errorHint: "anchorIds" },
  inspect_table: { valid: { anchorId: "t_1" }, invalid: { anchorId: 42 }, errorHint: "anchorId" },
  measure_page_gaps: {
    valid: { fromPage: 1, toPage: 3 },
    invalid: { fromPage: 3, toPage: 1 },
    errorHint: "toPage",
  },
  replace_selection: { valid: { text: "新文本", dryRun: true }, invalid: {}, errorHint: "text" },
  insert_text: {
    valid: { text: "新增内容", position: "end" },
    invalid: { text: "新增内容", position: "after" },
    errorHint: "anchorId",
  },
  delete_range: {
    valid: { range: { anchorId: "p_1" } },
    invalid: { range: { startParagraph: 3, endParagraph: 1 } },
    errorHint: "endParagraph",
  },
  format_text: {
    valid: { anchorIds: ["p_1"], format: { bold: true, fontSize: 12 } },
    invalid: { anchorIds: ["p_1"], format: {} },
    errorHint: "format",
  },
  format_paragraph: {
    valid: { anchorIds: ["p_1"], format: { alignment: "centered" } },
    invalid: { anchorIds: ["p_1"], format: { alignment: "middle" } },
    errorHint: "format.alignment",
  },
  apply_style: { valid: { anchorIds: ["p_1"], styleId: "Heading1" }, invalid: { anchorIds: ["p_1"] }, errorHint: "styleId" },
  set_superscript: {
    valid: { anchorIds: ["p_1"], citationPattern: "\\[[0-9]+\\]" },
    invalid: { anchorIds: ["p_1"], citationPattern: "[" },
    errorHint: "citationPattern",
  },
  scan_citations: { valid: { includeBibliography: true }, invalid: { pattern: "(" }, errorHint: "pattern" },
  set_paragraph_layout: {
    valid: { anchorIds: ["p_1"], layout: { pageBreakBefore: true } },
    invalid: { anchorIds: ["p_1"], layout: {} },
    errorHint: "layout",
  },
  set_table_row_cant_split: {
    valid: { anchorId: "t_1", rowIndexes: [0, 1] },
    invalid: { anchorId: "t_1", rowIndexes: [-1] },
    errorHint: "rowIndexes",
  },
  goto_page: { valid: { pageIndex: 2 }, invalid: { pageIndex: 0 }, errorHint: "pageIndex" },
  scroll_window: {
    valid: { direction: "down", unit: "page" },
    invalid: { direction: "left", unit: "page" },
    errorHint: "direction",
  },
  // visible 参数已移除：Word 不提供读取功能区状态的 API，只能切换。
  toggle_ribbon: { valid: {}, invalid: { visible: false }, errorHint: "Unrecognized key" },
  get_range_information: { valid: { anchorId: "p_1" }, invalid: {}, errorHint: "anchorId" },
  get_omaths: { valid: {}, invalid: { anchorIds: [1] }, errorHint: "anchorIds" },
  // outputPath / pageRange 已移除：任务窗格只能触发浏览器下载，无法指定路径或页范围。
  export_pdf: { valid: {}, invalid: { outputPath: "C:/tmp/a.pdf" }, errorHint: "Unrecognized key" },
  // 备份不接受任何参数：路径由 Bridge 限定在临时目录内，模型不能指定保存位置。
  backup_copy: { valid: {}, invalid: { path: "C:/tmp/backup.docx" }, errorHint: "Unrecognized key" },
};

describe("validateToolInput：28 个工具各一组合法/非法输入", () => {
  it("用例表覆盖全部 28 个工具，没有遗漏", () => {
    expect(Object.keys(CASES).sort()).toEqual(TOOL_SPECS.map((spec) => spec.name).sort());
  });

  for (const spec of TOOL_SPECS) {
    const testCase = CASES[spec.name];
    if (!testCase) throw new Error(`缺少 ${spec.name} 的校验用例`);

    it(`${spec.name}：合法输入通过`, () => {
      const result = validateToolInput(spec.name, testCase.valid);
      expect(result.ok, JSON.stringify(result)).toBe(true);
    });

    it(`${spec.name}：非法输入被拒绝并说明原因`, () => {
      const result = validateToolInput(spec.name, testCase.invalid);
      expect(result.ok).toBe(false);
      if (result.ok) return;
      expect(result.errors.length).toBeGreaterThan(0);
      expect(result.errors.join("\n")).toContain(testCase.errorHint);
    });
  }

  it("未知工具直接拒绝", () => {
    const result = validateToolInput("not_a_tool", {});
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.errors[0]).toContain("未知工具");
  });

  it("非对象输入被拒绝", () => {
    for (const input of [null, "text", 42, []]) {
      expect(validateToolInput("get_document_info", input).ok).toBe(false);
    }
  });

  it("默认值被填入解析结果", () => {
    const result = validateToolInput("measure_page_gaps", {});
    expect(result.ok).toBe(true);
    // 阈值默认 40pt：几 pt 的差异是排版正常抖动，不该报成"异常留白"。
    if (result.ok) expect(result.value).toEqual({ minGapPt: 40 });

    const readResult = validateToolInput("read_paragraphs", {});
    expect(readResult.ok).toBe(true);
    if (readResult.ok) {
      const value = readResult.value as { includeFormat: boolean; limit: number };
      expect(value.includeFormat).toBe(false);
      expect(value.limit).toBe(50);
    }
  });

  it("显式传值覆盖默认值", () => {
    const result = validateToolInput("read_paragraphs", { limit: 3 });
    expect(result.ok).toBe(true);
    if (result.ok) expect((result.value as { limit: number }).limit).toBe(3);
  });

  it("错误信息带字段路径，模型能自我修正", () => {
    const result = validateToolInput("format_paragraph", { anchorIds: ["p_1"], format: { alignment: "middle" } });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.errors[0]).toMatch(/^format\.alignment: /);
  });

  it("嵌套对象里出现未声明字段被拒绝（additionalProperties: false）", () => {
    const result = validateToolInput("format_text", { anchorIds: ["p_1"], format: { bold: true, glow: true } });
    expect(result.ok).toBe(false);
  });

  it("数组元素类型错误被拒绝", () => {
    const result = validateToolInput("format_text", { anchorIds: [1, 2], format: { bold: true } });
    expect(result.ok).toBe(false);
  });
});

describe("checkSemantics", () => {
  it("上标与下标互斥", () => {
    expect(checkSemantics("format_text", { anchorIds: ["p"], format: { superscript: true, subscript: true } })).toHaveLength(1);
    expect(checkSemantics("format_text", { anchorIds: ["p"], format: { superscript: true } })).toHaveLength(0);
  });

  it("空格式对象被视为参数错误", () => {
    expect(checkSemantics("format_text", { anchorIds: ["p"], format: {} })).toHaveLength(1);
    expect(checkSemantics("format_paragraph", { anchorIds: ["p"], format: {} })).toHaveLength(1);
    expect(checkSemantics("set_paragraph_layout", { anchorIds: ["p"], layout: {} })).toHaveLength(1);
  });

  it("insert_text 的 position 决定是否需要 anchorId", () => {
    expect(checkSemantics("insert_text", { text: "x", position: "end" })).toHaveLength(0);
    expect(checkSemantics("insert_text", { text: "x", position: "before", anchorId: "p_1" })).toHaveLength(0);
    expect(checkSemantics("insert_text", { text: "x", position: "before" })).toHaveLength(1);
  });

  it("正则参数必须是合法正则", () => {
    expect(checkSemantics("set_superscript", { anchorIds: ["p"], citationPattern: "\\[\\d+\\]" })).toHaveLength(0);
    expect(checkSemantics("set_superscript", { anchorIds: ["p"], citationPattern: "[" })).toHaveLength(1);
    expect(checkSemantics("scan_citations", { pattern: "[" })).toHaveLength(1);
  });

  it("范围端点顺序被校验", () => {
    expect(checkSemantics("delete_range", { range: { startParagraph: 1, endParagraph: 3 } })).toHaveLength(0);
    expect(checkSemantics("delete_range", { range: { startParagraph: 3, endParagraph: 1 } })).toHaveLength(1);
    expect(checkSemantics("measure_page_gaps", { fromPage: 2, toPage: 2 })).toHaveLength(0);
    expect(checkSemantics("measure_page_gaps", { fromPage: 2, toPage: 1 })).toHaveLength(1);
  });

  it("缺少范围字段时不做额外推断", () => {
    expect(checkSemantics("delete_range", {})).toHaveLength(0);
    expect(checkSemantics("format_text", {})).toHaveLength(0);
    expect(checkSemantics("get_document_info", {})).toHaveLength(0);
  });
});

describe("jsonSchemaToZod", () => {
  it("基本类型", () => {
    expect(jsonSchemaToZod({ type: "string" }).safeParse("x").success).toBe(true);
    expect(jsonSchemaToZod({ type: "string" }).safeParse(1).success).toBe(false);
    expect(jsonSchemaToZod({ type: "boolean" }).safeParse(true).success).toBe(true);
    expect(jsonSchemaToZod({ type: "number" }).safeParse(1.5).success).toBe(true);
    expect(jsonSchemaToZod({ type: "number" }).safeParse("1").success).toBe(false);
  });

  it("数值边界", () => {
    const schema = jsonSchemaToZod({ type: "number", minimum: 1, maximum: 3 });
    expect(schema.safeParse(0).success).toBe(false);
    expect(schema.safeParse(1).success).toBe(true);
    expect(schema.safeParse(4).success).toBe(false);
  });

  it("枚举", () => {
    const schema = jsonSchemaToZod({ type: "string", enum: ["a", "b"] });
    expect(schema.safeParse("a").success).toBe(true);
    expect(schema.safeParse("c").success).toBe(false);
  });

  it("非字符串枚举按值相等比较", () => {
    const schema = jsonSchemaToZod({ enum: [1, 2] });
    expect(schema.safeParse(1).success).toBe(true);
    expect(schema.safeParse(3).success).toBe(false);
  });

  it("数组与元素类型", () => {
    const schema = jsonSchemaToZod({ type: "array", items: { type: "string" } });
    expect(schema.safeParse(["a"]).success).toBe(true);
    expect(schema.safeParse([1]).success).toBe(false);
    expect(schema.safeParse("a").success).toBe(false);
  });

  it("无 items 的数组接受任意元素", () => {
    expect(jsonSchemaToZod({ type: "array" }).safeParse([1, "a", null]).success).toBe(true);
  });

  it("对象必填/可选与 additionalProperties", () => {
    const strict = jsonSchemaToZod({
      type: "object",
      properties: { a: { type: "string" } },
      required: ["a"],
      additionalProperties: false,
    });
    expect(strict.safeParse({ a: "x" }).success).toBe(true);
    expect(strict.safeParse({}).success).toBe(false);
    expect(strict.safeParse({ a: "x", b: 1 }).success).toBe(false);

    const loose = jsonSchemaToZod({ type: "object", properties: { a: { type: "string" } } });
    expect(loose.safeParse({ b: 1 }).success).toBe(true);
  });

  it("默认值生效", () => {
    const schema = jsonSchemaToZod({ type: "boolean", default: true });
    const parsed = schema.safeParse(undefined);
    expect(parsed.success).toBe(true);
    if (parsed.success) expect(parsed.data).toBe(true);
  });

  it("oneOf / anyOf 取并集", () => {
    const oneOf = jsonSchemaToZod({ oneOf: [{ type: "string" }, { type: "number" }] });
    expect(oneOf.safeParse("x").success).toBe(true);
    expect(oneOf.safeParse(1).success).toBe(true);
    expect(oneOf.safeParse(true).success).toBe(false);

    const anyOf = jsonSchemaToZod({ anyOf: [{ type: "boolean" }] });
    expect(anyOf.safeParse(false).success).toBe(true);
  });

  it("未知类型与空 schema 放行任意值", () => {
    expect(jsonSchemaToZod({ type: "mystery" }).safeParse("anything").success).toBe(true);
    expect(jsonSchemaToZod({}).safeParse(123).success).toBe(true);
  });
});
