import { describe, expect, it } from "vitest";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { CaseValidationError, loadCases, parseCase, resolveDocumentPath } from "../src/loader.ts";

const benchRoot = join(fileURLToPath(import.meta.url), "..", "..");

const minimal = `id: t-001
document: fixtures/thesis-30p.docx
mode: Edit
task: "把引用设为上标"
expect:
  citation_count: 42
metrics:
  max_latency_ms: 5000
  max_tool_calls: 10
`;

describe("parseCase", () => {
  it("解析计划 8.5 的标准格式", () => {
    const definition = parseCase(minimal, "t.yaml");
    expect(definition.id).toBe("t-001");
    expect(definition.document).toBe("fixtures/thesis-30p.docx");
    expect(definition.mode).toBe("Edit");
    expect(definition.expect.citation_count).toBe(42);
    expect(definition.metrics.maxLatencyMs).toBe(5000);
    expect(definition.metrics.maxToolCalls).toBe(10);
    expect(definition.metrics.maxHumanInterventions).toBeNull();
    // 未声明 suite 时按 mode 推断
    expect(definition.suite).toBe("tool");
  });

  it("mode 大小写不敏感，Ask 默认归入 agent 套件", () => {
    const definition = parseCase(minimal.replace("mode: Edit", "mode: ask"), "t.yaml");
    expect(definition.mode).toBe("Ask");
    expect(definition.suite).toBe("agent");
  });

  it("拒绝未知字段（拼写错误会让用例假通过）", () => {
    const broken = `${minimal}preconditons:
  - document_version: "sha256:x"
`;
    expect(() => parseCase(broken, "t.yaml")).toThrow(CaseValidationError);
    try {
      parseCase(broken, "t.yaml");
    } catch (error) {
      expect((error as CaseValidationError).issues.join()).toContain("preconditons");
    }
  });

  it("缺少必填字段时列出全部问题", () => {
    try {
      parseCase("mode: Edit\n", "t.yaml");
      throw new Error("应当抛错");
    } catch (error) {
      const issues = (error as CaseValidationError).issues.join("\n");
      expect(issues).toContain("缺少 id");
      expect(issues).toContain("缺少 document");
      expect(issues).toContain("缺少 task");
    }
  });

  it("非法 mode 被拒绝", () => {
    expect(() => parseCase(minimal.replace("mode: Edit", "mode: Auto"), "t.yaml")).toThrow(CaseValidationError);
  });

  it("YAML 语法错误给出可读错误", () => {
    expect(() => parseCase("id: [unclosed\n", "t.yaml")).toThrow(CaseValidationError);
  });
});

describe("loadCases", () => {
  it("加载仓库内全部用例，id 唯一且按 id 排序", async () => {
    const cases = await loadCases(join(benchRoot, "cases"));
    expect(cases.length).toBeGreaterThanOrEqual(20);
    const ids = cases.map((item) => item.definition.id);
    expect(new Set(ids).size).toBe(ids.length);
    expect([...ids].sort()).toEqual(ids);
  });

  it("覆盖计划要求的全部场景类别", async () => {
    const cases = await loadCases(join(benchRoot, "cases"));
    const tags = new Set(cases.flatMap((item) => item.definition.tags));
    for (const required of [
      "read",
      "format",
      "citation",
      "layout",
      "table",
      "pdf",
      "readonly",
      "revision",
      "duplicate-text",
      "unsaved",
    ]) {
      expect(tags, `缺少场景：${required}`).toContain(required);
    }
  });

  it("所有用例引用的 fixture 命名在 fixtures 目录规范内", async () => {
    const cases = await loadCases(join(benchRoot, "cases"));
    for (const item of cases) {
      expect(item.definition.document.startsWith("fixtures/")).toBe(true);
      expect(item.definition.document.endsWith(".docx")).toBe(true);
    }
  });
});

describe("resolveDocumentPath", () => {
  it("相对路径基于 benchmarks 根目录解析", () => {
    expect(resolveDocumentPath("fixtures/a.docx", "D:/bench")).toMatch(/fixtures[\\/]a\.docx$/);
  });

  it("绝对路径原样返回", () => {
    const absolute = "C:/tmp/a.docx";
    expect(resolveDocumentPath(absolute, "D:/bench")).toBe(absolute);
  });
});
