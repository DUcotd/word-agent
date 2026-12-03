/**
 * 工具输入校验。
 *
 * 设计取舍：JSON Schema 是**唯一事实来源**，zod 由它生成，而不是手写两份。
 * 手写两份必然会漂移——模型看到的 schema 和真正执行的校验一旦不一致，
 * 就会出现“模型以为合法、运行时被拒”这种最难排查的失败。
 *
 * 在结构校验之上还有一层**语义校验**（计划 4.6“工具参数语义校验”）：
 * 例如 insert_text 在 position≠end 时必须给 anchorId。这类约束用 JSON Schema
 * 表达会很啰嗦，但漏掉就会让工具执行到一半才报错。
 */

import { z } from "zod";
import type { JsonSchema } from "@word-agent/protocol";
import { getToolSpec } from "./registry.js";

/** 校验结果：成功时返回带默认值的解析结果，失败时返回带字段路径的错误列表。 */
export type ValidationResult = { ok: true; value: unknown } | { ok: false; errors: string[] };

/**
 * 把 protocol 的 JsonSchema 子集翻译成 zod。
 *
 * 只支持工具实际用到的关键字：type / properties / required / additionalProperties /
 * items / enum / minimum / maximum / default / oneOf / anyOf / description。
 * 遇到未知关键字直接忽略而不是抛错——schema 是数据，不应该让校验器崩掉。
 */
export function jsonSchemaToZod(schema: JsonSchema): z.ZodTypeAny {
  const withDefault = (built: z.ZodTypeAny): z.ZodTypeAny =>
    schema.default === undefined ? built : built.default(schema.default as never);

  if (schema.oneOf && schema.oneOf.length > 0) {
    const options = schema.oneOf.map(jsonSchemaToZod);
    return withDefault(z.union(options as [z.ZodTypeAny, z.ZodTypeAny, ...z.ZodTypeAny[]]));
  }
  if (schema.anyOf && schema.anyOf.length > 0) {
    const options = schema.anyOf.map(jsonSchemaToZod);
    return withDefault(z.union(options as [z.ZodTypeAny, z.ZodTypeAny, ...z.ZodTypeAny[]]));
  }

  if (schema.enum) {
    const values = schema.enum;
    const allStrings = values.every((value): value is string => typeof value === "string");
    if (allStrings && values.length > 0) {
      return withDefault(z.enum(values as [string, ...string[]]));
    }
    return withDefault(z.custom<unknown>((value) => values.some((candidate) => candidate === value)));
  }

  switch (schema.type) {
    case "string":
      return withDefault(z.string());
    case "boolean":
      return withDefault(z.boolean());
    case "number":
    case "integer": {
      let numberSchema = z.number();
      if (typeof schema.minimum === "number") numberSchema = numberSchema.min(schema.minimum);
      if (typeof schema.maximum === "number") numberSchema = numberSchema.max(schema.maximum);
      return withDefault(numberSchema);
    }
    case "array": {
      const item = schema.items ? jsonSchemaToZod(schema.items) : z.unknown();
      return withDefault(z.array(item));
    }
    case "object":
    case undefined: {
      if (!schema.properties && schema.type === undefined) return withDefault(z.unknown());
      const shape: Record<string, z.ZodTypeAny> = {};
      const required = new Set(schema.required ?? []);
      for (const [key, propertySchema] of Object.entries(schema.properties ?? {})) {
        const built = jsonSchemaToZod(propertySchema);
        // 带 default 的字段不能再包 optional：ZodOptional 会在 undefined 时直接短路，
        // 内层的 default 永远不执行，默认值就静默丢失了。
        const hasDefault = propertySchema.default !== undefined;
        shape[key] = required.has(key) || hasDefault ? built : built.optional();
      }
      // strict() 会改变 ZodObject 的类型参数（"strict" vs "strip"），因此分支各自返回，
      // 而不是赋给同一个变量——那样 TypeScript 无法统一推断。
      const objectSchema = z.object(shape);
      return withDefault(schema.additionalProperties === false ? objectSchema.strict() : objectSchema);
    }
    default:
      return withDefault(z.unknown());
  }
}

/** 把 zod 的 issue 路径渲染成 `range.startParagraph: 必须大于等于 0` 形式，便于模型自我修正。 */
function formatIssues(error: z.ZodError): string[] {
  return error.issues.map((issue) => {
    const path = issue.path.length > 0 ? issue.path.join(".") : "(root)";
    return `${path}: ${issue.message}`;
  });
}

/**
 * 按工具名校验输入。
 *
 * 未知工具直接失败：让未注册的工具名通过校验等于绕过了能力与策略检查。
 */
export function validateToolInput(name: string, input: unknown): ValidationResult {
  const spec = getToolSpec(name);
  if (!spec) return { ok: false, errors: [`未知工具：${name}`] };

  const parsed = jsonSchemaToZod(spec.inputSchema).safeParse(input);
  if (!parsed.success) return { ok: false, errors: formatIssues(parsed.error) };

  const semantic = checkSemantics(name, parsed.data as Record<string, unknown>);
  if (semantic.length > 0) return { ok: false, errors: semantic };

  return { ok: true, value: parsed.data };
}

/**
 * 工具级语义校验。
 *
 * 每条都对应一个真实会出错的场景，不是“看起来更严谨”的装饰。
 */
export function checkSemantics(name: string, input: Record<string, unknown>): string[] {
  const errors: string[] = [];

  switch (name) {
    case "insert_text": {
      // position=end 不需要锚点；其余位置没有锚点就无从插入。
      if (input.position !== "end" && typeof input.anchorId !== "string") {
        errors.push("anchorId: position 为 before/after 时必须提供 anchorId");
      }
      break;
    }
    case "set_superscript": {
      if (typeof input.citationPattern === "string") {
        try {
          new RegExp(input.citationPattern);
        } catch {
          errors.push("citationPattern: 不是合法的正则表达式");
        }
      }
      break;
    }
    case "scan_citations": {
      if (typeof input.pattern === "string") {
        try {
          new RegExp(input.pattern);
        } catch {
          errors.push("pattern: 不是合法的正则表达式");
        }
      }
      break;
    }
    case "read_paragraphs":
    case "delete_range": {
      const range = input.range as { startParagraph?: number; endParagraph?: number } | undefined;
      if (
        range &&
        typeof range.startParagraph === "number" &&
        typeof range.endParagraph === "number" &&
        range.endParagraph < range.startParagraph
      ) {
        errors.push("range.endParagraph: 不能小于 startParagraph");
      }
      break;
    }
    case "measure_page_gaps": {
      /*
       * 页范围用 fromPage/toPage 表达（1 基）。
       * 反过来传不会让工具报错——它只会返回空结果，而空结果会被
       * 理解成"这些页都没问题"，这是一个静默的错误结论。
       */
      if (typeof input.fromPage === "number" && typeof input.toPage === "number" && input.toPage < input.fromPage) {
        errors.push("toPage: 不能小于 fromPage");
      }
      break;
    }
    case "format_text": {
      const format = input.format as { superscript?: boolean; subscript?: boolean } | undefined;
      // 上标与下标互斥：同时为 true 时 Word 的行为取决于执行顺序，结果不可预期。
      if (format?.superscript === true && format?.subscript === true) {
        errors.push("format: superscript 与 subscript 不能同时为 true");
      }
      // 空格式对象会让工具“成功执行但什么都没改”，掩盖模型的参数错误。
      if (format && Object.keys(format).length === 0) {
        errors.push("format: 至少需要一个字符格式字段");
      }
      break;
    }
    case "set_paragraph_layout": {
      const layout = input.layout as Record<string, unknown> | undefined;
      if (layout && Object.keys(layout).length === 0) {
        errors.push("layout: 至少需要一个分页属性");
      }
      break;
    }
    case "format_paragraph": {
      const format = input.format as Record<string, unknown> | undefined;
      if (format && Object.keys(format).length === 0) {
        errors.push("format: 至少需要一个段落格式字段");
      }
      break;
    }
    default:
      break;
  }

  return errors;
}
