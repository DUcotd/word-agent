/**
 * 规则包（论文排版专项规则的可安装载体）。
 *
 * 为什么规则包是数据而不是代码：规则会随学校/期刊模板频繁变化，
 * 做成 JSON 才能让用户自行安装、版本化与回滚，而不必发版插件。
 * 代价是必须严格校验——一条写错的规则会在整篇文档上产生成百上千次误报。
 */
import { z } from "zod";

/** 单条规则。check 是规则引擎要执行的检查标识，params 是它的参数。 */
export interface RulePackRule {
  id: string;
  title: string;
  severity: "error" | "warning" | "info";
  check: string;
  fix?: string;
  params?: Record<string, unknown>;
}

/** 规则包。 */
export interface RulePack {
  id: string;
  name: string;
  version: string;
  description: string;
  rules: RulePackRule[];
}

/** 规则 id 只允许 ASCII 标识符：它会被用作日志键与跳过列表的键，中文会带来编码歧义。 */
const RULE_ID = /^[A-Za-z][A-Za-z0-9_.-]*$/;

/** 语义化版本，允许预发布后缀（1.0.0-beta.1）。 */
const SEMVER = /^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/;

const ruleSchema = z.object({
  id: z.string().regex(RULE_ID, "规则 id 必须以字母开头，只含字母数字与 _ . -"),
  title: z.string().min(1, "规则标题不能为空"),
  severity: z.enum(["error", "warning", "info"]),
  check: z.string().min(1, "check 不能为空"),
  fix: z.string().min(1).optional(),
  params: z.record(z.unknown()).optional(),
});

const packSchema = z.object({
  id: z.string().regex(RULE_ID, "规则包 id 必须以字母开头，只含字母数字与 _ . -"),
  name: z.string().min(1, "规则包名称不能为空"),
  version: z.string().regex(SEMVER, "version 必须是语义化版本，例如 1.0.0"),
  description: z.string().min(1, "描述不能为空"),
  rules: z.array(ruleSchema).min(1, "规则包至少要有一条规则"),
});

/**
 * 校验规则包，不抛异常。
 *
 * 除结构校验外还检查 id 唯一性：重复 id 会让"已跳过某规则"的记录同时命中两条规则，
 * 用户以为忽略了一条，实际忽略了另一条。
 */
export function validateRulePack(pack: unknown): { ok: boolean; errors: string[] } {
  const parsed = packSchema.safeParse(pack);
  if (!parsed.success) {
    return {
      ok: false,
      errors: parsed.error.issues.map((issue) => {
        const path = issue.path.length > 0 ? issue.path.join(".") : "(root)";
        return `${path}: ${issue.message}`;
      }),
    };
  }

  const errors: string[] = [];
  const seen = new Set<string>();
  for (const rule of parsed.data.rules) {
    if (seen.has(rule.id)) {
      errors.push(`rules: 重复的规则 id "${rule.id}"`);
    }
    seen.add(rule.id);
  }

  return { ok: errors.length === 0, errors };
}

/**
 * 加载规则包：校验通过则返回强类型对象，否则抛出带明细的错误。
 *
 * 抛出而不是返回 null：调用方（安装流程）必须处理失败，静默返回空包会让
 * 用户在"已安装"的假象下运行一篇没有任何规则检查的文档。
 */
export function loadRulePack(json: unknown): RulePack {
  const result = validateRulePack(json);
  if (!result.ok) {
    const error = new Error(`规则包校验失败: ${result.errors.join("; ")}`);
    error.name = "InvalidRulePackError";
    (error as Error & { code?: string }).code = "InvalidRulePack";
    (error as Error & { errors?: string[] }).errors = result.errors;
    throw error;
  }
  const parsed = packSchema.parse(json);
  return {
    id: parsed.id,
    name: parsed.name,
    version: parsed.version,
    description: parsed.description,
    rules: parsed.rules.map((rule) => ({
      id: rule.id,
      title: rule.title,
      severity: rule.severity,
      check: rule.check,
      ...(rule.fix !== undefined ? { fix: rule.fix } : {}),
      ...(rule.params !== undefined ? { params: rule.params } : {}),
    })),
  };
}
