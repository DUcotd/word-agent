/**
 * Skill 注册表：唯一的授权真相来源。
 *
 * 为什么 authorize 默认拒绝：Skill 的 allowedTools 是白名单，白名单的语义
 * 必须是"没写就是不允许"。任何"未注册 Skill"、"未知工具"都返回 false，
 * 否则一个拼写错误就会变成一次静默的越权放行。
 */
import { tokenize, keywordScore } from "../shared/text.js";
import { validateSkill, applyImportPolicy } from "./parse.js";
import type { SkillManifest, SkillPermission } from "./types.js";

export class SkillRegistry {
  private readonly skills = new Map<string, SkillManifest>();

  /** 注册 Skill。同名覆盖（用户修正后重新导入的常见路径）。 */
  register(skill: SkillManifest): void {
    const validated = validateSkill(skill);
    if (!validated.ok) {
      const error = new Error("Skill 校验失败: " + validated.errors.join("; "));
      error.name = "InvalidSkillError";
      (error as Error & { code?: string }).code = "InvalidSkill";
      (error as Error & { errors?: string[] }).errors = validated.errors;
      throw error;
    }
    const stored = applyImportPolicy(skill);
    this.skills.set(stored.name, { ...stored });
  }

  /** 批量注册。任何一个失败都会抛出，不会留下"注册了一半"的状态。 */
  registerAll(skills: readonly SkillManifest[]): void {
    const pending: SkillManifest[] = [];
    const errors: string[] = [];
    for (const skill of skills) {
      const validated = validateSkill(skill);
      if (!validated.ok) {
        errors.push(skill.name + ": " + validated.errors.join("; "));
        continue;
      }
      pending.push(skill);
    }
    if (errors.length > 0) {
      const error = new Error("Skill 校验失败: " + errors.join(" | "));
      error.name = "InvalidSkillError";
      (error as Error & { code?: string }).code = "InvalidSkill";
      (error as Error & { errors?: string[] }).errors = errors;
      throw error;
    }
    for (const skill of pending) this.register(skill);
  }

  /** 已注册 Skill 的快照（拷贝，防止调用方改到注册表内部状态）。 */
  list(): SkillManifest[] {
    return [...this.skills.values()].map((s) => ({ ...s, allowedTools: [...s.allowedTools], permissions: [...s.permissions] }));
  }

  get(name: string): SkillManifest | undefined {
    const found = this.skills.get(name);
    return found === undefined ? undefined : { ...found, allowedTools: [...found.allowedTools], permissions: [...found.permissions] };
  }

  unregister(name: string): boolean {
    return this.skills.delete(name);
  }

  /**
   * 按描述与当前任务做关键词匹配。
   *
   * 打分：description 权重 1，name 权重 0.6，body 权重 0.3。
   * description 是"何时使用"的声明，最该被匹配；body 只是补充语境，
   * 给它高权重会让正文里偶然出现的词把无关 Skill 顶上来。
   */
  match(task: string, limit = 3): SkillManifest[] {
    const tokens = tokenize(task);
    if (tokens.length === 0) return [];

    const scored = this.list().map((skill) => {
      const descriptionScore = keywordScore(tokens, skill.description);
      const nameScore = keywordScore(tokens, skill.name.replace(/[-_.]/g, " "));
      const bodyScore = keywordScore(tokens, skill.body);
      const score = descriptionScore + nameScore * 0.6 + bodyScore * 0.3;
      return { skill, score };
    });

    return scored
      .filter((item) => item.score > 0)
      .sort((a, b) => {
        if (b.score !== a.score) return b.score - a.score;
        // 同分时按名字排序，保证结果稳定（否则 Map 插入顺序会让测试抖动）。
        return a.skill.name < b.skill.name ? -1 : a.skill.name > b.skill.name ? 1 : 0;
      })
      .slice(0, Math.max(0, limit))
      .map((item) => item.skill);
  }

  /**
   * 校验某次工具调用是否在 Skill 授权范围内。
   *
   * 失败关闭：Skill 不存在、allowedTools 为空、工具不在白名单，一律 false。
   * 同时要求 permissions 与工具副作用不矛盾——声明了写工具却没有
   * write-document 权限的 Skill 属于配置错误，按越权处理。
   */
  authorize(skillName: string, toolName: string): boolean {
    const skill = this.skills.get(skillName);
    if (skill === undefined) return false;
    if (toolName.trim().length === 0) return false;
    if (!skill.allowedTools.includes(toolName)) return false;

    const declared = new Set<SkillPermission>(skill.permissions);
    const needed = requiredPermissionsForTool(toolName);
    for (const permission of needed) {
      if (!declared.has(permission)) return false;
    }
    return true;
  }

  /** 列出某个 Skill 实际可调用的工具（已按白名单过滤）。 */
  allowedTools(skillName: string): string[] {
    const skill = this.skills.get(skillName);
    if (skill === undefined) return [];
    return skill.allowedTools.filter((tool) => this.authorize(skillName, tool));
  }
}

/**
 * 工具名 → 该工具隐含需要的权限。
 *
 * 用命名约定而不是查 TOOL_SPECS：extensions 不能依赖 tools 包
 * （否则会形成 tools → extensions → tools 的循环依赖）。约定集中在这一处，
 * 新增工具时只需改这一个函数，并写清它属于读、写还是外部 IO。
 *
 * 读与写二选一：写工具本身也要读文档，要求同时声明两个权限只会制造
 * 无意义的配置负担，反而诱导人为了"能跑"而多给权限。
 * filesystem / network 是叠加维度。
 */
export function requiredPermissionsForTool(toolName: string): SkillPermission[] {
  const name = toolName.toLowerCase();
  const needs: SkillPermission[] = [];
  const isWrite = /(^|_)(set|apply|insert|delete|replace|format|modify|accept|remove|write)(_|$)/.test(name);
  needs.push(isWrite ? "write-document" : "read-document");
  if (/(^|_)(export|save|file|filesystem)(_|$)/.test(name)) needs.push("filesystem");
  if (/(^|_)(fetch|http|network|url|web|remote)(_|$)/.test(name)) needs.push("network");
  return needs;
}
