/**
 * Skill 的类型定义。
 *
 * 为什么 Skill 是一份"带权限清单的 Markdown"而不是一段提示词：
 * 提示词无法被审计。把 allowedTools / permissions 写进 frontmatter 后，
 * 每一次工具调用都可以回到某个具体 Skill 的授权范围上做校验（计划 4.6 权限隔离）。
 */

/** Skill 可声明的权限。与 Policy Engine 的判定维度一一对应，便于交叉校验。 */
export type SkillPermission = "read-document" | "write-document" | "network" | "filesystem";

export const SKILL_PERMISSIONS: readonly SkillPermission[] = [
  "read-document",
  "write-document",
  "network",
  "filesystem",
];

/** Skill 来源。imported 走"默认拒绝"，必须用户显式授权后才生效。 */
export type SkillSource = "builtin" | "user" | "imported";

export interface SkillManifest {
  /** 唯一标识。 */
  name: string;
  /** 何时使用（给模型看）。 */
  description: string;
  version: string;
  /** 该 Skill 允许调用的工具名；空数组表示只读。 */
  allowedTools: string[];
  /** 声明的权限，用于 Policy Engine 交叉校验。 */
  permissions: SkillPermission[];
  /** Skill 正文（Markdown），作为上下文注入。 */
  body: string;
  source: SkillSource;
  path?: string;
}

/** 校验结果。ok=false 时 errors 必须非空，且每条都能定位到具体字段。 */
export interface SkillValidation {
  ok: boolean;
  errors: string[];
}
