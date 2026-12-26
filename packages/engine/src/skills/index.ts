/**
 * @word-agent/engine 的 skills 子出口：Markdown 解析、校验、来源策略、
 * 内置 Skill 的纯逻辑加载/选择/上下文拼装。
 */

export * from "./types.js";
export * from "./parse.js";
export {
  buildBuiltinSkills,
  loadBuiltinSkills,
  selectSkills,
  buildSkillContext,
  MAX_SKILLS_PER_TURN,
  MAX_SKILL_CHARS,
  type BuiltinSkillRaw,
  type BuiltinSkillError,
  type BuiltinSkillsResult,
} from "./builtin.js";
