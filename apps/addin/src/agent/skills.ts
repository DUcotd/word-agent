/**
 * 内置 Skill 的 addin 薄适配层（M2 接线）。
 *
 * 解析、校验、按需选择与上下文拼装逻辑都在 @word-agent/engine 的 skills 里；
 * 内核不做文件 IO、也不依赖 Vite 的 `?raw`，所以这里只负责：
 * 1) 把 packages/engine/skills/*.md 在构建期内联成字符串（WebView2 无文件系统，运行时零 IO）；
 * 2) 用引擎的 buildBuiltinSkills 解析出模块级 BUILTIN_SKILLS / BUILTIN_SKILL_ERRORS；
 * 3) 保留迁移前的无参 loadBuiltinSkills() 与全部导出名，供 ChatPanel / diagnostics / 测试继续使用。
 */

import {
  buildBuiltinSkills,
  buildSkillContext,
  selectSkills,
  MAX_SKILLS_PER_TURN,
  MAX_SKILL_CHARS,
  type SkillManifest,
} from "@word-agent/engine";

/* 资产位置随内核迁移到 packages/engine/skills；仍在仓库根内，Vite dev/build 均可解析。 */
import citationFormatting from "../../../../packages/engine/skills/citation-formatting.md?raw";
import thesisLayout from "../../../../packages/engine/skills/thesis-layout.md?raw";
import pageDiagnosis from "../../../../packages/engine/skills/page-diagnosis.md?raw";

/** 内置 Skill 的原始 Markdown。新增文件时在这里登记。 */
const RAW_SKILLS: ReadonlyArray<{ id: string; raw: string }> = [
  { id: "citation-formatting", raw: citationFormatting },
  { id: "thesis-layout", raw: thesisLayout },
  { id: "page-diagnosis", raw: pageDiagnosis },
];

/**
 * 解析并校验内置 Skill（保持迁移前的无参签名）。
 *
 * 解析/校验规则完全由引擎的 buildBuiltinSkills 决定：校验失败的 Skill 被跳过并进入 errors，
 * 不会让整个任务窗格崩溃，但失败信息会暴露给诊断页，而不是静默吞掉。
 */
export function loadBuiltinSkills(): { skills: SkillManifest[]; errors: Array<{ id: string; errors: string[] }> } {
  return buildBuiltinSkills(RAW_SKILLS);
}

/**
 * 模块级内置 Skill。
 *
 * 在模块加载时解析一次即可：Skill 内容是构建期内联的常量，不会变。
 * 每次请求重新解析只会白白消耗 CPU。
 */
const initial = buildBuiltinSkills(RAW_SKILLS);
export const BUILTIN_SKILLS: SkillManifest[] = initial.skills;

/** 内置 Skill 的解析错误，供诊断页展示（正常情况下应为空）。 */
export const BUILTIN_SKILL_ERRORS = initial.errors;

/* 选择与上下文拼装是纯逻辑，直接复用引擎实现。 */
export { buildSkillContext, selectSkills, MAX_SKILLS_PER_TURN, MAX_SKILL_CHARS };
export type { SkillManifest };
