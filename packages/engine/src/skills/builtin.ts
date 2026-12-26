/**
 * 内置 Skill 的解析、校验、按需选择与上下文拼装。
 *
 * 迁移前在 apps/addin/src/agent/skills.ts 里；引擎不依赖 Vite 的 ?raw，
 * 也不做运行时文件 IO（任务窗格无文件系统）。调用方把 Markdown 原文作为
 * { id, raw } 数组传入；addin 继续负责 ?raw 导入与模块级常量。
 */

import { parseSkillMarkdown, validateSkill, withSource } from "./parse.js";
import type { SkillManifest } from "./types.js";

/** 一份内置 Skill 的原始 Markdown。 */
export interface BuiltinSkillRaw {
  id: string;
  raw: string;
}

/** 解析/校验失败的 Skill 诊断信息。 */
export interface BuiltinSkillError {
  id: string;
  errors: string[];
}

/** buildBuiltinSkills 的返回值。 */
export interface BuiltinSkillsResult {
  skills: SkillManifest[];
  errors: BuiltinSkillError[];
}

/**
 * 解析并校验内置 Skill。
 *
 * 校验失败的 Skill 被**跳过**而不是让整个应用崩溃：
 * 一个 Markdown 文件的 frontmatter 写错不该导致任务窗格打不开。
 * 但失败信息会通过返回值暴露给诊断页，而不是静默吞掉。
 */
export function buildBuiltinSkills(raw: ReadonlyArray<BuiltinSkillRaw>): BuiltinSkillsResult {
  const skills: SkillManifest[] = [];
  const errors: BuiltinSkillError[] = [];

  for (const entry of raw) {
    const parsed = parseSkillMarkdown(entry.raw);
    if (parsed.errors.length > 0) {
      errors.push({ id: entry.id, errors: parsed.errors });
      continue;
    }
    const manifest = withSource(parsed.manifest, "builtin");
    const validation = validateSkill(manifest);
    if (!validation.ok) {
      errors.push({ id: entry.id, errors: validation.errors });
      continue;
    }
    skills.push(manifest);
  }

  return { skills, errors };
}

/**
 * 兼容迁移前的函数名；现在必须传入 raw 数组。
 * 新代码优先用 buildBuiltinSkills（语义更明确：只做纯解析，不做 IO）。
 */
export function loadBuiltinSkills(raw: ReadonlyArray<BuiltinSkillRaw>): BuiltinSkillsResult {
  return buildBuiltinSkills(raw);
}

/**
 * 判断一个 Skill 是否与本次请求相关。
 *
 * 为什么不用向量检索：Skill 只有三份，每份的 description 已经写明了触发词
 * （"引用""上标""参考文献角标"）。向量检索要为三个文档引入 embedding 调用、
 * 增加延迟与不确定性，收益为零。
 *
 * 匹配策略：把 description 里的中文词组与用户输入做包含判断。
 * 中文没有空格分词，所以不能用英文那套按词匹配。
 */
export function selectSkills(skills: SkillManifest[], userText: string): SkillManifest[] {
  const text = userText.toLowerCase();
  if (text.trim().length === 0) return [];

  return skills.filter((skill) => {
    /*
     * 触发词来自 Skill 自己的 description：约定写成
     * "当用户提到"引用""上标"…时使用"。这里把引号里的词抽出来。
     *
     * 从 description 抽取而不是在代码里硬编码一份词表：
     * 硬编码意味着新增 Skill 时要改两处，而漏改的表现是"这个 Skill 从不生效"。
     */
    const quoted = [...skill.description.matchAll(/[“"]([^”"]{2,12})[”"]/g)].map((m) => m[1]!);
    const candidates = quoted.length > 0 ? quoted : [skill.name];
    return candidates.some((word) => text.includes(word.toLowerCase()));
  });
}

/**
 * 把选中的 Skill 正文拼成一段注入到系统提示里的文本。
 *
 * 为什么限制总长度：Skill 正文加起来有一万多字，全塞进系统提示会挤占
 * 真正重要的上下文（文档结构、工具结果）。只注入**相关**的 Skill，
 * 并且单次最多两份——再多就说明用户的需求本身该拆开问。
 */
export const MAX_SKILLS_PER_TURN = 2;
export const MAX_SKILL_CHARS = 6000;

export function buildSkillContext(skills: SkillManifest[]): string {
  if (skills.length === 0) return "";
  const chosen = skills.slice(0, MAX_SKILLS_PER_TURN);
  const blocks: string[] = ["以下是与本次请求相关的操作规范，请严格遵循："];
  let used = 0;
  for (const skill of chosen) {
    const body = skill.body.trim();
    if (used + body.length > MAX_SKILL_CHARS) {
      // 截断而不是跳过：前半部分通常包含"适用场景"与"步骤"，那是最有用的。
      const remaining = MAX_SKILL_CHARS - used;
      if (remaining > 200) {
        blocks.push("### Skill: " + skill.name + "\n" + body.slice(0, remaining) + "…");
        used += remaining;
      }
      break;
    }
    /*
     * 标题用 "### Skill: name" 而不是 "## name"：
     * Skill 正文自己带 "## 适用场景" 这类二级标题，两者混在一起时
     * 调用方（和用户）都分不清哪一行是 Skill 边界。
     */
    blocks.push("### Skill: " + skill.name + "\n" + body);
    used += body.length;
  }
  return blocks.join("\n\n");
}
