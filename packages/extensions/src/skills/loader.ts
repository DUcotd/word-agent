/**
 * 从目录加载 Skill 文件。
 *
 * 为什么这个文件允许 import node:fs：extensions 是宿主侧（Host/Node）包，
 * 与 protocol/intel/engine/tools 那类"必须能在浏览器里跑"的纯逻辑包不同，
 * 它天然运行在 Node 进程里（MCP stdio、SQLite 都在这一侧）。
 * 纯逻辑（解析/校验/匹配）仍然与 IO 分离，便于单测。
 */
import { readdir, readFile, stat } from "node:fs/promises";
import { join } from "node:path";
import { parseSkillMarkdown, validateSkill, withSource } from "./parse.js";
import type { SkillManifest, SkillSource } from "./types.js";

export interface LoadSkillsOptions {
  /** 覆盖从目录推断的来源。缺省按目录名推断：builtin/ → builtin，其余 → user。 */
  source?: SkillSource;
  /**
   * 是否跳过校验失败的 Skill。
   * 默认 true（一个坏文件不该让整个目录不可用）；设为 false 时**抛错**，
   * 用于"导入"这类必须全量成功的场景——返回一个 name 为空的半成品 manifest
   * 比直接失败更危险，它会被下游当成一个真实的 Skill 处理。
   */
  skipInvalid?: boolean;
  /** 收集被跳过文件的诊断信息。 */
  onInvalid?: (info: { path: string; errors: string[] }) => void;
}

/** 从目录名推断来源：`builtin` 子目录里的算内置，其余算用户放置。 */
function inferSource(dir: string, filePath: string): SkillSource {
  const normalized = filePath.slice(dir.length).replace(/\\/g, "/");
  if (normalized.startsWith("/builtin/") || dir.replace(/\\/g, "/").endsWith("/builtin")) {
    return "builtin";
  }
  return "user";
}

/**
 * 加载目录下所有 `*.md` Skill。
 *
 * 只读一层（不递归）：Skill 目录是用户手工维护的，递归会让人不小心把
 * `docs/` 里的任意 Markdown 也变成可执行授权清单。
 * 目录不存在时返回空数组而不是抛错：首次启动时目录往往还没创建。
 */
export async function loadSkillsFromDirectory(dir: string, opts: LoadSkillsOptions = {}): Promise<SkillManifest[]> {
  const { source, skipInvalid = true, onInvalid } = opts;
  let entries: string[];
  try {
    const info = await stat(dir);
    if (!info.isDirectory()) return [];
    entries = await readdir(dir);
  } catch {
    return [];
  }

  const files = entries.filter((name) => name.toLowerCase().endsWith(".md")).sort();
  const out: SkillManifest[] = [];

  for (const name of files) {
    const filePath = join(dir, name);
    let raw: string;
    try {
      raw = await readFile(filePath, "utf8");
    } catch (error) {
      onInvalid?.({ path: filePath, errors: ["读取失败: " + (error as Error).message] });
      if (skipInvalid) continue;
      throw error;
    }

    const parsed = parseSkillMarkdown(raw);
    const errors = [...parsed.errors];
    const validated = validateSkill(parsed.manifest);
    if (!validated.ok) errors.push(...validated.errors);

    if (errors.length > 0) {
      onInvalid?.({ path: filePath, errors });
      if (skipInvalid) continue;
      const error = new Error("Skill 文件校验失败 " + filePath + ": " + errors.join("; "));
      error.name = "InvalidSkillFileError";
      (error as Error & { code?: string; path?: string; errors?: string[] }).code = "InvalidSkillFile";
      (error as Error & { path?: string; errors?: string[] }).path = filePath;
      (error as Error & { errors?: string[] }).errors = errors;
      throw error;
    }

    const resolvedSource = source ?? inferSource(dir, filePath);
    const manifest = withSource({ ...parsed.manifest, path: filePath }, resolvedSource);
    out.push(manifest);
  }

  return out;
}
