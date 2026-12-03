import { fileURLToPath } from "node:url";
import { readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { loadSkillsFromDirectory } from "../skills/loader.js";

/**
 * Skill 文档与工具 schema 的对账。
 *
 * Skill 是写给**模型**的操作手册。它说错一个字段名，模型就会按错的写——
 * 而工具可能"成功"返回（例如 firstLineIndent 单位是磅，写 2 也合法）。
 *
 * 已经发生过一次：thesis-layout.md 教模型用 `firstLineIndent: 2` 做「首行缩进 2 字符」，
 * 而那个字段的单位是磅——2 磅几乎看不出缩进，工具却返回成功。
 * 同一类陷阱在第三十六轮刚修过代码，文档里还留着旧写法。
 *
 * 为什么直接读 schema 源文件而不是 import @word-agent/tools：
 * extensions 不依赖 tools（依赖方向是 tools → protocol，extensions 只依赖 protocol），
 * 为了一个测试引入反向依赖不值得。这里只做文本层面的字段名提取，够用。
 */

const SKILLS_DIR = fileURLToPath(new URL("../../skills", import.meta.url));
const SPECS_DIR = fileURLToPath(new URL("../../../tools/src/specs", import.meta.url));
const SCHEMA_FILE = fileURLToPath(new URL("../../../protocol/src/schemas.ts", import.meta.url));

/** 从正文里提取反引号包裹的标识符。 */
function backticked(text: string): string[] {
  return [...text.matchAll(/`([A-Za-z_][A-Za-z0-9_.]*)`/g)].map((m) => m[1]);
}

/** 收集 schema 源文件里出现过的属性名（`key: { ... }` 与 `key: { type:` 两种形态）。 */
function schemaPropertyNames(): Set<string> {
  const names = new Set<string>();
  const sources = [
    readFileSync(SCHEMA_FILE, "utf8"),
    ...readdirSync(SPECS_DIR)
      .filter((f) => f.endsWith(".ts") && !f.endsWith(".test.ts"))
      .map((f) => readFileSync(join(SPECS_DIR, f), "utf8")),
  ];
  for (const source of sources) {
    for (const match of source.matchAll(/^\s{2,}([a-zA-Z][A-Za-z0-9]*):\s*\{/gm)) {
      names.add(match[1]);
    }
  }
  return names;
}

/** 收集工具名（`name: "tool_name"`）。 */
function toolNames(): Set<string> {
  const names = new Set<string>();
  for (const file of readdirSync(SPECS_DIR).filter((f) => f.endsWith(".ts") && !f.endsWith(".test.ts"))) {
    const source = readFileSync(join(SPECS_DIR, file), "utf8");
    for (const match of source.matchAll(/name:\s*"([a-z_]+)"/g)) names.add(match[1]);
  }
  return names;
}

describe("Skill 文档与工具 schema 对账", () => {
  const properties = schemaPropertyNames();
  const tools = toolNames();

  it("确实提取到了 schema 字段与工具名（防止空跑）", () => {
    expect(properties.size).toBeGreaterThan(20);
    expect(tools.size).toBeGreaterThan(20);
  });

  it("确实加载到了 Skill（防止空跑）", async () => {
    const skills = await loadSkillsFromDirectory(SKILLS_DIR, { skipInvalid: false });
    expect(skills.length).toBeGreaterThanOrEqual(3);
  });

  it("文档里用反引号引用的工具名都真实存在", async () => {
    const skills = await loadSkillsFromDirectory(SKILLS_DIR, { skipInvalid: false });
    const missing: string[] = [];
    for (const skill of skills) {
      for (const token of backticked(skill.body)) {
        if (!token.includes("_") || token.includes(".")) continue;
        if (tools.has(token) || properties.has(token)) continue;
        missing.push(`${skill.name}: ${token}`);
      }
    }
    expect(missing).toEqual([]);
  });

  it("教模型做「首行缩进 N 字符」时必须用 firstLineIndentChars", async () => {
    /*
     * firstLineIndent 的单位是磅。写 2 会得到 2 磅——几乎看不出来的缩进，
     * 而工具返回成功。这是第三十六轮修过的坑，文档必须跟着改。
     */
    const skills = await loadSkillsFromDirectory(SKILLS_DIR, { skipInvalid: false });
    const offenders: string[] = [];
    for (const skill of skills) {
      for (const line of skill.body.split("\n")) {
        if (!/缩进/.test(line)) continue;
        if (!line.includes("firstLineIndent")) continue;
        if (/不要用|别用|不要|错误/.test(line)) continue;
        if (line.includes("firstLineIndentChars")) continue;
        offenders.push(`${skill.name}: ${line.trim()}`);
      }
    }
    expect(offenders).toEqual([]);
  });

  it("文档里提到的字段名都在 schema 里（拼错的字段会被模型照抄）", async () => {
    const skills = await loadSkillsFromDirectory(SKILLS_DIR, { skipInvalid: false });
    const missing: string[] = [];
    for (const skill of skills) {
      for (const token of backticked(skill.body)) {
        if (!/^[a-z][A-Za-z0-9]*$/.test(token)) continue;
        if (token.length < 4) continue;
        if (properties.has(token) || tools.has(token)) continue;
        // 文档里常见的非字段词（OOXML / COM 属性名）。
        if (["eastAsia", "ascii", "keepWithNext", "insertFootnote", "font", "superscript"].includes(token)) continue;
        missing.push(`${skill.name}: ${token}`);
      }
    }
    expect(missing).toEqual([]);
  });
});
