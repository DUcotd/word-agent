import { mkdtemp, rm, writeFile, mkdir } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { loadSkillsFromDirectory } from "./loader.js";

let dir: string;

const VALID = (name: string) =>
  ["---", "name: " + name, "description: " + name + " 的描述", "version: 1.0.0", "allowedTools:", "  - read_paragraphs", "permissions:", "  - read-document", "---", "", "# " + name].join("\n");

beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), "skill-loader-"));
});

afterEach(async () => {
  await rm(dir, { recursive: true, force: true });
});

describe("loadSkillsFromDirectory", () => {
  it("加载目录下所有 md 并按名字排序", async () => {
    await writeFile(join(dir, "b.md"), VALID("b-skill"), "utf8");
    await writeFile(join(dir, "a.md"), VALID("a-skill"), "utf8");
    const skills = await loadSkillsFromDirectory(dir);
    expect(skills.map((s) => s.name)).toEqual(["a-skill", "b-skill"]);
    expect(skills[0]?.path).toBe(join(dir, "a.md"));
    expect(skills[0]?.source).toBe("user");
  });

  it("忽略非 md 文件", async () => {
    await writeFile(join(dir, "a.md"), VALID("a-skill"), "utf8");
    await writeFile(join(dir, "notes.txt"), "随便写点", "utf8");
    await writeFile(join(dir, "data.json"), "{}", "utf8");
    const skills = await loadSkillsFromDirectory(dir);
    expect(skills).toHaveLength(1);
  });

  it("目录不存在返回空数组（不抛错）", async () => {
    const skills = await loadSkillsFromDirectory(join(dir, "missing"));
    expect(skills).toEqual([]);
  });

  it("传入文件路径返回空数组", async () => {
    const file = join(dir, "a.md");
    await writeFile(file, VALID("a-skill"), "utf8");
    expect(await loadSkillsFromDirectory(file)).toEqual([]);
  });

  it("默认跳过非法文件并回调诊断", async () => {
    await writeFile(join(dir, "good.md"), VALID("good-skill"), "utf8");
    await writeFile(join(dir, "bad.md"), "没有 frontmatter", "utf8");
    const invalid: Array<{ path: string; errors: string[] }> = [];
    const skills = await loadSkillsFromDirectory(dir, { onInvalid: (info) => invalid.push(info) });
    expect(skills.map((s) => s.name)).toEqual(["good-skill"]);
    expect(invalid).toHaveLength(1);
    expect(invalid[0]?.errors.length).toBeGreaterThan(0);
  });

  it("skipInvalid=false 时非法文件抛错并带路径与明细", async () => {
    await writeFile(join(dir, "bad.md"), "没有 frontmatter", "utf8");
    await expect(loadSkillsFromDirectory(dir, { skipInvalid: false })).rejects.toMatchObject({
      code: "InvalidSkillFile",
      path: join(dir, "bad.md"),
    });
  });

  it("skipInvalid=false 且全部合法时正常返回", async () => {
    await writeFile(join(dir, "a.md"), VALID("a-skill"), "utf8");
    const skills = await loadSkillsFromDirectory(dir, { skipInvalid: false });
    expect(skills.map((s) => s.name)).toEqual(["a-skill"]);
  });

  it("source 可显式覆盖为 imported 并清空权限", async () => {
    await writeFile(join(dir, "a.md"), VALID("a-skill"), "utf8");
    const skills = await loadSkillsFromDirectory(dir, { source: "imported" });
    expect(skills[0]?.source).toBe("imported");
    expect(skills[0]?.allowedTools).toEqual([]);
    expect(skills[0]?.permissions).toEqual([]);
  });

  it("builtin 子目录推断为 builtin 来源", async () => {
    const builtinDir = join(dir, "builtin");
    await mkdir(builtinDir, { recursive: true });
    await writeFile(join(builtinDir, "a.md"), VALID("a-skill"), "utf8");
    const skills = await loadSkillsFromDirectory(builtinDir);
    expect(skills[0]?.source).toBe("builtin");
    expect(skills[0]?.allowedTools).toEqual(["read_paragraphs"]);
  });
});
