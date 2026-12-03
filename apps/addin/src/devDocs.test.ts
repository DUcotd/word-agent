import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 用户文档里的**数字断言**与**字段名**必须与代码一致。
 *
 * 文档是第五个"出口"（前四个：代码、Skill、Markdown 报告、界面）。
 * 它不像代码那样有编译器和类型检查盯着，写错了没有任何机制会报错——
 * 而用户会照着它操作，照着它理解产品能力。
 *
 * 已经发生过一次（第五十六轮）：Skill 文档教模型用 firstLineIndent 做「2 字符缩进」。
 * 这一轮把同样的检查扩到用户文档。
 */

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, "../../..");

/** 收集工具名与 schema 字段名（从源文件文本提取，避免跨包依赖）。 */
function schemaNames(): { tools: Set<string>; fields: Set<string> } {
  const tools = new Set<string>();
  const fields = new Set<string>();
  const specsDir = join(repoRoot, "packages/tools/src/specs");
  for (const file of readdirSync(specsDir).filter((f) => f.endsWith(".ts") && !f.endsWith(".test.ts"))) {
    const source = readFileSync(join(specsDir, file), "utf8");
    for (const m of source.matchAll(/name:\s*"([a-z_]+)"/g)) tools.add(m[1] ?? "");
  }
  const schemaFiles = [
    "packages/protocol/src/schemas.ts",
    ...readdirSync(specsDir)
      .filter((f) => f.endsWith(".ts") && !f.endsWith(".test.ts"))
      .map((f) => `packages/tools/src/specs/${f}`),
  ];
  for (const rel of schemaFiles) {
    const source = readFileSync(join(repoRoot, rel), "utf8");
    for (const m of source.matchAll(/^\s{2,}([a-zA-Z][A-Za-z0-9]*):\s*\{/gm)) fields.add(m[1] ?? "");
  }
  return { tools, fields };
}

const USER_DOCS = ["README.md", "docs/engineering/HOW-TO-USE.md", "docs/engineering/MODEL-SETUP.md"];

describe("用户文档与代码对账", () => {
  const { tools, fields } = schemaNames();

  it("确实提取到了工具与字段（防止空跑）", () => {
    expect(tools.size).toBeGreaterThan(20);
    expect(fields.size).toBeGreaterThan(20);
  });

  it("文档里写的「N 个工具」与实际数量一致", () => {
    /*
     * 数字断言最容易过期：加一个工具就要改文档，而没人会记得。
     * 这里只校验明确的「N 个工具」句式——它是在断言事实。
     */
    const offenders: string[] = [];
    for (const rel of USER_DOCS) {
      const text = readFileSync(join(repoRoot, rel), "utf8");
      for (const m of text.matchAll(/(\d+)\s*个工具/g)) {
        if (Number(m[1]) !== tools.size) offenders.push(`${rel}: 写了 ${m[1]} 个，实际 ${tools.size} 个`);
      }
    }
    expect(offenders).toEqual([]);
  });

  it("文档里用反引号引用的工具名都真实存在", () => {
    const offenders: string[] = [];
    for (const rel of USER_DOCS) {
      const text = readFileSync(join(repoRoot, rel), "utf8");
      for (const m of text.matchAll(/`([a-z][a-z0-9_]{3,})`/g)) {
        const token = m[1] ?? "";
        if (!token.includes("_")) continue;
        if (tools.has(token) || fields.has(token)) continue;
        // 命令名、包名、环境变量不算。
        if (/^(pnpm|npm|node|dev_|build_|start_)/.test(token)) continue;
        offenders.push(`${rel}: ${token}`);
      }
    }
    expect(offenders).toEqual([]);
  });

  it("讲「首行缩进 N 字符」时不能只提 firstLineIndent（单位是磅）", () => {
    /*
     * 这是第五十六轮在 Skill 文档里修过的同一个坑。
     * 用户文档里教错，用户就会照着说，模型就会照着写。
     */
    const offenders: string[] = [];
    for (const rel of USER_DOCS) {
      const lines = readFileSync(join(repoRoot, rel), "utf8").split("\n");
      for (const line of lines) {
        if (!/缩进/.test(line)) continue;
        if (!line.includes("firstLineIndent")) continue;
        if (line.includes("firstLineIndentChars")) continue;
        if (/不要用|别用|错误|磅/.test(line)) continue;
        offenders.push(`${rel}: ${line.trim().slice(0, 80)}`);
      }
    }
    expect(offenders).toEqual([]);
  });

  it("讲「N 倍行距」时提到 lineSpacingMultiple", () => {
    // 只检查明确在教"倍行距"的文档行。
    const howTo = readFileSync(join(repoRoot, "docs/engineering/HOW-TO-USE.md"), "utf8");
    if (/倍行距/.test(howTo)) {
      expect(howTo).toContain("lineSpacingMultiple");
    }
  });
});
