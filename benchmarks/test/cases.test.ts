import { describe, expect, it } from "vitest";
import { readdirSync, readFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { parse as parseYaml } from "yaml";

/**
 * 用例的静态自检。
 *
 * 26 个用例现在全部因「没有 Word 宿主」而跳过——这本身是诚实的，
 * 但跳过不等于无事可做：**用例文件自身的一致性可以离线检查**。
 *
 * 已经发生过的问题（第 50 轮修的一个）：
 * 如果 expect 里的键宿主不返回，旧代码会把它当作 undefined 相等而"通过"。
 * 那条已经在 runner 里修了，这里补的是用例层面的检查。
 */

const here = dirname(fileURLToPath(import.meta.url));
const caseDir = resolve(here, "../cases");
const fixtureDir = resolve(here, "../fixtures");

interface RawCase {
  id?: string;
  document?: string;
  mode?: string;
  task?: string;
  expect?: Record<string, unknown>;
  requires?: unknown;
  tags?: unknown;
}

const cases = readdirSync(caseDir)
  .filter((name) => name.endsWith(".yaml"))
  .map((name) => ({ name, raw: parseYaml(readFileSync(join(caseDir, name), "utf8")) as RawCase }));

describe("benchmark 用例的静态一致性", () => {
  it("确实加载到了全部用例（防止路径写错导致空跑）", () => {
    expect(cases.length).toBe(26);
  });

  it("每个用例的 fixture 都真实存在", () => {
    const missing = cases
      .filter(({ raw }) => {
        const doc = raw.document;
        if (typeof doc !== "string") return true;
        const file = doc.replace(/^fixtures\//, "");
        try {
          readFileSync(join(fixtureDir, file));
          return false;
        } catch {
          return true;
        }
      })
      .map(({ name }) => name);
    expect(missing).toEqual([]);
  });

  it("每个用例都有非空的 expect（空 expect 等于永远通过）", () => {
    const empty = cases
      .filter(({ raw }) => !raw.expect || Object.keys(raw.expect).length === 0)
      .map(({ name }) => name);
    expect(empty).toEqual([]);
  });

  it("expect 的键名统一用 snake_case（混用大小写会让人误判字段是否存在）", () => {
    const offenders: string[] = [];
    for (const { name, raw } of cases) {
      for (const key of Object.keys(raw.expect ?? {})) {
        if (!/^[a-z][a-z0-9_]*$/.test(key)) offenders.push(`${name}: ${key}`);
      }
    }
    expect(offenders).toEqual([]);
  });

  it("同一个 expect 键在不同用例里含义一致（不会一处是数量、一处是布尔）", () => {
    /*
     * 这条抓的是"同名不同义"。例如 page_count 在一个用例里期望 30（数字），
     * 在另一个用例里期望 "changed"（字符串）——那是合理的；
     * 但如果一个期望数字、一个期望布尔，就说明有人误解了这个字段。
     */
    const kindOf = (value: unknown): string => {
      if (value === "unchanged" || value === "changed") return "sentinel";
      if (typeof value === "object" && value !== null && !Array.isArray(value)) {
        const keys = Object.keys(value as Record<string, unknown>);
        return keys.every((k) => k === "min" || k === "max") ? "range" : "object";
      }
      if (Array.isArray(value)) return "array";
      return typeof value;
    };

    const seen = new Map<string, Set<string>>();
    for (const { raw } of cases) {
      for (const [key, value] of Object.entries(raw.expect ?? {})) {
        const set = seen.get(key) ?? new Set<string>();
        set.add(kindOf(value));
        seen.set(key, set);
      }
    }

    const conflicts = [...seen.entries()]
      .filter(([, kinds]) => {
        // sentinel 与 range 可以和具体类型共存；只有"数字 vs 布尔"这类才是真冲突。
        const concrete = [...kinds].filter((k) => k !== "sentinel" && k !== "range");
        return concrete.length > 1;
      })
      .map(([key, kinds]) => `${key}: ${[...kinds].join("/")}`);

    expect(conflicts).toEqual([]);
  });
});
