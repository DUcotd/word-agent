import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 操作记录必须持久化，且删除会话时一起删。
 *
 * 为什么这条重要：操作记录是用户事后**唯一**的回溯依据——
 * 「三天前那次改格式到底改对了没有」只有这里能回答。
 * 而它之前只存在于内存，关掉侧栏就没了。
 *
 * 第七十轮我刚把校验结论接进操作记录，让它承载"改对了没有"这个信息；
 * 但如果记录本身不持久化，那份信息只活到关闭侧栏为止。
 *
 * 隐私上还有一条：删会话 / 清除全部时必须连操作记录一起删。
 * 留着等于用户以为删干净了，实际文档改动痕迹还在。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(srcRoot, rel), "utf8");
}

describe("操作记录持久化", () => {
  const store = read("state/sessionStore.ts");
  const card = read("ui/EditPlanCard.tsx");
  const list = read("ui/ConversationList.tsx");

  it("数据库里有 operations 这个 store", () => {
    /*
     * 这里 toContain 够用：断言的是「常量存在」与「建表调用存在」，
     * 两者都是声明式的——建表调用本身就是使用。
     * 真正需要防的「建了表但读写没用它」由下面的 appendOperation / loadOperations 覆盖。
     */
    expect(store).toContain('const OPERATIONS = "operations"');
    expect(store).toContain("db.createObjectStore(OPERATIONS");
  });

  it("执行计划后写入了操作记录", () => {
    const lines = card.split("\n").filter((line) => !/^\s*import\b/.test(line));
    expect(lines.some((line) => /appendOperation\s*\(/.test(line))).toBe(true);
  });

  it("打开历史会话时读回了操作记录", () => {
    const lines = list.split("\n").filter((line) => !/^\s*import\b/.test(line));
    expect(lines.some((line) => /loadOperations\s*\(/.test(line))).toBe(true);
    expect(list).toContain("log/load");
  });

  it("删除会话时连操作记录一起删", () => {
    // 同样要查删除动作，不是"出现过"。
    const deleteBlock = /export async function deleteSession[\s\S]{0,900}?\n\}/.exec(store)?.[0] ?? "";
    expect(deleteBlock).toMatch(/objectStore\(OPERATIONS\)\.delete\(/);
  });

  it("「清除全部」也清操作记录（否则隐私承诺是假的）", () => {
    /*
     * 只查 "OPERATIONS 出现过" 不够：transaction([...]) 那一行里就有它。
     * 必须查**清理动作**本身：objectStore(OPERATIONS).clear()
     */
    const purgeBlock = /export async function purgeAllSessions[\s\S]{0,700}?\n\}/.exec(store)?.[0] ?? "";
    expect(purgeBlock).toMatch(/objectStore\(OPERATIONS\)\.clear\(\)/);
  });
});