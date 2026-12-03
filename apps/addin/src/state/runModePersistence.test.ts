import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 用户的选择必须被记住。
 *
 * 第七十五轮修了「设置从来没被读回」。这一轮查同一个问题的另一半：
 * **有些选择根本没被写进去**。
 *
 * 具体是运行模式：用户在聊天页切到「编辑」，关掉侧栏再打开，
 * 又回到「问答」。他得每次重新切，而且会以为上次没点成功。
 *
 * 根因：切换模式只 dispatch 了 `runMode/set`（当前模式），
 * 没有更新 `settings.runModeDefault`（记住的选择）。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(srcRoot, rel), "utf8");
}

describe("运行模式会被记住", () => {
  const panel = read("ui/ChatPanel.tsx");
  const store = read("state/store.tsx");
  const app = read("App.tsx");

  it("切换模式时写进了 settings.runModeDefault", () => {
    // 必须匹配赋值形态，不是名字出现。
    expect(panel).toMatch(/runModeDefault:\s*mode/);
  });

  it("切换模式时调用了 saveSettings（不只是改内存）", () => {
    const lines = panel.split("\n").filter((line) => !/^\s*import\b/.test(line));
    expect(lines.some((line) => /saveSettings\s*\(/.test(line))).toBe(true);
  });

  it("启动读回设置时同步了当前模式", () => {
    /*
     * 只把默认值存下来不够：启动后 state.runMode 仍是初始值，
     * 用户看到的还是「问答」。必须 syncRunMode 把它带过去。
     */
    expect(app).toMatch(/syncRunMode:\s*true/);
    expect(store).toMatch(/syncRunMode[\s\S]{0,200}runMode:/);
  });

  it("运行中改设置不会冲掉用户当前的临时模式", () => {
    /*
     * syncRunMode 只在启动时为 true。
     * 否则用户在设置里调一下字号，当前模式会被悄悄重置回默认。
     */
    const settingsPanel = read("ui/SettingsPanel.tsx");
    expect(settingsPanel).not.toContain("syncRunMode");
  });
});