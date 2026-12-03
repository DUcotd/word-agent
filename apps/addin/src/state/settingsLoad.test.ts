import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 设置必须真的被读回来。
 *
 * 真实症状：用户填好 Gateway 地址、token、Provider、模型，
 * 关掉 Word 再打开——**全没了**，得重新填一遍。
 *
 * 原因：`INITIAL_STATE.settings` 直接用了 `DEFAULT_SETTINGS`，
 * 而 `loadSettings()` 只在 OperationLog 里被调用过一次（只为拿 gatewayUrl）。
 * 也就是说：**保存有代码，读取没代码**。
 *
 * 这类 bug 很难被发现，因为保存成功、界面正常、下次打开也不报错——
 * 只是值回到了默认。用户会以为是自己没保存。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(srcRoot, rel), "utf8");
}

describe("设置在启动时被读回", () => {
  const app = read("App.tsx");
  const settings = read("state/settings.ts");

  it("App 挂载时调用了读取函数", () => {
    // 必须匹配调用形态，不只是名字出现（import 那行也有）。
    const lines = app.split("\n").filter((line) => !/^\s*import\b/.test(line));
    expect(lines.some((line) => /loadSettingsWithStatus\s*\(/.test(line))).toBe(true);
  });

  it("读回的值 dispatch 进了 store", () => {
    expect(app).toMatch(/dispatch\(\{\s*type:\s*"settings\/set"/);
  });

  it("读取函数区分「没存过」与「读不出来」", () => {
    /*
     * 两者对用户的意义完全不同：
     * - 没存过 = 首次使用，正常，不该报警；
     * - 读不出来 = 他填过但丢了，必须说。
     */
    expect(settings).toContain("SettingsLoadStatus");
    for (const status of ["ok", "empty", "invalid", "unreadable"]) {
      expect(settings).toContain(`"${status}"`);
    }
  });

  it("读不出来时界面会提示", () => {
    /*
     * 查的是 t(...) 调用形态：光在注释里提到键名不算"会提示"。
     */
    expect(app).toMatch(/t\(\s*loaded\.status === "invalid" \? "settings\.loadInvalid" : "settings\.loadUnreadable"/);
  });
});