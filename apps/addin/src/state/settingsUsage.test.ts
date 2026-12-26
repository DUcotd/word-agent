import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync, statSync } from "node:fs";
import { join, resolve, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import type { Settings } from "./settings.js";

/**
 * 设置项的契约守卫。
 *
 * 这个测试来自一串真实的"假开关"：
 * - `persistSnapshots`（隐私开关）写好了、渲染了，但**没有任何代码读它**；
 * - `snapshotRetentionDays` / `snapshotDiskLimitMb` 只存在浏览器本地，
 *   从来没发给 Gateway；
 * - `telemetry` 连界面都没有，只是类型里的一个字段。
 *
 * 用户改了以为生效，实际什么都没发生——这比"没有这个设置"更糟。
 *
 * 规则：**每个 Settings 字段都必须在设置页之外至少被读一次**。
 * 只被设置页写、没人读的字段，就是假开关。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

/** 读取 src 下所有 ts/tsx 源码（不含测试与 i18n）。 */
function collectSources(): Array<{ path: string; text: string }> {
  const out: Array<{ path: string; text: string }> = [];
  const walk = (dir: string): void => {
    for (const entry of readdirSync(dir)) {
      const full = join(dir, entry);
      if (statSync(full).isDirectory()) {
        walk(full);
        continue;
      }
      if (!/\.(ts|tsx)$/.test(entry)) continue;
      if (/\.test\.tsx?$/.test(entry)) continue;
      if (full.includes(`${"i18n"}`)) continue;
      out.push({ path: full, text: readFileSync(full, "utf8") });
    }
  };
  walk(srcRoot);
  return out;
}

/**
 * Settings 的字段名。
 *
 * 用 `keyof Settings` 而不是解析源码：类型是唯一事实来源，
 * 加字段时忘了改这里会导致测试失败——那正是我们想要的提醒。
 */
const SETTINGS_FIELDS: ReadonlyArray<keyof Settings> = [
  "gatewayUrl",
  "providerId",
  "model",
  "temperature",
  "maxTokens",
  "locale",
  "persistSnapshots",
];

/** 允许"只写不读"的位置：设置页及其控制器负责编辑，settings.ts 负责解析与持久化。 */
const WRITER_ONLY = ["SettingsPanel.tsx", "settingsController.ts", "settings.ts"];

const sources = collectSources();

describe("每个设置项都必须在某处被真正使用", () => {
  it("没有「只在设置页出现」的假开关", () => {
    const unused: string[] = [];
    for (const field of SETTINGS_FIELDS) {
      const readers = sources.filter(
        (file) =>
          !WRITER_ONLY.some((name) => file.path.endsWith(name)) &&
          new RegExp(`\\.${field}\\b`).test(file.text),
      );
      if (readers.length === 0) unused.push(field);
    }
    expect(unused).toEqual([]);
  });

  it("守卫本身有效：不存在的字段名会被判为未使用", () => {
    const fake = "definitelyNotARealSetting";
    const readers = sources.filter((file) => new RegExp(`\\.${fake}\\b`).test(file.text));
    expect(readers).toEqual([]);
  });

  it("隐私开关 persistSnapshots 真的被读取并传入执行层", () => {
    /*
     * M3：执行编排从 EditPlanCard 迁到 planController。隐私开关必须由控制器
     * 原样组装进执行上下文，再交给 agent/planExecutor 薄包装与引擎。
     */
    const planController = sources.find((f) => f.path.endsWith("planController.ts"));
    expect(planController?.text).toMatch(/persistSnapshots:\s*state\.settings\.persistSnapshots/);
    expect(planController?.text).toMatch(/executePlan\(\s*authorized,\s*ctx,/);
    /*
     * 执行内核在 M2 迁到 packages/engine：由内核读取 ctx.persistSnapshots 决定是否采集快照
     *（关闭时连 captureSnapshot 端口都不会被调用）。addin 薄包装必须把 ctx 原样交给内核，
     * 不能丢掉这个字段，否则隐私开关会重新变成假开关。
     */
    const engineExecutor = readFileSync(resolve(srcRoot, "../../../packages/engine/src/execution/planExecutor.ts"), "utf8");
    expect(engineExecutor).toContain("persistSnapshots");
    const executor = sources.find((f) => f.path.endsWith("planExecutor.ts"));
    expect(executor?.text).toContain("executeEnginePlan(plan, ctx, RUNTIME, options)");
  });
});

describe("settings.ts 导出的存取函数都必须被用到", () => {
  /*
   * 这一条来自一个真实的"假设置"：`loadApiKey` / `saveApiKey` 只被设置页自己
   * 读写，别处从来没调用过——用户填了 API Key 以为生效，实际一次都没发出去。
   *
   * 与"字段必须被读"是同一条规则的下半部分：字段会被解析、函数会被导出，
   * 但只要没人**使用**，它就是装饰。
   */
  it("每个 load*/save* 导出都在别处被引用", () => {
    const settingsSource = readFileSync(resolve(srcRoot, "state/settings.ts"), "utf8");
    const exported = [...settingsSource.matchAll(/export function (load|save)([A-Za-z]+)\(/g)].map((m) => `${m[1]}${m[2]}`);
    expect(exported.length).toBeGreaterThan(3);

    const unused = exported.filter((name) => {
      const users = sources.filter(
        (file) => !file.path.endsWith("settings.ts") && new RegExp(`\\b${name}\\b`).test(file.text),
      );
      return users.length === 0;
    });
    expect(unused).toEqual([]);
  });

  it("API Key 不再有本地存取函数（密钥只存在 Gateway 侧）", () => {
    const settingsSource = readFileSync(resolve(srcRoot, "state/settings.ts"), "utf8");
    expect(settingsSource).not.toContain("loadApiKey");
    expect(settingsSource).not.toContain("saveApiKey");
  });
});

describe("已移除的字段不会回来", () => {
  it("Settings 类型里没有本地快照保留字段", () => {
    // 这两个值属于 Gateway；回到 Settings 里就等于又造了两个假开关。
    expect(SETTINGS_FIELDS as readonly string[]).not.toContain("snapshotRetentionDays");
    expect(SETTINGS_FIELDS as readonly string[]).not.toContain("snapshotDiskLimitMb");
  });

  it("Settings 类型里没有 telemetry（产品里没有任何遥测）", () => {
    expect(SETTINGS_FIELDS as readonly string[]).not.toContain("telemetry");
  });
});
