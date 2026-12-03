import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { zhCN } from "../i18n/zh-CN.js";
import { enUS } from "../i18n/en-US.js";

/**
 * 用户看到错误的地方**不止一处**。
 *
 * 第六十六轮补了「错误码 → 该做什么」的文案，但只接进了聊天消息。
 * 工具执行失败走的是另一条路径（ToolTrace），那里只有错误码和 message，没有建议。
 * 而工具失败恰恰是最常见的一类：Word 忙、锚点过期、参数不合法。
 *
 * 这又是「两个出口」——第七次。
 */

const here = dirname(fileURLToPath(import.meta.url));
const uiRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(uiRoot, rel), "utf8");
}

describe("错误建议必须出现在所有展示错误的地方", () => {
  const SURFACES = [
    { file: "ui/ChatPanel.tsx", label: "聊天消息" },
    { file: "ui/ToolTrace.tsx", label: "工具轨迹" },
  ];

  it("每个展示错误的界面都**调用**了 errorHintKeyOf", () => {
    /*
     * 不能只查"文件里有没有这个词"——import 语句里也有。
     * 第六十七轮的守卫体检就是这样抓到自己的：把调用改成 null 之后，
     * import 那行还留着 errorHintKeyOf，旧断言照样通过。
     *
     * 必须匹配真实的调用形态：errorHintKeyOf( ... ) 且不是 import 行。
     */
    const missing = SURFACES.filter((surface) => {
      const lines = read(surface.file).split("\n");
      return !lines.some((line) => {
        if (/^\s*import\b/.test(line)) return false;
        return /errorHintKeyOf\s*\(/.test(line);
      });
    }).map((surface) => surface.label);
    expect(missing).toEqual([]);
  });

  it("界面上不再直接渲染裸错误码", () => {
    /*
     * `（AdapterFailure）` 对用户没有意义。
     * 要么换成可读名称（errCode.*），要么干脆不显示。
     */
    const offenders: string[] = [];
    for (const surface of SURFACES) {
      const source = read(surface.file);
      for (const m of source.matchAll(/\{[^}]*error[^}]*\.code\}[^<]*/g)) {
        const snippet = m[0];
        if (snippet.includes("errCode.")) continue; // 走映射是允许的
        offenders.push(`${surface.label}: ${snippet.slice(0, 60)}`);
      }
    }
    expect(offenders).toEqual([]);
  });

  it("每个已知错误码都有可读名称（中英文）", () => {
    const codes = [
      "AdapterFailure",
      "Cancelled",
      "Internal",
      "CapabilityMissing",
      "SchemaValidation",
      "TargetNotFound",
      "PolicyDenied",
      "UnknownResult",
      "StreamError",
    ];
    const missing: string[] = [];
    for (const code of codes) {
      for (const [name, dict] of [["zh", zhCN], ["en", enUS]] as const) {
        if (!Object.prototype.hasOwnProperty.call(dict, `errCode.${code}`)) missing.push(`${code}@${name}`);
      }
    }
    expect(missing).toEqual([]);
  });
});