import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * ToolResult 的每个字段，界面上都必须被读取。
 *
 * 这类问题反复出现：
 *
 * | 轮次 | 字段 | 后果 |
 * |---|---|---|
 * | 67 | error.code | 界面显示裸枚举值 |
 * | 68 | warnings | **完全不显示** |
 *
 * `warnings` 是「成功了但你需要知道」：上标与下标互斥被忽略、
 * 样式名读回不一致、替换后读回文本不符……
 * 这些既不是成功也不是失败，用户却一个字都看不到。
 *
 * 规则：ToolResult 的每个字段，在 ui/ 下必须有读取点。
 */

const here = dirname(fileURLToPath(import.meta.url));
const uiRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(uiRoot, rel), "utf8");
}

/** ToolResult 的字段。 */
const RESULT_FIELDS = ["ok", "data", "error", "warnings", "verification"] as const;

/**
 * 显式豁免：这些字段**有意**不在界面上渲染，每条都要写清原因。
 * 不写原因就加进来，等于把守卫关掉。
 */
const EXEMPT: Array<{ field: string; why: string }> = [
  {
    field: "data",
    why: "工具的原始返回值，结构因工具而异（段落数组、页面几何、样式列表…）。它给模型用，直接倒给用户只会是一屏 JSON。用户在界面上需要的是 error / warnings / verification 这三类结论。",
  },
];

/**
 * M3：ToolTrace 不再直接读取 `result.ok`，而是渲染 store reducer 推导出的
 * `entry.status`（trace/finish 里由 `action.result.ok` 决定 ok/error）。
 * 用户仍然看得到成功/失败徽章；这条间接出口必须完整保留：
 * reducer 读 ok → UI 按 status 取颜色与文案，且 ok 有对应的 success/成功标签。
 */
function okRenderedThroughStatus(): boolean {
  const slice = read("state/slices/plan.ts");
  const trace = read("ui/ToolTrace.tsx");
  return (
    /status:\s*action\.status\s*\?\?\s*\(action\.result\.ok\s*\?\s*"ok"\s*:\s*"error"\)/.test(slice) &&
    /color=\{STATUS_COLOR\[entry\.status\]\}/.test(trace) &&
    /\{t\(STATUS_LABEL\[entry\.status\]\)\}/.test(trace) &&
    /\bok:\s*"success"/.test(trace) &&
    /\bok:\s*"trace\.ok"/.test(trace)
  );
}

describe("ToolResult 的字段都要在界面上有出口", () => {
  const surfaces = ["ui/ToolTrace.tsx", "ui/ChatPanel.tsx"].map(read).join("\n");

  it("每个字段都在界面里被**真正读取**（不是只在注释里出现）", () => {
    /*
     * 只查字段名是否出现是不够的：注释里写一句"warnings 是…"也能通过。
     * 第六十八轮的守卫体检就是这样抓到自己的。
     *
     * 要求：必须有一行**不是注释**、且包含 `result.<field>` 或 `result?.<field>`。
     */
    /*
     * 必须逐行跟踪"当前是否在块注释里"。
     *
     * 只判断行首是不是 `*` 不够：JSX 里的注释第二行往往以中文开头
     * （`warnings 是"成功了但你需要知道"…`），会被当成代码行。
     */
    const exempt = new Set(EXEMPT.map((item) => item.field));
    const codeLines: string[] = [];
    let inBlockComment = false;
    for (const raw of surfaces.split("\n")) {
      const line = raw.trim();
      if (inBlockComment) {
        if (line.includes("*/")) inBlockComment = false;
        continue;
      }
      if (line.startsWith("/*")) {
        if (!line.includes("*/")) inBlockComment = true;
        continue;
      }
      if (line.startsWith("//") || line.startsWith("*")) continue;
      codeLines.push(line);
    }

    /*
     * 光"读到字段"还不够：渲染块的条件被改成 `false &&` 之后，
     * 块内的 `result.warnings.map(...)` 仍然在，但永远不会执行。
     *
     * 所以要额外要求：每个字段的渲染块必须有一个**不是常量假**的守卫条件。
     * 这里用"字段名出现在条件表达式里且该行不含 `false &&`/`true ||`"来近似。
     */
    /*
     * 条件可能写在使用点的**上一行**：
     *   {entry.result?.warnings && entry.result.warnings.length > 0 && (
     *     {entry.result.warnings.map(...)}
     *
     * 所以判断要覆盖"本行 + 上一行"：只要这一对里出现过常量假，就判为无效。
     */
    /*
     * 渲染块可能是嵌套的：
     *   {entry.result?.warnings && entry.result.warnings.length > 0 && (   ← 条件
     *     <div>
     *       {entry.result.warnings.map(...)}                                ← 使用点
     *
     * 使用点在条件下面好几行，所以不能只看相邻行。
     * 做法：找到使用点，往上找最近的以 && 或 ? 结尾的行，那才是它的条件。
     */
    function conditionAbove(index: number): string {
      for (let i = index - 1; i >= 0 && index - i <= 12; i -= 1) {
        const line = codeLines[i] ?? "";
        if (/&&\s*\(?\s*$/.test(line) || /\?\s*\(?\s*$/.test(line)) return line;
      }
      return "";
    }

    const missing = RESULT_FIELDS.filter((field) => {
      if (exempt.has(field)) return false;
      // ok 的界面出口在 M3 后改为经由 entry.status；只有整条链都成立才算有出口。
      if (field === "ok" && okRenderedThroughStatus()) return false;
      const pattern = new RegExp(`result\\??\\.${field}\\b`);
      return !codeLines.some((line, index) => {
        if (!pattern.test(line)) return false;
        if (/\bfalse\s*&&/.test(line)) return false;
        const condition = conditionAbove(index);
        if (/\bfalse\s*&&/.test(condition)) return false; // 常量假的条件不算
        if (/\btrue\s*\|\|/.test(condition)) return false;
        return true;
      });
    });
    expect(missing).toEqual([]);
  });

  it("ok 经由 store 推导的 entry.status 显示成功/失败徽章", () => {
    expect(okRenderedThroughStatus()).toBe(true);
  });

  it("warnings 有专门的渲染分支（不是只出现字段名）", () => {
    const trace = read("ui/ToolTrace.tsx");
    expect(trace).toMatch(/result\?\.warnings[\s\S]{0,200}map\(/);
  });

  it("verification 失败时有专门的渲染分支", () => {
    const trace = read("ui/ToolTrace.tsx");
    expect(trace).toMatch(/verification[\s\S]{0,120}!.*passed/);
  });

  it("每条豁免都写了原因（不写原因的豁免等于把守卫关掉）", () => {
    for (const item of EXEMPT) expect(item.why.length).toBeGreaterThan(20);
  });
});
