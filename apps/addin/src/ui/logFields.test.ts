import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 声明了却没人用的字段，等于没有。
 *
 * `OperationLogEntry.verification` 存在了很久：类型里声明、注释齐全，
 * 但**既没有赋值点，也没有读取点**——纯粹的死代码。
 *
 * 更糟的是它看起来像"已经做了"：读代码的人看到这个字段会以为
 * "操作记录里能查校验结论"，实际上查不到。
 *
 * 规则：UI 状态类型里每个可选字段，必须在源码里有赋值点**和**读取点。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(srcRoot, rel), "utf8");
}

describe("操作记录的字段必须真的被用起来", () => {
  const store = read("state/store.tsx");
  const log = read("ui/OperationLog.tsx");
  // M3：操作记录的构造与汇总从 EditPlanCard 迁到 planController。
  const planController = read("controllers/planController.ts");

  it("verification 有赋值点（不是只有声明）", () => {
    // 赋值发生在 planController 汇总逐条校验、构造操作记录条目时。
    expect(planController).toMatch(/const verification = aggregateVerification\(result\.results\)/);
    expect(planController).toMatch(/verification:\s*outcome\.verification/);
  });

  it("verification 有读取点（操作记录里能看到）", () => {
    expect(log).toMatch(/entry\.verification/);
  });

  it("warnings 也有赋值点与读取点", () => {
    expect(store).toMatch(/warnings\?: string\[\]/);
    expect(planController).toMatch(/warnings:\s*hasWarnings\s*\?\s*result\.results\.flatMap/);
    expect(planController).toMatch(/outcome\.warnings\.length > 0 \? \{ warnings: outcome\.warnings \}/);
    expect(log).toMatch(/entry\.warnings/);
  });

  it("汇总函数用的是协议里的 VerificationResult（不是自造的简化类型）", () => {
    // 自造类型会漏掉 level/warnings/rollbackRecommended，
    // 后续消费者拿到的就不是完整的校验结论。
    expect(planController).toMatch(/aggregateVerification[\s\S]{0,400}VerificationResult/);
    expect(planController).not.toMatch(/level:\s*"strict"\s*\|\s*"lenient"/);
  });
});
