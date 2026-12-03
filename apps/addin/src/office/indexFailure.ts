/**
 * 索引失败的解释与前置探测。
 *
 * 为什么单独成文件：这两件事都是纯逻辑（不碰 React、不碰 DOM），
 * 留在 App.tsx 里既测不到，也会让"失败时到底说了什么"变成只能靠肉眼验收的东西。
 */

import { normalizeOfficeError } from "./errors.js";
import { runInWord } from "./host.js";
import { t } from "../i18n/index.js";

/** 一次空 sync 的结果：只验证"侧栏还能不能跟 Word 说话"，不碰任何文档内容。 */
export interface ChannelProbe {
  ok: boolean;
  code: string;
}

/**
 * 探测 Word 通道。
 *
 * 为什么需要：GeneralException 有两类成因，处置方式**相反**——
 *  - 通道断了（侧栏与 Word 的通信失效，常见于开发时反复刷新侧栏）：
 *    换什么读法都失败，只能关掉侧栏重开；
 *  - 文档内容特殊（超大文档、异常域）：换读法能绕开。
 * 一次什么都不读的 sync 是最干净的判据：它过了，说明通道好，问题在内容。
 */
export async function probeWordChannel(): Promise<ChannelProbe> {
  try {
    await runInWord(async () => undefined);
    return { ok: true, code: "" };
  } catch (error) {
    return { ok: false, code: normalizeOfficeError(error).code };
  }
}

/**
 * 把索引失败翻译成用户能照做的话。
 *
 * `GeneralException` 对用户零信息量。它背后通常是两类情况，
 * 而这两类的处置方式完全不同——所以要把它们分开说。
 *
 * 阶段前缀必须保留：withStage 把它写进 message 的目的就是"说明失败在哪一步"，
 * 而这里如果按 code 返回固定文案，前缀就被整段丢掉了——
 * 那正是"加了诊断却依然诊断不出"的原因。
 */
export function describeIndexFailure(error: Error, channel: ChannelProbe): string {
  const code = (error as { code?: string }).code ?? "";
  const stage = /^\[([^\]]+)\]/.exec(error.message)?.[1] ?? null;
  const where = stage ? t("banner.indexFailedStage", { stage }) : "";
  /*
   * 通道探测失败优先说：所有读法都失败、连一次空 sync 都过不去，
   * 说明问题不在文档内容，而在侧栏与 Word 的连接——两者的处置方式完全不同。
   */
  if (!channel.ok) {
    return t("banner.indexFailedChannel", { code: channel.code || "Unknown" });
  }
  if (code === "GeneralException") return `${t("banner.indexFailedGeneric")}${where}`;
  if (code === "Timeout" || code === "RequestAborted") return `${t("banner.indexFailedTimeout")}${where}`;
  if (code === "ItemNotFound") return `${t("banner.indexFailedStale")}${where}`;
  return `${error.message}${where}`;
}
