/**
 * 文档级撤销/重做。
 *
 * 为什么需要这一层而不是让用户按 Ctrl+Z：AI 一次计划可能包含十几个操作，
 * 用户无法预知"按一次撤销会退回哪一步"。这里把 Document.undo(times) 暴露出来，
 * 让"撤销整份计划"成为一个明确的一步动作。
 *
 * 能力边界（必须诚实对待）：
 * - Word.Document.undo / redo 属于 **WordApiDesktop 1.4**（Windows 2508+）；
 * - 旧版 Word 上这两个方法根本不存在，此时必须返回 CapabilityMissing，
 *   而不是静默无效——用户会以为已经撤销，实际文档没变；
 * - 撤销是**破坏性**的：它会把用户自己的编辑也一起撤掉。
 *   因此本模块只提供"执行一次撤销"的原语，是否提供按钮由 UI 依能力矩阵决定。
 */

import { normalizeOfficeError, OfficeCallError } from "./errors.js";
import { runInWord } from "./host.js";

/** 撤销/重做 API 的可用性。unknown 表示尚未探测。 */
export type UndoApiAvailability = "available" | "unavailable" | "unknown";

/** Word.Document 上我们关心的两个桌面版方法（Office.js 类型定义里可能缺失）。 */
interface DesktopUndoDocument {
  undo?: (times?: number) => OfficeExtension.ClientResult<boolean>;
  redo?: (times?: number) => OfficeExtension.ClientResult<boolean>;
}

/**
 * 探测撤销 API 是否存在。
 *
 * 刻意**不调用** undo/redo：探测本身不能修改用户文档。
 * 只做 typeof 检查，因此对文档零副作用。
 */
export async function detectUndoSupport(): Promise<{ undo: boolean; redo: boolean; detail: string }> {
  try {
    const result = await runInWord(async (context) => {
      const doc = context.document as unknown as DesktopUndoDocument;
      return { undo: typeof doc.undo === "function", redo: typeof doc.redo === "function" };
    });
    if (result.undo || result.redo) {
      return { ...result, detail: "Word.Document.undo / redo 可用（WordApiDesktop 1.4）" };
    }
    return { ...result, detail: "当前 Word 版本未暴露 Document.undo / redo（需要 WordApiDesktop 1.4）" };
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    return { undo: false, redo: false, detail: `撤销能力探测失败：${normalized.message}` };
  }
}

/**
 * 单次 `Document.undo(n)` 的上限。
 *
 * 为什么分批：之前把总次数直接截到 100，于是一份产生了 150 个撤销步的计划
 * 只会退 100 步，而返回的 `times` 是 100——用户看到"已撤销 100 步"，
 * 以为退完了，实际还剩 50 步留在文档里。
 * 这是"静默少退"，比多退更难发现。
 */
const UNDO_BATCH = 25;

/** 一次撤销请求的总上限（防止调用方传入离谱数字）。 */
const MAX_UNDO_TOTAL = 500;

/** 把 times 收敛到 [1, MAX_UNDO_TOTAL]。 */
function clampTimes(times: number): number {
  if (!Number.isFinite(times)) return 1;
  return Math.min(MAX_UNDO_TOTAL, Math.max(1, Math.round(times)));
}

async function runUndoOrRedo(kind: "undo" | "redo", times: number): Promise<{ ok: boolean; times: number }> {
  const count = Math.max(1, Math.min(UNDO_BATCH, Math.round(times) || 1));
  try {
    const ok = await runInWord(async (context) => {
      const doc = context.document as unknown as DesktopUndoDocument;
      const method = doc[kind];
      if (typeof method !== "function") {
        throw new OfficeCallError(
          "CapabilityMissing",
          `当前 Word 版本不支持 Document.${kind}，需要 WordApiDesktop 1.4（Windows 2508+）。请改用 Word 原生 Ctrl+Z。`,
        );
      }
      const result = method.call(doc, count);
      await context.sync();
      return result.value === true;
    });
    return { ok, times: count };
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    throw new OfficeCallError(
      normalized.code === "GeneralException" ? "CapabilityMissing" : normalized.code,
      `${kind === "undo" ? "撤销" : "重做"}失败：${normalized.message}`,
    );
  }
}

/**
 * 撤销最近 times 个操作。
 *
 * 返回值里的 ok 来自 Word 本身：false 表示"没有可撤销的内容"，
 * 这不是异常，但必须如实告诉用户，否则会出现"点了没反应"的观感。
 */
export async function undoDocument(
  times = 1,
): Promise<{ ok: boolean; times: number; requested: number; truncated: boolean }> {
  const requested = clampTimes(times);
  let done = 0;
  while (done < requested) {
    const batch = Math.min(UNDO_BATCH, requested - done);
    const result = await runUndoOrRedo("undo", batch);
    if (!result.ok) break;
    done += batch;
  }
  return { ok: done > 0, times: done, requested, truncated: done < requested };
}

/** 重做最近 times 个被撤销的操作（分批规则同撤销）。 */
export async function redoDocument(
  times = 1,
): Promise<{ ok: boolean; times: number; requested: number; truncated: boolean }> {
  const requested = clampTimes(times);
  let done = 0;
  while (done < requested) {
    const batch = Math.min(UNDO_BATCH, requested - done);
    const result = await runUndoOrRedo("redo", batch);
    if (!result.ok) break;
    done += batch;
  }
  return { ok: done > 0, times: done, requested, truncated: done < requested };
}
