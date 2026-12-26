/**
 * 导航与视图控制。
 *
 * 这些操作**不修改文档内容**，只改变用户看到的位置或界面状态，
 * 因此不需要走 EditPlan 确认——但它们仍然"有副作用"，
 * 失败时必须如实返回而不是假装成功（用户会以为已经跳过去了）。
 *
 * 依赖 WordApiDesktop 1.4 的 Window API（Windows 2508+）。
 * 旧版 Word 上会以 CapabilityMissing 失败，而不是静默无效。
 */

import { normalizeOfficeError, OfficeCallError } from "./errors.js";
import { runInWord } from "./host.js";
import { hashText } from "@word-agent/protocol";

/** 跳转到指定页。页码 1 基。 */
export async function gotoPage(pageIndex: number, select = false): Promise<void> {
  try {
    await runInWord(async (context) => {
      const pages = context.document.body.getRange("Start").pages;
      pages.load("items");
      await context.sync();

      const page = pages.items[pageIndex - 1];
      if (!page) {
        throw new OfficeCallError("ItemNotFound", `页码 ${pageIndex} 超出范围（共 ${pages.items.length} 页）`);
      }
      // "Start" 把光标放到页首；"Select" 会选中整页内容，对用户是破坏性的，只在显式要求时用。
      page.getRange().select(select ? "Select" : "Start");
      await context.sync();
    });
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    throw new OfficeCallError(
      normalized.code === "GeneralException" ? "CapabilityMissing" : normalized.code,
      `跳转失败：${normalized.message}。需要 WordApiDesktop 1.2（Word.Page）。`,
    );
  }
}

/**
 * 滚动窗口。
 *
 * 用 pageScroll（整页）与 smallScroll（按行）两个不同 API，
 * 而不是给同一个方法传不同参数——它们的滚动单位本来就不同，
 * 混用会让"滚动 3 行"实际滚了 3 页。
 */
export async function scrollWindow(direction: "up" | "down", unit: "page" | "line", count: number): Promise<void> {
  const amount = Math.max(1, Math.round(count));
  try {
    await runInWord(async (context) => {
      const windows = context.document.windows;
      windows.load("items");
      await context.sync();
      const active = windows.items[0];
      if (!active) {
        throw new OfficeCallError("ItemNotFound", "没有活动窗口");
      }

      const options = direction === "down" ? { down: amount } : { up: amount };
      if (unit === "page") {
        active.pageScroll(options);
      } else {
        active.smallScroll(options);
      }
      await context.sync();
    });
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    throw new OfficeCallError(
      normalized.code === "GeneralException" ? "CapabilityMissing" : normalized.code,
      `滚动失败：${normalized.message}。需要 WordApiDesktop 1.4（Window.pageScroll / smallScroll）。`,
    );
  }
}

/**
 * 把指定段落滚动到可视区域并放置光标。
 *
 * 为什么不用 gotoPage：页码定位需要 WordApiDesktop 1.2，而"跳到这一段"
 * 只需要 WordApi 1.1 的 paragraph.select()。文档地图的节点天然带段落下标，
 * 走这条更基础的路径可用性更高，也不会有"页码过期"的问题。
 *
 * selectMode 用 "Start" 而不是 "Select"：选中整段会让用户的下一步输入
 * 直接覆盖掉那段文字，属于破坏性副作用。
 */
export async function revealParagraph(paragraphIndex: number, expectedTextHash?: string): Promise<void> {
  try {
    await runInWord(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items");
      await context.sync();
      const paragraph = paragraphs.items[paragraphIndex];
      if (!paragraph) {
        throw new OfficeCallError("ItemNotFound", `段落下标越界：${paragraphIndex}`);
      }
      if (expectedTextHash !== undefined) {
        paragraph.load("text");
        await context.sync();
        if (hashText(paragraph.text) !== expectedTextHash) {
          throw new OfficeCallError("ItemNotFound", "原文段落已变化。");
        }
      }
      paragraph.select("Start");
      await context.sync();
    });
  } catch (error) {
    if (error instanceof OfficeCallError) throw error;
    const normalized = normalizeOfficeError(error);
    throw new OfficeCallError(normalized.code, `定位段落失败：${normalized.message}`);
  }
}

/**
 * 切换功能区显示状态。
 *
 * **能力边界（必须诚实对待）**：Word 的 `Window.toggleRibbon()` 是**纯切换**语义，
 * 且 `Word.Window` 没有暴露 `ribbonVisible` 之类的状态属性——
 * 也就是说，调用方**无法读到当前状态，也无法设置绝对状态**。
 *
 * 因此这里的 `visible` 参数只能表达意图，不能保证结果：
 * - 如果用户说"隐藏功能区"而它本来就是隐藏的，调用后会变成显示；
 * - 返回值是"我们执行了切换"，不是"当前状态等于 visible"。
 *
 * 这个限制如实写进返回值与 detail，而不是假装能做到绝对控制。
 */
export async function toggleRibbon(): Promise<{ toggled: true; note: string }> {
  try {
    await runInWord(async (context) => {
      const windows = context.document.windows;
      windows.load("items");
      await context.sync();
      const active = windows.items[0];
      if (!active) throw new OfficeCallError("ItemNotFound", "没有活动窗口");
      active.toggleRibbon();
      await context.sync();
    });
    return {
      toggled: true,
      note: "已执行切换。Word 未提供读取功能区状态的 API，因此无法保证切换后的绝对状态。",
    };
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    throw new OfficeCallError(
      normalized.code === "GeneralException" ? "CapabilityMissing" : normalized.code,
      `功能区切换失败：${normalized.message}。需要 WordApiDesktop 1.4（Window.toggleRibbon）。`,
    );
  }
}
