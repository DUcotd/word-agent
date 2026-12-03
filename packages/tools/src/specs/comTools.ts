/**
 * COM 专属工具的补充定义。
 *
 * 这里只放**没有**在上面几个文件出现、且必须依赖 Word Bridge 的工具。
 * 拆分出来是为了让“COM 不可用 → 这些工具从模型视野消失”这件事在代码结构上一目了然。
 */

import type { ToolSpec } from "@word-agent/protocol";

/**
 * 目前为空数组：计划第 6 章的 27 个工具已经全部在 readTools / textTools / layoutTools 中定义。
 * 保留这个导出是为了让后续 Phase 4 的 COM 专属工具（如撤销分组 UndoRecord）有明确的落点，
 * 而不是散落到别的文件里。
 */
export const COM_TOOLS: ToolSpec[] = [];
