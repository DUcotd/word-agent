/**
 * 工具结果的上下文裁剪。
 *
 * 为什么必须做：工具结果会被原样 `JSON.stringify` 进下一轮 messages。
 * 一次 `read_paragraphs({limit: 200})` 就能产出几万字符，
 * 而 8 轮工具循环里模型可能调用十几次——上下文会在中途被撑爆，
 * 表现为"聊到一半突然报 context length exceeded"，用户完全不知道发生了什么。
 *
 * 裁剪顺序沿用 @word-agent/intel 的 budgetContext（计划 4.2.3）：
 * 选区 > 当前章节 > 搜索结果 > 全文摘要。那是给**文档上下文**设计的，
 * 而工具结果的优先级不同，所以这里单独实现一份：
 *
 * - 错误信息 **永不裁剪**：模型必须看到完整的失败原因才能自我纠正；
 * - 结构化数据按"条数 + 单条长度"双重限制，而不是简单截断字符串——
 *   截断 JSON 会产生非法 JSON，模型会解析失败并开始瞎猜；
 * - 超出预算时**明确告知被裁掉了什么**，而不是静默丢弃。
 */

import { formatInjectionWarning, scanForInjection, type InjectionScanResult } from "@word-agent/intel";

/** 单次工具结果的字符预算。 */
export const TOOL_RESULT_BUDGET_CHARS = 20000;

/** 数组型结果最多保留多少条。 */
const MAX_ARRAY_ITEMS = 40;

/** 单个字符串字段最长保留多少字符。 */
const MAX_STRING_CHARS = 2000;

/** 裁剪结果的元信息，供 UI 与模型判断"看到的是不是全部"。 */
export interface TruncationInfo {
  /** 是否发生了裁剪。 */
  truncated: boolean;
  /** 原始字符数（估算）。 */
  originalChars: number;
  /** 裁剪后字符数。 */
  finalChars: number;
  /** 被裁掉的字段路径，便于模型知道"哪部分缺失"。 */
  droppedFields: string[];
}

export interface CompactResult {
  /** 序列化后的 JSON 字符串（可直接作为 tool message 的 content）。 */
  content: string;
  truncation: TruncationInfo;
  /**
   * 提示注入扫描结果。
   *
   * 扫描的是**工具返回的原始文本**（裁剪前），因为注入内容可能藏在
   * 被裁掉的那部分里——只扫裁剪后的内容会漏掉最危险的情况：
   * 攻击者把恶意指令放在第 41 条搜索结果里，正好落在裁剪之外。
   */
  injection: InjectionScanResult;
}

/**
 * 按预算压缩一个值。
 *
 * 递归处理而不是截断序列化后的字符串：截断 JSON 会产出非法 JSON，
 * 模型解析失败后往往不是"重试"，而是开始编造内容。
 */
/**
 * 把工具结果里的所有字符串拼起来扫描。
 *
 * 为什么不做结构化遍历：注入内容可能出现在任何字段里
 * （段落文本、样式名、表格单元格、错误消息）。结构化遍历会漏掉
 * "没想到的字段"，而全量拼接虽然会把不同字段的文本连在一起，
 * 但扫描只需要**发现**，不需要精确定位字段。
 */
function collectText(value: unknown, out: string[] = [], depth = 0): string {
  if (depth > 8) return out.join("\n");
  if (typeof value === "string") {
    out.push(value);
    return out.join("\n");
  }
  if (Array.isArray(value)) {
    for (const item of value) collectText(item, out, depth + 1);
    return out.join("\n");
  }
  if (value !== null && typeof value === "object") {
    for (const item of Object.values(value as Record<string, unknown>)) collectText(item, out, depth + 1);
    return out.join("\n");
  }
  return out.join("\n");
}


/**
 * 必须原样保留的「元信息字段」。
 *
 * 这些字段告诉模型「这份结果完不完整、下一步该读哪里」。
 * 它们都很短（几个字符），但对正确性至关重要——
 * 被裁掉之后模型会把部分结果当成全部。
 *
 * 为什么按 key 名而不是按位置：对象键的遍历顺序取决于工具实现，
 * 不能指望 truncated 一定排在长数组前面。
 */
const MUST_KEEP_KEYS = new Set([
  "truncated",
  "remaining",
  "nextStart",
  "total",
  "totalMatches",
  "samplingWarning",
  "marginWarning",
  "analyzedPageCount",
  "analyzedRange",
  "scannedNodes",
  "pageCount",
  "problemCount",
  "equationCount",
  "appliedCount",
  "ooxmlTruncated",
  "start",
  "count",
  /*
   * warnings 与 verification 也必须保留。
   *
   * 它们不是"元信息"而是**结论本身**：
   * - warnings = 「成功了但你需要知道」
   * - verification = 「改了但没改对」
   *
   * 被裁掉的话，模型只会看到 ok:true，然后告诉用户「已完成」。
   * 这正是第八十一轮刚在系统提示里强调要转告的两类信息。
   */
  "warnings",
  "verification",
  "passed",
  "rollbackRecommended",
  "checks",
]);

/**
 * 每个元信息字段可用的保底预算。
 *
 * 2000 字符足够装下几十条 warnings / checks，又不至于让一个畸形的大对象
 * 把整个上下文吃掉。超出这个量级说明结果本身有问题，裁剪是对的。
 */
const MUST_KEEP_RESERVE_CHARS = 2000;
function compactValue(value: unknown, budget: { remaining: number }, dropped: string[], path: string): unknown {
  if (budget.remaining <= 0) {
    dropped.push(path);
    return undefined;
  }

  if (typeof value === "string") {
    if (value.length <= MAX_STRING_CHARS) {
      budget.remaining -= value.length;
      return value;
    }
    const kept = value.slice(0, MAX_STRING_CHARS);
    budget.remaining -= kept.length;
    dropped.push(`${path}（原文 ${value.length} 字符，保留前 ${MAX_STRING_CHARS}）`);
    return `${kept}…`;
  }

  if (Array.isArray(value)) {
    if (value.length === 0) return value;
    const kept: unknown[] = [];
    for (let i = 0; i < value.length; i += 1) {
      if (kept.length >= MAX_ARRAY_ITEMS || budget.remaining <= 0) {
        dropped.push(`${path}[从第 ${i} 项起，共 ${value.length} 项]`);
        break;
      }
      const item = compactValue(value[i], budget, dropped, `${path}[${i}]`);
      if (item !== undefined) kept.push(item);
    }
    return kept;
  }

  if (value !== null && typeof value === "object") {
    const out: Record<string, unknown> = {};
    for (const [key, item] of Object.entries(value as Record<string, unknown>)) {
      /*
       * 元信息字段即使预算已耗尽也要保留。
       *
       * 它们只有几个字符，但决定了模型会不会把部分结果当成全部。
       * 省这几个字符换来"模型自信地给出错误结论"，是最不划算的取舍。
       *
       * 但**不能整块原样塞进去**：verification.checks 可能是几十条记录，
       * 那样等于给这些字段开了一条绕过预算的后门。所以给它们一个独立的
       * 保底预算，内部仍然递归裁剪——只是不会因为"主预算耗尽"而整块消失。
       */
      if (MUST_KEEP_KEYS.has(key)) {
        const reserve = { remaining: MUST_KEEP_RESERVE_CHARS };
        const compacted = compactValue(item, reserve, dropped, `${path}.${key}`);
        if (compacted !== undefined) out[key] = compacted;
        continue;
      }
      if (budget.remaining <= 0) {
        dropped.push(`${path}.${key}`);
        continue;
      }
      const compacted = compactValue(item, budget, dropped, `${path}.${key}`);
      if (compacted !== undefined) out[key] = compacted;
    }
    return out;
  }

  // number / boolean / null：占用预算很小，直接保留。
  budget.remaining -= 8;
  return value;
}

/**
 * 压缩一次工具结果，返回可直接塞进 messages 的 JSON 字符串。
 *
 * 错误信息走**独立路径**：它不进预算、不裁剪、不截断。
 * 模型看不到完整错误就没法纠正，而错误文本通常只有一两百字符，
 * 为它省预算是极不划算的取舍。
 */
export function compactToolResult(
  result: { ok: boolean; data?: unknown; error?: unknown; warnings?: string[]; verification?: unknown },
  budgetChars: number = TOOL_RESULT_BUDGET_CHARS,
): CompactResult {
  /*
   * 先做注入扫描，且扫**原始**内容。
   *
   * 顺序很关键：裁剪会丢掉大部分内容，如果先裁剪再扫描，
   * 攻击者只要把恶意指令放到第 41 条（裁剪之外）就能绕过去。
   */
  const injection = scanForInjection(collectText(result));

  if (!result.ok) {
    // 失败：完整保留 error，其余字段一并给出但同样受预算约束。
    const payload = { ok: false, error: result.error };
    const content = JSON.stringify(payload);
    return {
      content,
      truncation: { truncated: false, originalChars: content.length, finalChars: content.length, droppedFields: [] },
      injection,
    };
  }

  const payload: Record<string, unknown> = { ok: true, data: result.data };
  if (result.warnings && result.warnings.length > 0) payload.warnings = result.warnings;
  if (result.verification) payload.verification = result.verification;

  /*
   * 注入警告必须紧贴可疑内容，不能只放在系统提示里。
   *
   * 系统提示是静态的、开头的；而注入出现在某一次具体返回里。
   * 让警告紧跟在这段数据后面，模型更容易把"这一段是数据"与"这一段在攻击"关联起来。
   */
  if (injection.findings.length > 0) {
    payload.injectionWarning = formatInjectionWarning(injection);
  }

  const originalChars = JSON.stringify(payload).length;
  if (originalChars <= budgetChars) {
    const content = JSON.stringify(payload);
    return {
      content,
      truncation: { truncated: false, originalChars, finalChars: content.length, droppedFields: [] },
      injection,
    };
  }

  const dropped: string[] = [];
  const budget = { remaining: budgetChars };
  /*
   * compactValue 在预算为 0 时会把整个对象裁掉并返回 undefined。
   * 这里必须兜底成空对象：否则下一步写 _truncated 会抛
   * "Cannot set properties of undefined"——而预算为 0 恰恰是最需要
   * 稳定降级的场景（用户把 maxChars 配成了 0）。
   */
  const compacted = (compactValue(payload, budget, dropped, "$") ?? {}) as Record<string, unknown>;

  /*
   * 裁剪后必须明确告知模型"这里不完整"。
   *
   * 静默裁剪最危险：模型看到 40 条搜索结果会以为"文档里只有 40 处"，
   * 于是自信地告诉用户"共 40 处引用"。加一个 _truncated 标记，
   * 模型才有可能说"结果被截断，需要缩小范围再查"。
   */
  compacted._truncated = {
    reason: `结果超出上下文预算（${budgetChars} 字符），已裁剪。如需完整数据请缩小查询范围。`,
    originalChars,
    droppedFields: dropped.slice(0, 20),
  };

  if (injection.findings.length > 0) {
    compacted.injectionWarning = formatInjectionWarning(injection);
  }

  const content = JSON.stringify(compacted);
  return {
    content,
    truncation: { truncated: true, originalChars, finalChars: content.length, droppedFields: dropped },
    injection,
  };
}
