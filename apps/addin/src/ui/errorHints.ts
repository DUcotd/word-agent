/**
 * 错误码 → 用户该做什么。
 *
 * 为什么需要这一层：现在的错误消息对开发者够用，对用户完全是天书——
 * "上游拒绝鉴权（HTTP 401）：invalid_api_key" 这句话里，
 * 用户唯一需要知道的是"API Key 不对，去设置里换一个"，但它一个字都没说。
 *
 * 设计原则：
 * 1. **说下一步，不说原因**。原因已经在 message 里，这里只补行动。
 * 2. **不猜**。只有字典里确实有建议的码才返回 key；其余返回 null，
 *    让用户看到一条干净的错误，而不是一条编造的建议。
 * 3. 建议必须**在本产品里可执行**。"联系管理员"在一个单机工具里毫无意义。
 */

import { zhCN } from "../i18n/zh-CN.js";

/** 已知错误码的处置建议 key（可直接传给 t）。返回 null 表示没有针对性建议。 */
export function errorHintKeyOf(code: string | undefined | null): string | null {
  if (!code) return null;
  const key = `err.${code}`;
  // 用中文基准字典判断是否存在：英文缺失会回退到中文，不会出现裸 key。
  return Object.prototype.hasOwnProperty.call(zhCN, key) ? key : null;
}
