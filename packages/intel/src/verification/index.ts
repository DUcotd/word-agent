/**
 * 验证引擎对外出口。
 *
 * 汇总为单一入口，让 engine 侧只 import "@word-agent/intel"，不必知道内部分文件结构；
 * 也避免下游误 import 内部实现（xml.ts 是纯内部工具，不在此导出）。
 */
export {
  verifyTextUnchanged,
  verifyStructure,
  verifyFormat,
  diffNodes,
  type NodeDiff,
} from "./verify.js";
export {
  validateOoxmlFragment,
  diffOoxml,
  ooxmlSignature,
  type OoxmlIssue,
  type OoxmlSignature,
  type ValidateOoxmlOptions,
} from "./ooxml.js";
