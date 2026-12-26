/**
 * 文本规范化、SHA-256 与文档指纹的唯一实现在 @word-agent/protocol（doc-fp-v1）。
 *
 * 历史背景：intel 曾自带一份纯 TS 的 SHA-256 / normalizeText / 旧版带前缀指纹实现，
 * addin 与 COM 桥各自又有一份互不兼容的版本，三端指纹无法互认。M1 起统一到
 * packages/protocol/src/fingerprint.ts（契约 docs/engineering/FINGERPRINT-CONTRACT.md），
 * 本文件只做重导出：既让 intel 内部沿用 `../hashing.js` 的相对导入，也让下游继续从
 * `@word-agent/intel` 拿到同名函数；不得在此重新实现算法。
 */
export {
  DOC_FINGERPRINT_PREFIX,
  DOC_FINGERPRINT_UNAVAILABLE,
  DOC_FINGERPRINT_VERSION,
  documentFingerprint,
  hashText,
  normalizeText,
  sha256Hex,
} from "@word-agent/protocol";
