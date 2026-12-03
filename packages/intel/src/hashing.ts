/**
 * 文本规范化与 SHA-256 摘要。
 *
 * 为什么不用 node:crypto：intel 是纯逻辑包，同一份代码要在任务窗格（浏览器 / WebView）与
 * Node 侧运行。node:crypto 在 WebView 里不存在，靠打包 polyfill 会把环境假设藏进构建产物，
 * 一旦换打包器就静默失效。纯 TS 实现零依赖、跨运行时结果一致；代价是比原生慢一个数量级，
 * 但哈希只作用在段落文本上，量级可以忽略。
 */

/** SHA-256 轮常量：前 64 个素数立方根小数部分的前 32 位。 */
const K = new Uint32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
]);

/** SHA-256 初始哈希值：前 8 个素数平方根小数部分的前 32 位。 */
const INITIAL_HASH = new Uint32Array([
  0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19,
]);

/**
 * 零宽字符与 BOM。
 * Word 会在书签边界、可选连字符、域结果处插入这些字符；它们不产生可见差异，
 * 但如果参与哈希，"同一段文字"就会算出不同哈希，锚点解析随即失效。
 */
const ZERO_WIDTH_CHARS = /[\u200B-\u200D\u2060\uFEFF]/g;

/** 连续空白（含全角空格 U+3000、不换行空格 U+00A0）折叠为单个半角空格。 */
const WHITESPACE_RUN = /\s+/gu;

/**
 * 文本规范化：NFC + 去零宽字符 + 折叠连续空白 + trim。
 *
 * 所有哈希都必须基于规范化文本，否则同一段内容在不同采集路径下会得到不同哈希，
 * 锚点解析与"内容未变"验证都会误报。
 */
export function normalizeText(text: string): string {
  if (typeof text !== "string" || text.length === 0) {
    return "";
  }
  return text.normalize("NFC").replace(ZERO_WIDTH_CHARS, "").replace(WHITESPACE_RUN, " ").trim();
}

/**
 * 手写 UTF-8 编码。
 * 不依赖 TextEncoder：该全局对象在 lib=ES2022 的纯逻辑包里没有类型声明，
 * 且不同运行时对孤立代理项的处理不完全一致，这里统一替换为 U+FFFD。
 */
function utf8Encode(input: string): Uint8Array {
  const bytes: number[] = [];
  for (let i = 0; i < input.length; i += 1) {
    let cp = input.codePointAt(i);
    if (cp === undefined) {
      break;
    }
    if (cp > 0xffff) {
      // 代理对占两个 UTF-16 码元，跳过低位代理
      i += 1;
    } else if (cp >= 0xd800 && cp <= 0xdfff) {
      // 孤立代理项无法编码，按 WHATWG 规范替换
      cp = 0xfffd;
    }
    if (cp < 0x80) {
      bytes.push(cp);
    } else if (cp < 0x800) {
      bytes.push(0xc0 | (cp >> 6), 0x80 | (cp & 0x3f));
    } else if (cp < 0x10000) {
      bytes.push(0xe0 | (cp >> 12), 0x80 | ((cp >> 6) & 0x3f), 0x80 | (cp & 0x3f));
    } else {
      bytes.push(
        0xf0 | (cp >> 18),
        0x80 | ((cp >> 12) & 0x3f),
        0x80 | ((cp >> 6) & 0x3f),
        0x80 | (cp & 0x3f),
      );
    }
  }
  return Uint8Array.from(bytes);
}

function rotr(value: number, bits: number): number {
  return (value >>> bits) | (value << (32 - bits));
}

/**
 * 任意字节的 SHA-256（hex，小写）。
 *
 * 字符串按 UTF-8 编码后再摘要，与 Node 的 createHash("sha256").update(s, "utf8") 结果一致。
 */
export function sha256Hex(data: string | Uint8Array): string {
  const bytes = typeof data === "string" ? utf8Encode(data) : data;
  const state = INITIAL_HASH.slice();
  const totalBits = bytes.length * 8;
  // 消息 + 0x80 + 若干 0 + 8 字节长度，总长为 64 的整数倍
  const blockCount = Math.floor((bytes.length + 8) / 64) + 1;
  const padded = new Uint8Array(blockCount * 64);
  padded.set(bytes);
  padded[bytes.length] = 0x80;
  const high = Math.floor(totalBits / 4294967296);
  const low = totalBits >>> 0;
  const end = padded.length;
  padded[end - 8] = (high >>> 24) & 0xff;
  padded[end - 7] = (high >>> 16) & 0xff;
  padded[end - 6] = (high >>> 8) & 0xff;
  padded[end - 5] = high & 0xff;
  padded[end - 4] = (low >>> 24) & 0xff;
  padded[end - 3] = (low >>> 16) & 0xff;
  padded[end - 2] = (low >>> 8) & 0xff;
  padded[end - 1] = low & 0xff;

  const w = new Uint32Array(64);
  for (let block = 0; block < blockCount; block += 1) {
    const offset = block * 64;
    for (let t = 0; t < 16; t += 1) {
      const p = offset + t * 4;
      w[t] = ((padded[p]! << 24) | (padded[p + 1]! << 16) | (padded[p + 2]! << 8) | padded[p + 3]!) >>> 0;
    }
    for (let t = 16; t < 64; t += 1) {
      const s0 = rotr(w[t - 15]!, 7) ^ rotr(w[t - 15]!, 18) ^ (w[t - 15]! >>> 3);
      const s1 = rotr(w[t - 2]!, 17) ^ rotr(w[t - 2]!, 19) ^ (w[t - 2]! >>> 10);
      w[t] = (w[t - 16]! + s0 + w[t - 7]! + s1) >>> 0;
    }

    let a = state[0]!;
    let b = state[1]!;
    let c = state[2]!;
    let d = state[3]!;
    let e = state[4]!;
    let f = state[5]!;
    let g = state[6]!;
    let h = state[7]!;

    for (let t = 0; t < 64; t += 1) {
      const s1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
      const ch = (e & f) ^ (~e & g);
      const temp1 = (h + s1 + ch + K[t]! + w[t]!) >>> 0;
      const s0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (s0 + maj) >>> 0;
      h = g;
      g = f;
      f = e;
      e = (d + temp1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) >>> 0;
    }

    state[0] = (state[0]! + a) >>> 0;
    state[1] = (state[1]! + b) >>> 0;
    state[2] = (state[2]! + c) >>> 0;
    state[3] = (state[3]! + d) >>> 0;
    state[4] = (state[4]! + e) >>> 0;
    state[5] = (state[5]! + f) >>> 0;
    state[6] = (state[6]! + g) >>> 0;
    state[7] = (state[7]! + h) >>> 0;
  }

  let hex = "";
  for (let i = 0; i < state.length; i += 1) {
    hex += state[i]!.toString(16).padStart(8, "0");
  }
  return hex;
}

/**
 * 规范化后的 SHA-256（hex，小写）。
 *
 * 锚点比较、文本未变验证都走这里，保证"看起来一样"的两段文字得到同一个哈希。
 */
export function hashText(text: string): string {
  return sha256Hex(normalizeText(text));
}

/**
 * 文档级指纹：对 (节点数, 首段哈希, 末段哈希, 样式集合哈希) 组合哈希。
 *
 * 用于未保存文档的身份匹配（计划 4.9.2 第二级）。样式集合先排序再哈希，
 * 因为样式数组的顺序随采集方式变化，但集合本身不变。
 */
export function documentFingerprint(input: {
  nodeCount: number;
  firstTextHash: string;
  lastTextHash: string;
  styleIds: string[];
}): string {
  const styleSetHash = hashText([...input.styleIds].sort().join("\u0000"));
  return sha256Hex(
    "wai-fingerprint-v1|" +
      String(input.nodeCount) +
      "|" +
      input.firstTextHash +
      "|" +
      input.lastTextHash +
      "|" +
      styleSetHash,
  );
}
