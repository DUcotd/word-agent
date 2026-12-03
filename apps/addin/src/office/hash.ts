/**
 * 纯 TypeScript 的 SHA-256。
 *
 * 为什么不用 crypto.subtle：任务窗格里的调用是异步的，而版本比对、段落指纹计算会在
 * 一次 sync 回调里同步发生；另外 Phase 4 需要与 COM 侧 `sha256:...` 指纹对齐，
 * 用同一算法比用非密码学哈希更安全（碰撞概率直接影响"是否改错文档"的判断）。
 */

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

function rotr(x: number, n: number): number {
  return (x >>> n) | (x << (32 - n));
}

/** UTF-8 编码。手写而不是用 TextEncoder，是为了在 Node 测试与 WebView2 中得到完全一致的结果。 */
function utf8Bytes(text: string): Uint8Array {
  const out: number[] = [];
  for (let i = 0; i < text.length; i += 1) {
    let code = text.charCodeAt(i);
    if (code >= 0xd800 && code <= 0xdbff && i + 1 < text.length) {
      const next = text.charCodeAt(i + 1);
      if (next >= 0xdc00 && next <= 0xdfff) {
        code = 0x10000 + ((code - 0xd800) << 10) + (next - 0xdc00);
        i += 1;
      }
    }
    if (code < 0x80) out.push(code);
    else if (code < 0x800) out.push(0xc0 | (code >> 6), 0x80 | (code & 0x3f));
    else if (code < 0x10000) out.push(0xe0 | (code >> 12), 0x80 | ((code >> 6) & 0x3f), 0x80 | (code & 0x3f));
    else out.push(0xf0 | (code >> 18), 0x80 | ((code >> 12) & 0x3f), 0x80 | ((code >> 6) & 0x3f), 0x80 | (code & 0x3f));
  }
  return Uint8Array.from(out);
}

/** 对字节序列计算 SHA-256，返回小写 hex。 */
export function sha256Hex(data: string | Uint8Array): string {
  const bytes = typeof data === "string" ? utf8Bytes(data) : data;
  const bitLen = bytes.length * 8;
  // 补齐到 64 字节整数倍：数据 + 0x80 + 8 字节长度。必须用 ceil 而不是
  // "(len+9>>6)+1"——后者在 len+9 恰好等于 64 时会多补一个整块，导致哈希错误。
  const withPad = new Uint8Array(Math.ceil((bytes.length + 9) / 64) * 64);
  withPad.set(bytes);
  withPad[bytes.length] = 0x80;
  // 长度字段固定 64 位大端；JS 数组长度远小于 2^32，高 32 位按位运算拆分。
  const hi = Math.floor(bitLen / 0x100000000);
  const lo = bitLen >>> 0;
  const lenOffset = withPad.length - 8;
  withPad[lenOffset] = (hi >>> 24) & 0xff;
  withPad[lenOffset + 1] = (hi >>> 16) & 0xff;
  withPad[lenOffset + 2] = (hi >>> 8) & 0xff;
  withPad[lenOffset + 3] = hi & 0xff;
  withPad[lenOffset + 4] = (lo >>> 24) & 0xff;
  withPad[lenOffset + 5] = (lo >>> 16) & 0xff;
  withPad[lenOffset + 6] = (lo >>> 8) & 0xff;
  withPad[lenOffset + 7] = lo & 0xff;

  const h = new Uint32Array([
    0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19,
  ]);
  const w = new Uint32Array(64);

  for (let offset = 0; offset < withPad.length; offset += 64) {
    for (let i = 0; i < 16; i += 1) {
      const p = offset + i * 4;
      w[i] = ((withPad[p]! << 24) | (withPad[p + 1]! << 16) | (withPad[p + 2]! << 8) | withPad[p + 3]!) >>> 0;
    }
    for (let i = 16; i < 64; i += 1) {
      const s0 = rotr(w[i - 15]!, 7) ^ rotr(w[i - 15]!, 18) ^ (w[i - 15]! >>> 3);
      const s1 = rotr(w[i - 2]!, 17) ^ rotr(w[i - 2]!, 19) ^ (w[i - 2]! >>> 10);
      w[i] = (w[i - 16]! + s0 + w[i - 7]! + s1) >>> 0;
    }

    let a = h[0]!, b = h[1]!, c = h[2]!, d = h[3]!, e = h[4]!, f = h[5]!, g = h[6]!, hh = h[7]!;
    for (let i = 0; i < 64; i += 1) {
      const S1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
      const ch = (e & f) ^ (~e & g);
      const t1 = (hh + S1 + ch + K[i]! + w[i]!) >>> 0;
      const S0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const t2 = (S0 + maj) >>> 0;
      hh = g;
      g = f;
      f = e;
      e = (d + t1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (t1 + t2) >>> 0;
    }
    h[0] = (h[0]! + a) >>> 0;
    h[1] = (h[1]! + b) >>> 0;
    h[2] = (h[2]! + c) >>> 0;
    h[3] = (h[3]! + d) >>> 0;
    h[4] = (h[4]! + e) >>> 0;
    h[5] = (h[5]! + f) >>> 0;
    h[6] = (h[6]! + g) >>> 0;
    h[7] = (h[7]! + hh) >>> 0;
  }

  let hex = "";
  for (let i = 0; i < 8; i += 1) hex += h[i]!.toString(16).padStart(8, "0");
  return hex;
}

/**
 * 文本规范化：NFC + 去零宽字符 + 折叠连续空白 + trim。
 * 与 @word-agent/intel 的 normalizeText 语义一致——两端哈希必须可比，
 * 但 addin 不允许 import intel（见任务约束），故在此重复一份最小实现。
 */
export function normalizeText(text: string): string {
  return text
    .normalize("NFC")
    .replace(/[\u200b-\u200f\ufeff]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

/** 文本哈希：带 `sha256:` 前缀，与 COM 侧指纹格式对齐。 */
export function hashText(text: string): string {
  return `sha256:${sha256Hex(normalizeText(text))}`;
}
