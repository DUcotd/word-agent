/**
 * 文本归一化与分词。Skills 匹配与记忆检索共用同一套分词，
 * 否则同一句话在两个子系统里会得到不同的切分结果，用户看到的行为就不一致。
 *
 * 中文没有空格，按空格切词等于整段当一个词；这里用「CJK 二元组 + 拉丁词」
 * 的折中方案：不引入分词词典（体积与许可证成本），但足以让关键词检索工作。
 */

/** 归一化：NFKC（全角转半角）+ 小写 + 折叠空白。检索两侧必须用同一函数。 */
export function normalizeForMatch(text: string): string {
  return text.normalize("NFKC").toLowerCase().replace(/\s+/g, " ").trim();
}

/** CJK 统一表意文字区间。 */
function isCjk(ch: string): boolean {
  const code = ch.codePointAt(0) ?? 0;
  return (
    (code >= 0x4e00 && code <= 0x9fff) ||
    (code >= 0x3400 && code <= 0x4dbf) ||
    (code >= 0xf900 && code <= 0xfaff) ||
    (code >= 0x3040 && code <= 0x30ff)
  );
}

/**
 * 分词：拉丁词按 [a-z0-9_] 切分并丢掉单字符；CJK 连续段切成二元组，
 * 单字段落保留单字。返回去重后的 token 列表（顺序按首次出现）。
 */
export function tokenize(text: string): string[] {
  const normalized = normalizeForMatch(text);
  const out: string[] = [];
  const seen = new Set<string>();
  const push = (token: string): void => {
    if (token.length === 0 || seen.has(token)) return;
    seen.add(token);
    out.push(token);
  };

  let latin = "";
  let cjkRun = "";
  const flushLatin = (): void => {
    if (latin.length >= 2) push(latin);
    latin = "";
  };
  const flushCjk = (): void => {
    if (cjkRun.length === 0) return;
    if (cjkRun.length === 1) {
      push(cjkRun);
    } else {
      for (let i = 0; i + 1 < cjkRun.length; i += 1) {
        push(cjkRun.slice(i, i + 2));
      }
    }
    cjkRun = "";
  };

  for (const ch of normalized) {
    if (isCjk(ch)) {
      flushLatin();
      cjkRun += ch;
      continue;
    }
    if (/[a-z0-9_]/.test(ch)) {
      flushCjk();
      latin += ch;
      continue;
    }
    flushLatin();
    flushCjk();
  }
  flushLatin();
  flushCjk();
  return out;
}

/** 关键词得分：命中 token 的字符权重占比，0..1。整句包含时直接满分。 */
export function keywordScore(queryTokens: readonly string[], haystack: string): number {
  if (queryTokens.length === 0) return 0;
  const normalized = normalizeForMatch(haystack);
  if (normalized.length === 0) return 0;

  let total = 0;
  let hit = 0;
  for (const token of queryTokens) {
    const weight = token.length;
    total += weight;
    if (normalized.includes(token)) hit += weight;
  }
  if (total === 0) return 0;
  return Math.min(1, hit / total);
}

/**
 * 余弦相似度。维度不一致或零向量返回 0：
 * 换过 embedder 的旧记忆不该因为"算不出来"而崩溃，也不该冒充高相关。
 */
export function cosineSimilarity(a: readonly number[], b: readonly number[]): number {
  if (a.length === 0 || b.length === 0 || a.length !== b.length) return 0;
  let dot = 0;
  let na = 0;
  let nb = 0;
  for (let i = 0; i < a.length; i += 1) {
    const x = a[i] ?? 0;
    const y = b[i] ?? 0;
    dot += x * y;
    na += x * x;
    nb += y * y;
  }
  if (na === 0 || nb === 0) return 0;
  return dot / (Math.sqrt(na) * Math.sqrt(nb));
}
