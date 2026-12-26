import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import {
  DOC_FINGERPRINT_PREFIX,
  DOC_FINGERPRINT_UNAVAILABLE,
  DOC_FINGERPRINT_VERSION,
  documentFingerprint,
  hashText,
  normalizeText,
  sha256Hex,
} from "./fingerprint.js";

/** 共享固定向量的结构（packages/protocol/vectors/doc-fp-v1.json，只读）。 */
interface NormalizationVector {
  name: string;
  input: string;
  normalized: string;
}

interface TextHashVector {
  name: string;
  input: string;
  expected: string;
}

interface FingerprintVector {
  name: string;
  paragraphCount: number;
  firstText: string;
  lastText: string;
  expected: string;
}

interface FingerprintVectors {
  spec: string;
  description: string;
  normalizationVectors: NormalizationVector[];
  textHashVectors: TextHashVector[];
  fingerprintVectors: FingerprintVector[];
}

// 相对测试文件本身解析，不依赖 vitest 的 cwd（在仓库根跑单文件测试时也成立）。
const vectorsPath = fileURLToPath(new URL("../vectors/doc-fp-v1.json", import.meta.url));
const vectors = JSON.parse(readFileSync(vectorsPath, "utf8")) as FingerprintVectors;

/** node:crypto 参考实现：用于和手写 SHA-256 / UTF-8 编码逐字节对拍。 */
function nodeSha256(data: string | Uint8Array): string {
  return createHash("sha256").update(data).digest("hex");
}

describe("doc-fp-v1 常量", () => {
  it("版本、前缀与失败标记精确固定", () => {
    expect(DOC_FINGERPRINT_VERSION).toBe("doc-fp-v1");
    expect(DOC_FINGERPRINT_PREFIX).toBe("doc-fp-v1:");
    expect(DOC_FINGERPRINT_UNAVAILABLE).toBe("doc-fp-v1:unavailable");
  });

  it("共享向量文件就是当前契约版本，且三组向量均非空", () => {
    expect(vectors.spec).toBe(DOC_FINGERPRINT_VERSION);
    expect(vectors.normalizationVectors.length).toBeGreaterThan(0);
    expect(vectors.textHashVectors.length).toBeGreaterThan(0);
    expect(vectors.fingerprintVectors.length).toBeGreaterThan(0);
  });
});

describe("共享向量：normalizationVectors（normalizeText）", () => {
  for (const vector of vectors.normalizationVectors) {
    it(vector.name, () => {
      expect(normalizeText(vector.input)).toBe(vector.normalized);
    });
  }
});

describe("共享向量：textHashVectors（hashText）", () => {
  for (const vector of vectors.textHashVectors) {
    it(vector.name, () => {
      const actual = hashText(vector.input);
      expect(actual).toBe(vector.expected);
      // 契约：hashText = sha256Hex(normalizeText(text))，输出裸 64 位小写 hex。
      expect(actual).toBe(sha256Hex(normalizeText(vector.input)));
      expect(actual).toMatch(/^[0-9a-f]{64}$/);
    });
  }
});

describe("共享向量：fingerprintVectors（documentFingerprint）", () => {
  for (const vector of vectors.fingerprintVectors) {
    it(vector.name, () => {
      const actual = documentFingerprint({
        paragraphCount: vector.paragraphCount,
        firstText: vector.firstText,
        lastText: vector.lastText,
      });
      expect(actual).toBe(vector.expected);
      expect(actual).toMatch(/^doc-fp-v1:[0-9a-f]{64}$/);
    });
  }
});

describe("normalizeText 契约边界", () => {
  it("依次处理：NFC → 去零宽字符 → 折叠空白 → 裁剪 ASCII 空格", () => {
    // 零宽字符夹在两个空格之间：必须先删零宽再折叠，结果只能有一个空格。
    expect(normalizeText("a \u200B b")).toBe("a b");
    expect(normalizeText("a\u200B\u200Bb")).toBe("ab");
    expect(normalizeText("  A\u3000 B \n\t C  ")).toBe("A B C");
    // 仅首尾的 NBSP / 全角空格被折叠成 ASCII 空格后再裁剪。
    expect(normalizeText("\u00A0 abc \u3000")).toBe("abc");
  });

  it("删除全部零宽字符与 BOM（U+200B–U+200F、U+2060、U+FEFF）", () => {
    expect(normalizeText("a\u200Bb\u200Cc\u200Dd\u200Ee\u200Ff\u2060g\uFEFFh")).toBe("abcdefgh");
    expect(normalizeText("\u200B\u200C\u200D\u200E\u200F\u2060\uFEFF")).toBe("");
  });

  it("折叠契约列出的全部空白字符（含 BEL、控制符、各类 Unicode 空格）", () => {
    const raw = "a\u0007b\tc\nd\u000Be\u000Cf\rg\u0020h\u0085i\u00A0j\u1680k\u2000l\u200Am\u2028n\u2029o\u202Fp\u205Fq\u3000r";
    expect(normalizeText(raw)).toBe("a b c d e f g h i j k l m n o p q r");
    const allEnQuadToHair = Array.from({ length: 11 }, (_, i) => String.fromCharCode(0x2000 + i)).join("");
    expect(normalizeText(`x${allEnQuadToHair}y`)).toBe("x y");
    expect(normalizeText(" \t\u3000 ")).toBe("");
  });

  it("NFC 等价：组合重音与预组合字符规范化结果一致", () => {
    expect(normalizeText("e\u0301")).toBe("\u00e9");
    expect(normalizeText("e\u0301")).toBe(normalizeText("\u00e9"));
  });

  it("空串、非字符串与 null 运行时一律返回空串", () => {
    expect(normalizeText("")).toBe("");
    expect(normalizeText(undefined as unknown as string)).toBe("");
    expect(normalizeText(null as unknown as string)).toBe("");
    expect(normalizeText(123 as unknown as string)).toBe("");
  });
});

describe("sha256Hex / hashText 算法与格式", () => {
  it("匹配标准 SHA-256 测试向量", () => {
    expect(sha256Hex("")).toBe("e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855");
    expect(sha256Hex("abc")).toBe("ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad");
    expect(sha256Hex("The quick brown fox jumps over the lazy dog")).toBe(
      "d7a8fbb307d7809469ca9abcb0082e4f8d5651e46d3cdb762d02d0bf37c9e592",
    );
    expect(sha256Hex("abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq")).toBe(
      "248d6a61d20638b8e5c026930c3e6039a33ce45964ff2167f6ecedd419db06c1",
    );
  });

  it("与 node:crypto 对拍：多字节、代理对及 64 字节块填充边界", () => {
    const samples = [
      "中文段落",
      "混合 mixed 文本 😀 🚀",
      "é",
      "e\u0301",
      "\u{20000}",
    ];
    for (const sample of samples) {
      expect(sha256Hex(sample)).toBe(nodeSha256(sample));
    }
    // 55/56 字节跨越单块与双块；63/64/119/120 覆盖更多填充边界；多字节按字节数而非字符数计。
    for (const length of [0, 1, 3, 54, 55, 56, 57, 63, 64, 65, 119, 120, 127, 128, 129, 1000]) {
      const ascii = "x".repeat(length);
      expect(sha256Hex(ascii)).toBe(nodeSha256(ascii));
      expect(sha256Hex(ascii)).toMatch(/^[0-9a-f]{64}$/);
    }
    for (const repeat of [1, 18, 19, 21, 22, 42, 43]) {
      const cjk = "中".repeat(repeat);
      expect(sha256Hex(cjk)).toBe(nodeSha256(cjk));
    }
  });

  it("Uint8Array 输入与等价字符串结果一致（sha256Hex 不规范化字节）", () => {
    expect(sha256Hex(Uint8Array.from([0x61, 0x62, 0x63]))).toBe(sha256Hex("abc"));
    // 字节路径不裁剪空白：空格字节参与摘要。
    expect(sha256Hex(Uint8Array.from([0x20, 0x61, 0x62, 0x63]))).not.toBe(sha256Hex("abc"));
    expect(sha256Hex(Uint8Array.from([0x20, 0x61, 0x62, 0x63]))).toBe(nodeSha256(Uint8Array.from([0x20, 0x61, 0x62, 0x63])));
  });

  it("孤立代理项按 U+FFFD 编码，不抛错", () => {
    expect(sha256Hex("\ud800")).toBe(sha256Hex("\uFFFD"));
    expect(sha256Hex("\udc00")).toBe(sha256Hex("\uFFFD"));
    expect(sha256Hex("a\ud800b")).toBe(nodeSha256("a\uFFFDb"));
    expect(hashText("\ud800")).toBe(hashText("\uFFFD"));
  });

  it("hashText 输出裸 64 位小写 hex（不带 sha256: / doc-fp-v1: 前缀）", () => {
    const hashed = hashText("abc");
    expect(hashed).toBe("ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad");
    expect(hashed).toMatch(/^[0-9a-f]{64}$/);
    expect(hashed).not.toContain(":");
    expect(hashed.startsWith("sha256:")).toBe(false);
  });

  it("空白变体原文哈希相同；NFC 组合与预组合哈希相同", () => {
    expect(hashText("  第一章\u200b\t绪论  ")).toBe(hashText("第一章 绪论"));
    expect(hashText("本章\u3000小结。\r\n")).toBe(hashText("本章 小结。"));
    expect(hashText("e\u0301")).toBe(hashText("\u00e9"));
    expect(hashText("   ")).toBe(hashText(""));
    expect(hashText("研究方法")).not.toBe(hashText("研究方法论"));
  });
});

describe("documentFingerprint 契约边界", () => {
  const base = { paragraphCount: 3, firstText: "第一章 绪论", lastText: "参考文献" };

  it("输出格式固定为 doc-fp-v1:<64 位小写 hex>", () => {
    for (const paragraphCount of [0, 1, 2, 10, 1234]) {
      const fp = documentFingerprint({ paragraphCount, firstText: "首段", lastText: "末段" });
      expect(fp).toMatch(/^doc-fp-v1:[0-9a-f]{64}$/);
      expect(fp.startsWith(DOC_FINGERPRINT_PREFIX)).toBe(true);
      expect(fp).not.toContain("sha256:");
    }
  });

  it("payload 逐字节符合契约：doc-fp-v1\n<count>\n<firstDigest>\n<lastDigest>\n", () => {
    const firstText = "  第一章\u200b\t绪论  ";
    const lastText = "本章\u3000小结。\r\n";
    const payload = `doc-fp-v1\n2\n${hashText(firstText)}\n${hashText(lastText)}\n`;
    expect(payload.endsWith("\n")).toBe(true);
    expect(documentFingerprint({ paragraphCount: 2, firstText, lastText })).toBe(`doc-fp-v1:${sha256Hex(payload)}`);
    // 首末段摘要基于规范化文本：若直接对原文摘要会得到不同结果。
    expect(hashText(firstText)).toBe(hashText("第一章 绪论"));
  });

  it("空白变体等价的文档得到同一指纹", () => {
    const canonical = documentFingerprint({ paragraphCount: 2, firstText: "第一章 绪论", lastText: "本章 小结。" });
    const variant = documentFingerprint({
      paragraphCount: 2,
      firstText: "  第一章\u200b\t绪论  ",
      lastText: "本章\u3000小结。\r\n",
    });
    expect(variant).toBe(canonical);
    expect(variant).toBe("doc-fp-v1:d79d3c2b78ed976c77fd012ecd5ce256b96f94d07ef5a43b025cc7c1d08cd9c6");
  });

  it("NFC 组合与预组合的首末段得到同一指纹", () => {
    const composed = documentFingerprint({ paragraphCount: 1, firstText: "\u00e9", lastText: "\u00e9" });
    const decomposed = documentFingerprint({ paragraphCount: 1, firstText: "e\u0301", lastText: "e\u0301" });
    expect(decomposed).toBe(composed);
  });

  it("段落数、首段原文或末段原文变化都会改变指纹", () => {
    const fp = documentFingerprint(base);
    expect(documentFingerprint({ ...base, paragraphCount: 4 })).not.toBe(fp);
    expect(documentFingerprint({ ...base, paragraphCount: 2 })).not.toBe(fp);
    expect(documentFingerprint({ ...base, firstText: "第二章 方法" })).not.toBe(fp);
    expect(documentFingerprint({ ...base, lastText: "致谢" })).not.toBe(fp);
  });

  it("空文档：paragraphCount=0 且首末段为空串", () => {
    expect(documentFingerprint({ paragraphCount: 0, firstText: "", lastText: "" })).toBe(
      "doc-fp-v1:035a1d6550f7017ff7d05c9f2b96fd894a286d518406813de07cde465908606b",
    );
    // 段落数为 0 时，非空首末段仍是合法输入但会得到不同指纹（调用方应传 ""）。
    expect(documentFingerprint({ paragraphCount: 0, firstText: "甲", lastText: "" })).not.toBe(
      documentFingerprint({ paragraphCount: 0, firstText: "", lastText: "" }),
    );
  });

  it("paragraphCount 必须是非负整数，否则抛 RangeError", () => {
    const invalid: unknown[] = [-1, -100, 1.5, 0.5, NaN, Infinity, -Infinity, Number.MAX_SAFE_INTEGER + 1, "3", undefined, null];
    for (const paragraphCount of invalid) {
      expect(() => documentFingerprint({ paragraphCount: paragraphCount as number, firstText: "甲", lastText: "乙" })).toThrow(RangeError);
    }
    // 合法边界：0 与安全整数上限可用。
    expect(documentFingerprint({ paragraphCount: 0, firstText: "", lastText: "" })).toMatch(/^doc-fp-v1:/);
    expect(documentFingerprint({ paragraphCount: Number.MAX_SAFE_INTEGER, firstText: "甲", lastText: "乙" })).toMatch(/^doc-fp-v1:[0-9a-f]{64}$/);
  });
});
