import { describe, expect, it } from "vitest";
import { hashText, normalizeText, sha256Hex } from "../office/hash.js";

describe("sha256Hex", () => {
  it("匹配已知向量", () => {
    expect(sha256Hex("")).toBe("e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855");
    expect(sha256Hex("abc")).toBe("ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad");
    expect(sha256Hex("abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq")).toBe(
      "248d6a61d20638b8e5c026930c3e6039a33ce45964ff2167f6ecedd419db06c1",
    );
  });

  it("正确处理 55/56/64 字节的填充边界", () => {
    // 55 字节是最后一个能塞进单块的输入；56 字节起需要两块。
    const a = "a".repeat(55);
    const b = "a".repeat(56);
    const c = "a".repeat(64);
    expect(sha256Hex(a)).toHaveLength(64);
    expect(sha256Hex(b)).toHaveLength(64);
    expect(sha256Hex(c)).toHaveLength(64);
    expect(sha256Hex(a)).not.toBe(sha256Hex(b));
  });

  it("UTF-8 编码与 Node crypto 一致", async () => {
    const { createHash } = await import("node:crypto");
    for (const sample of ["中文段落", "混合 mixed 文本 😀", "a".repeat(1000)]) {
      const expected = createHash("sha256").update(sample, "utf8").digest("hex");
      expect(sha256Hex(sample)).toBe(expected);
    }
  });

  it("接受字节数组", () => {
    expect(sha256Hex(Uint8Array.from([0x61, 0x62, 0x63]))).toBe(
      "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad",
    );
  });
});

describe("normalizeText", () => {
  it("折叠空白并去掉零宽字符", () => {
    expect(normalizeText("  你好\u200b  世界  ")).toBe("你好 世界");
  });

  it("NFC 归一化把组合字符合并", () => {
    expect(normalizeText("e\u0301")).toBe("é");
  });

  it("保留中文标点与数字", () => {
    expect(normalizeText("第 2 章：方法")).toBe("第 2 章：方法");
  });
});

describe("hashText", () => {
  it("带 sha256: 前缀", () => {
    expect(hashText("abc")).toBe("sha256:ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad");
  });

  it("规范化后相同的文本得到相同哈希", () => {
    expect(hashText("  abc  ")).toBe(hashText("abc"));
    expect(hashText("a\u200bbc")).toBe(hashText("abc"));
  });

  it("不同文本得到不同哈希", () => {
    expect(hashText("abc")).not.toBe(hashText("abd"));
  });
});
