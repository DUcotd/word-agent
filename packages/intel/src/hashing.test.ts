import { describe, expect, it } from "vitest";
import { documentFingerprint, hashText, normalizeText, sha256Hex } from "./hashing.js";

describe("sha256Hex", () => {
  // 参考值来自 node:crypto，作为跨运行时一致性的锚点
  it("匹配标准测试向量", () => {
    expect(sha256Hex("")).toBe("e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855");
    expect(sha256Hex("abc")).toBe("ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad");
    expect(sha256Hex("The quick brown fox jumps over the lazy dog")).toBe(
      "d7a8fbb307d7809469ca9abcb0082e4f8d5651e46d3cdb762d02d0bf37c9e592",
    );
  });

  it("正确处理 UTF-8 多字节与代理对", () => {
    expect(sha256Hex("中文段落")).toBe("51e2034db6a67fbb5eed5cfde30a0489eddb7847b45be9a67de7c58b3edbd4dc");
    expect(sha256Hex("\u{20000}")).toBe("b7f1d99f1b642c1c4d9aa82cc46b4f180698f0c85b3c4064acd12adbef9b0590");
  });

  it("跨块边界（55/56/63/64 字节）填充正确", () => {
    expect(sha256Hex("y".repeat(55))).toBe("fb66d40c3bfff05b0d5af8612d0abfbfacc6f5f26c330bc7ad634f1f44bc20ad");
    expect(sha256Hex("z".repeat(56))).toBe("c66a5b692b9a20229733ef8b87cfec52679c86a0c0245643484c46d4dcd82afa");
    expect(sha256Hex("w".repeat(63))).toBe("eb61332fc5ba011970028238eb314d2735e7922d42d102bac62595a410b092ed");
    expect(sha256Hex("q".repeat(64))).toBe("ee8e658590c9a5e119400a774415a01db104de1ee6e2c29ec69aa73ef46544d2");
  });

  it("接受字节数组，且与字符串路径等价", () => {
    const bytes = Uint8Array.from([0x61, 0x62, 0x63]);
    expect(sha256Hex(bytes)).toBe(sha256Hex("abc"));
  });

  it("孤立代理项按 U+FFFD 处理而不是抛错", () => {
    expect(sha256Hex("\ud800")).toBe(sha256Hex("\uFFFD"));
  });
});

describe("normalizeText", () => {
  it("去掉零宽字符与 BOM", () => {
    expect(normalizeText("a\u200Bb\uFEFFc")).toBe("abc");
  });

  it("折叠连续空白（含全角空格与换行）", () => {
    expect(normalizeText("  A\u3000 B \n\t C  ")).toBe("A B C");
  });

  it("做 NFC 归一化", () => {
    // e + 组合重音 → é
    expect(normalizeText("e\u0301")).toBe("\u00e9");
  });

  it("空输入与非法输入返回空串", () => {
    expect(normalizeText("")).toBe("");
    expect(normalizeText(undefined as unknown as string)).toBe("");
  });
});

describe("hashText", () => {
  it("规范化后相同的文本哈希相同", () => {
    expect(hashText("  研究方法 ")).toBe(hashText("研究方法"));
    expect(hashText("A\u200b B")).toBe(hashText("A B"));
  });

  it("内容不同则哈希不同", () => {
    expect(hashText("研究方法")).not.toBe(hashText("研究方法论"));
  });

  it("空文本与规范化后为空的内容哈希一致", () => {
    expect(hashText("   ")).toBe(hashText(""));
  });
});

describe("documentFingerprint", () => {
  const base = {
    nodeCount: 3,
    firstTextHash: hashText("首段"),
    lastTextHash: hashText("末段"),
    styleIds: ["Normal", "Heading1"],
  };

  it("相同输入得到相同指纹", () => {
    expect(documentFingerprint(base)).toBe(documentFingerprint({ ...base }));
  });

  it("样式集合顺序不影响指纹", () => {
    expect(documentFingerprint(base)).toBe(
      documentFingerprint({ ...base, styleIds: ["Heading1", "Normal"] }),
    );
  });

  it("节点数、首末段或样式集合变化都会改变指纹", () => {
    expect(documentFingerprint(base)).not.toBe(documentFingerprint({ ...base, nodeCount: 4 }));
    expect(documentFingerprint(base)).not.toBe(
      documentFingerprint({ ...base, firstTextHash: hashText("别的") }),
    );
    expect(documentFingerprint(base)).not.toBe(
      documentFingerprint({ ...base, styleIds: ["Normal"] }),
    );
  });

  it("是 64 位小写十六进制", () => {
    expect(documentFingerprint(base)).toMatch(/^[0-9a-f]{64}$/);
  });
});
