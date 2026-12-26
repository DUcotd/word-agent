import { describe, expect, it } from "vitest";
import * as protocol from "@word-agent/protocol";
import { documentFingerprint, hashText, normalizeText, sha256Hex } from "./hashing.js";

/**
 * intel 侧不再持有哈希/指纹实现：这里守卫的是"重导出的是 protocol 的规范函数"，
 * 算法本身的逐向量断言在 packages/protocol/src/fingerprint.test.ts。
 */
describe("哈希与指纹统一到 @word-agent/protocol（doc-fp-v1）", () => {
  it("重导出的就是 protocol 的规范函数，不存在第二份实现", () => {
    expect(normalizeText).toBe(protocol.normalizeText);
    expect(hashText).toBe(protocol.hashText);
    expect(sha256Hex).toBe(protocol.sha256Hex);
    expect(documentFingerprint).toBe(protocol.documentFingerprint);
  });

  it("sha256Hex 返回 64 位小写 hex，接受字符串与字节数组", () => {
    expect(sha256Hex("")).toBe("e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855");
    expect(sha256Hex("abc")).toBe("ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad");
    expect(sha256Hex(Uint8Array.from([0x61, 0x62, 0x63]))).toBe(sha256Hex("abc"));
    expect(sha256Hex("\ud800")).toBe(sha256Hex("\uFFFD"));
  });
});

describe("normalizeText（intel 侧回归）", () => {
  it("去掉零宽字符与 BOM、折叠空白并裁剪首尾", () => {
    expect(normalizeText("  你好\u200b  世界  ")).toBe("你好 世界");
    expect(normalizeText("A\u200b B")).toBe("A B");
    expect(normalizeText("  A\u3000 B \n\t C  ")).toBe("A B C");
    expect(normalizeText("hello\r\nworld\u0007")).toBe("hello world");
  });

  it("NFC 归一化把组合字符合并", () => {
    expect(normalizeText("e\u0301")).toBe("\u00e9");
  });

  it("保留中文标点与数字；空串与非法输入返回空串", () => {
    expect(normalizeText("第 2 章：方法")).toBe("第 2 章：方法");
    expect(normalizeText("")).toBe("");
    expect(normalizeText(undefined as unknown as string)).toBe("");
  });
});

describe("hashText（intel 侧回归）", () => {
  it("规范化后相同的文本哈希相同，且输出裸 64 位小写 hex", () => {
    expect(hashText("  研究方法 ")).toBe(hashText("研究方法"));
    expect(hashText("A\u200b B")).toBe(hashText("A B"));
    expect(hashText("e\u0301")).toBe(hashText("\u00e9"));
    expect(hashText("abc")).toBe("ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad");
    expect(hashText("abc")).toMatch(/^[0-9a-f]{64}$/);
    expect(hashText("abc").startsWith("sha256:")).toBe(false);
  });

  it("内容不同则哈希不同；空文本与规范化后为空的内容哈希一致", () => {
    expect(hashText("研究方法")).not.toBe(hashText("研究方法论"));
    expect(hashText("   ")).toBe(hashText(""));
  });
});

describe("documentFingerprint（intel 侧回归，doc-fp-v1）", () => {
  const two = { paragraphCount: 2, firstText: "第一章 绪论", lastText: "本章 小结。" };

  it("相同输入得到相同指纹，输出 doc-fp-v1:<64hex>", () => {
    const fp = documentFingerprint(two);
    expect(fp).toBe(documentFingerprint({ ...two }));
    expect(fp).toMatch(/^doc-fp-v1:[0-9a-f]{64}$/);
    expect(fp).toBe("doc-fp-v1:d79d3c2b78ed976c77fd012ecd5ce256b96f94d07ef5a43b025cc7c1d08cd9c6");
  });

  it("空白变体与 NFC 变体不改变指纹", () => {
    expect(documentFingerprint({ ...two, firstText: "  第一章\u200b\t绪论  ", lastText: "本章\u3000小结。\r\n" })).toBe(documentFingerprint(two));
    expect(documentFingerprint({ paragraphCount: 1, firstText: "e\u0301", lastText: "e\u0301" })).toBe(
      documentFingerprint({ paragraphCount: 1, firstText: "\u00e9", lastText: "\u00e9" }),
    );
  });

  it("段落数、首段或末段变化都会改变指纹", () => {
    const fp = documentFingerprint(two);
    expect(documentFingerprint({ ...two, paragraphCount: 3 })).not.toBe(fp);
    expect(documentFingerprint({ ...two, firstText: "别的" })).not.toBe(fp);
    expect(documentFingerprint({ ...two, lastText: "别的" })).not.toBe(fp);
  });

  it("空文档向量；非法 paragraphCount 抛 RangeError", () => {
    expect(documentFingerprint({ paragraphCount: 0, firstText: "", lastText: "" })).toBe(
      "doc-fp-v1:035a1d6550f7017ff7d05c9f2b96fd894a286d518406813de07cde465908606b",
    );
    expect(() => documentFingerprint({ paragraphCount: -1, firstText: "", lastText: "" })).toThrow(RangeError);
    expect(() => documentFingerprint({ paragraphCount: 1.5, firstText: "", lastText: "" })).toThrow(RangeError);
  });
});
