import { describe, expect, it } from "vitest";
import { DocumentContentGuard } from "./documentGuard.js";

const PARAGRAPH_A = "本文提出了一种基于稀疏注意力机制的文档检索方法，并在三个公开数据集上验证了有效性。";
const PARAGRAPH_B = "实验结果表明，该方法在召回率上优于现有基线模型，同时保持了较低的计算开销。";

describe("DocumentContentGuard", () => {
  it("未登记文本时只按键名判定", () => {
    const guard = new DocumentContentGuard();
    expect(guard.inspect({ query: "随便什么内容" }).leaked).toBe(false);
    expect(guard.inspect({ documentText: "任意" }).leaked).toBe(true);
  });

  it("登记文本后命中正文片段即判定泄漏", () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText(PARAGRAPH_A);
    const result = guard.inspect({ prompt: "请总结：" + PARAGRAPH_A });
    expect(result.leaked).toBe(true);
    expect(result.findings[0]?.reason).toBe("document-text");
  });

  it("只命中半句（小于片段长度）不算泄漏", () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText(PARAGRAPH_A);
    const result = guard.inspect({ prompt: "本文提出了一种" });
    expect(result.leaked).toBe(false);
  });

  it("短文本不会被登记（避免误命中）", () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText("因此");
    expect(guard.fragmentCount).toBe(0);
    expect(guard.inspect({ prompt: "因此" }).leaked).toBe(false);
  });

  it("多句文本切句后每句都是片段", () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText(PARAGRAPH_A + PARAGRAPH_B);
    expect(guard.fragmentCount).toBeGreaterThanOrEqual(3);
    expect(guard.inspect({ prompt: PARAGRAPH_B }).leaked).toBe(true);
  });

  it("嵌套对象与数组都被扫描，并给出路径", () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText(PARAGRAPH_A);
    const result = guard.inspect({ items: [{ text: PARAGRAPH_A }] });
    expect(result.leaked).toBe(true);
    expect(result.findings[0]?.path).toBe("args.items[0].text");
  });

  it("文档键名命中即使值为空也拒绝", () => {
    const guard = new DocumentContentGuard();
    const result = guard.inspect({ documentText: "" });
    expect(result.leaked).toBe(true);
    expect(result.findings[0]?.reason).toBe("document-key");
  });

  it("键名大小写不敏感", () => {
    const guard = new DocumentContentGuard();
    expect(guard.inspect({ DocumentText: "x" }).leaked).toBe(true);
    expect(guard.inspect({ FULLTEXT: "x" }).leaked).toBe(true);
  });

  it("clear 后不再命中", () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText(PARAGRAPH_A);
    guard.clear();
    expect(guard.fragmentCount).toBe(0);
    expect(guard.inspect({ prompt: PARAGRAPH_A }).leaked).toBe(false);
  });

  it("插入空格不能绕过检测（去掉全部空白后比较）", () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText(PARAGRAPH_A);
    const spaced = PARAGRAPH_A.split("").join(" ");
    expect(guard.inspect({ prompt: spaced }).leaked).toBe(true);
  });

  it("非字符串/数字/布尔值不参与扫描", () => {
    const guard = new DocumentContentGuard();
    expect(guard.inspect({ n: 42, b: true, nul: null }).leaked).toBe(false);
  });
});
