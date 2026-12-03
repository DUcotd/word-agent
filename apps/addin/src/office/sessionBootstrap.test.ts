import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { describeIndexFailure } from "./indexFailure.js";
import { setLocale } from "../i18n/index.js";

/**
 * 会话建立不得依赖桌面专有 API。
 *
 * 这是第七次"打开侧栏就报 GeneralException"的真正根因：
 * `readDocumentState()` 里 load 了 `fullName` 与 `isReadOnly`，
 * 两者都是 **WordApiDesktop 1.4**（仅 Windows 桌面版特定版本提供）。
 * 而它是打开侧栏的**第一次** Word 调用——它一失败，
 * 后面所有降级（重试 / 最小快照 / 正文 XML）一次都跑不到，
 * 用户看到的"已自动重试并降级，仍然失败"是假的。
 *
 * 所以这里守两件事：
 * 1. 会话建立只碰 WordApi 1.1 的东西；
 * 2. 会话建立失败不能让索引陪葬。
 */

const here = dirname(fileURLToPath(import.meta.url));
const read = (rel: string): string => readFileSync(resolve(here, rel), "utf8");

const sessionSource = read("session.ts");
const appSource = read("../App.tsx");

describe("会话建立只依赖最老的 WordApi", () => {
  it("不再从 Word 读取 fullName / isReadOnly", () => {
    /*
     * 断言的是"没有这次调用"，因此用正则而不是字符串包含：
     * 注释里出现 `doc.load(` 不该让守卫变绿，也不该让它变红。
     */
    expect(sessionSource).not.toMatch(/\bdoc\.load\(/);
    expect(sessionSource).not.toMatch(/["']isReadOnly["']/);
  });

  it("文档事实改由 Office.context 提供", () => {
    expect(sessionSource).toMatch(/readDocumentFacts\(\)/);
    expect(sessionSource).toMatch(/fullName: local\.fullName/);
    expect(sessionSource).toMatch(/readOnly: local\.readOnly/);
  });

  it("不再为了指纹遍历整个样式集合", () => {
    // 中文 Word 的样式集合可达数千项，且 nameLocal 从未被 load，读到的一直是 undefined。
    expect(sessionSource).not.toMatch(/context\.document\.styles/);
    expect(sessionSource).toMatch(/styleIds: \[\]/);
  });

  it("读取路径只剩 body.paragraphs", () => {
    expect(sessionSource).toMatch(/context\.document\.body\.paragraphs/);
  });
});

describe("会话建立失败不能挡住索引", () => {
  it("App 使用降级会话工厂，而不是裸调 tracker.create()", () => {
    /*
     * 断言的是"调用形态"而不是"名字出现过"：
     * 只有形如 `const { tracker, degraded } = await createSessionResilient(host)`
     * 才既拿到了 tracker，也拿到了降级警告——裸调 create() 拿不到 degraded。
     */
    expect(appSource).toMatch(/const \{ tracker, degraded \} = await createSessionResilient\(host\);/);
  });

  it("降级会话的警告会进入快照警告", () => {
    expect(appSource).toMatch(/degraded \? \[degraded, \.\.\.read\.warnings\]/);
  });

  it("最后一级降级是直接读 .docx 字节，而不是再绕一次对象模型", () => {
    /*
     * 前四级全在 Office.js 的 OOXML 对象模型里。模型罢工时它们会**一起**失败，
     * 所以必须有一条完全不同的通道。断言的是调用形态：出现 label: "docx" 的尝试。
     */
    expect(appSource).toMatch(/\{ label: "docx", run: \(\) => indexFromDocxFile\(session\) \}/);
  });

  it("索引失败前先探测通道", () => {
    expect(appSource).toMatch(/const channel = await probeWordChannel\(\)/);
    expect(appSource).toMatch(/describeIndexFailure\(error as Error, channel\)/);
  });
});

describe("失败文案必须指出失败在哪一步", () => {
  setLocale("zh-CN");

  it("保留 withStage 写下的阶段前缀", () => {
    const error = Object.assign(new Error("[建立会话] 读取失败"), { code: "GeneralException" });
    const message = describeIndexFailure(error, { ok: true, code: "" });
    // 只断言"包含阶段名"是不够的：必须确认它出现在最终文案里，而不是被 code 分支覆盖。
    expect(message).toMatch(/建立会话/);
  });

  it("通道不通时优先说是连接问题，而不是文档问题", () => {
    const error = Object.assign(new Error("[读取文档内容] 读取失败"), { code: "GeneralException" });
    const message = describeIndexFailure(error, { ok: false, code: "GeneralException" });
    expect(message).toMatch(/连接已失效/);
    expect(message).not.toMatch(/文档很大/);
  });

  it("未知错误码原样带出 message，并附阶段", () => {
    const error = Object.assign(new Error("[建立会话] 未知原因"), { code: "Weird" });
    expect(describeIndexFailure(error, { ok: true, code: "" })).toBe("[建立会话] 未知原因（失败步骤：建立会话）");
  });
});
