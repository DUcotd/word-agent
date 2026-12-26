# 文档指纹契约 doc-fp-v1

> 状态：M1 契约冻结。本文是 addin（Office.js/TS）与 word-bridge（COM/C#）共用的唯一规范。
> 共享测试向量：[`packages/protocol/vectors/doc-fp-v1.json`](../../packages/protocol/vectors/doc-fp-v1.json)。
> 任何算法改动都必须升级版本号并新增向量；旧版本号不得复用。

## 为什么存在

写入前校验必须回答一个问题：**审批计划时看到的文档，和现在要写入的文档，是不是同一份？**
任务窗格用 Office.js 计算指纹，COM 桥用 Word COM 计算指纹；两边必须得到**逐字符相同**的字符串，
否则 Bridge 的写前核对（`expectedFingerprint`）会把合法写入误判为 `DocumentChanged` 并拒绝。

历史上有三套互不兼容的算法（addin `\u0001` 拼接 + `sha256:` 内层、COM `\|` 拼接 + 裸 hex、intel 带 `wai-fingerprint-v1\|` 前缀），
本契约取代它们；旧实现与旧测试一并删除，不再保留兼容分支。

## 1. 文本规范化 `normalizeText(text)`

输入按以下顺序处理（TS 与 C# 必须逐步一致）：

1. 非字符串、`null` 或空串 → 空串。
2. Unicode NFC 归一化（TS `normalize("NFC")`；C# `Normalize(NormalizationForm.FormC)`）。
3. 删除所有零宽 / BOM 字符：`U+200B`–`U+200F`、`U+2060`、`U+FEFF`。
4. 把连续的下列字符折叠成一个 ASCII 空格 `U+0020`：
   - `U+0007`（Word 表格单元格标记 BEL）
   - `U+0009`–`U+000D`（TAB / LF / VT / FF / CR）
   - `U+0020`、`U+0085`、`U+00A0`、`U+1680`
   - `U+2000`–`U+200A`、`U+2028`、`U+2029`、`U+202F`、`U+205F`、`U+3000`
5. 删除首尾的 ASCII 空格（`U+0020`）。

等价正则（TS）：

```ts
const ZERO_WIDTH = /[\u200B-\u200F\u2060\uFEFF]/g;
const WHITESPACE = /[\u0007\u0009-\u000D\u0020\u0085\u00A0\u1680\u2000-\u200A\u2028\u2029\u202F\u205F\u3000]+/g;
text.normalize("NFC").replace(ZERO_WIDTH, "").replace(WHITESPACE, " ").replace(/^ +| +$/g, "");
```

## 2. 文本哈希 `hashText(text)`

`hashText(text)` = 对 `normalizeText(text)` 的 UTF-8 字节做 SHA-256，输出 **64 位小写十六进制**（不带前缀）。
TS 对孤立代理项按 `U+FFFD` 编码；C# `Encoding.UTF8` 使用默认替换回退，行为一致。

## 3. 文档指纹 `documentFingerprint({ paragraphCount, firstText, lastText })`

输入：

- `paragraphCount`：非负整数。Word 主文档段落数（Office.js `body.paragraphs.items.length` / COM `Document.Paragraphs.Count`）。
- `firstText`：第 1 段的原文（未规范化；空文档传 `""`）。
- `lastText`：最后一段的原文；`paragraphCount === 0` 时传 `""`。

步骤：

1. `firstDigest = hashText(firstText)`，`lastDigest = hashText(lastText)`。
2. 构造 payload（UTF-8，行尾固定为 LF `U+000A`，末尾也有一个 LF）：

```
doc-fp-v1\n<paragraphCount的十进制，无前导零>\n<firstDigest>\n<lastDigest>\n
```

3. 输出：`"doc-fp-v1:" + sha256Hex(payload)`（`sha256Hex` 为小写 hex，不规范化 payload）。

**v1 不包含样式集合**：Office.js 侧读取样式名既慢又易与 COM `NameLocal` 不一致；
样式变化通常伴随可见文本或段落数变化，未覆盖的盲区（仅样式变化）作为已知限制记录在案。
指纹是“文档身份/粗粒度变更”信号，不替代逐操作读回验证。

失败标记：采集失败时不得编造指纹；Bridge 返回 `doc-fp-v1:unavailable`，addin 占位会话使用 `doc-fp-v1:pending`。

## 4. 测试向量与对拍

- 固定向量：`packages/protocol/vectors/doc-fp-v1.json`，包含规范化、文本哈希、指纹三组。
  - TS：`packages/protocol/src/fingerprint.test.ts` 读取并逐条断言。
  - C#：`services/word-bridge/tests/DocumentFingerprintVectorTests.cs` 读取同一文件逐条断言。
- 真机对拍：在真实 Word 中打开文档并在任务窗格运行诊断页，诊断报告会给出
  `文档指纹跨端对拍` 探针：任务窗格会话指纹与 Bridge `/doc/sessions` 返回的指纹必须完全一致。
- 未完成真机对拍前，M1 只能标“代码完成/待对拍”，不得标“已验证”。

## 5. 消费者

| 运行时 | 实现位置 | 用途 |
|---|---|---|
| TS 共享 | `packages/protocol/src/fingerprint.ts` | addin 会话 `OfficeDocumentSession` 的 `documentHash/baseVersion/expectedCurrentVersion/observedVersion`；intel snapshot `meta.hash` |
| C# COM 桥 | `services/word-bridge/Com/DocumentResolver.cs` | `BridgeSessionInfo.Fingerprint`、写前 `expectedFingerprint` 核对、`FingerprintCommand` |
| 读取方 | `apps/addin/src/office/session.ts`、`apps/addin/src/ui/EditPlanCard.tsx` → `BridgeClient.format` | 计划审批时的版本即指纹；COM 写入前比对 |
