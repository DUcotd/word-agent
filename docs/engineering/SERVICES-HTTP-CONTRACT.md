# 本地服务 HTTP 契约

> 所有服务只监听 `127.0.0.1`，端口写入 `%LOCALAPPDATA%\WordAgent\<service>.port`，
> 鉴权 token 写入 `%LOCALAPPDATA%\WordAgent\<service>.token`（ACL 仅当前用户）。
> 所有响应为 JSON，字段名 **camelCase**，与 `packages/protocol/src/events.ts` 一致。
>
> 状态目录可能回退到 `WORDAGENT_STATE_DIR` 或 `%TEMP%\WordAgent`，以 `/health` 的 `stateDirectory` 为准。
> `/health` 的 `version` 字段是**产品版本**（0.2.0）；诊断/基准报告的 `schemaVersion`（1.0）与诊断探针 `probeVersion`（0.1.0）是各自独立的结构/探针版本，不随产品版本递增（见 [RELEASE-0.2.0.md](RELEASE-0.2.0.md)）。
> **段落索引入参约定（M4 起）**：`/doc/measure`、`/doc/format` 的 `paragraphIndex` / `paragraphIndexes` 是 **1-based**
> （Word `Paragraphs.Item(index)`，范围 `1..Count`）；任务窗格锚点 `p_N` 是 **0-based**。addin 客户端发请求时 `+1`，
> 读回 `/doc/measure`、`/doc/omath` 的 `paragraphIndex` 时 `-1`；`/doc/omath` 结果里的 `paragraphIndex` 同样是 1-based。

## 1. Word Bridge（.NET 10 LTS）

### 通用头

| 头 | 必填 | 说明 |
|---|---|---|
| `X-WAI-Token` | 是 | 与 token 文件内容一致 |
| `X-WAI-Timestamp` | 是 | Unix 毫秒，与服务器时间偏差 > 60s 拒绝 |
| `X-WAI-Nonce` | 是 | 随机串，5 分钟内不得重复（防重放） |
| `Origin` | 是 | 必须在白名单：`https://localhost:*`、`http://localhost:*`、`https://127.0.0.1:*` |

### GET /health → `BridgeHealth`

```json
{ "ok": true, "version": "0.2.0", "wordVersion": "16.0", "wordBuild": "16.0.20326.20318",
  "staThread": true, "uptimeMs": 12345, "documentCount": 2 }
```

### GET /sessions → `BridgeSessionInfo[]`

```json
[{ "documentId": "d_1a2b", "fullName": "C:\\docs\\thesis.docx", "saved": true, "readOnly": false,
   "windowHwnd": "0x00120A3C", "wordInstanceId": "w_7f3c", "paragraphCount": 842,
   "fingerprint": "doc-fp-v1:<64 位小写 hex>" }]
```

### POST /sessions/bind

请求：

```json
{ "method": "path" | "fingerprint" | "user-confirmed",
  "fullName": "C:\\docs\\thesis.docx",
  "fingerprint": "doc-fp-v1:<64 位小写 hex>",
  "documentId": "d_1a2b",
  "officeSessionId": "s_9f2a" }
```

响应 200：`{ "documentId": "...", "fullName": "...", "windowHwnd": "...", "paragraphCount": 842, "fingerprint": "doc-fp-v1:<64 位小写 hex>" }`
响应 409：`{ "code": "AmbiguousDocument", "message": "...", "detail": { "candidates": [ ... ] } }`
**无法唯一确定时必须 409，绝不写入。**

### POST /doc/measure

`paragraphIndexes` 为 **1-based** Word 段落索引（`1..Count`）。响应中的 `paragraphIndex` 原样回显 1-based；
addin 客户端映射回 `p_<paragraphIndex-1>`（0-based）。

```json
{ "documentId": "d_1a2b", "operationKey": "op_uuid", "paragraphIndexes": [12, 40, 77] }
```

响应：`{ "results": [{ "paragraphIndex": 12, "pageNumber": 3, "verticalPosition": 142.5, "horizontalPosition": 72.0, "visible": true }] }`

不可见范围（Range.Information 返回 -1）必须返回
`{ "visible": false, "error": { "code": "NotVisible", "message": "..." } }`，**不要**返回 pageNumber: -1。

### POST /doc/format

`paragraphFormat[].paragraphIndex` 为 **1-based** Word 段落索引（`1..Count`）；无 `paragraphFormat` 时只处理表格行。
addin 客户端对 layout 写入的每个 `p_N` 发送 `paragraphIndex = N + 1`。

```json
{ "documentId": "d_1a2b", "operationKey": "op_uuid", "dryRun": false,
  "expectedFingerprint": "doc-fp-v1:<64 位小写 hex>",
  "paragraphFormat": [{ "paragraphIndex": 12, "pageBreakBefore": true, "keepWithNext": true }],
  "tableRowFormat": [{ "tableIndex": 0, "rowIndex": 2, "allowBreakAcrossPages": false }] }
```

响应：`{ "ok": true, "applied": 3, "rejectedCount": 0, "changedNodes": ["p_12","t0r2"], "observedFingerprint": "doc-fp-v1:<64 位小写 hex>" }`

**字段别名**：`paragraphs` / `tableRows` 是历史写法，服务端仍接受（避免"字段名对不上"
变成用户眼里的"排版功能坏了"），但**两个别名同时出现时直接 400**——不替调用方猜用哪一份。
新代码一律用 `paragraphFormat` / `tableRowFormat`。

**ok 与 rejected 的语义**（调用方必须两个都看）：

| 场景 | ok | applied | rejected |
|---|---|---|---|
| 全部生效 | true | N | 空 |
| 文档只读 | false | 0 | `[{ "target": "document", ... }]` |
| 部分生效 | **false** | **>0** | 非空 |

"部分生效"是最危险的一种：它看起来成功了一半。只看 `applied` 会把它当成成功。

**版本校验**：带 `expectedFingerprint` 时，服务端在写入**之前**核对文档指纹；
不一致返回 409 `DocumentChanged`，调用方必须重新预览，不能直接重试。

**幂等登记在执行之前**：同一个 `operationKey` 在结果落盘前再次进入返回 409 `WordBusy`。
超时（`ComTimeout`）**不释放**登记——COM 可能仍在执行，放行重试等于让它写第二次。

### POST /doc/export-pdf

```json
{ "documentId": "d_1a2b", "operationKey": "op_uuid" }
```

响应：`{ "ok": true, "path": "C:\\Users\\...\\Temp\\wordagent\\export_xxx.pdf", "byteSize": 842133, "pageCount": 30 }`
**导出路径必须在临时目录内**，禁止任意路径写入。

### POST /doc/omath

```json
{ "documentId": "d_1a2b", "operationKey": "op_uuid" }
```

响应：`{ "equations": [{ "index": 0, "paragraphIndex": 55, "linearText": "E=mc^2", "type": "OMML" }] }`

`paragraphIndex` 为 **1-based**（与 `/doc/format`、`/doc/measure` 一致）；addin 读回时 `-1` 映射为 `p_N`。

### POST /doc/save-copy

```json
{ "documentId": "d_1a2b", "operationKey": "op_uuid" }
```

响应：`{ "ok": true, "path": "...", "byteSize": 123456, "documentPathUnchanged": true, "documentNameUnchanged": true }`

`documentPathUnchanged` / `documentNameUnchanged` 是 Phase 0 验证 SaveCopyAs 无副作用的关键证据，
必须真实读回 Document.FullName 前后对比，不能写死 true。

### 错误格式

```json
{ "code": "ComTimeout" | "WordBusy" | "DocumentNotFound" | "AmbiguousDocument" |
          "Unauthorized" | "InvalidRequest" | "Internal",
  "message": "人类可读", "detail": {} }
```

**COM 超时语义**：`ComTimeout` 表示客户端等待超时，**不代表 Word 没有执行**。
必须同时返回 `"requiresReconcile": true`，调用方进入 Unknown 状态协调，禁止自动重试。

## 2. PDF Analyzer（Python）

鉴权同 Bridge（token 文件 `pdf-analyzer.token`）。

### GET /health

```json
{ "ok": true, "version": "0.2.0", "pymupdfVersion": "1.28.6" }
```

### POST /analyze

```json
{ "path": "C:\\Temp\\wordagent\\export_xxx.pdf" }
```

响应：

```json
{ "ok": true, "pageCount": 30,
  "pages": [{
    "index": 1, "width": 595.3, "height": 841.9,
    "margins": { "top": 72.0, "right": 90.0, "bottom": 72.0, "left": 90.0 },
    "contentArea": { "x0": 90.0, "y0": 72.0, "x1": 505.3, "y1": 769.9 },
    "textBlocks": [{ "bbox": [90,72,505,300], "text": "..." }],
    "imageBlocks": [{ "bbox": [90,320,300,500] }],
    "drawingBlocks": [{ "bbox": [90,520,505,700] }],
    "header": { "bbox": [90,20,505,60], "text": "..." },
    "footer": { "bbox": [90,790,505,820], "text": "..." },
    "coverage": 0.82,
    "blankSpace": { "bottomGapPt": 12.5, "topGapPt": 0.0, "classification": "normal" | "paragraph-pagebreak" | "table-row-split" | "floating-object" | "section-break" | "style-inheritance" | "whitelisted", "reason": "..." }
  }]
}
```

### POST /diff

```json
{ "beforePath": "...", "afterPath": "..." }
```

响应：

```json
{ "ok": true, "pageCountBefore": 30, "pageCountAfter": 28,
  "changedPages": [{ "index": 5, "textBlockShifts": [{ "before": [90,72,505,300], "after": [90,72,505,340] }],
                     "blankHeightBefore": 120.0, "blankHeightAfter": 40.0, "objectMoves": [] }] }
```

## 3. Local Agent Gateway（Node）

见 `docs/engineering/INTERFACES.md` 第 6 节。健康检查：

```json
{ "ok": true, "version": "0.2.0", "uptimeMs": 1234, "providers": 2 }
```
