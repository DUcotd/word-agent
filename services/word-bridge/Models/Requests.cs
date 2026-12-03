using System.Text.Json.Serialization;

namespace WordBridge.Models;

/// <summary>绑定方式。与 protocol 的 <c>ComDocumentBinding.bindingMethod</c> 一致。</summary>
[JsonConverter(typeof(JsonStringEnumConverter<BindMethod>))]
public enum BindMethod
{
    [JsonStringEnumMemberName("path")]
    Path,

    [JsonStringEnumMemberName("fingerprint")]
    Fingerprint,

    [JsonStringEnumMemberName("user-confirmed")]
    UserConfirmed,
}

/// <summary>
/// POST /sessions/bind 请求体。
/// 三种方式对应计划 4.9.2 的非侵入式绑定顺序：路径 → 指纹 → 用户确认。
/// </summary>
public sealed record BindRequest
{
    [JsonPropertyName("method")]
    public BindMethod Method { get; init; } = BindMethod.Path;

    /// <summary>method=path 时必填。</summary>
    [JsonPropertyName("fullName")]
    public string? FullName { get; init; }

    /// <summary>method=fingerprint 时必填。</summary>
    [JsonPropertyName("fingerprint")]
    public string? Fingerprint { get; init; }

    /// <summary>method=user-confirmed 时必填。</summary>
    [JsonPropertyName("documentId")]
    public string? DocumentId { get; init; }

    /// <summary>Office.js 侧会话 ID，仅用于审计与后续核对，不参与匹配。</summary>
    [JsonPropertyName("officeSessionId")]
    public string? OfficeSessionId { get; init; }
}

/// <summary>POST /sessions/bind 成功响应。</summary>
public sealed record BindResponse
{
    [JsonPropertyName("documentId")]
    public string DocumentId { get; init; } = string.Empty;

    [JsonPropertyName("fullName")]
    public string? FullName { get; init; }

    [JsonPropertyName("windowHwnd")]
    public string? WindowHwnd { get; init; }

    [JsonPropertyName("paragraphCount")]
    public int ParagraphCount { get; init; }

    [JsonPropertyName("fingerprint")]
    public string Fingerprint { get; init; } = string.Empty;

    /// <summary>实际采用的绑定方式，便于审计"这次绑定凭什么成功"。</summary>
    [JsonPropertyName("bindingMethod")]
    public string BindingMethod { get; init; } = string.Empty;
}

/// <summary>
/// 所有文档级命令的公共字段。
///
/// 为什么不是 abstract：System.Text.Json 无法实例化抽象类型，
/// 而 /doc/export-pdf、/doc/omath、/doc/save-copy 的请求体只有这两个字段，
/// 直接复用本类型作为反序列化目标，避免为每个端点重复定义空壳 DTO。
/// </summary>
public record DocumentCommandRequest
{
    /// <summary>目标文档标识（来自 /sessions 或 /sessions/bind）。</summary>
    [JsonPropertyName("documentId")]
    public string? DocumentId { get; init; }

    /// <summary>
    /// 幂等键。同一个 operationKey 重复提交必须返回首次结果，而不是再次执行（计划 4.7.3）。
    /// </summary>
    [JsonPropertyName("operationKey")]
    public string? OperationKey { get; init; }
}

/// <summary>POST /doc/measure 请求体。</summary>
public sealed record MeasureRequest : DocumentCommandRequest
{
    /// <summary>1 基段落索引列表。</summary>
    [JsonPropertyName("paragraphIndexes")]
    public List<int>? ParagraphIndexes { get; init; }
}

/// <summary>单段落的测量结果。不可见时 visible=false 且带 error，绝不返回 pageNumber=-1。</summary>
public sealed record MeasureResult
{
    [JsonPropertyName("paragraphIndex")]
    public int ParagraphIndex { get; init; }

    [JsonPropertyName("pageNumber")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public int? PageNumber { get; init; }

    [JsonPropertyName("verticalPosition")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public double? VerticalPosition { get; init; }

    [JsonPropertyName("horizontalPosition")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public double? HorizontalPosition { get; init; }

    [JsonPropertyName("visible")]
    public bool Visible { get; init; }

    [JsonPropertyName("error")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public MeasureError? Error { get; init; }
}

/// <summary>测量失败的具体原因。</summary>
public sealed record MeasureError
{
    [JsonPropertyName("code")]
    public string Code { get; init; } = BridgeErrorCodes.NotVisible;

    [JsonPropertyName("message")]
    public string Message { get; init; } = string.Empty;
}

/// <summary>POST /doc/measure 响应。</summary>
public sealed record MeasureResponse
{
    [JsonPropertyName("results")]
    public List<MeasureResult> Results { get; init; } = new();
}

/// <summary>段落格式修改项。</summary>
public sealed record ParagraphFormatChange
{
    [JsonPropertyName("paragraphIndex")]
    public int ParagraphIndex { get; init; }

    [JsonPropertyName("pageBreakBefore")]
    public bool? PageBreakBefore { get; init; }

    [JsonPropertyName("keepWithNext")]
    public bool? KeepWithNext { get; init; }

    [JsonPropertyName("keepTogether")]
    public bool? KeepTogether { get; init; }
}

/// <summary>表格行格式修改项。</summary>
public sealed record TableRowFormatChange
{
    [JsonPropertyName("tableIndex")]
    public int TableIndex { get; init; }

    [JsonPropertyName("rowIndex")]
    public int RowIndex { get; init; }

    /// <summary>false = 禁止跨页断行（对应 Row.AllowBreakAcrossPages）。</summary>
    [JsonPropertyName("allowBreakAcrossPages")]
    public bool? AllowBreakAcrossPages { get; init; }
}

/// <summary>POST /doc/format 请求体。</summary>
public sealed record FormatRequest : DocumentCommandRequest
{
    /// <summary>true 时只计算将修改什么，不写文档（Phase 0 诊断页需要）。</summary>
    [JsonPropertyName("dryRun")]
    public bool DryRun { get; init; }

    [JsonPropertyName("paragraphFormat")]
    public List<ParagraphFormatChange>? ParagraphFormat { get; init; }

    [JsonPropertyName("tableRowFormat")]
    public List<TableRowFormatChange>? TableRowFormat { get; init; }
}

/// <summary>POST /doc/format 响应。</summary>
public sealed record FormatResponse
{
    [JsonPropertyName("ok")]
    public bool Ok { get; init; }

    /// <summary>实际生效（dryRun 时为"将生效"）的修改项数。</summary>
    [JsonPropertyName("applied")]
    public int Applied { get; init; }

    /// <summary>受影响的节点标识，例如 "p_12"、"t0r2"。</summary>
    [JsonPropertyName("changedNodes")]
    public List<string> ChangedNodes { get; init; } = new();

    [JsonPropertyName("dryRun")]
    public bool DryRun { get; init; }

    /// <summary>被拒绝的条目及原因（越界索引、只读文档等），失败关闭而非静默跳过。</summary>
    [JsonPropertyName("rejected")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public List<RejectedChange>? Rejected { get; init; }
}

/// <summary>被拒绝的修改项。</summary>
public sealed record RejectedChange
{
    [JsonPropertyName("target")]
    public string Target { get; init; } = string.Empty;

    [JsonPropertyName("reason")]
    public string Reason { get; init; } = string.Empty;
}

/// <summary>POST /doc/export-pdf 响应。</summary>
public sealed record ExportPdfResponse
{
    [JsonPropertyName("ok")]
    public bool Ok { get; init; }

    /// <summary>导出文件绝对路径，保证位于临时目录内。</summary>
    [JsonPropertyName("path")]
    public string Path { get; init; } = string.Empty;

    [JsonPropertyName("byteSize")]
    public long ByteSize { get; init; }

    [JsonPropertyName("pageCount")]
    public int PageCount { get; init; }

    /// <summary>实际使用的导出格式（固定为 PDF）。</summary>
    [JsonPropertyName("format")]
    public string Format { get; init; } = "PDF";
}

/// <summary>一个原生公式。</summary>
public sealed record OMathInfo
{
    [JsonPropertyName("index")]
    public int Index { get; init; }

    /// <summary>公式所在段落索引（1 基）。</summary>
    [JsonPropertyName("paragraphIndex")]
    public int ParagraphIndex { get; init; }

    /// <summary>线性文本形式（Range.Text），可能为空字符串。</summary>
    [JsonPropertyName("linearText")]
    public string LinearText { get; init; } = string.Empty;

    /// <summary>公式类型标记。当前只区分 OMML 与未知。</summary>
    [JsonPropertyName("type")]
    public string Type { get; init; } = "OMML";
}

/// <summary>POST /doc/omath 响应。</summary>
public sealed record OMathResponse
{
    [JsonPropertyName("equations")]
    public List<OMathInfo> Equations { get; init; } = new();

    /// <summary>扫描范围（段落总数），便于调用方判断是否被截断。</summary>
    [JsonPropertyName("scannedParagraphs")]
    public int ScannedParagraphs { get; init; }

    [JsonPropertyName("truncated")]
    public bool Truncated { get; init; }
}

/// <summary>POST /doc/save-copy 响应。</summary>
public sealed record SaveCopyResponse
{
    [JsonPropertyName("ok")]
    public bool Ok { get; init; }

    [JsonPropertyName("path")]
    public string Path { get; init; } = string.Empty;

    [JsonPropertyName("byteSize")]
    public long ByteSize { get; init; }

    /// <summary>
    /// SaveCopyAs 前后 Document.FullName 是否保持不变。
    /// 这是 Phase 0 验证"无副作用备份"的关键证据，**必须真实读回比较**，不能写死 true。
    /// </summary>
    [JsonPropertyName("documentPathUnchanged")]
    public bool DocumentPathUnchanged { get; init; }

    /// <summary>SaveCopyAs 前后 Document.Name 是否保持不变。</summary>
    [JsonPropertyName("documentNameUnchanged")]
    public bool DocumentNameUnchanged { get; init; }

    /// <summary>无法比较（例如前后读取都失败）时的说明；正常为 null。</summary>
    [JsonPropertyName("comparisonNote")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? ComparisonNote { get; init; }

    /// <summary>前后 FullName 原值，供审计与差异定位（不含正文）。</summary>
    [JsonPropertyName("fullNameBefore")]
    public string? FullNameBefore { get; init; }

    [JsonPropertyName("fullNameAfter")]
    public string? FullNameAfter { get; init; }

    /// <summary>SaveCopyAs 前后 Document.Saved 是否保持不变（不应把文档标记为已保存）。</summary>
    [JsonPropertyName("savedFlagUnchanged")]
    public bool SavedFlagUnchanged { get; init; }
}

/// <summary>错误 detail 中返回的候选文档列表（409 AmbiguousDocument / 404 DocumentNotFound）。</summary>
public sealed record CandidateListDetail
{
    [JsonPropertyName("candidates")]
    public IReadOnlyList<BridgeSessionInfo> Candidates { get; init; } = Array.Empty<BridgeSessionInfo>();
}

/// <summary>ComTimeout 的 detail：说明客户端等待了多久。</summary>
public sealed record ComTimeoutDetail
{
    [JsonPropertyName("timeoutMs")]
    public double TimeoutMs { get; init; }

    /// <summary>STA 队列中仍在排队的请求数，用于判断 Word 是否卡死。</summary>
    [JsonPropertyName("pendingCount")]
    public int PendingCount { get; init; }
}

/// <summary>UndoRecord 分组撤销的请求体。</summary>
public sealed record UndoRecordRequest
{
    [JsonPropertyName("documentId")]
    public string? DocumentId { get; init; }

    [JsonPropertyName("operationKey")]
    public string? OperationKey { get; init; }

    /// <summary>自定义撤销记录名，显示在 Word 撤销下拉列表中。</summary>
    [JsonPropertyName("recordName")]
    public string? RecordName { get; init; }
}

/// <summary>UndoRecord 分组撤销响应。</summary>
public sealed record UndoRecordResponse
{
    [JsonPropertyName("ok")]
    public bool Ok { get; init; }

    [JsonPropertyName("recordName")]
    public string RecordName { get; init; } = string.Empty;

    /// <summary>是否成功开启自定义记录（Word 在保护视图/只读时会拒绝）。</summary>
    [JsonPropertyName("started")]
    public bool Started { get; init; }

    [JsonPropertyName("ended")]
    public bool Ended { get; init; }

    /// <summary>支持嵌套层数，便于排查"记录未关闭"。</summary>
    [JsonPropertyName("depth")]
    public int Depth { get; init; }
}
