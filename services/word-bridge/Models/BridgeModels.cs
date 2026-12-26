using System.Text.Json.Serialization;

namespace WordBridge.Models;

/// <summary>
/// 本地桥健康检查响应。
/// 字段与 <c>packages/protocol/src/events.ts</c> 的 <c>BridgeHealth</c> 逐字一致（camelCase）。
/// </summary>
public sealed record BridgeHealth
{
    /// <summary>服务是否可用。COM 不可用时仍为 true（服务本身健康），由 wordVersion 为 null 表达。</summary>
    [JsonPropertyName("ok")]
    public bool Ok { get; init; }

    /// <summary>Bridge 版本。</summary>
    [JsonPropertyName("version")]
    public string Version { get; init; } = "0.1.0";

    /// <summary>Word 主版本，例如 "16.0"；无运行实例时为 null。</summary>
    [JsonPropertyName("wordVersion")]
    public string? WordVersion { get; init; }

    /// <summary>Word 完整 Build，例如 "16.0.20326.20318"；无运行实例时为 null。</summary>
    [JsonPropertyName("wordBuild")]
    public string? WordBuild { get; init; }

    /// <summary>COM 宿主线程是否为 STA。恒为 true：所有 COM 调用都在专用 STA 线程上串行执行。</summary>
    [JsonPropertyName("staThread")]
    public bool StaThread { get; init; }

    /// <summary>进程启动至今的毫秒数。</summary>
    [JsonPropertyName("uptimeMs")]
    public long UptimeMs { get; init; }

    /// <summary>当前通过 ROT 枚举到的 Word 文档总数。</summary>
    [JsonPropertyName("documentCount")]
    public int DocumentCount { get; init; }
}

/// <summary>
/// 一个可绑定的 Word 文档会话。
/// 字段与 <c>packages/protocol/src/events.ts</c> 的 <c>BridgeSessionInfo</c> 逐字一致。
/// </summary>
public sealed record BridgeSessionInfo
{
    /// <summary>Bridge 分配的稳定文档标识（进程内稳定，Word 重启后失效）。</summary>
    [JsonPropertyName("documentId")]
    public string DocumentId { get; init; } = string.Empty;

    /// <summary>文档完整路径；未保存文档为 null（Word 返回的 "文档1" 之类不是路径）。</summary>
    [JsonPropertyName("fullName")]
    public string? FullName { get; init; }

    /// <summary>文档是否已保存（Document.Saved）。</summary>
    [JsonPropertyName("saved")]
    public bool Saved { get; init; }

    /// <summary>文档是否只读（Document.ReadOnly）。</summary>
    [JsonPropertyName("readOnly")]
    public bool ReadOnly { get; init; }

    /// <summary>窗口句柄，十六进制字符串（例如 "0x00120A3C"）。</summary>
    [JsonPropertyName("windowHwnd")]
    public string? WindowHwnd { get; init; }

    /// <summary>Word 实例标识（进程级），用于区分多个 Word 实例。</summary>
    [JsonPropertyName("wordInstanceId")]
    public string WordInstanceId { get; init; } = string.Empty;

    /// <summary>段落数。</summary>
    [JsonPropertyName("paragraphCount")]
    public int ParagraphCount { get; init; }

    /// <summary>规范文档指纹（"doc-fp-v1:..."，见 docs/engineering/FINGERPRINT-CONTRACT.md）：由段落数、首段文本哈希、末段文本哈希决定，不含样式集合。采集失败为 "doc-fp-v1:unavailable"。</summary>
    [JsonPropertyName("fingerprint")]
    public string Fingerprint { get; init; } = string.Empty;
}

/// <summary>错误码。与 protocol 的 <c>BridgeErrorCode</c> 一致。</summary>
public static class BridgeErrorCodes
{
    public const string Unauthorized = "Unauthorized";
    public const string AmbiguousDocument = "AmbiguousDocument";
    public const string DocumentNotFound = "DocumentNotFound";
    public const string ComTimeout = "ComTimeout";
    public const string WordBusy = "WordBusy";
    public const string InvalidRequest = "InvalidRequest";

    /// <summary>文档在预览之后发生了变化：按旧下标写入会改错地方，必须重新预览。</summary>
    public const string DocumentChanged = "DocumentChanged";
    public const string Internal = "Internal";
    public const string NotVisible = "NotVisible";
}

/// <summary>
/// 统一错误响应体。
/// <c>requiresReconcile</c> 只在 <c>ComTimeout</c> 时为 true：表示"客户端等待超时，
/// 不代表 Word 没有执行"，调用方必须进入 Unknown 协调，禁止自动重试（计划 4.7.3）。
/// </summary>
public sealed record BridgeError
{
    [JsonPropertyName("code")]
    public string Code { get; init; } = BridgeErrorCodes.Internal;

    [JsonPropertyName("message")]
    public string Message { get; init; } = string.Empty;

    [JsonPropertyName("detail")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public object? Detail { get; init; }

    /// <summary>true 表示结果未知、需要协调；仅在 ComTimeout 时出现。</summary>
    [JsonPropertyName("requiresReconcile")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool RequiresReconcile { get; init; }
}
