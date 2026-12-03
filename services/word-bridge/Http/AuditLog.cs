using System.Text.Json;

namespace WordBridge.Http;

/// <summary>
/// 结构化审计日志（JSONL）。
///
/// 为什么单独封装：计划 9.2 要求"日志默认不记录正文，只记录节点 ID、哈希、工具名、耗时"。
/// 把"哪些字段能进日志"集中在一处，避免某个端点随手把文档文本写进日志。
/// </summary>
public sealed class AuditLog
{
    private readonly string _path;
    private readonly object _gate = new();
    private readonly ILogger<AuditLog> _logger;

    public AuditLog(ILogger<AuditLog> logger)
    {
        _logger = logger;
        var dir = System.IO.Path.Combine(Security.StateFiles.StateDirectory, "logs");
        Directory.CreateDirectory(dir);
        _path = System.IO.Path.Combine(dir, "word-bridge.jsonl");
    }

    /// <summary>日志文件路径。</summary>
    public string LogFilePath => _path;

    /// <summary>记录一次请求。</summary>
    public void Record(RequestAudit audit)
    {
        var line = JsonSerializer.Serialize(audit, AuditJsonContext.Default.RequestAudit);
        lock (_gate)
        {
            try
            {
                File.AppendAllText(_path, line + Environment.NewLine);
            }
            catch (IOException)
            {
                // 日志写失败不能影响业务响应
            }
        }

        // 用固定模板 + 参数化，而不是把整行 JSON 当模板：审计行里若出现 { }
        // 会被 Microsoft.Extensions.Logging 当作格式占位符，导致日志内容被截断或错位。
        _logger.LogInformation("audit {Method} {Route} {Status}", audit.Method, audit.Route, audit.Status);
    }
}

/// <summary>一次请求的审计记录。字段刻意不含文档正文。</summary>
public sealed record RequestAudit
{
    public string Ts { get; init; } = DateTimeOffset.Now.ToString("O");

    public string Module { get; init; } = "word-bridge";

    public string Method { get; init; } = string.Empty;

    public string Route { get; init; } = string.Empty;

    public int Status { get; init; }

    public double DurationMs { get; init; }

    /// <summary>目标文档标识（不是路径，避免泄露用户目录结构）。</summary>
    public string? DocumentId { get; init; }

    /// <summary>命令名，例如 doc.measure。</summary>
    public string? Command { get; init; }

    /// <summary>幂等键（调用方生成，不含业务内容）。</summary>
    public string? OperationKey { get; init; }

    /// <summary>错误码。</summary>
    public string? ErrorCode { get; init; }

    /// <summary>COM 调用是否超时（超时需协调，不代表失败）。</summary>
    public bool TimedOut { get; init; }

    /// <summary>STA 线程 ID，用于证明 COM 调用确实在 STA 上执行。</summary>
    public int StaThreadId { get; init; }

    /// <summary>是否命中幂等缓存（没有真正执行 COM）。</summary>
    public bool IdempotentHit { get; init; }
}

/// <summary>源生成的 JSON 序列化上下文，避免反射开销并支持裁剪。</summary>
[System.Text.Json.Serialization.JsonSerializable(typeof(RequestAudit))]
internal sealed partial class AuditJsonContext : System.Text.Json.Serialization.JsonSerializerContext
{
}
