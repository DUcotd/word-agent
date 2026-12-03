namespace WordAgentHost;

/// <summary>受管子进程的声明式定义。</summary>
/// <remarks>
/// 为什么用声明式而不是硬编码启动逻辑：新增服务（例如后续的渲染服务）只需增加一条定义，
/// 监控、重启、日志收集逻辑全部复用，避免每加一个服务就改一遍守护代码。
/// </remarks>
public sealed record ServiceDefinition
{
    /// <summary>服务标识，用于日志与状态查询。</summary>
    public required string Name { get; init; }

    /// <summary>可执行文件路径（绝对路径或可从 PATH 解析）。</summary>
    public required string FileName { get; init; }

    /// <summary>命令行参数。</summary>
    public IReadOnlyList<string> Arguments { get; init; } = Array.Empty<string>();

    /// <summary>工作目录；null 表示继承宿主目录。</summary>
    public string? WorkingDirectory { get; init; }

    /// <summary>额外环境变量。</summary>
    public IReadOnlyDictionary<string, string> Environment { get; init; } =
        new Dictionary<string, string>();

    /// <summary>
    /// 健康检查 URL；null 表示只做进程存活检查。
    /// </summary>
    public string? HealthUrl { get; init; }

    /// <summary>健康检查超时。</summary>
    public TimeSpan HealthTimeout { get; init; } = TimeSpan.FromSeconds(5);

    /// <summary>连续失败多少次后重启。</summary>
    public int FailureThreshold { get; init; } = 3;

    /// <summary>重启退避基数，实际间隔按 2^n 递增并封顶 <see cref="MaxBackoff"/>。</summary>
    public TimeSpan BaseBackoff { get; init; } = TimeSpan.FromSeconds(2);

    /// <summary>退避上限。</summary>
    public TimeSpan MaxBackoff { get; init; } = TimeSpan.FromSeconds(60);

    /// <summary>是否默认启用（可通过命令行 --only 覆盖）。</summary>
    public bool EnabledByDefault { get; init; } = true;
}
