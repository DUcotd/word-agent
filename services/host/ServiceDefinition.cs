namespace WordAgentHost;

/// <summary>健康检查方式（由服务定义显式决定，不再靠"猜"端口文件名）。</summary>
public enum HealthCheckMode
{
    /// <summary>只按进程存活判定；仅在显式配置 <see cref="ServiceDefinition.LivenessOnly"/> 时使用。</summary>
    ProcessOnly,

    /// <summary>对固定 <see cref="ServiceDefinition.HealthUrl"/> 做 HTTP 探活。</summary>
    HttpUrl,

    /// <summary>从状态目录的端口文件读取端口，再对 http://127.0.0.1:&lt;port&gt;/health 做 HTTP 探活。</summary>
    PortFile,
}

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
    /// 固定健康检查 URL；设置后按 <see cref="HealthCheckMode.HttpUrl"/> 探活。
    /// null 时按 <see cref="PortFileName"/> 从状态目录读取端口（或显式 <see cref="LivenessOnly"/> 只查进程）。
    /// </summary>
    public string? HealthUrl { get; init; }

    /// <summary>
    /// 端口文件名（位于状态目录下），仅对端口文件探活方式生效；null 时默认 <c>Name + ".port"</c>。
    /// 必须与服务实际写出的文件名一致：Word Bridge 写的是 <c>bridge.port</c>（不是 <c>word-bridge.port</c>），
    /// PDF Analyzer 写的是 <c>pdf-analyzer.port</c>。
    /// </summary>
    public string? PortFileName { get; init; }

    /// <summary>
    /// 显式只做进程存活检查（不发起 HTTP 探活），适用于没有健康端点的服务。
    /// 注意：这与"端口文件缺失/过期"不同——后者会进入 <see cref="ServiceState.Degraded"/> 并持续告警，
    /// 不会被静默当成健康。
    /// </summary>
    public bool LivenessOnly { get; init; }

    /// <summary>
    /// 允许健康检查忽略 TLS 证书错误，仅用于探测本机自签证书的 https 加载项服务
    /// （https://127.0.0.1:&lt;port&gt;/healthz）。Supervisor 只对回环地址放宽校验。
    /// </summary>
    public bool AllowSelfSignedLoopbackCertificate { get; init; }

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

    /// <summary>实际生效的健康检查方式：显式 <see cref="LivenessOnly"/> → 固定 <see cref="HealthUrl"/> → 端口文件。</summary>
    public HealthCheckMode HealthCheckMode =>
        LivenessOnly ? HealthCheckMode.ProcessOnly
        : !string.IsNullOrWhiteSpace(HealthUrl) ? HealthCheckMode.HttpUrl
        : HealthCheckMode.PortFile;

    /// <summary>实际读取的端口文件名：显式 <see cref="PortFileName"/> 优先，否则 <c>Name + ".port"</c>。</summary>
    public string ResolvePortFileName() =>
        string.IsNullOrWhiteSpace(PortFileName) ? $"{Name}.port" : PortFileName.Trim();
}
