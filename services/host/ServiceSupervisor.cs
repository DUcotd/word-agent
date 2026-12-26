using System.Diagnostics;
using System.Globalization;
using System.Net.Security;
using System.Text;
using Microsoft.Extensions.Logging;

namespace WordAgentHost;

/// <summary>服务运行状态。</summary>
public enum ServiceState
{
    /// <summary>未启动。</summary>
    Stopped,

    /// <summary>正在启动。</summary>
    Starting,

    /// <summary>运行且健康。</summary>
    Healthy,

    /// <summary>
    /// 进程存活，但无法完成 HTTP 健康判定（例如端口文件缺失/仍是旧值/内容无效）。
    /// 不会触发重启（进程可能只是还没写出端口文件），但会记录告警与 LastError，绝不静默当成健康。
    /// </summary>
    Degraded,

    /// <summary>进程在跑但健康检查失败。</summary>
    Unhealthy,

    /// <summary>正在重启。</summary>
    Restarting,

    /// <summary>已放弃（超过重启上限）。</summary>
    Failed,
}

/// <summary>单个服务的运行时快照。</summary>
public sealed record ServiceStatus
{
    public required string Name { get; init; }

    public required ServiceState State { get; init; }

    public int? ProcessId { get; init; }

    public int RestartCount { get; init; }

    public int ConsecutiveFailures { get; init; }

    public string? LastError { get; init; }

    public DateTimeOffset? StartedAt { get; init; }
}

/// <summary>
/// 单个服务的监督器：启动、健康检查、失败重启、日志收集。
///
/// 健康判定规则（与 M4 审计 P0-2 对应）：
///   1. 进程存活是前提；
///   2. 固定 HealthUrl 的服务（gateway / addin）直接 HTTP 探活；
///   3. 随机端口服务（word-bridge / pdf-analyzer）必须按定义里显式声明的端口文件名
///      （bridge.port / pdf-analyzer.port）读取端口，再 GET http://127.0.0.1:&lt;port&gt;/health；
///   4. 端口文件缺失、不可读、内容无效，或自本进程启动后从未更新（上次运行残留）时，
///      状态置为 <see cref="ServiceState.Degraded"/> 并告警，不触发重启，也不当作健康；
///   5. 只有显式 LivenessOnly 的定义才只按进程存活判定，启动时日志会如实说明。
/// </summary>
public sealed class ServiceSupervisor : IAsyncDisposable
{
    /// <summary>降级告警的最小重复间隔，避免 10s 一轮的检查把日志刷满。</summary>
    private static readonly TimeSpan DegradedWarningInterval = TimeSpan.FromSeconds(60);

    private readonly ServiceDefinition _definition;
    private readonly ILogger _logger;
    private readonly string _logDirectory;
    private readonly string _stateDirectory;
    private readonly HttpClient _http;
    private readonly SemaphoreSlim _gate = new(1, 1);
    private readonly ProcessJob? _job;
    private readonly object _logSync = new();

    private Process? _process;
    private StreamWriter? _logWriter;
    private string? _resolvedHealthUrl;
    private PortFileSnapshot? _portFileBaseline;
    private DateTimeOffset? _lastDegradedWarningAt;
    private string? _lastDegradedDetail;
    private ServiceState _state = ServiceState.Stopped;
    private int _restartCount;
    private int _consecutiveFailures;
    private string? _lastError;
    private DateTimeOffset? _startedAt;
    private bool _disposed;

    public ServiceSupervisor(
        ServiceDefinition definition,
        ILogger logger,
        string logDirectory,
        ProcessJob? job = null,
        string? stateDirectory = null)
    {
        _definition = definition;
        _logger = logger;
        _logDirectory = logDirectory;
        _stateDirectory = stateDirectory ?? ServiceCatalog.StateDirectory;
        _job = job;
        // 健康检查目标永远是本机回环地址：显式禁用系统/环境代理。
        // 否则机器上配置了 HTTP(S)_PROXY 或系统代理时，对 127.0.0.1 的探活会被送进代理，
        // 表现为莫名超时 → 健康服务被误判 Unhealthy 并被反复重启。
        var handler = new HttpClientHandler { UseProxy = false };
        if (definition.AllowSelfSignedLoopbackCertificate)
        {
            // 仅用于探测本机自签证书的 https 加载项服务：只对回环地址放宽证书校验，
            // 其它任何主机仍走标准 TLS 校验。
            handler.ServerCertificateCustomValidationCallback = (request, _, _, errors) =>
                IsTrustedHealthEndpoint(request.RequestUri, errors);
        }

        _http = new HttpClient(handler) { Timeout = definition.HealthTimeout };
    }

    /// <summary>服务定义。</summary>
    public ServiceDefinition Definition => _definition;

    /// <summary>
    /// 健康检查的 TLS 校验策略：证书正常通过时接受；否则只在目标 URI 是本机回环地址时放宽
    /// （用于自签证书的 https://127.0.0.1:&lt;AddinPort&gt;/healthz）。任何非回环目标仍必须通过标准校验。
    /// </summary>
    internal static bool IsTrustedHealthEndpoint(Uri? requestUri, SslPolicyErrors errors) =>
        errors == SslPolicyErrors.None || (requestUri?.IsLoopback ?? false);

    /// <summary>当前状态快照。</summary>
    public ServiceStatus Snapshot() => new()
    {
        Name = _definition.Name,
        State = _state,
        ProcessId = _process?.HasExited == false ? _process.Id : null,
        RestartCount = _restartCount,
        ConsecutiveFailures = _consecutiveFailures,
        LastError = _lastError,
        StartedAt = _startedAt,
    };

    /// <summary>启动子进程。已运行则忽略。</summary>
    public async Task StartAsync(CancellationToken cancellationToken)
    {
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            if (_process is { HasExited: false })
            {
                return;
            }

            _state = ServiceState.Starting;
            var startInfo = new ProcessStartInfo
            {
                FileName = _definition.FileName,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                WorkingDirectory = _definition.WorkingDirectory ?? Environment.CurrentDirectory,
            };
            foreach (var argument in _definition.Arguments)
            {
                startInfo.ArgumentList.Add(argument);
            }

            foreach (var pair in _definition.Environment)
            {
                startInfo.Environment[pair.Key] = pair.Value;
            }

            Directory.CreateDirectory(_logDirectory);
            var logPath = Path.Combine(_logDirectory, $"{_definition.Name}.log");
            // 重启前先释放上一个子进程的日志文件句柄：Windows 上 StreamWriter 不 Dispose 会一直占着
            // <service>.log，第二次 new StreamWriter(..., append: true) 直接抛"文件正被另一进程使用"，
            // 导致任何一次自动重启都失败。这里统一由 CloseLogWriter 管理句柄生命周期。
            CloseLogWriter();
            var writer = new StreamWriter(logPath, append: true, Encoding.UTF8) { AutoFlush = true };
            lock (_logSync)
            {
                _logWriter = writer;
            }

            // 记录启动前的端口文件状态：只有内容/修改时间相对启动前发生变化的端口文件才可信。
            // 否则会把上一次运行残留的端口当成新进程的端口去探活（旧端口上恰好有别的服务时
            // 甚至会被误判为健康）。
            _resolvedHealthUrl = null;
            _portFileBaseline = _definition.HealthCheckMode == HealthCheckMode.PortFile
                ? PortFileSnapshot.Capture(ResolvePortFilePath())
                : null;
            _lastDegradedWarningAt = null;
            _lastDegradedDetail = null;

            var process = new Process { StartInfo = startInfo, EnableRaisingEvents = true };
            process.OutputDataReceived += (_, e) => WriteServiceLog(writer, "out", e.Data);
            process.ErrorDataReceived += (_, e) => WriteServiceLog(writer, "err", e.Data);
            process.Exited += (_, _) =>
            {
                // 只有仍是"当前子进程"的退出才更新状态：重启时旧进程的 Exited 事件可能晚于
                // 新进程启动才到达（Kill 后事件在线程池上异步派发），若不判断会把刚拉起的新进程
                // 误标成 Unhealthy / 覆盖 LastError。
                if (!ReferenceEquals(_process, process))
                {
                    return;
                }

                // 子进程自行退出也要更新状态，否则监督器会一直以为它健康
                if (_state is ServiceState.Healthy or ServiceState.Unhealthy or ServiceState.Degraded)
                {
                    _state = ServiceState.Unhealthy;
                    _lastError = $"进程已退出（ExitCode={SafeExitCode(process)}）";
                }
            };

            process.Start();
            process.BeginOutputReadLine();
            process.BeginErrorReadLine();

            // 必须在进程启动后立刻加入 Job：早于它 spawn 出自己的子进程
            _job?.TryAssign(process, _logger);

            _process = process;
            _startedAt = DateTimeOffset.UtcNow;
            _state = ServiceState.Healthy;
            _consecutiveFailures = 0;
            _lastError = null;

            _logger.LogInformation(
                "服务 {Name} 已启动（PID {Pid}），日志 {LogPath}；健康检查：{Health}",
                _definition.Name,
                process.Id,
                logPath,
                DescribeConfiguredHealth());
        }
        catch (Exception ex)
        {
            CloseLogWriter();
            _state = ServiceState.Unhealthy;
            _lastError = ex.Message;
            _logger.LogError(ex, "服务 {Name} 启动失败", _definition.Name);
        }
        finally
        {
            _gate.Release();
        }
    }

    /// <summary>把子进程的一行输出追加到 &lt;service&gt;.log；写句柄已关闭（重启/停止）时直接丢弃。</summary>
    private void WriteServiceLog(StreamWriter writer, string channel, string? data)
    {
        if (data is null)
        {
            return;
        }

        lock (_logSync)
        {
            if (!ReferenceEquals(_logWriter, writer))
            {
                return;
            }

            try
            {
                writer.WriteLine($"{DateTimeOffset.Now:HH:mm:ss} [{channel}] {data}");
            }
            catch (ObjectDisposedException)
            {
                // 子进程退出后的迟到输出：句柄已关闭，忽略。
            }
            catch (IOException)
            {
                // 磁盘/文件被占用等：日志失败不能影响监督。
            }
        }
    }

    /// <summary>关闭当前子进程日志文件句柄（幂等）。重启/停止时必须调用，否则 Windows 上无法重新打开日志文件。</summary>
    private void CloseLogWriter()
    {
        lock (_logSync)
        {
            var writer = _logWriter;
            _logWriter = null;
            if (writer is null)
            {
                return;
            }

            try
            {
                writer.Flush();
                writer.Dispose();
            }
            catch (ObjectDisposedException)
            {
                // 已关闭
            }
            catch (IOException)
            {
                // 忽略关闭失败
            }
        }
    }

    private static int? SafeExitCode(Process process)
    {
        try
        {
            return process.ExitCode;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// 执行一次健康检查；不健康时按阈值重启。
    /// 端口文件缺失/过期属于 <see cref="ServiceState.Degraded"/>：只告警，不累计失败、不重启。
    /// </summary>
    public async Task TickAsync(CancellationToken cancellationToken)
    {
        if (_state == ServiceState.Failed)
        {
            return;
        }

        var probe = await ProbeHealthAsync(cancellationToken).ConfigureAwait(false);

        if (probe.Outcome == ServiceState.Healthy)
        {
            if (_state == ServiceState.Degraded)
            {
                _logger.LogInformation("服务 {Name} 健康检查已恢复（HTTP 探活成功）", _definition.Name);
            }

            _state = ServiceState.Healthy;
            _consecutiveFailures = 0;
            _lastError = null;
            _lastDegradedDetail = null;
            _lastDegradedWarningAt = null;
            return;
        }

        if (probe.Outcome == ServiceState.Degraded)
        {
            _state = ServiceState.Degraded;
            _lastError = probe.Detail;
            LogDegraded(probe.Detail);
            return;
        }

        _consecutiveFailures++;
        _state = ServiceState.Unhealthy;
        _lastError = probe.Detail;
        if (_consecutiveFailures < _definition.FailureThreshold)
        {
            return;
        }

        await RestartAsync(cancellationToken).ConfigureAwait(false);
    }

    /// <summary>一次健康探测的结果：Healthy / Degraded（进程活着但无法判定）/ Unhealthy（计入重启阈值）。</summary>
    private readonly record struct HealthProbe(ServiceState Outcome, string? Detail)
    {
        public static HealthProbe Healthy => new(ServiceState.Healthy, null);

        public static HealthProbe Degraded(string detail) => new(ServiceState.Degraded, detail);

        public static HealthProbe Unhealthy(string detail) => new(ServiceState.Unhealthy, detail);
    }

    /// <summary>健康检查：进程存活 + （可选）HTTP 探活。</summary>
    private async Task<HealthProbe> ProbeHealthAsync(CancellationToken cancellationToken)
    {
        if (_process is null || _process.HasExited)
        {
            _lastError = _process is null ? "进程未启动" : $"进程已退出（ExitCode={SafeExitCode(_process)}）";
            return HealthProbe.Unhealthy(_lastError);
        }

        var mode = _definition.HealthCheckMode;
        if (mode == HealthCheckMode.ProcessOnly)
        {
            // 显式配置的仅存活检查：启动日志已如实说明"健康检查：仅进程存活"。
            return HealthProbe.Healthy;
        }

        string? healthUrl;
        if (mode == HealthCheckMode.HttpUrl)
        {
            healthUrl = _definition.HealthUrl!.Trim();
            if (_resolvedHealthUrl is null)
            {
                _resolvedHealthUrl = healthUrl;
                _logger.LogInformation(
                    "服务 {Name} 健康检查地址解析为 {Url}（固定地址）",
                    _definition.Name,
                    healthUrl);
            }
        }
        else
        {
            healthUrl = ResolvePortFileHealthUrl(out var degradedDetail);
            if (healthUrl is null)
            {
                return HealthProbe.Degraded(degradedDetail ?? "端口文件不可用，无法进行 HTTP 健康检查");
            }
        }

        try
        {
            using var response = await _http
                .GetAsync(healthUrl, HttpCompletionOption.ResponseHeadersRead, cancellationToken)
                .ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                return HealthProbe.Unhealthy($"健康检查返回 {(int)response.StatusCode}（{healthUrl}）");
            }

            return HealthProbe.Healthy;
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            return HealthProbe.Unhealthy(
                $"健康检查超时（{_definition.HealthTimeout.TotalSeconds.ToString("0.#", CultureInfo.InvariantCulture)}s）：{healthUrl}");
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            // 把内层原因（如 TLS 握手失败、连接被拒）一并写进 LastError，便于诊断而不只是"异常"。
            var detail = ex.Message;
            var inner = ex.InnerException;
            for (var depth = 0; inner is not null && depth < 3; depth++, inner = inner.InnerException)
            {
                if (!detail.Contains(inner.Message, StringComparison.Ordinal))
                {
                    detail += " → " + inner.Message;
                }
            }

            return HealthProbe.Unhealthy($"健康检查异常：{ex.GetType().Name}（{healthUrl}）：{detail}");
        }
    }

    /// <summary>状态目录下实际要读取的端口文件完整路径。</summary>
    private string ResolvePortFilePath() => Path.Combine(_stateDirectory, _definition.ResolvePortFileName());

    /// <summary>
    /// 解析端口文件健康检查 URL。
    /// 服务使用随机端口，端口号写在定义声明的端口文件里（word-bridge → bridge.port，
    /// pdf-analyzer → pdf-analyzer.port）。解析成功后缓存 URL 并记录日志；重启后重新解析。
    /// 失败时通过 <paramref name="degradedDetail"/> 返回可读原因，由调用方置为 Degraded。
    /// </summary>
    private string? ResolvePortFileHealthUrl(out string? degradedDetail)
    {
        degradedDetail = null;
        if (_resolvedHealthUrl is not null)
        {
            return _resolvedHealthUrl;
        }

        var portFile = ResolvePortFilePath();
        if (!File.Exists(portFile))
        {
            degradedDetail = $"端口文件不存在：{portFile}（等待 {_definition.Name} 写出；当前只确认进程存活，不触发重启）";
            return null;
        }

        string text;
        DateTime lastWriteUtc;
        try
        {
            lastWriteUtc = File.GetLastWriteTimeUtc(portFile);
            text = ReadPortFileText(portFile).Trim();
        }
        catch (Exception ex)
        {
            degradedDetail = $"端口文件不可读：{portFile}（{ex.GetType().Name}: {ex.Message}）";
            return null;
        }

        if (!int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var port) || port < 1 || port > 65535)
        {
            degradedDetail = $"端口文件内容无效：{portFile}（{DescribePortText(text)}）";
            return null;
        }

        var baseline = _portFileBaseline;
        if (baseline is { Exists: true } && baseline.Text == text && baseline.LastWriteUtc == lastWriteUtc)
        {
            degradedDetail = $"端口文件自本进程启动后未更新（可能仍是上次运行残留）：{portFile}（内容 {port}）";
            return null;
        }

        var url = $"http://127.0.0.1:{port}/health";
        _resolvedHealthUrl = url;
        _logger.LogInformation(
            "服务 {Name} 健康检查地址解析为 {Url}（来自 {PortFile}，端口 {Port}）",
            _definition.Name,
            url,
            portFile,
            port);
        return url;
    }

    private static string ReadPortFileText(string path)
    {
        // 允许服务端同时写入/替换：端口文件是纯文本小数，读一次即可。
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        return reader.ReadToEnd();
    }

    private static string DescribePortText(string text)
    {
        if (text.Length == 0)
        {
            return "空内容";
        }

        var preview = text.Length <= 24 ? text : text[..24] + "…";
        preview = preview.Replace('\r', ' ').Replace('\n', ' ');
        return $"\"{preview}\"";
    }

    private void LogDegraded(string? detail)
    {
        var now = DateTimeOffset.UtcNow;
        var changed = !string.Equals(_lastDegradedDetail, detail, StringComparison.Ordinal);
        var due = _lastDegradedWarningAt is null || now - _lastDegradedWarningAt >= DegradedWarningInterval;
        if (!changed && !due)
        {
            return;
        }

        _logger.LogWarning(
            "服务 {Name} 降级（Degraded）：{Reason}。进程仍在运行，本轮不做 HTTP 健康判定、不触发重启；请检查端口文件或状态目录。",
            _definition.Name,
            detail ?? "未知原因");
        _lastDegradedWarningAt = now;
        _lastDegradedDetail = detail;
    }

    /// <summary>启动日志里如实说明该服务的健康检查方式。</summary>
    private string DescribeConfiguredHealth()
    {
        return _definition.HealthCheckMode switch
        {
            HealthCheckMode.HttpUrl => $"HTTP {_definition.HealthUrl}",
            HealthCheckMode.PortFile => $"端口文件 {ResolvePortFilePath()} → http://127.0.0.1:<port>/health",
            _ => "仅进程存活（未配置 HTTP 探活）",
        };
    }

    /// <summary>重启服务，按指数退避，超过上限后标记失败。</summary>
    private async Task RestartAsync(CancellationToken cancellationToken)
    {
        _state = ServiceState.Restarting;
        _restartCount++;

        // 指数退避：连续失败的服务不应该被高频重启拖垮整机
        var backoff = TimeSpan.FromMilliseconds(
            Math.Min(
                _definition.MaxBackoff.TotalMilliseconds,
                _definition.BaseBackoff.TotalMilliseconds * Math.Pow(2, Math.Min(_restartCount - 1, 10))));

        _logger.LogWarning(
            "服务 {Name} 连续失败 {Failures} 次，第 {Restart} 次重启，退避 {Backoff}ms；原因：{Reason}",
            _definition.Name,
            _consecutiveFailures,
            _restartCount,
            backoff.TotalMilliseconds,
            _lastError ?? "未知");

        try
        {
            await Task.Delay(backoff, cancellationToken).ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            return;
        }

        await StopInternalAsync().ConfigureAwait(false);
        _consecutiveFailures = 0;
        _resolvedHealthUrl = null; // 端口文件可能已变化，重启后重新解析
        await StartAsync(cancellationToken).ConfigureAwait(false);

        if (_restartCount >= 10 && _state != ServiceState.Healthy)
        {
            _state = ServiceState.Failed;
            _logger.LogError("服务 {Name} 重启次数达到上限，放弃自动重启", _definition.Name);
        }
    }

    /// <summary>停止子进程（含整棵进程树）。</summary>
    public async Task StopAsync()
    {
        await _gate.WaitAsync().ConfigureAwait(false);
        try
        {
            await StopInternalAsync().ConfigureAwait(false);
            _state = ServiceState.Stopped;
        }
        finally
        {
            _gate.Release();
        }
    }

    private Task StopInternalAsync()
    {
        var process = _process;
        _process = null;
        if (process is null)
        {
            CloseLogWriter();
            return Task.CompletedTask;
        }

        try
        {
            if (!process.HasExited)
            {
                // Kill(entireProcessTree) 保证 node/python 的子进程不会变成孤儿
                process.Kill(entireProcessTree: true);
                process.WaitForExit(5000);
            }
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "停止服务 {Name} 时出错", _definition.Name);
        }
        finally
        {
            process.Dispose();
            // 释放日志文件句柄，下一次 StartAsync 才能以追加方式重新打开 <service>.log。
            CloseLogWriter();
        }

        return Task.CompletedTask;
    }

    public async ValueTask DisposeAsync()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        await StopAsync().ConfigureAwait(false);
        _http.Dispose();
        _gate.Dispose();
    }

    /// <summary>进程启动前端口文件的快照，用于识别"上次运行残留"的旧端口文件。</summary>
    private sealed record PortFileSnapshot(bool Exists, DateTime LastWriteUtc, string Text)
    {
        public static PortFileSnapshot Capture(string path)
        {
            try
            {
                if (!File.Exists(path))
                {
                    return new PortFileSnapshot(false, default, string.Empty);
                }

                return new PortFileSnapshot(true, File.GetLastWriteTimeUtc(path), ReadPortFileText(path).Trim());
            }
            catch
            {
                // 读不到就按"启动前不存在"处理：启动后若能读到仍会正常解析，不影响恢复。
                return new PortFileSnapshot(false, default, string.Empty);
            }
        }
    }
}
