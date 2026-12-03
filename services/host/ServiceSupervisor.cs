using System.Diagnostics;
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
/// </summary>
public sealed class ServiceSupervisor : IAsyncDisposable
{
    private readonly ServiceDefinition _definition;
    private readonly ILogger _logger;
    private readonly string _logDirectory;
    private readonly HttpClient _http = new();
    private readonly SemaphoreSlim _gate = new(1, 1);

    private Process? _process;
    private string? _resolvedHealthUrl;
    private ServiceState _state = ServiceState.Stopped;
    private int _restartCount;
    private int _consecutiveFailures;
    private string? _lastError;
    private DateTimeOffset? _startedAt;
    private bool _disposed;

    public ServiceSupervisor(ServiceDefinition definition, ILogger logger, string logDirectory, ProcessJob? job = null)
    {
        _definition = definition;
        _logger = logger;
        _logDirectory = logDirectory;
        _job = job;
        _http.Timeout = definition.HealthTimeout;
    }

    /// <summary>Job Object：子进程随 Host 退出（防止强杀后留下孤儿）。</summary>
    private readonly ProcessJob? _job;

    /// <summary>服务定义。</summary>
    public ServiceDefinition Definition => _definition;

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
            var writer = new StreamWriter(logPath, append: true, Encoding.UTF8) { AutoFlush = true };

            var process = new Process { StartInfo = startInfo, EnableRaisingEvents = true };
            process.OutputDataReceived += (_, e) =>
            {
                if (e.Data is not null)
                {
                    writer.WriteLine($"{DateTimeOffset.Now:HH:mm:ss} [out] {e.Data}");
                }
            };
            process.ErrorDataReceived += (_, e) =>
            {
                if (e.Data is not null)
                {
                    writer.WriteLine($"{DateTimeOffset.Now:HH:mm:ss} [err] {e.Data}");
                }
            };
            process.Exited += (_, _) =>
            {
                // 子进程自行退出也要更新状态，否则监督器会一直以为它健康
                if (_state is ServiceState.Healthy or ServiceState.Unhealthy)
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
                "服务 {Name} 已启动（PID {Pid}），日志 {LogPath}",
                _definition.Name,
                process.Id,
                logPath);
        }
        catch (Exception ex)
        {
            _state = ServiceState.Unhealthy;
            _lastError = ex.Message;
            _logger.LogError(ex, "服务 {Name} 启动失败", _definition.Name);
        }
        finally
        {
            _gate.Release();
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
    /// </summary>
    public async Task TickAsync(CancellationToken cancellationToken)
    {
        if (_state == ServiceState.Failed)
        {
            return;
        }

        var healthy = await CheckHealthAsync(cancellationToken).ConfigureAwait(false);
        if (healthy)
        {
            _state = ServiceState.Healthy;
            _consecutiveFailures = 0;
            return;
        }

        _consecutiveFailures++;
        _state = ServiceState.Unhealthy;
        if (_consecutiveFailures < _definition.FailureThreshold)
        {
            return;
        }

        await RestartAsync(cancellationToken).ConfigureAwait(false);
    }

    /// <summary>健康检查：进程存活 + （可选）HTTP 探活。</summary>
    private async Task<bool> CheckHealthAsync(CancellationToken cancellationToken)
    {
        if (_process is null || _process.HasExited)
        {
            _lastError = _process is null ? "进程未启动" : $"进程已退出（ExitCode={SafeExitCode(_process)}）";
            return false;
        }

        var healthUrl = ResolveHealthUrl();
        if (string.IsNullOrWhiteSpace(healthUrl))
        {
            // 只做存活检查：进程活着就算健康
            return true;
        }

        try
        {
            using var response = await _http.GetAsync(healthUrl, cancellationToken).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                _lastError = $"健康检查返回 {(int)response.StatusCode}";
                return false;
            }

            return true;
        }
        catch (Exception ex)
        {
            _lastError = $"健康检查异常：{ex.GetType().Name}";
            return false;
        }
    }

    /// <summary>
    /// 解析健康检查 URL。
    /// 服务使用随机端口，端口号写在 &lt;service&gt;.port 文件里；这里优先读文件，
    /// 静态 HealthUrl 仅作为固定端口的覆盖手段。
    /// </summary>
    private string? ResolveHealthUrl()
    {
        if (!string.IsNullOrWhiteSpace(_definition.HealthUrl))
        {
            return _definition.HealthUrl;
        }

        if (_resolvedHealthUrl is not null)
        {
            return _resolvedHealthUrl;
        }

        var portFile = Path.Combine(ServiceCatalog.StateDirectory, $"{_definition.Name}.port");
        try
        {
            if (!File.Exists(portFile))
            {
                return null;
            }

            var text = File.ReadAllText(portFile).Trim();
            if (!int.TryParse(text, out var port) || port <= 0)
            {
                return null;
            }

            _resolvedHealthUrl = $"http://127.0.0.1:{port}/health";
            _logger.LogInformation(
                "服务 {Name} 健康检查地址解析为 {Url}（来自 {PortFile}）",
                _definition.Name,
                _resolvedHealthUrl,
                portFile);
            return _resolvedHealthUrl;
        }
        catch (Exception ex)
        {
            _logger.LogDebug(ex, "读取 {PortFile} 失败", portFile);
            return null;
        }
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
}
