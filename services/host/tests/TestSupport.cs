using System.Net;
using System.Net.Sockets;
using System.Text;
using Microsoft.Extensions.Logging;

namespace WordAgentHost.Tests;

/// <summary>一次性临时目录：测试结束自动删除。</summary>
internal sealed class TempDirectory : IDisposable
{
    public string Path { get; }

    public TempDirectory(string prefix = "wa-host-test-")
    {
        Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), prefix + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Path);
    }

    public string Combine(params string[] parts) =>
        System.IO.Path.Combine(new[] { Path }.Concat(parts).ToArray());

    /// <summary>在临时目录下写入文件（自动建父目录），返回绝对路径。</summary>
    public string Write(string relativePath, string content = "")
    {
        var full = System.IO.Path.Combine(Path, relativePath.Replace('/', System.IO.Path.DirectorySeparatorChar));
        Directory.CreateDirectory(System.IO.Path.GetDirectoryName(full)!);
        File.WriteAllText(full, content, new UTF8Encoding(false));
        return full;
    }

    public void Dispose()
    {
        for (var attempt = 0; attempt < 3; attempt++)
        {
            try
            {
                if (Directory.Exists(Path))
                {
                    Directory.Delete(Path, recursive: true);
                }

                return;
            }
            catch
            {
                Thread.Sleep(100);
            }
        }
    }
}

/// <summary>把日志收集到内存，供断言检查"解析出的 URL / 降级告警"是否真的写出。</summary>
internal sealed class CapturingLogger : ILogger
{
    private readonly object _sync = new();
    private readonly List<(LogLevel Level, string Message)> _entries = new();

    public IReadOnlyList<(LogLevel Level, string Message)> Entries
    {
        get
        {
            lock (_sync)
            {
                return _entries.ToArray();
            }
        }
    }

    public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;

    public bool IsEnabled(LogLevel logLevel) => true;

    public void Log<TState>(
        LogLevel logLevel,
        EventId eventId,
        TState state,
        Exception? exception,
        Func<TState, Exception?, string> formatter)
    {
        var message = formatter(state, exception);
        lock (_sync)
        {
            _entries.Add((logLevel, message));
        }
    }

    public bool Contains(LogLevel level, string fragment) =>
        Entries.Any(e => e.Level == level && e.Message.Contains(fragment, StringComparison.Ordinal));

    public string Dump() => string.Join(Environment.NewLine, Entries.Select(e => $"[{e.Level}] {e.Message}"));
}

/// <summary>最小 HTTP mock 上游：只回答 /health 状态码，可运行时切换健康/不健康。</summary>
internal sealed class MockHttpServer : IDisposable
{
    private readonly TcpListener _listener;
    private readonly CancellationTokenSource _cts = new();
    private readonly Task _acceptLoop;
    private readonly object _sync = new();
    private readonly List<string> _targets = new();
    private Func<string, int> _statusForTarget;

    public int Port { get; }

    public MockHttpServer(Func<string, int>? statusForTarget = null)
    {
        _statusForTarget = statusForTarget ?? (_ => 200);
        _listener = new TcpListener(IPAddress.Loopback, 0);
        _listener.Start();
        Port = ((IPEndPoint)_listener.LocalEndpoint).Port;
        _acceptLoop = Task.Run(AcceptLoopAsync);
    }

    public IReadOnlyList<string> RequestTargets
    {
        get
        {
            lock (_sync)
            {
                return _targets.ToArray();
            }
        }
    }

    public void SetHealthy(bool healthy) => SetStatus(_ => healthy ? 200 : 503);

    public void SetStatus(Func<string, int> statusForTarget)
    {
        lock (_sync)
        {
            _statusForTarget = statusForTarget;
        }
    }

    private async Task AcceptLoopAsync()
    {
        while (!_cts.IsCancellationRequested)
        {
            TcpClient client;
            try
            {
                client = await _listener.AcceptTcpClientAsync(_cts.Token).ConfigureAwait(false);
            }
            catch
            {
                break;
            }

            _ = Task.Run(() => HandleAsync(client));
        }
    }

    private async Task HandleAsync(TcpClient client)
    {
        try
        {
            using (client)
            {
                client.NoDelay = true;
                var stream = client.GetStream();
                var request = await ReadRequestHeadAsync(stream, _cts.Token).ConfigureAwait(false);
                if (request is null)
                {
                    return;
                }

                var target = ExtractTarget(request);
                int status;
                lock (_sync)
                {
                    _targets.Add(target);
                    status = _statusForTarget(target);
                }

                await WriteResponseAsync(stream, status, _cts.Token).ConfigureAwait(false);
            }
        }
        catch
        {
            // 测试关闭/客户端中断时忽略
        }
    }

    internal static async Task<string?> ReadRequestHeadAsync(Stream stream, CancellationToken cancellationToken)
    {
        var buffer = new byte[4096];
        var collected = new StringBuilder();
        while (!collected.ToString().Contains("\r\n\r\n", StringComparison.Ordinal))
        {
            var read = await stream.ReadAsync(buffer.AsMemory(0, buffer.Length), cancellationToken).ConfigureAwait(false);
            if (read <= 0)
            {
                return null;
            }

            collected.Append(Encoding.ASCII.GetString(buffer, 0, read));
            if (collected.Length > 64 * 1024)
            {
                return null;
            }
        }

        return collected.ToString();
    }

    internal static string ExtractTarget(string requestHead)
    {
        var firstLine = requestHead.Split("\r\n", 2, StringSplitOptions.None)[0];
        var parts = firstLine.Split(' ');
        return parts.Length >= 2 ? parts[1] : "/";
    }

    internal static async Task WriteResponseAsync(Stream stream, int status, CancellationToken cancellationToken)
    {
        var reason = status switch
        {
            200 => "OK",
            404 => "Not Found",
            503 => "Service Unavailable",
            _ => "Status",
        };
        var body = "{\"ok\":" + (status == 200 ? "true" : "false") + "}";
        var response = $"HTTP/1.1 {status} {reason}\r\nContent-Type: application/json\r\nContent-Length: {Encoding.UTF8.GetByteCount(body)}\r\nConnection: close\r\n\r\n{body}";
        var bytes = Encoding.UTF8.GetBytes(response);
        await stream.WriteAsync(bytes.AsMemory(0, bytes.Length), cancellationToken).ConfigureAwait(false);
        await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
    }

    public void Dispose()
    {
        _cts.Cancel();
        try
        {
            _listener.Stop();
        }
        catch
        {
            // ignore
        }

        try
        {
            _acceptLoop.Wait(1000);
        }
        catch
        {
            // ignore
        }

        _cts.Dispose();
    }
}

internal static class TestSupport
{
    /// <summary>在 PATH 上解析可执行文件（测试只用 node）。</summary>
    public static string ResolveOnPath(string fileName)
    {
        var path = Environment.GetEnvironmentVariable("PATH") ?? string.Empty;
        foreach (var directory in path.Split(System.IO.Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            try
            {
                var candidate = System.IO.Path.Combine(directory.Trim('"'), fileName);
                if (File.Exists(candidate))
                {
                    return candidate;
                }
            }
            catch (ArgumentException)
            {
                // ignore
            }
        }

        return fileName;
    }

    public static string NodeExecutable => ResolveOnPath("node.exe");

    public static bool IsProcessAlive(int? pid)
    {
        if (pid is null)
        {
            return false;
        }

        try
        {
            using var process = System.Diagnostics.Process.GetProcessById(pid.Value);
            return !process.HasExited;
        }
        catch (ArgumentException)
        {
            return false;
        }
    }

    public static async Task WaitUntilAsync(Func<bool> condition, int timeoutMs = 3000, string? message = null)
    {
        var deadline = DateTime.UtcNow.AddMilliseconds(timeoutMs);
        while (DateTime.UtcNow < deadline)
        {
            if (condition())
            {
                return;
            }

            await Task.Delay(25).ConfigureAwait(false);
        }

        if (!condition())
        {
            throw new AssertionException(message ?? $"等待条件在 {timeoutMs}ms 内未满足");
        }
    }

    public static async Task KillIfAliveAsync(int? pid)
    {
        if (pid is null)
        {
            return;
        }

        try
        {
            using var process = System.Diagnostics.Process.GetProcessById(pid.Value);
            if (!process.HasExited)
            {
                process.Kill(entireProcessTree: true);
                await process.WaitForExitAsync().ConfigureAwait(false);
            }
        }
        catch
        {
            // ignore
        }
    }
}
