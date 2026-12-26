using System.Net;
using System.Net.Sockets;
using Microsoft.Extensions.Logging;

namespace WordAgentHost.Tests;

/// <summary>
/// ServiceSupervisor 行为测试：真实 node 子进程 + 临时状态目录 + 回环 mock HTTP/HTTPS。
/// 覆盖 M4 审计 P0-2：bridge.port（而非 word-bridge.port）、缺失/过期/无效端口文件 → Degraded 且不重启、
/// 写出/更新后恢复并记录解析出的 URL、HTTP 失败计入阈值并触发重启、显式 LivenessOnly、自签 https /healthz。
/// </summary>
public sealed class ServiceSupervisorTests
{
    private static readonly string[] HoldArgs = { "-e", "setInterval(() => {}, 1000);" };

    private static ServiceSupervisor NewSupervisor(ServiceDefinition definition, CapturingLogger logger, TempDirectory temp) =>
        new(definition, logger, temp.Combine("logs"), job: null, stateDirectory: temp.Combine("state"));

    private static int GetFreePort()
    {
        var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        var port = ((IPEndPoint)listener.LocalEndpoint).Port;
        listener.Stop();
        return port;
    }

    [Fact]
    public async Task MissingBridgePortDegradesInsteadOfHealthyAndRecoversFromRealBridgePortFile()
    {
        using var temp = new TempDirectory();
        Directory.CreateDirectory(temp.Combine("state"));
        using var decoy = new MockHttpServer();
        using var bridgeMock = new MockHttpServer();
        // 干扰项：旧代码按 Name + ".port" 会读 word-bridge.port；它指向一个健康服务，但不应被采用。
        File.WriteAllText(temp.Combine("state", "word-bridge.port"), decoy.Port.ToString());
        var logger = new CapturingLogger();
        var definition = new ServiceDefinition
        {
            Name = "word-bridge",
            FileName = TestSupport.NodeExecutable,
            Arguments = HoldArgs,
            PortFileName = "bridge.port",
            FailureThreshold = 1, // 证明 Degraded 不会触发重启：若误判失败，1 次就会重启
            BaseBackoff = TimeSpan.FromMilliseconds(10),
            MaxBackoff = TimeSpan.FromMilliseconds(20),
            HealthTimeout = TimeSpan.FromSeconds(2),
        };
        await using var supervisor = NewSupervisor(definition, logger, temp);

        await supervisor.StartAsync(CancellationToken.None);
        var started = supervisor.Snapshot();
        Assert.Equal(ServiceState.Healthy, started.State);
        Assert.True(started.ProcessId is not null && TestSupport.IsProcessAlive(started.ProcessId), "node 子进程应已启动");

        await supervisor.TickAsync(CancellationToken.None);
        var degraded = supervisor.Snapshot();
        Assert.Equal(ServiceState.Degraded, degraded.State, "缺少 bridge.port 时必须为 Degraded，不能静默 Healthy；日志：" + logger.Dump());
        Assert.Equal(0, degraded.ConsecutiveFailures);
        Assert.Equal(0, degraded.RestartCount);
        Assert.True(degraded.ProcessId is not null && TestSupport.IsProcessAlive(degraded.ProcessId), "Degraded 不应终止仍在运行的进程");
        Assert.Contains("端口文件不存在", degraded.LastError);
        Assert.Contains("bridge.port", degraded.LastError);
        Assert.Equal(0, decoy.RequestTargets.Count);
        Assert.True(logger.Contains(LogLevel.Warning, "Degraded"), "降级必须写 Warning 日志：" + logger.Dump());
        Assert.True(logger.Contains(LogLevel.Warning, "bridge.port"), "告警应指出实际读取的端口文件：" + logger.Dump());

        // 再 Tick 一次：仍为 Degraded，且未重启。
        await supervisor.TickAsync(CancellationToken.None);
        Assert.Equal(ServiceState.Degraded, supervisor.Snapshot().State);
        Assert.Equal(0, supervisor.Snapshot().RestartCount);
        Assert.Equal(0, decoy.RequestTargets.Count);

        // Bridge 写出真实端口后：解析健康地址、写日志、恢复 Healthy。
        File.WriteAllText(temp.Combine("state", "bridge.port"), bridgeMock.Port.ToString());
        await supervisor.TickAsync(CancellationToken.None);
        var healthy = supervisor.Snapshot();
        var expectedUrl = $"http://127.0.0.1:{bridgeMock.Port}/health";
        Assert.Equal(ServiceState.Healthy, healthy.State, "写出 bridge.port 后应恢复 Healthy；日志：" + logger.Dump());
        Assert.Null(healthy.LastError);
        Assert.Equal(0, healthy.RestartCount);
        Assert.Equal(0, healthy.ConsecutiveFailures);
        Assert.True(bridgeMock.RequestTargets.Contains("/health"), "应实际探活 bridge /health，实际请求：" + string.Join(",", bridgeMock.RequestTargets));
        Assert.Equal(0, decoy.RequestTargets.Count);
        Assert.True(logger.Contains(LogLevel.Information, expectedUrl), "解析出的健康检查 URL 必须写日志：" + logger.Dump());
        Assert.True(logger.Contains(LogLevel.Information, "bridge.port"), "日志应说明端口来源：" + logger.Dump());
    }

    [Fact]
    public async Task StaleBridgePortFileFromPreviousRunIsNotTrustedUntilUpdated()
    {
        using var temp = new TempDirectory();
        Directory.CreateDirectory(temp.Combine("state"));
        using var oldMock = new MockHttpServer();
        using var newMock = new MockHttpServer();
        var portFile = temp.Combine("state", "bridge.port");
        // 上次运行残留的旧端口文件：内容有效且旧端口上恰好有健康服务。
        File.WriteAllText(portFile, oldMock.Port.ToString());
        await Task.Delay(60);
        var logger = new CapturingLogger();
        var definition = new ServiceDefinition
        {
            Name = "word-bridge",
            FileName = TestSupport.NodeExecutable,
            Arguments = HoldArgs,
            PortFileName = "bridge.port",
            FailureThreshold = 1,
            BaseBackoff = TimeSpan.FromMilliseconds(10),
            MaxBackoff = TimeSpan.FromMilliseconds(20),
            HealthTimeout = TimeSpan.FromSeconds(2),
        };
        await using var supervisor = NewSupervisor(definition, logger, temp);
        await supervisor.StartAsync(CancellationToken.None);

        await supervisor.TickAsync(CancellationToken.None);
        var stale = supervisor.Snapshot();
        Assert.Equal(ServiceState.Degraded, stale.State, "启动前就存在的旧端口文件不应被当成本次进程的端口；日志：" + logger.Dump());
        Assert.Contains("未更新", stale.LastError);
        Assert.Contains("bridge.port", stale.LastError);
        Assert.Equal(0, oldMock.RequestTargets.Count);
        Assert.Equal(0, stale.RestartCount);
        Assert.Equal(0, stale.ConsecutiveFailures);
        Assert.True(stale.ProcessId is not null && TestSupport.IsProcessAlive(stale.ProcessId));

        // 新 Bridge 写出新的随机端口 → 文件内容/mtime 变化 → 才能信任并探活新端口。
        File.WriteAllText(portFile, newMock.Port.ToString());
        await supervisor.TickAsync(CancellationToken.None);
        var healthy = supervisor.Snapshot();
        Assert.Equal(ServiceState.Healthy, healthy.State, "端口文件更新后应恢复 Healthy；日志：" + logger.Dump());
        Assert.True(newMock.RequestTargets.Contains("/health"));
        Assert.Equal(0, oldMock.RequestTargets.Count);
        Assert.Equal(0, healthy.RestartCount);
        Assert.True(logger.Contains(LogLevel.Information, $"http://127.0.0.1:{newMock.Port}/health"), logger.Dump());
    }

    [Fact]
    public async Task InvalidOrEmptyPortFileDegradesThenRecovers()
    {
        using var temp = new TempDirectory();
        Directory.CreateDirectory(temp.Combine("state"));
        using var bridgeMock = new MockHttpServer();
        var portFile = temp.Combine("state", "bridge.port");
        File.WriteAllText(portFile, "not-a-port");
        var logger = new CapturingLogger();
        var definition = new ServiceDefinition
        {
            Name = "word-bridge",
            FileName = TestSupport.NodeExecutable,
            Arguments = HoldArgs,
            PortFileName = "bridge.port",
            FailureThreshold = 1,
            BaseBackoff = TimeSpan.FromMilliseconds(10),
            MaxBackoff = TimeSpan.FromMilliseconds(20),
            HealthTimeout = TimeSpan.FromSeconds(2),
        };
        await using var supervisor = NewSupervisor(definition, logger, temp);
        await supervisor.StartAsync(CancellationToken.None);

        await supervisor.TickAsync(CancellationToken.None);
        var invalid = supervisor.Snapshot();
        Assert.Equal(ServiceState.Degraded, invalid.State);
        Assert.Contains("内容无效", invalid.LastError);
        Assert.Contains(portFile, invalid.LastError);
        Assert.Equal(0, invalid.RestartCount);

        foreach (var bad in new[] { "", "70000", "0", "12 34" })
        {
            File.WriteAllText(portFile, bad);
            await supervisor.TickAsync(CancellationToken.None);
            var degraded = supervisor.Snapshot();
            Assert.Equal(ServiceState.Degraded, degraded.State, $"bridge.port={bad.Replace("\r", "").Replace("\n", "")} 应保持 Degraded");
            Assert.Contains("内容无效", degraded.LastError);
            Assert.Equal(0, degraded.RestartCount);
            Assert.Equal(0, degraded.ConsecutiveFailures);
        }

        File.WriteAllText(portFile, bridgeMock.Port.ToString());
        await supervisor.TickAsync(CancellationToken.None);
        Assert.Equal(ServiceState.Healthy, supervisor.Snapshot().State, logger.Dump());
        Assert.True(bridgeMock.RequestTargets.Contains("/health"));
        Assert.True(supervisor.Snapshot().ProcessId is not null && TestSupport.IsProcessAlive(supervisor.Snapshot().ProcessId));
    }

    [Fact]
    public async Task HttpProbeFailuresCountTowardRestartAndRecoverWhenHealthy()
    {
        using var temp = new TempDirectory();
        using var mock = new MockHttpServer();
        var healthy = true;
        mock.SetStatus(_ => healthy ? 200 : 503);
        var logger = new CapturingLogger();
        var healthUrl = $"http://127.0.0.1:{mock.Port}/health";
        var definition = new ServiceDefinition
        {
            Name = "gateway",
            FileName = TestSupport.NodeExecutable,
            Arguments = HoldArgs,
            HealthUrl = healthUrl,
            FailureThreshold = 2,
            BaseBackoff = TimeSpan.FromMilliseconds(10),
            MaxBackoff = TimeSpan.FromMilliseconds(20),
            HealthTimeout = TimeSpan.FromSeconds(2),
        };
        await using var supervisor = NewSupervisor(definition, logger, temp);
        await supervisor.StartAsync(CancellationToken.None);
        var pid1 = supervisor.Snapshot().ProcessId;
        Assert.True(pid1 is not null);

        await supervisor.TickAsync(CancellationToken.None);
        Assert.Equal(ServiceState.Healthy, supervisor.Snapshot().State);
        Assert.True(mock.RequestTargets.Contains("/health"));
        Assert.True(logger.Contains(LogLevel.Information, healthUrl), "固定健康检查 URL 应写日志：" + logger.Dump());
        Assert.True(logger.Contains(LogLevel.Information, "固定地址"), logger.Dump());

        healthy = false;
        await supervisor.TickAsync(CancellationToken.None);
        var firstFailure = supervisor.Snapshot();
        Assert.Equal(ServiceState.Unhealthy, firstFailure.State);
        Assert.Equal(1, firstFailure.ConsecutiveFailures);
        Assert.Equal(0, firstFailure.RestartCount);
        Assert.Equal(pid1, firstFailure.ProcessId);
        Assert.Contains("503", firstFailure.LastError);
        Assert.Contains(healthUrl, firstFailure.LastError);
        Assert.True(TestSupport.IsProcessAlive(pid1), "未达阈值不应重启/杀进程");

        // 第二次失败达到阈值 → 重启（重新拉起的进程即使上游仍 503，StartAsync 后状态先为 Healthy，下一轮再判）。
        await supervisor.TickAsync(CancellationToken.None);
        var restarted = supervisor.Snapshot();
        Assert.Equal(1, restarted.RestartCount);
        Assert.Equal(0, restarted.ConsecutiveFailures);
        Assert.Equal(ServiceState.Healthy, restarted.State, $"重启后应为 Healthy；lastError={restarted.LastError}；日志：{logger.Dump()}");
        Assert.True(restarted.ProcessId is not null && restarted.ProcessId != pid1, "重启后应是新的子进程");
        Assert.True(TestSupport.IsProcessAlive(restarted.ProcessId));
        await TestSupport.WaitUntilAsync(() => !TestSupport.IsProcessAlive(pid1), 3000, "旧子进程应已被终止");
        Assert.True(logger.Contains(LogLevel.Warning, "第 1 次重启"), logger.Dump());
        Assert.True(logger.Contains(LogLevel.Warning, "健康检查返回 503"), logger.Dump());

        healthy = true;
        await supervisor.TickAsync(CancellationToken.None);
        var recovered = supervisor.Snapshot();
        Assert.Equal(ServiceState.Healthy, recovered.State);
        Assert.Equal(0, recovered.ConsecutiveFailures);
        Assert.Null(recovered.LastError);
        Assert.Equal(1, recovered.RestartCount);
    }

    [Fact]
    public async Task UnreachableStaticHealthUrlIsUnhealthyWithReadableErrorAndDoesNotRestartBeforeThreshold()
    {
        using var temp = new TempDirectory();
        var deadPort = GetFreePort();
        var logger = new CapturingLogger();
        var healthUrl = $"http://127.0.0.1:{deadPort}/health";
        var definition = new ServiceDefinition
        {
            Name = "gateway",
            FileName = TestSupport.NodeExecutable,
            Arguments = HoldArgs,
            HealthUrl = healthUrl,
            FailureThreshold = 3,
            // Windows 回环上连接未监听端口约 2s 才返回 ECONNREFUSED；超时设长一点才能覆盖"连接被拒"分支。
            HealthTimeout = TimeSpan.FromSeconds(6),
        };
        await using var supervisor = NewSupervisor(definition, logger, temp);
        await supervisor.StartAsync(CancellationToken.None);
        await supervisor.TickAsync(CancellationToken.None);
        var snapshot = supervisor.Snapshot();
        Assert.Equal(ServiceState.Unhealthy, snapshot.State);
        Assert.Equal(1, snapshot.ConsecutiveFailures);
        Assert.Equal(0, snapshot.RestartCount);
        Assert.Contains("健康检查异常", snapshot.LastError);
        Assert.Contains(healthUrl, snapshot.LastError);
        Assert.True(snapshot.ProcessId is not null && TestSupport.IsProcessAlive(snapshot.ProcessId));
    }

    [Fact]
    public async Task ExplicitLivenessOnlyStaysHealthyWithoutAnyPortFile()
    {
        using var temp = new TempDirectory();
        var logger = new CapturingLogger();
        var definition = new ServiceDefinition
        {
            Name = "custom-liveness",
            FileName = TestSupport.NodeExecutable,
            Arguments = HoldArgs,
            LivenessOnly = true,
            FailureThreshold = 1,
        };
        await using var supervisor = NewSupervisor(definition, logger, temp);
        await supervisor.StartAsync(CancellationToken.None);
        await supervisor.TickAsync(CancellationToken.None);
        var snapshot = supervisor.Snapshot();
        Assert.Equal(ServiceState.Healthy, snapshot.State, logger.Dump());
        Assert.Null(snapshot.LastError);
        Assert.Equal(0, snapshot.RestartCount);
        Assert.False(logger.Contains(LogLevel.Warning, "Degraded"), "显式 LivenessOnly 不应报降级：" + logger.Dump());
        Assert.True(logger.Contains(LogLevel.Information, "仅进程存活"), "启动日志必须如实说明只做存活检查：" + logger.Dump());
    }

    [Fact]
    public async Task DefaultPortFileNameUsesNamePlusPortForPdfAnalyzer()
    {
        using var temp = new TempDirectory();
        Directory.CreateDirectory(temp.Combine("state"));
        using var analyzerMock = new MockHttpServer();
        var logger = new CapturingLogger();
        var definition = new ServiceDefinition
        {
            Name = "pdf-analyzer",
            FileName = TestSupport.NodeExecutable,
            Arguments = HoldArgs,
            // 不显式设置 PortFileName / HealthUrl：按 Name + ".port" → pdf-analyzer.port
            FailureThreshold = 1,
            BaseBackoff = TimeSpan.FromMilliseconds(10),
            MaxBackoff = TimeSpan.FromMilliseconds(20),
            HealthTimeout = TimeSpan.FromSeconds(2),
        };
        await using var supervisor = NewSupervisor(definition, logger, temp);
        await supervisor.StartAsync(CancellationToken.None);

        await supervisor.TickAsync(CancellationToken.None);
        var degraded = supervisor.Snapshot();
        Assert.Equal(ServiceState.Degraded, degraded.State);
        Assert.Contains(temp.Combine("state", "pdf-analyzer.port"), degraded.LastError);
        Assert.Equal(0, degraded.RestartCount);

        File.WriteAllText(temp.Combine("state", "pdf-analyzer.port"), analyzerMock.Port.ToString());
        await supervisor.TickAsync(CancellationToken.None);
        var healthy = supervisor.Snapshot();
        Assert.Equal(ServiceState.Healthy, healthy.State, logger.Dump());
        Assert.True(analyzerMock.RequestTargets.Contains("/health"));
        Assert.True(logger.Contains(LogLevel.Information, $"http://127.0.0.1:{analyzerMock.Port}/health"), logger.Dump());
        Assert.True(logger.Contains(LogLevel.Information, "pdf-analyzer.port"), logger.Dump());
    }

    [Fact]
    public async Task ExitedProcessIsDetectedAsUnhealthyBeforeRestartThreshold()
    {
        using var temp = new TempDirectory();
        var logger = new CapturingLogger();
        var definition = new ServiceDefinition
        {
            Name = "short-lived",
            FileName = TestSupport.NodeExecutable,
            Arguments = new[] { "-e", "setTimeout(() => process.exit(3), 150);" },
            LivenessOnly = true,
            FailureThreshold = 3,
            BaseBackoff = TimeSpan.FromMilliseconds(10),
            MaxBackoff = TimeSpan.FromMilliseconds(20),
        };
        await using var supervisor = NewSupervisor(definition, logger, temp);
        await supervisor.StartAsync(CancellationToken.None);
        Assert.True(supervisor.Snapshot().ProcessId is not null);
        await TestSupport.WaitUntilAsync(() => supervisor.Snapshot().ProcessId is null, 5000, "短生命周期子进程应已退出");

        await supervisor.TickAsync(CancellationToken.None);
        var snapshot = supervisor.Snapshot();
        Assert.Equal(ServiceState.Unhealthy, snapshot.State);
        Assert.Equal(1, snapshot.ConsecutiveFailures);
        Assert.Equal(0, snapshot.RestartCount);
        Assert.Contains("进程已退出", snapshot.LastError);
        Assert.Null(snapshot.ProcessId);
    }

    [Fact]
    public async Task SelfSignedHttpsAddinHealthzNeedsExplicitLoopbackCertificateOptIn()
    {
        // 用真实的 installer/package/serve-addin.mjs + 开发 PFX 当 HTTPS 上游：
        // Windows 上 SChannel 不接受临时私钥，本机又无权限把测试证书写进用户密钥容器，
        // 因此不自己造 HTTPS 服务器；证书缺失时跳过（日志里如实说明），HTTPS 代理行为本身由
        // installer/package/serve-addin.test.mjs 覆盖。
        var repoRoot = FindRepoRoot();
        var devPfx = repoRoot is null ? null : Path.Combine(repoRoot, "certs", "localhost.pfx");
        if (repoRoot is null || devPfx is null || !File.Exists(devPfx))
        {
            Console.WriteLine("  SKIP  SelfSignedHttpsAddinHealthz...：certs\\localhost.pfx 不存在（先运行 tools/dev/New-DevCert.ps1）");
            return;
        }

        using var temp = new TempDirectory();
        var root = temp.Combine("addin-root");
        Directory.CreateDirectory(root);
        File.WriteAllText(Path.Combine(root, "index.html"), "<!doctype html><title>Word Agent</title>");
        var serveAddin = Path.Combine(repoRoot, "installer", "package", "serve-addin.mjs");
        var stateDir = temp.Combine("state");
        Directory.CreateDirectory(stateDir);
        var gatewayPort = GetFreePort();
        var pdfPort = GetFreePort();
        var port1 = GetFreePort();
        var port2 = GetFreePort();

        string[] ArgsFor(int port) => new[]
        {
            serveAddin,
            "--root", root,
            "--port", port.ToString(),
            "--pfx", devPfx,
            "--passphrase", "word-agent-dev",
            "--state-dir", stateDir,
            "--gateway-port", gatewayPort.ToString(),
            "--pdf-port", pdfPort.ToString(),
        };

        var logger = new CapturingLogger();
        var addin = new ServiceDefinition
        {
            Name = "addin",
            FileName = TestSupport.NodeExecutable,
            Arguments = ArgsFor(port1),
            HealthUrl = $"https://127.0.0.1:{port1}/healthz",
            AllowSelfSignedLoopbackCertificate = true,
            FailureThreshold = 3,
            HealthTimeout = TimeSpan.FromSeconds(5),
        };
        await using (var supervisor = NewSupervisor(addin, logger, temp))
        {
            await supervisor.StartAsync(CancellationToken.None);
            await WaitForPortOpenAsync(port1);
            await supervisor.TickAsync(CancellationToken.None);
            var snapshot = supervisor.Snapshot();
            Assert.Equal(ServiceState.Healthy, snapshot.State, "真实的 serve-addin HTTPS /healthz 应可探活（允许回环自签证书）：" + logger.Dump() + "；lastError=" + snapshot.LastError);
            Assert.Equal(0, snapshot.RestartCount);
            Assert.Equal(0, snapshot.ConsecutiveFailures);
        }

        // 放宽只对回环地址生效：非回环目标即便证书错误也必须拒绝（纯函数单测，不依赖本机是否信任开发证书）。
        Assert.True(ServiceSupervisor.IsTrustedHealthEndpoint(new Uri("https://127.0.0.1:3443/healthz"), System.Net.Security.SslPolicyErrors.RemoteCertificateChainErrors));
        Assert.True(ServiceSupervisor.IsTrustedHealthEndpoint(new Uri("https://localhost:3443/healthz"), System.Net.Security.SslPolicyErrors.RemoteCertificateNameMismatch));
        Assert.False(ServiceSupervisor.IsTrustedHealthEndpoint(new Uri("https://example.com/healthz"), System.Net.Security.SslPolicyErrors.RemoteCertificateChainErrors));
        Assert.False(ServiceSupervisor.IsTrustedHealthEndpoint(null, System.Net.Security.SslPolicyErrors.RemoteCertificateNotAvailable));
        Assert.True(ServiceSupervisor.IsTrustedHealthEndpoint(new Uri("https://example.com/healthz"), System.Net.Security.SslPolicyErrors.None));
    }

    private static string? FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        for (var i = 0; i < 8 && dir is not null; i++, dir = dir.Parent)
        {
            if (Directory.Exists(Path.Combine(dir.FullName, "services"))
                && File.Exists(Path.Combine(dir.FullName, "installer", "package", "serve-addin.mjs")))
            {
                return dir.FullName;
            }
        }

        return null;
    }

    private static async Task WaitForPortOpenAsync(int port, int timeoutMs = 5000)
    {
        var deadline = DateTime.UtcNow.AddMilliseconds(timeoutMs);
        while (DateTime.UtcNow < deadline)
        {
            try
            {
                using var client = new TcpClient();
                await client.ConnectAsync(IPAddress.Loopback, port).ConfigureAwait(false);
                return;
            }
            catch (SocketException)
            {
                await Task.Delay(50).ConfigureAwait(false);
            }
        }

        throw new AssertionException($"回环端口 {port} 在 {timeoutMs}ms 内未开始监听");
    }
}

