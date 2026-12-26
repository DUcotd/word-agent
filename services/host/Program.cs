using Microsoft.Extensions.Logging;
using WordAgentHost;

// ---------------------------------------------------------------------------
// WordAgentHost：后台服务守护进程（Phase 0 最小可运行版本）。
//
// 能力：单实例互斥、子进程托管、健康检查、自动重启（指数退避）、日志收集、开机自启开关。
// 安装布局下还会托管 addin 静态+反向代理 HTTPS 服务（node tools\serve-addin.mjs），
// 并默认启用 gateway。健康检查按服务定义显式选择固定 URL / 端口文件 / 仅存活，
// 端口文件缺失或过期时状态为 Degraded 并持续告警，不会静默当作健康。
// 托盘 UI 属于 Phase 6；--tray 当前只是"不打印逐行状态"的控制台模式，
// 这一点在 README 中如实标注，避免被误认为已实现托盘。
// ---------------------------------------------------------------------------

var options = HostOptions.Parse(args);

using var loggerFactory = LoggerFactory.Create(builder =>
{
    builder.AddSimpleConsole(console =>
    {
        console.SingleLine = true;
        console.TimestampFormat = "HH:mm:ss ";
    });
    builder.SetMinimumLevel(LogLevel.Information);
});
var logger = loggerFactory.CreateLogger("WordAgentHost");

using var singleInstance = new SingleInstance();
if (!singleInstance.TryAcquire())
{
    logger.LogWarning("已有 WordAgentHost 实例在运行，本次启动退出（单实例互斥）");
    return 2;
}

Directory.CreateDirectory(ServiceCatalog.LogDirectory);

// ---- 自启开关（用户显式要求时才改注册表）----
if (options.Autostart is { } wanted)
{
    var ok = Autostart.Set(wanted);
    logger.LogInformation(
        "开机自启设置为 {Wanted}：{Result}（当前值 {Current}）",
        wanted,
        ok ? "成功" : "失败",
        Autostart.IsEnabled());
}

if (options.CheckOnly)
{
    logger.LogInformation("== 环境自检（--check）==");
    logger.LogInformation("仓库根目录：{Repo}", ServiceCatalog.RepoRoot);
    logger.LogInformation("状态目录：{State}", ServiceCatalog.StateDirectory);
    logger.LogInformation("日志目录：{Logs}", ServiceCatalog.LogDirectory);
    logger.LogInformation("开机自启：{Autostart}", Autostart.IsEnabled());
    logger.LogInformation("自启命令：{Command}", Autostart.ReadCommand() ?? "(未设置)");

    var definitions = ServiceCatalog.Create(out var checkNotes);
    foreach (var note in checkNotes)
    {
        logger.LogWarning("服务目录提示：{Note}", note);
    }

    if (definitions.Count == 0)
    {
        logger.LogWarning("未发现任何可托管服务；请先构建 services/word-bridge 并确认 Python 路径");
    }

    foreach (var definition in definitions)
    {
        var health = definition.HealthCheckMode switch
        {
            HealthCheckMode.HttpUrl => $"HTTP {definition.HealthUrl}",
            HealthCheckMode.PortFile => $"端口文件 {Path.Combine(ServiceCatalog.StateDirectory, definition.ResolvePortFileName())} → http://127.0.0.1:<port>/health",
            _ => "仅进程存活（显式配置）",
        };
        logger.LogInformation(
            "服务 {Name}：{File} {Args}（默认启用 {Enabled}；健康检查：{Health}）",
            definition.Name,
            definition.FileName,
            string.Join(' ', definition.Arguments),
            definition.EnabledByDefault ? "是" : "否",
            health);
    }

    return definitions.Count > 0 ? 0 : 3;
}

// ---- 启动受管服务 ----
var allDefinitions = ServiceCatalog.Create(out var catalogNotes);
foreach (var note in catalogNotes)
{
    logger.LogWarning("服务目录提示：{Note}", note);
}

var selected = options.Only.Count > 0
    ? allDefinitions.Where(d => options.Only.Contains(d.Name, StringComparer.OrdinalIgnoreCase)).ToList()
    : allDefinitions.Where(d => d.EnabledByDefault).ToList();

if (selected.Count == 0)
{
    logger.LogWarning("没有可启动的服务。请先运行 dotnet build services/word-bridge，并确认 Python 路径。");
}

// Job Object：即使 Host 被强杀，内核也会终止所有子进程（避免孤儿 node/python）
using var job = ProcessJob.TryCreate(logger);

var supervisors = selected
    .Select(d => new ServiceSupervisor(d, loggerFactory.CreateLogger($"svc:{d.Name}"), ServiceCatalog.LogDirectory, job))
    .ToList();

using var shutdown = new CancellationTokenSource();
Console.CancelKeyPress += (_, e) =>
{
    e.Cancel = true;
    logger.LogInformation("收到 Ctrl+C，正在停止所有服务…");
    shutdown.Cancel();
};
AppDomain.CurrentDomain.ProcessExit += (_, _) =>
{
    // 进程退出时尽力停掉子进程，避免留下孤儿 node/python
    foreach (var supervisor in supervisors)
    {
        supervisor.StopAsync().GetAwaiter().GetResult();
    }
};

logger.LogInformation(
    "WordAgentHost 启动（{Mode} 模式），托管 {Count} 个服务：{Names}",
    options.Tray ? "托盘" : "控制台",
    supervisors.Count,
    string.Join(", ", supervisors.Select(s => s.Definition.Name)));

foreach (var supervisor in supervisors)
{
    await supervisor.StartAsync(shutdown.Token).ConfigureAwait(false);
}

// ---- 健康检查主循环 ----
try
{
    while (!shutdown.IsCancellationRequested)
    {
        await Task.Delay(options.HealthInterval, shutdown.Token).ConfigureAwait(false);

        foreach (var supervisor in supervisors)
        {
            await supervisor.TickAsync(shutdown.Token).ConfigureAwait(false);
        }

        if (!options.Tray)
        {
            foreach (var supervisor in supervisors)
            {
                var status = supervisor.Snapshot();
                logger.LogInformation(
                    "状态 {Name}: {State} pid={Pid} 重启={Restarts} 连续失败={Failures} {Error}",
                    status.Name,
                    status.State,
                    status.ProcessId?.ToString() ?? "-",
                    status.RestartCount,
                    status.ConsecutiveFailures,
                    status.LastError ?? string.Empty);
            }
        }
    }
}
catch (OperationCanceledException)
{
    // 正常退出
}
finally
{
    foreach (var supervisor in supervisors)
    {
        await supervisor.StopAsync().ConfigureAwait(false);
        await supervisor.DisposeAsync().ConfigureAwait(false);
    }

    logger.LogInformation("WordAgentHost 已退出");
}

return 0;
