using System.Text.Json;
using Microsoft.AspNetCore.Http.Json;
using WordBridge.Com;
using WordBridge.Http;
using WordBridge.Security;

// ---------------------------------------------------------------------------
// Word Bridge 进程入口。
//
// 关键约束（对应 development-plan.md 4.9.5 / 9.3）：
//   - 只监听 127.0.0.1，随机端口写入 %LOCALAPPDATA%\WordAgent\bridge.port；
//   - token 写入 bridge.token，ACL 仅当前用户；
//   - 所有 COM 调用在唯一 STA 线程上串行执行（WordComHost / StaTaskQueue）；
//   - 拒绝任意 ProgID / 方法名，只接受本程序声明的命令。
// ---------------------------------------------------------------------------

// 诊断钩子：.NET 中任意线程的未处理异常都会终止进程，而 Kestrel 的日志未必来得及落盘。
// 把致命异常写进独立文件，保证"进程为什么退出"可追溯（生产环境同样需要）。
var crashLog = Path.Combine(WordBridge.Security.StateFiles.StateDirectory, "word-bridge-crash.log");
void RecordCrash(string source, Exception? ex)
{
    try
    {
        Directory.CreateDirectory(Path.GetDirectoryName(crashLog)!);
        File.AppendAllText(
            crashLog,
            $"{DateTimeOffset.Now:O} [{source}] {ex?.GetType().FullName}: {ex?.Message}{Environment.NewLine}{ex?.StackTrace}{Environment.NewLine}");
    }
    catch
    {
        // 记录失败也不能再抛
    }
}

AppDomain.CurrentDomain.UnhandledException += (_, e) => RecordCrash("AppDomain", e.ExceptionObject as Exception);
TaskScheduler.UnobservedTaskException += (_, e) => RecordCrash("TaskScheduler", e.Exception);

var builder = WebApplication.CreateBuilder(args);

// 端口：0 = 由系统分配随机端口，避免与用户其它服务冲突
var host = builder.Configuration["Bridge:Host"] ?? "127.0.0.1";
var configuredPort = builder.Configuration.GetValue("Bridge:Port", 0);

builder.WebHost.ConfigureKestrel(options =>
{
    // 只绑定回环地址：即使配置写错也不暴露到局域网
    options.Listen(System.Net.IPAddress.Loopback, configuredPort);
    options.AddServerHeader = false;
});

builder.Logging.ClearProviders();
builder.Logging.AddSimpleConsole(options =>
{
    options.SingleLine = true;
    options.TimestampFormat = "HH:mm:ss ";
});

builder.Services.Configure<JsonOptions>(options =>
{
    options.SerializerOptions.PropertyNamingPolicy = JsonNamingPolicy.CamelCase;
    options.SerializerOptions.DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull;
});

builder.Services.AddSingleton<BridgeRuntimeInfo>();
builder.Services.AddSingleton<WordComHost>();
builder.Services.AddSingleton<AuditLog>();
builder.Services.AddSingleton(new OperationStore());
builder.Services.AddSingleton(sp =>
{
    var options = new BridgeSecurityOptions();
    var token = StateFiles.LoadOrCreateToken();
    return new BridgeAuthenticator(options, token);
});

var app = builder.Build();

// ---- 启动序列：先建 STA 线程与状态文件，再开始监听 -------------------------

var runtime = app.Services.GetRequiredService<BridgeRuntimeInfo>();
var comHost = app.Services.GetRequiredService<WordComHost>();
var audit = app.Services.GetRequiredService<AuditLog>();
var logger = app.Services.GetRequiredService<ILoggerFactory>().CreateLogger("WordBridge");

StateFiles.EnsureStateDirectory();

// 主动解析一次鉴权器：token 是在它的 DI 工厂里创建的，
// 而 /health 不需要鉴权、不会触发该工厂。若不在这里强制求值，
// token 文件会一直不存在，加载项永远拿不到凭证——服务"看起来正常"却不可用。
try
{
    var authenticator = app.Services.GetRequiredService<WordBridge.Security.BridgeAuthenticator>();
    _ = authenticator.Token;
    if (!File.Exists(StateFiles.TokenFilePath))
    {
        logger.LogWarning("token 文件未生成：{Path}", StateFiles.TokenFilePath);
    }
}
catch (Exception ex)
{
    runtime.StateFileError = $"token 初始化失败：{ex.Message}";
    logger.LogError(ex, "token 初始化失败");
}

try
{
    await comHost.InitializeAsync(TimeSpan.FromSeconds(10));
}
catch (Exception ex)
{
    // STA 线程起不来意味着所有 COM 能力都不可用，但 HTTP 服务仍应启动，
    // 以便加载项能读到"为什么不可用"而不是连接被拒绝。
    runtime.DegradedReason = $"STA 线程初始化失败：{ex.Message}";
    logger.LogError(ex, "STA 线程初始化失败");
}

// 探测一次 Word 可用性，把结论写进 degradedReason（只探测，不修改任何文档）
if (runtime.DegradedReason is null)
{
    try
    {
        var (version, _) = await comHost.GetWordVersionAsync(TimeSpan.FromSeconds(5));
        if (version is null)
        {
            runtime.DegradedReason =
                "未通过 ROT 枚举到正在运行的 Word 实例。"
                + "本机实测：从独立 .NET 进程枚举 ROT 可能返回空（Word 未运行，或 Word 未在该会话注册）。"
                + "/sessions 会如实返回空数组；请先打开 Word 再调用。";
        }
    }
    catch (StaTimeoutException)
    {
        runtime.DegradedReason = "Word COM 调用超时，Word 可能正忙或未响应。";
    }
    catch (Exception ex)
    {
        runtime.DegradedReason = $"COM 探测失败：{ex.GetType().Name}: {ex.Message}";
    }
}

ApiEndpoints.MapWordBridgeEndpoints(app);

// ---- 监听后写端口文件 -----------------------------------------------------

app.Lifetime.ApplicationStarted.Register(() =>
{
    var address = app.Urls.FirstOrDefault() ?? $"http://{host}:{configuredPort}";
    if (!Uri.TryCreate(address, UriKind.Absolute, out var uri))
    {
        return;
    }

    runtime.ListenPort = uri.Port;
    try
    {
        StateFiles.WritePort(uri.Port);
        logger.LogInformation(
            "Word Bridge 已启动：{Address}；状态目录 {StateDir}；端口文件 {PortFile}；token 文件 {TokenFile}",
            address,
            StateFiles.StateDirectory,
            StateFiles.PortFilePath,
            StateFiles.TokenFilePath);
    }
    catch (Exception ex)
    {
        // 端口文件写不进去不能让服务退出：加载项仍可通过已知端口访问，
        // 但必须在 /health 与日志里如实说明，否则调用方会以为端口文件是权威来源。
        runtime.StateFileError = $"端口文件写入失败：{ex.Message}";
        logger.LogError(ex, "端口文件写入失败：{Path}", StateFiles.PortFilePath);
    }
});

app.Lifetime.ApplicationStopping.Register(() =>
{
    RecordCrash("ApplicationStopping", null);
    audit.Record(new RequestAudit
    {
        Method = "SYSTEM",
        Route = "/shutdown",
        Status = 200,
        StaThreadId = comHost.StaThreadId,
    });
});

runtime.StateDirectory = StateFiles.StateDirectory;
runtime.StateDirectoryFallback = StateFiles.FallbackReason;

logger.LogInformation(
    "Word Bridge 启动中；状态目录 {StateDir}；首选目录可用 {Preferred}；STA 线程 {StaThreadId}；降级说明 {Degraded}",
    StateFiles.StateDirectory,
    StateFiles.UsesPreferredDirectory,
    comHost.StaThreadId,
    runtime.DegradedReason ?? "无");

if (StateFiles.FallbackReason is not null)
{
    logger.LogWarning("状态目录回退：{Reason}", StateFiles.FallbackReason);
}

try
{
    await app.RunAsync();
    RecordCrash("RunAsyncReturned", null);
}
catch (Exception ex)
{
    RecordCrash("RunAsyncThrew", ex);
    throw;
}
finally
{
    RecordCrash("MainExiting", null);
}

/// <summary>供集成测试引用的标记类型（WebApplicationFactory 需要）。</summary>
public partial class Program
{
}
