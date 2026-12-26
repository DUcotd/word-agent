using System.Globalization;
using System.Text.Json;

namespace WordAgentHost;

/// <summary>
/// 解析服务清单所需的运行环境快照。
/// 生产环境用 <see cref="ServiceCatalog.DefaultContext"/>；测试可注入临时目录/环境变量，
/// 无需真的安装到 %LOCALAPPDATA% 就能验证安装布局与开发布局的托管清单。
/// </summary>
public sealed record CatalogContext
{
    /// <summary>仓库根目录。</summary>
    public required string RepoRoot { get; init; }

    /// <summary>应用目录：安装布局是 %LOCALAPPDATA%\WordAgent\app；开发布局是 services\host\bin\...。</summary>
    public required string AppDirectory { get; init; }

    /// <summary>状态目录（端口文件、token、日志）。</summary>
    public required string StateDirectory { get; init; }

    /// <summary>环境变量读取器（默认 <see cref="Environment.GetEnvironmentVariable(string)"/>）。</summary>
    public Func<string, string?> GetEnvironmentVariable { get; init; } = Environment.GetEnvironmentVariable;

    /// <summary>在 PATH 上查找可执行文件（找不到返回 null）。</summary>
    public Func<string, string?> ResolveExecutable { get; init; } = DefaultResolveExecutable;

    /// <summary>null 表示按目录特征自动判断；显式 true/false 主要给测试用。</summary>
    public bool? InstalledLayout { get; init; }

    internal static string? DefaultResolveExecutable(string fileName)
    {
        var path = Environment.GetEnvironmentVariable("PATH") ?? string.Empty;
        foreach (var directory in path.Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            try
            {
                var candidate = Path.Combine(directory.Trim('"'), fileName);
                if (File.Exists(candidate))
                {
                    return candidate;
                }
            }
            catch (ArgumentException)
            {
                // PATH 里可能有非法字符的条目，跳过即可。
            }
        }

        return null;
    }
}

/// <summary>
/// 受管服务清单：同时支持"开发布局"与"安装后布局"。
///
/// 为什么必须支持两套布局：开发时二进制在 services/*/bin/Debug/…，安装后在
/// %LOCALAPPDATA%\WordAgent\app\{bridge,host,gateway,pdf-analyzer,addin,tools,certs}。
/// 只认其中一种，另一种就会"服务清单为空、Host 起来了但什么都不管"——而且不报错，最难排查。
///
/// 解析顺序（每一步都可以用环境变量覆盖，便于测试与非常规安装）：
///   1. 显式覆盖（WORDAGENT_*_EXE / WORDAGENT_APP_DIR 等）
///   2. 安装布局：&lt;AppDir&gt;\{component}\&lt;exe&gt;
///   3. 开发布局：&lt;RepoRoot&gt;\services\{component}\bin\Debug\net10.0\&lt;exe&gt;
///   4. PATH 解析（node / python 这类运行时）
///
/// 端口与健康检查（M4 审计 P0-1 / P0-2）：
///   - word-bridge：随机端口，实际端口写入状态目录的 bridge.port（不是 word-bridge.port）；
///   - pdf-analyzer：端口写入 pdf-analyzer.port（默认文件名即 Name + ".port"）；
///   - gateway：固定端口（WAI_GATEWAY_PORT → 5178），直接探活 http://127.0.0.1:&lt;port&gt;/health；
///   - addin：安装布局下由 Host 托管的 node serve-addin.mjs（https://127.0.0.1:&lt;AddinPort&gt;），
///     同时提供静态文件与 /__gw、/__pdf、/__bridge 反向代理；探活 /healthz。
/// 安装布局默认启用 gateway 与 addin；开发布局保持 gateway 关闭（由 pnpm dev 启动）且不启动 addin（由 Vite 提供）。
/// </summary>
public static class ServiceCatalog
{
    /// <summary>仓库根目录（从 Host 可执行文件位置向上推断）。</summary>
    public static string RepoRoot { get; } = ResolveRepoRoot();

    /// <summary>
    /// 安装后的应用目录。
    ///
    /// 默认取 Host 自身所在目录的父级：Host 装在 app\host\WordAgentHost.exe，
    /// 因此 app 目录是它的上一层。这样安装布局不依赖任何环境变量即可工作。
    /// </summary>
    public static string AppDirectory { get; } = ResolveAppDirectory();

    /// <summary>状态目录（与 Bridge / Analyzer / Gateway / 加载项服务共用）。</summary>
    public static string StateDirectory { get; } = ResolveStateDirectory();

    /// <summary>日志目录。</summary>
    public static string LogDirectory { get; } = Path.Combine(StateDirectory, "logs");

    private static string ResolveStateDirectory()
    {
        var overrideDir = Environment.GetEnvironmentVariable("WORDAGENT_STATE_DIR");
        if (!string.IsNullOrWhiteSpace(overrideDir))
        {
            return overrideDir!;
        }

        return Path.Combine(
            Environment.GetEnvironmentVariable("LOCALAPPDATA")
            ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "AppData", "Local"),
            "WordAgent");
    }

    private static string ResolveAppDirectory()
    {
        var overrideDir = Environment.GetEnvironmentVariable("WORDAGENT_APP_DIR");
        if (!string.IsNullOrWhiteSpace(overrideDir))
        {
            return overrideDir!;
        }

        // 安装布局：app/host/WordAgentHost.exe → app
        var baseDir = new DirectoryInfo(AppContext.BaseDirectory);
        if (baseDir.Parent is not null &&
            string.Equals(baseDir.Name, "host", StringComparison.OrdinalIgnoreCase))
        {
            return baseDir.Parent.FullName;
        }

        return AppContext.BaseDirectory;
    }

    private static string ResolveRepoRoot()
    {
        var overrideRoot = Environment.GetEnvironmentVariable("WORDAGENT_REPO_ROOT");
        if (!string.IsNullOrWhiteSpace(overrideRoot))
        {
            return overrideRoot!;
        }

        // bin/Debug/net10.0 → services/host → services → repo
        var current = AppContext.BaseDirectory;
        var dir = new DirectoryInfo(current);
        while (dir is not null)
        {
            if (Directory.Exists(Path.Combine(dir.FullName, "services")))
            {
                return dir.FullName;
            }

            dir = dir.Parent;
        }

        return Environment.CurrentDirectory;
    }

    /// <summary>默认运行环境上下文（使用进程实际的路径与环境变量）。</summary>
    public static CatalogContext DefaultContext() => new()
    {
        RepoRoot = RepoRoot,
        AppDirectory = AppDirectory,
        StateDirectory = StateDirectory,
        GetEnvironmentVariable = Environment.GetEnvironmentVariable,
        ResolveExecutable = CatalogContext.DefaultResolveExecutable,
    };

    /// <summary>
    /// 在多个候选路径中选第一个存在的；都不存在返回 null。
    /// 返回候选列表本身用于诊断（Host 启动时打印"找过哪些路径"）。
    /// </summary>
    private static string? FirstExisting(out IReadOnlyList<string> tried, params string?[] candidates)
    {
        var list = new List<string>();
        foreach (var candidate in candidates)
        {
            if (string.IsNullOrWhiteSpace(candidate))
            {
                continue;
            }

            list.Add(candidate!);
            if (File.Exists(candidate))
            {
                tried = list;
                return candidate;
            }
        }

        tried = list;
        return null;
    }

    /// <summary>
    /// 判断是否为安装布局。依据安装器实际写出的落点，而不是当前工作目录：
    ///   - &lt;AppDir&gt;\install.json（Install.ps1 最后写入安装记录）；
    ///   - &lt;AppDir&gt;\host\WordAgentHost.exe（Host 自身位于 app\host）；
    ///   - &lt;AppDir&gt;\addin 与 &lt;AppDir&gt;\tools\serve-addin.mjs 同时存在。
    /// 开发布局（services\host\bin\Debug\net10.0）三者都不满足。
    /// </summary>
    private static bool LooksLikeInstalledLayout(string appDir)
    {
        return File.Exists(Path.Combine(appDir, "install.json"))
               || File.Exists(Path.Combine(appDir, "host", "WordAgentHost.exe"))
               || (Directory.Exists(Path.Combine(appDir, "addin")) && File.Exists(Path.Combine(appDir, "tools", "serve-addin.mjs")));
    }

    private static string? ReadEnv(CatalogContext context, string name)
    {
        var value = context.GetEnvironmentVariable(name);
        return string.IsNullOrWhiteSpace(value) ? null : value.Trim();
    }

    private static bool TryParsePort(string? text, out int port)
    {
        return int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out port) && port is >= 1 and <= 65535;
    }

    /// <summary>
    /// 加载项静态+代理服务的监听端口：WORDAGENT_ADDIN_PORT → install.json 的 addinPort → 3443。
    /// 必须与 Install.ps1 改写进清单的 SourceLocation 端口一致。
    /// </summary>
    private static int ResolveAddinPort(CatalogContext context, List<string> notes)
    {
        var envPort = ReadEnv(context, "WORDAGENT_ADDIN_PORT");
        if (envPort is not null)
        {
            if (TryParsePort(envPort, out var fromEnv))
            {
                return fromEnv;
            }

            notes.Add($"WORDAGENT_ADDIN_PORT 无效（{envPort}），回退到 install.json / 3443");
        }

        var installJson = Path.Combine(context.AppDirectory, "install.json");
        try
        {
            if (File.Exists(installJson))
            {
                using var document = JsonDocument.Parse(File.ReadAllText(installJson));
                if (document.RootElement.ValueKind == JsonValueKind.Object &&
                    document.RootElement.TryGetProperty("addinPort", out var node) &&
                    node.ValueKind == JsonValueKind.Number &&
                    node.TryGetInt32(out var fromInstall) &&
                    fromInstall is >= 1 and <= 65535)
                {
                    return fromInstall;
                }
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            notes.Add($"读取 {installJson} 的 addinPort 失败（{ex.GetType().Name}），回退到默认 3443");
        }

        return 3443;
    }

    /// <summary>
    /// Gateway 端口：与 apps/gateway/src/config.ts 的读取顺序一致（WAI_GATEWAY_PORT，其次 PORT，默认 5178）。
    /// 安装布局下忽略环境里无关的 PORT（例如开发工具注入的值），并把解析结果写回子进程的
    /// WAI_GATEWAY_PORT，保证 Host 探活、Gateway 监听、加载项代理三处端口一致。
    /// </summary>
    private static int ResolveGatewayPort(CatalogContext context, bool installed)
    {
        var configured = ReadEnv(context, "WAI_GATEWAY_PORT");
        if (configured is null && !installed)
        {
            configured = ReadEnv(context, "PORT");
        }

        return TryParsePort(configured, out var port) ? port : 5178;
    }

    /// <summary>解析 Python：显式覆盖 → 安装布局优先 PATH（目标机不保证有 D:\miniforge3）→ 开发机 miniforge 兜底。</summary>
    private static string? ResolvePython(CatalogContext context, bool installed)
    {
        var explicitPath = ReadEnv(context, "WORDAGENT_PYTHON");
        if (explicitPath is not null)
        {
            return explicitPath;
        }

        var fromPath = context.ResolveExecutable("python.exe") ?? context.ResolveExecutable("python3.exe");
        var bundled = @"D:\miniforge3\python.exe";
        var hasBundled = File.Exists(bundled);
        return installed ? fromPath ?? (hasBundled ? bundled : null) : (hasBundled ? bundled : null) ?? fromPath;
    }

    private static string ResolveDotnetRoot(CatalogContext context)
    {
        var overrideRoot = ReadEnv(context, "WORDAGENT_DOTNET_ROOT");
        if (overrideRoot is not null)
        {
            return overrideRoot;
        }

        // 自包含发布不需要 DOTNET_ROOT；只有框架依赖时才需要指向仓库内 SDK。
        var bundled = Path.Combine(context.RepoRoot, ".tools", "dotnet");
        return Directory.Exists(bundled) ? bundled : string.Empty;
    }

    /// <summary>构造默认运行环境下的服务定义列表。</summary>
    public static IReadOnlyList<ServiceDefinition> Create(out IReadOnlyList<string> diagnostics) =>
        Create(DefaultContext(), out diagnostics);

    /// <summary>兼容旧调用点：不关心诊断信息时用这个。</summary>
    public static IReadOnlyList<ServiceDefinition> Create() => Create(out _);

    /// <summary>用指定环境上下文构造服务定义列表。找不到任何服务时返回空列表——调用方必须显式报告。</summary>
    public static IReadOnlyList<ServiceDefinition> Create(CatalogContext context, out IReadOnlyList<string> diagnostics)
    {
        ArgumentNullException.ThrowIfNull(context);

        var notes = new List<string>();
        var services = new List<ServiceDefinition>();
        var repoRoot = context.RepoRoot;
        var appDir = context.AppDirectory;
        var installed = context.InstalledLayout ?? LooksLikeInstalledLayout(appDir);
        var addinPort = ResolveAddinPort(context, notes);
        var gatewayPort = ResolveGatewayPort(context, installed);
        var gatewayHealthUrl = $"http://127.0.0.1:{gatewayPort.ToString(CultureInfo.InvariantCulture)}/health";

        // ---- Word Bridge（.NET）：COM 专属能力，随机端口 ----
        var bridgeExe = FirstExisting(
            out var bridgeTried,
            ReadEnv(context, "WORDAGENT_BRIDGE_EXE"),
            Path.Combine(appDir, "bridge", "WordBridge.exe"),
            Path.Combine(repoRoot, "services", "word-bridge", "bin", "Debug", "net10.0", "WordBridge.exe"),
            Path.Combine(repoRoot, "services", "word-bridge", "bin", "Release", "net10.0", "win-x64", "WordBridge.exe"));
        if (bridgeExe is not null)
        {
            services.Add(new ServiceDefinition
            {
                Name = "word-bridge",
                FileName = bridgeExe,
                WorkingDirectory = Path.GetDirectoryName(bridgeExe),
                // 关键：Bridge 进程写的是状态目录下的 bridge.port（services/word-bridge/Security/StateFiles.cs），
                // 不是 Name + ".port"（word-bridge.port）。写错名字会永远读不到端口 → 退化成只查进程存活。
                PortFileName = "bridge.port",
                // /health 会探测 COM / ROT，最长约 6s；给足超时避免 Word 忙时误判不健康。
                HealthTimeout = TimeSpan.FromSeconds(15),
                Environment = new Dictionary<string, string>
                {
                    ["WORDAGENT_STATE_DIR"] = context.StateDirectory,
                    ["DOTNET_ROOT"] = ResolveDotnetRoot(context),
                },
                FailureThreshold = 3,
            });
        }
        else
        {
            notes.Add("word-bridge 未找到；候选：" + string.Join(" | ", bridgeTried));
        }

        // ---- PDF Analyzer：优先打包后的独立 exe，其次 Python 模块（安装包源码回退 / 开发布局） ----
        var analyzerExe = FirstExisting(
            out var analyzerTried,
            ReadEnv(context, "WORDAGENT_PDF_ANALYZER_EXE"),
            Path.Combine(appDir, "pdf-analyzer", "wordagent-pdf-analyzer.exe"));
        if (analyzerExe is not null)
        {
            services.Add(new ServiceDefinition
            {
                Name = "pdf-analyzer",
                FileName = analyzerExe,
                WorkingDirectory = Path.GetDirectoryName(analyzerExe),
                // PDF Analyzer 实际写的是 pdf-analyzer.port；显式声明，不依赖 Name 恰好等于文件名前缀。
                PortFileName = "pdf-analyzer.port",
                Environment = new Dictionary<string, string>
                {
                    ["WORDAGENT_STATE_DIR"] = context.StateDirectory,
                },
                FailureThreshold = 3,
            });
        }
        else
        {
            var python = ResolvePython(context, installed);
            var devSourceDir = Path.Combine(repoRoot, "services", "pdf-analyzer");
            var packagedSourceDir = Path.Combine(appDir, "pdf-analyzer", "src");
            string? sourceDir = null;
            if (Directory.Exists(Path.Combine(devSourceDir, "pdf_analyzer")))
            {
                sourceDir = devSourceDir;
            }
            else if (Directory.Exists(Path.Combine(packagedSourceDir, "pdf_analyzer")))
            {
                sourceDir = packagedSourceDir;
            }

            if (python is not null && sourceDir is not null)
            {
                services.Add(new ServiceDefinition
                {
                    Name = "pdf-analyzer",
                    FileName = python,
                    Arguments = new[] { "-m", "pdf_analyzer" },
                    WorkingDirectory = sourceDir,
                    PortFileName = "pdf-analyzer.port",
                    Environment = new Dictionary<string, string>
                    {
                        ["PYTHONPATH"] = sourceDir,
                        ["WORDAGENT_STATE_DIR"] = context.StateDirectory,
                    },
                    FailureThreshold = 3,
                });
            }
            else
            {
                var hint = sourceDir is null
                    ? "未找到 pdf_analyzer 源码目录"
                    : "找到源码但未找到 Python（可用 WORDAGENT_PYTHON 指定）";
                notes.Add("pdf-analyzer 未找到（既无打包 exe，也无可用 Python + 源码：" + hint + "）；候选：" + string.Join(" | ", analyzerTried));
            }
        }

        // ---- Gateway（Node）：优先打包后的 SEA exe；其次安装包 bundle/tsc 回退；再次开发布局 dist/server.js ----
        var gatewayExe = FirstExisting(
            out var gatewayTried,
            ReadEnv(context, "WORDAGENT_GATEWAY_EXE"),
            Path.Combine(appDir, "gateway", "gateway.exe"));
        if (gatewayExe is not null)
        {
            services.Add(new ServiceDefinition
            {
                Name = "gateway",
                FileName = gatewayExe,
                WorkingDirectory = Path.GetDirectoryName(gatewayExe),
                HealthUrl = gatewayHealthUrl,
                Environment = new Dictionary<string, string>
                {
                    ["WORDAGENT_STATE_DIR"] = context.StateDirectory,
                    ["WAI_GATEWAY_PORT"] = gatewayPort.ToString(CultureInfo.InvariantCulture),
                },
                // 安装布局默认启动 Gateway（任务窗格默认连 127.0.0.1:5178）；
                // 开发布局保持 false：Gateway 由 pnpm dev / dev:gateway 单独启动，Host 再起一份会端口冲突。
                EnabledByDefault = installed,
                FailureThreshold = 5,
            });
        }
        else
        {
            var nodeExe = ReadEnv(context, "WORDAGENT_NODE") ?? context.ResolveExecutable("node.exe") ?? "node";
            string? installedGatewayEntry = null;
            if (installed)
            {
                installedGatewayEntry = FirstExisting(
                    out _,
                    Path.Combine(appDir, "gateway", "gateway.cjs"),
                    Path.Combine(appDir, "gateway", "server.js"));
            }

            var devGatewayDir = Path.Combine(repoRoot, "apps", "gateway");
            var devGatewayEntry = Path.Combine(devGatewayDir, "dist", "server.js");
            if (installedGatewayEntry is not null)
            {
                services.Add(new ServiceDefinition
                {
                    Name = "gateway",
                    FileName = nodeExe,
                    Arguments = new[] { installedGatewayEntry },
                    WorkingDirectory = Path.GetDirectoryName(installedGatewayEntry),
                    HealthUrl = gatewayHealthUrl,
                    Environment = new Dictionary<string, string>
                    {
                        ["WORDAGENT_STATE_DIR"] = context.StateDirectory,
                        ["WAI_GATEWAY_PORT"] = gatewayPort.ToString(CultureInfo.InvariantCulture),
                    },
                    EnabledByDefault = true, // 安装包 SEA 回退布局：仍默认启动
                    FailureThreshold = 5,
                });
            }
            else if (!installed && File.Exists(devGatewayEntry))
            {
                services.Add(new ServiceDefinition
                {
                    Name = "gateway",
                    FileName = nodeExe,
                    Arguments = new[] { devGatewayEntry },
                    WorkingDirectory = devGatewayDir,
                    HealthUrl = gatewayHealthUrl,
                    Environment = new Dictionary<string, string>
                    {
                        ["WORDAGENT_STATE_DIR"] = context.StateDirectory,
                        ["WAI_GATEWAY_PORT"] = gatewayPort.ToString(CultureInfo.InvariantCulture),
                    },
                    EnabledByDefault = false, // 开发布局由 pnpm dev 启动
                    FailureThreshold = 5,
                });
            }
            else
            {
                var extra = installed
                    ? Path.Combine(appDir, "gateway", "gateway.cjs") + " | " + Path.Combine(appDir, "gateway", "server.js")
                    : devGatewayEntry;
                notes.Add("gateway 未找到；候选：" + string.Join(" | ", gatewayTried) + " | " + extra);
            }
        }

        // ---- 加载项静态 + 反向代理 HTTPS 服务（Node）：仅安装布局（或显式覆盖） ----
        string? serveAddin = null;
        IReadOnlyList<string> serveAddinTried = Array.Empty<string>();
        var overrideServeAddin = ReadEnv(context, "WORDAGENT_SERVE_ADDIN");
        if (installed || overrideServeAddin is not null)
        {
            serveAddin = FirstExisting(
                out serveAddinTried,
                overrideServeAddin,
                Path.Combine(appDir, "tools", "serve-addin.mjs"));
        }

        if (serveAddin is not null)
        {
            var nodeExe = ReadEnv(context, "WORDAGENT_NODE") ?? context.ResolveExecutable("node.exe") ?? "node";
            var passphrase = ReadEnv(context, "WORDAGENT_PFX_PASSPHRASE") ?? "word-agent-local";
            var addinRoot = Path.Combine(appDir, "addin");
            var pfxPath = Path.Combine(appDir, "certs", "localhost.pfx");
            services.Add(new ServiceDefinition
            {
                Name = "addin",
                FileName = nodeExe,
                Arguments = new[]
                {
                    serveAddin,
                    "--root", addinRoot,
                    "--port", addinPort.ToString(CultureInfo.InvariantCulture),
                    "--pfx", pfxPath,
                    "--state-dir", context.StateDirectory,
                    // 把 Host 解析出的 Gateway 端口显式传给代理，保证 /__gw 与 Host 探活同一端口。
                    "--gateway-port", gatewayPort.ToString(CultureInfo.InvariantCulture),
                },
                WorkingDirectory = appDir,
                // 自签证书只用于 https://127.0.0.1:<AddinPort>/healthz 的本机探活。
                HealthUrl = $"https://127.0.0.1:{addinPort.ToString(CultureInfo.InvariantCulture)}/healthz",
                AllowSelfSignedLoopbackCertificate = true,
                HealthTimeout = TimeSpan.FromSeconds(5),
                Environment = new Dictionary<string, string>
                {
                    ["WORDAGENT_STATE_DIR"] = context.StateDirectory,
                    ["WORDAGENT_PFX_PASSPHRASE"] = passphrase,
                },
                EnabledByDefault = true,
                FailureThreshold = 5,
            });
        }
        else if (installed)
        {
            notes.Add("addin 静态/代理服务未找到；候选：" + string.Join(" | ", serveAddinTried) + "（清单 SourceLocation 将无人提供）");
        }

        diagnostics = notes;
        return services;
    }
}
