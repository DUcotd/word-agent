namespace WordAgentHost;

/// <summary>
/// 受管服务清单：同时支持"开发布局"与"安装后布局"。
///
/// 为什么必须支持两套布局：开发时二进制在 services/*/bin/Debug/…，安装后在
/// %LOCALAPPDATA%\WordAgent\app\{bridge,host,gateway,pdf-analyzer}\。只认其中一种，
/// 另一种就会"服务清单为空、Host 起来了但什么都不管"——而且不报错，最难排查。
///
/// 解析顺序（每一步都可以用环境变量覆盖，便于测试与非常规安装）：
///   1. 显式覆盖（WORDAGENT_*_EXE / WORDAGENT_APP_DIR）
///   2. 安装布局：&lt;AppDir&gt;\{component}\&lt;exe&gt;
///   3. 开发布局：&lt;RepoRoot&gt;\services\{component}\bin\Debug\net10.0\&lt;exe&gt;
///   4. PATH 解析（仅 gateway 这类可能被全局安装的组件）
///
/// 端口一律用 0（随机），Host 通过读各服务的 *.port 文件获取实际端口。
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

    /// <summary>状态目录（与 Bridge / Analyzer 共用）。</summary>
    public static string StateDirectory { get; } =
        Environment.GetEnvironmentVariable("WORDAGENT_STATE_DIR")
        ?? Path.Combine(
            Environment.GetEnvironmentVariable("LOCALAPPDATA")
            ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "AppData", "Local"),
            "WordAgent");

    /// <summary>日志目录。</summary>
    public static string LogDirectory { get; } = Path.Combine(StateDirectory, "logs");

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

    /// <summary>构造默认服务定义列表。找不到任何服务时返回空列表——调用方必须显式报告。</summary>
    public static IReadOnlyList<ServiceDefinition> Create(out IReadOnlyList<string> diagnostics)
    {
        var notes = new List<string>();
        var services = new List<ServiceDefinition>();

        // ---- Word Bridge（.NET）：COM 专属能力 ----
        var bridgeExe = FirstExisting(
            out var bridgeTried,
            Environment.GetEnvironmentVariable("WORDAGENT_BRIDGE_EXE"),
            Path.Combine(AppDirectory, "bridge", "WordBridge.exe"),
            Path.Combine(RepoRoot, "services", "word-bridge", "bin", "Debug", "net10.0", "WordBridge.exe"),
            Path.Combine(RepoRoot, "services", "word-bridge", "bin", "Release", "net10.0", "win-x64", "WordBridge.exe"));
        if (bridgeExe is not null)
        {
            services.Add(new ServiceDefinition
            {
                Name = "word-bridge",
                FileName = bridgeExe,
                WorkingDirectory = Path.GetDirectoryName(bridgeExe),
                HealthUrl = null, // 端口随机，Host 从 bridge.port 读取后再探活
                Environment = new Dictionary<string, string>
                {
                    ["WORDAGENT_STATE_DIR"] = StateDirectory,
                    ["DOTNET_ROOT"] = ResolveDotnetRoot(),
                },
                FailureThreshold = 3,
            });
        }
        else
        {
            notes.Add("word-bridge 未找到；候选：" + string.Join(" | ", bridgeTried));
        }

        // ---- PDF Analyzer：优先打包后的独立 exe，其次 Python 模块 ----
        var analyzerExe = FirstExisting(
            out var analyzerTried,
            Environment.GetEnvironmentVariable("WORDAGENT_PDF_ANALYZER_EXE"),
            Path.Combine(AppDirectory, "pdf-analyzer", "wordagent-pdf-analyzer.exe"));
        if (analyzerExe is not null)
        {
            services.Add(new ServiceDefinition
            {
                Name = "pdf-analyzer",
                FileName = analyzerExe,
                WorkingDirectory = Path.GetDirectoryName(analyzerExe),
                Environment = new Dictionary<string, string>
                {
                    ["WORDAGENT_STATE_DIR"] = StateDirectory,
                },
                FailureThreshold = 3,
            });
        }
        else
        {
            var python = Environment.GetEnvironmentVariable("WORDAGENT_PYTHON")
                         ?? FirstExisting(out _, @"D:\miniforge3\python.exe", "python.exe");
            var analyzerDir = Path.Combine(RepoRoot, "services", "pdf-analyzer");
            if (python is not null && Directory.Exists(analyzerDir))
            {
                services.Add(new ServiceDefinition
                {
                    Name = "pdf-analyzer",
                    FileName = python,
                    Arguments = new[] { "-m", "pdf_analyzer" },
                    WorkingDirectory = analyzerDir,
                    Environment = new Dictionary<string, string>
                    {
                        ["PYTHONPATH"] = analyzerDir,
                        ["WORDAGENT_STATE_DIR"] = StateDirectory,
                    },
                    FailureThreshold = 3,
                });
            }
            else
            {
                notes.Add("pdf-analyzer 未找到（既无打包 exe，也无可用 Python + 源码）；候选：" + string.Join(" | ", analyzerTried));
            }
        }

        // ---- Gateway（Node）：优先打包后的 SEA exe，其次 dist/server.js ----
        var gatewayExe = FirstExisting(
            out var gatewayTried,
            Environment.GetEnvironmentVariable("WORDAGENT_GATEWAY_EXE"),
            Path.Combine(AppDirectory, "gateway", "gateway.exe"));
        if (gatewayExe is not null)
        {
            services.Add(new ServiceDefinition
            {
                Name = "gateway",
                FileName = gatewayExe,
                WorkingDirectory = Path.GetDirectoryName(gatewayExe),
                Environment = new Dictionary<string, string>
                {
                    ["WORDAGENT_STATE_DIR"] = StateDirectory,
                },
                EnabledByDefault = false, // Phase 0 不默认启动
                FailureThreshold = 5,
            });
        }
        else
        {
            var gatewayDir = Path.Combine(RepoRoot, "apps", "gateway");
            var gatewayEntry = Path.Combine(gatewayDir, "dist", "server.js");
            if (File.Exists(gatewayEntry))
            {
                services.Add(new ServiceDefinition
                {
                    Name = "gateway",
                    FileName = "node",
                    Arguments = new[] { gatewayEntry },
                    WorkingDirectory = gatewayDir,
                    EnabledByDefault = false,
                    FailureThreshold = 5,
                });
            }
            else
            {
                notes.Add("gateway 未找到；候选：" + string.Join(" | ", gatewayTried) + " | " + gatewayEntry);
            }
        }

        diagnostics = notes;
        return services;
    }

    /// <summary>兼容旧调用点：不关心诊断信息时用这个。</summary>
    public static IReadOnlyList<ServiceDefinition> Create() => Create(out _);

    private static string ResolveDotnetRoot()
    {
        var overrideRoot = Environment.GetEnvironmentVariable("WORDAGENT_DOTNET_ROOT");
        if (!string.IsNullOrWhiteSpace(overrideRoot))
        {
            return overrideRoot!;
        }

        // 自包含发布不需要 DOTNET_ROOT；只有框架依赖时才需要指向仓库内 SDK。
        var bundled = Path.Combine(RepoRoot, ".tools", "dotnet");
        return Directory.Exists(bundled) ? bundled : string.Empty;
    }
}
