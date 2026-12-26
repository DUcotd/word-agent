namespace WordAgentHost.Tests;

/// <summary>ServiceCatalog 的布局解析与健康配置测试（纯文件系统 + 注入环境，不启动任何服务）。</summary>
public sealed class ServiceCatalogTests
{
    private const string FakeNode = @"C:\fake\node.exe";
    private const string FakePython = @"C:\fake\python.exe";

    private static ServiceDefinition Find(IReadOnlyList<ServiceDefinition> services, string name) =>
        services.Single(s => s.Name == name);

    private static string ArgAfter(ServiceDefinition definition, string flag)
    {
        var args = definition.Arguments.ToArray();
        var index = Array.IndexOf(args, flag);
        Assert.True(index >= 0 && index + 1 < args.Length, $"服务 {definition.Name} 的参数缺少 {flag} 的取值：{string.Join(' ', args)}");
        return args[index + 1];
    }

    private static CatalogContext MakeContext(
        string appDirectory,
        string repoRoot,
        string stateDirectory,
        Dictionary<string, string?>? environment = null,
        string? nodeOnPath = FakeNode,
        string? pythonOnPath = null)
    {
        var env = environment ?? new Dictionary<string, string?>();
        return new CatalogContext
        {
            RepoRoot = repoRoot,
            AppDirectory = appDirectory,
            StateDirectory = stateDirectory,
            GetEnvironmentVariable = name => env.TryGetValue(name, out var value) ? value : null,
            ResolveExecutable = name => name switch
            {
                "node.exe" => nodeOnPath,
                "python.exe" => pythonOnPath,
                _ => null,
            },
        };
    }

    /// <summary>构造一个最小安装布局：app\{host,bridge,gateway,pdf-analyzer,addin,tools,certs} + install.json。</summary>
    private static string CreateInstalledApp(TempDirectory temp, int addinPort = 3555, bool withGatewayExe = true, bool withPdfExe = true, bool withAddin = true)
    {
        temp.Write("app/host/WordAgentHost.exe");
        temp.Write("app/bridge/WordBridge.exe");
        if (withGatewayExe)
        {
            temp.Write("app/gateway/gateway.exe");
        }
        else
        {
            temp.Write("app/gateway/gateway.cjs", "// bundled gateway");
        }

        if (withPdfExe)
        {
            temp.Write("app/pdf-analyzer/wordagent-pdf-analyzer.exe");
        }
        else
        {
            temp.Write("app/pdf-analyzer/src/pdf_analyzer/__init__.py");
        }

        if (withAddin)
        {
            temp.Write("app/addin/index.html", "<!doctype html>");
            temp.Write("app/tools/serve-addin.mjs", "// serve-addin");
        }

        temp.Write("app/certs/localhost.pfx", "pfx");
        temp.Write("app/install.json", "{\"addinPort\":" + addinPort + "}");
        return temp.Combine("app");
    }

    [Fact]
    public void InstalledLayoutUsesExplicitPortFilesAndStartsAddinAndGatewayByDefault()
    {
        using var temp = new TempDirectory();
        var app = CreateInstalledApp(temp);
        var state = temp.Combine("state");
        var context = MakeContext(app, temp.Combine("empty-repo"), state);
        var services = ServiceCatalog.Create(context, out var notes);

        Assert.Equal(0, notes.Count, "完整安装布局不应有缺失提示：" + string.Join(" | ", notes));
        Assert.Equal("word-bridge,pdf-analyzer,gateway,addin", string.Join(",", services.Select(s => s.Name)));

        // P0-2：Bridge 必须读 bridge.port，而不是 Name + ".port"（word-bridge.port）。
        var bridge = Find(services, "word-bridge");
        Assert.Equal("bridge.port", bridge.PortFileName);
        Assert.Equal("bridge.port", bridge.ResolvePortFileName());
        Assert.Equal(HealthCheckMode.PortFile, bridge.HealthCheckMode);
        Assert.Null(bridge.HealthUrl);
        Assert.Equal(app + "\\bridge\\WordBridge.exe", bridge.FileName);
        Assert.Equal(state, bridge.Environment["WORDAGENT_STATE_DIR"]);
        Assert.Equal(TimeSpan.FromSeconds(15), bridge.HealthTimeout);
        Assert.True(bridge.EnabledByDefault);

        // PDF Analyzer 写的是 pdf-analyzer.port。
        var pdf = Find(services, "pdf-analyzer");
        Assert.Equal("pdf-analyzer.port", pdf.PortFileName);
        Assert.Equal("pdf-analyzer.port", pdf.ResolvePortFileName());
        Assert.Equal(HealthCheckMode.PortFile, pdf.HealthCheckMode);
        Assert.Equal(app + "\\pdf-analyzer\\wordagent-pdf-analyzer.exe", pdf.FileName);
        Assert.True(pdf.EnabledByDefault);

        // Gateway：安装布局默认启用 + 固定 /health 探活。
        var gateway = Find(services, "gateway");
        Assert.True(gateway.EnabledByDefault, "安装布局必须默认启用 Gateway，否则任务窗格连不上 127.0.0.1:5178");
        Assert.Equal(HealthCheckMode.HttpUrl, gateway.HealthCheckMode);
        Assert.Equal("http://127.0.0.1:5178/health", gateway.HealthUrl);
        Assert.Equal("5178", gateway.Environment["WAI_GATEWAY_PORT"]);
        Assert.Equal(app + "\\gateway\\gateway.exe", gateway.FileName);

        // Addin：安装布局由 Host 托管 node serve-addin.mjs（静态 + 反向代理），默认启用。
        var addin = Find(services, "addin");
        Assert.True(addin.EnabledByDefault);
        Assert.Equal(FakeNode, addin.FileName);
        Assert.Equal(HealthCheckMode.HttpUrl, addin.HealthCheckMode);
        Assert.Equal("https://127.0.0.1:3555/healthz", addin.HealthUrl);
        Assert.True(addin.AllowSelfSignedLoopbackCertificate);
        Assert.Equal(app + "\\tools\\serve-addin.mjs", addin.Arguments[0]);
        Assert.Equal(app + "\\addin", ArgAfter(addin, "--root"));
        Assert.Equal("3555", ArgAfter(addin, "--port"));
        Assert.Equal(app + "\\certs\\localhost.pfx", ArgAfter(addin, "--pfx"));
        Assert.Equal(state, ArgAfter(addin, "--state-dir"));
        Assert.Equal("5178", ArgAfter(addin, "--gateway-port"));
        Assert.Equal(state, addin.Environment["WORDAGENT_STATE_DIR"]);
        Assert.Equal("word-agent-local", addin.Environment["WORDAGENT_PFX_PASSPHRASE"]);
    }

    [Fact]
    public void InstalledLayoutHonorsEnvOverridesForPortsAndPassphrase()
    {
        using var temp = new TempDirectory();
        var app = CreateInstalledApp(temp);
        var state = temp.Combine("state");
        var env = new Dictionary<string, string?>
        {
            ["WORDAGENT_ADDIN_PORT"] = "3888",
            ["WAI_GATEWAY_PORT"] = "5999",
            ["PORT"] = "7000", // 安装布局忽略无关的 PORT，避免被环境里的其它工具带偏
            ["WORDAGENT_PFX_PASSPHRASE"] = "custom-pass",
            ["WORDAGENT_NODE"] = @"D:\tools\node.exe",
        };
        var services = ServiceCatalog.Create(MakeContext(app, temp.Combine("empty-repo"), state, env), out var notes);
        Assert.Equal(0, notes.Count, string.Join(" | ", notes));

        var gateway = Find(services, "gateway");
        Assert.Equal("http://127.0.0.1:5999/health", gateway.HealthUrl);
        Assert.Equal("5999", gateway.Environment["WAI_GATEWAY_PORT"]);

        var addin = Find(services, "addin");
        Assert.Equal(@"D:\tools\node.exe", addin.FileName);
        Assert.Equal("https://127.0.0.1:3888/healthz", addin.HealthUrl);
        Assert.Equal("3888", ArgAfter(addin, "--port"));
        Assert.Equal("5999", ArgAfter(addin, "--gateway-port"));
        Assert.Equal("custom-pass", addin.Environment["WORDAGENT_PFX_PASSPHRASE"]);
    }

    [Fact]
    public void AddinPortFallsBackToInstallJsonThenDefault3443()
    {
        using var temp = new TempDirectory();
        var app = CreateInstalledApp(temp, addinPort: 3666);
        var state = temp.Combine("state");
        var repo = temp.Combine("empty-repo");

        // install.json 的 addinPort 生效（Install.ps1 -AddinPort 自定义端口时 Host 必须跟着走）。
        var fromInstall = ServiceCatalog.Create(MakeContext(app, repo, state), out _);
        Assert.Equal("https://127.0.0.1:3666/healthz", Find(fromInstall, "addin").HealthUrl);
        Assert.Equal("3666", ArgAfter(Find(fromInstall, "addin"), "--port"));

        // 非法环境变量：给出提示并回退 install.json 的值。
        var env = new Dictionary<string, string?> { ["WORDAGENT_ADDIN_PORT"] = "not-a-port" };
        var invalidEnv = ServiceCatalog.Create(MakeContext(app, repo, state, env), out var invalidNotes);
        Assert.Equal("https://127.0.0.1:3666/healthz", Find(invalidEnv, "addin").HealthUrl);
        Assert.True(invalidNotes.Any(n => n.Contains("WORDAGENT_ADDIN_PORT", StringComparison.Ordinal)), "非法 WORDAGENT_ADDIN_PORT 应给出提示");

        // install.json 损坏：回退默认 3443 并在诊断里说明，不抛异常。
        File.WriteAllText(temp.Combine("app", "install.json"), "{ not-json");
        var malformed = ServiceCatalog.Create(MakeContext(app, repo, state), out var malformedNotes);
        Assert.Equal("https://127.0.0.1:3443/healthz", Find(malformed, "addin").HealthUrl);
        Assert.Equal("3443", ArgAfter(Find(malformed, "addin"), "--port"));
        Assert.True(malformedNotes.Any(n => n.Contains("回退到默认 3443", StringComparison.Ordinal)), "install.json 损坏应给出诊断提示");

        // 没有任何端口来源：默认 3443（与 Install.ps1 默认值、清单默认值一致）。
        File.Delete(temp.Combine("app", "install.json"));
        var fallback = ServiceCatalog.Create(MakeContext(app, repo, state), out _);
        Assert.Equal("https://127.0.0.1:3443/healthz", Find(fallback, "addin").HealthUrl);
    }

    [Fact]
    public void InstalledLayoutFallsBackToNodeBundledGatewayWhenSeaExeMissing()
    {
        using var temp = new TempDirectory();
        var app = CreateInstalledApp(temp, withGatewayExe: false);
        var services = ServiceCatalog.Create(MakeContext(app, temp.Combine("empty-repo"), temp.Combine("state")), out var notes);
        Assert.Equal(0, notes.Count, string.Join(" | ", notes));

        var gateway = Find(services, "gateway");
        Assert.Equal(FakeNode, gateway.FileName);
        Assert.Equal(app + "\\gateway\\gateway.cjs", gateway.Arguments.Single());
        Assert.Equal(app + "\\gateway", gateway.WorkingDirectory);
        Assert.True(gateway.EnabledByDefault, "SEA 回退为 bundle+node 时安装布局仍应默认启动 Gateway");
        Assert.Equal("http://127.0.0.1:5178/health", gateway.HealthUrl);
        Assert.True(services.Any(s => s.Name == "addin"));
    }

    [Fact]
    public void InstalledLayoutFallsBackToPackagedPythonSourceForAnalyzer()
    {
        using var temp = new TempDirectory();
        var app = CreateInstalledApp(temp, withPdfExe: false);
        var context = MakeContext(app, temp.Combine("empty-repo"), temp.Combine("state"), pythonOnPath: FakePython);
        var services = ServiceCatalog.Create(context, out var notes);
        Assert.Equal(0, notes.Count, string.Join(" | ", notes));

        var pdf = Find(services, "pdf-analyzer");
        Assert.Equal(FakePython, pdf.FileName);
        Assert.Equal("-m,pdf_analyzer", string.Join(",", pdf.Arguments));
        Assert.Equal(app + "\\pdf-analyzer\\src", pdf.WorkingDirectory);
        Assert.Equal(app + "\\pdf-analyzer\\src", pdf.Environment["PYTHONPATH"]);
        Assert.Equal("pdf-analyzer.port", pdf.PortFileName);
    }

    [Fact]
    public void DevLayoutKeepsGatewayDisabledAndDoesNotStartAddinServer()
    {
        using var temp = new TempDirectory();
        var repo = temp.Combine("repo");
        temp.Write("repo/services/word-bridge/bin/Debug/net10.0/WordBridge.exe");
        temp.Write("repo/services/pdf-analyzer/pdf_analyzer/__init__.py");
        temp.Write("repo/apps/gateway/dist/server.js", "// gateway");
        temp.Write("repo/services/host/bin/Debug/net10.0/WordAgentHost.exe");
        var appDir = temp.Combine("repo", "services", "host", "bin", "Debug", "net10.0");
        var state = temp.Combine("state");
        var env = new Dictionary<string, string?> { ["WORDAGENT_PYTHON"] = FakePython };
        var services = ServiceCatalog.Create(MakeContext(appDir, repo, state, env), out var notes);

        Assert.Equal(0, notes.Count, string.Join(" | ", notes));
        Assert.Equal("word-bridge,pdf-analyzer,gateway", string.Join(",", services.Select(s => s.Name)));
        Assert.False(services.Any(s => s.Name == "addin"), "开发布局由 Vite(3000) 提供加载项，Host 不应再起 addin 服务");

        var bridge = Find(services, "word-bridge");
        Assert.Equal("bridge.port", bridge.PortFileName);
        Assert.Equal(repo + "\\services\\word-bridge\\bin\\Debug\\net10.0\\WordBridge.exe", bridge.FileName);

        var pdf = Find(services, "pdf-analyzer");
        Assert.Equal(FakePython, pdf.FileName);
        Assert.Equal(repo + "\\services\\pdf-analyzer", pdf.WorkingDirectory);
        Assert.Equal("pdf-analyzer.port", pdf.PortFileName);

        var gateway = Find(services, "gateway");
        Assert.False(gateway.EnabledByDefault, "开发布局的 Gateway 由 pnpm dev 启动，Host 默认不启动以免端口冲突");
        Assert.Equal(FakeNode, gateway.FileName);
        Assert.Equal(repo + "\\apps\\gateway\\dist\\server.js", gateway.Arguments.Single());
        Assert.Equal("http://127.0.0.1:5178/health", gateway.HealthUrl);
        Assert.Equal("5178", gateway.Environment["WAI_GATEWAY_PORT"]);

        // 开发布局仍遵循 WAI_GATEWAY_PORT / PORT（与 apps/gateway/src/config.ts 一致）。
        var envWithPort = new Dictionary<string, string?> { ["WORDAGENT_PYTHON"] = FakePython, ["PORT"] = "6001" };
        var devWithPort = ServiceCatalog.Create(MakeContext(appDir, repo, state, envWithPort), out _);
        var devGateway = Find(devWithPort, "gateway");
        Assert.Equal("http://127.0.0.1:6001/health", devGateway.HealthUrl);
        Assert.Equal("6001", devGateway.Environment["WAI_GATEWAY_PORT"]);
    }

    [Fact]
    public void InstalledLayoutReportsMissingAddinServerButStillEnablesGateway()
    {
        using var temp = new TempDirectory();
        var app = CreateInstalledApp(temp, withAddin: false);
        var services = ServiceCatalog.Create(MakeContext(app, temp.Combine("empty-repo"), temp.Combine("state")), out var notes);

        Assert.False(services.Any(s => s.Name == "addin"));
        Assert.True(notes.Any(n => n.Contains("addin 静态/代理服务未找到", StringComparison.Ordinal)), "缺少加载项服务时必须在诊断里如实报告：" + string.Join(" | ", notes));
        Assert.True(Find(services, "gateway").EnabledByDefault, "install.json/安装目录特征仍应识别为安装布局");
    }

    [Fact]
    public void EmptyLayoutReportsDiagnosticsInsteadOfSilentlySucceeding()
    {
        using var temp = new TempDirectory();
        var services = ServiceCatalog.Create(MakeContext(temp.Combine("empty-app"), temp.Combine("empty-repo"), temp.Combine("state")), out var notes);
        Assert.Equal(0, services.Count);
        Assert.True(notes.Any(n => n.Contains("word-bridge 未找到", StringComparison.Ordinal)));
        Assert.True(notes.Any(n => n.Contains("gateway 未找到", StringComparison.Ordinal)));
    }

    [Fact]
    public void HealthModeSelectionIsExplicitAndPortFileDefaultsToNamePlusPort()
    {
        var plain = new ServiceDefinition { Name = "pdf-analyzer", FileName = "x" };
        Assert.Equal(HealthCheckMode.PortFile, plain.HealthCheckMode);
        Assert.Equal("pdf-analyzer.port", plain.ResolvePortFileName());

        var explicitName = new ServiceDefinition { Name = "word-bridge", FileName = "x", PortFileName = "bridge.port" };
        Assert.Equal(HealthCheckMode.PortFile, explicitName.HealthCheckMode);
        Assert.Equal("bridge.port", explicitName.ResolvePortFileName());

        var staticUrl = new ServiceDefinition { Name = "gateway", FileName = "x", HealthUrl = "http://127.0.0.1:5178/health" };
        Assert.Equal(HealthCheckMode.HttpUrl, staticUrl.HealthCheckMode);
        // 固定 URL 优先于端口文件（端口文件仅作回退信息保留）。
        var both = staticUrl with { PortFileName = "gateway.port" };
        Assert.Equal(HealthCheckMode.HttpUrl, both.HealthCheckMode);

        var liveness = new ServiceDefinition { Name = "addon", FileName = "x", LivenessOnly = true };
        Assert.Equal(HealthCheckMode.ProcessOnly, liveness.HealthCheckMode);
        // 显式 LivenessOnly 优先于其它配置。
        var livenessWithUrl = liveness with { HealthUrl = "http://127.0.0.1:1/health" };
        Assert.Equal(HealthCheckMode.ProcessOnly, livenessWithUrl.HealthCheckMode);
    }
}
