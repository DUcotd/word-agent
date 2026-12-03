namespace WordAgentHost;

/// <summary>Host 启动参数。</summary>
public sealed record HostOptions
{
    /// <summary>托盘模式（Phase 6 完整实现；当前为控制台 + 状态行）。</summary>
    public bool Tray { get; init; }

    /// <summary>只启动指定服务；空表示按定义全部启动。</summary>
    public IReadOnlyList<string> Only { get; init; } = Array.Empty<string>();

    /// <summary>不启动任何子进程，只做一次环境自检后退出（CI / 诊断用）。</summary>
    public bool CheckOnly { get; init; }

    /// <summary>健康检查间隔。</summary>
    public TimeSpan HealthInterval { get; init; } = TimeSpan.FromSeconds(10);

    /// <summary>开机自启开关。</summary>
    public bool? Autostart { get; init; }

    /// <summary>解析命令行。</summary>
    public static HostOptions Parse(string[] args)
    {
        var tray = args.Any(a => a.Equals("--tray", StringComparison.OrdinalIgnoreCase));
        var checkOnly = args.Any(a => a.Equals("--check", StringComparison.OrdinalIgnoreCase));

        var only = new List<string>();
        for (var i = 0; i < args.Length - 1; i++)
        {
            if (args[i].Equals("--only", StringComparison.OrdinalIgnoreCase))
            {
                only.AddRange(args[i + 1].Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));
            }
        }

        bool? autostart = null;
        if (args.Any(a => a.Equals("--autostart-on", StringComparison.OrdinalIgnoreCase)))
        {
            autostart = true;
        }
        else if (args.Any(a => a.Equals("--autostart-off", StringComparison.OrdinalIgnoreCase)))
        {
            autostart = false;
        }

        return new HostOptions
        {
            Tray = tray,
            Only = only,
            CheckOnly = checkOnly,
            Autostart = autostart,
        };
    }
}
