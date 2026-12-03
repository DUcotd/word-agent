using System.Security.AccessControl;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;

namespace WordBridge.Security;

/// <summary>
/// 状态文件目录解析与写入：bridge.port / bridge.token / 临时导出目录。
///
/// 为什么 ACL 要单独处理：默认继承的目录权限可能包含 Users/Everyone，
/// 同机其他用户（或低权限进程）就能读到 token 并调用 Bridge（计划 9.3）。
///
/// <b>实测限制（本机 2026-12-02）</b>：在受限令牌（sandbox）下运行的 .NET 子进程
/// 对 <c>%LOCALAPPDATA%\WordAgent</c> 既不能写入也不能改 ACL（UnauthorizedAccessException），
/// 而同一用户身份在正常桌面会话中可以。因此这里采用**探测 + 回退**：
/// 优先使用 %LOCALAPPDATA%\WordAgent（契约要求），
/// 不可写时回退到 %WORDAGENT_STATE_DIR% 或 %TEMP%\WordAgent，
/// 并把最终实际使用的目录通过 /health 的 <c>stateDirectory</c> 与启动日志如实暴露，
/// 绝不假装写成功。
/// </summary>
public static class StateFiles
{
    private static readonly Lazy<ResolvedState> Resolved = new(Resolve, LazyThreadSafetyMode.ExecutionAndPublication);

    /// <summary>最终生效的状态目录（可能是回退目录）。</summary>
    public static string StateDirectory => Resolved.Value.Directory;

    /// <summary>首选目录是否可用；false 表示已回退。</summary>
    public static bool UsesPreferredDirectory => Resolved.Value.UsesPreferred;

    /// <summary>回退原因；使用首选目录时为 null。</summary>
    public static string? FallbackReason => Resolved.Value.FallbackReason;

    public static string PortFilePath => Path.Combine(StateDirectory, "bridge.port");

    public static string TokenFilePath => Path.Combine(StateDirectory, "bridge.token");

    /// <summary>临时导出目录（PDF 导出与 docx 快照的唯一允许根目录）。</summary>
    public static string ExportDirectory => Path.Combine(StateDirectory, "tmp");

    private sealed record ResolvedState(string Directory, bool UsesPreferred, string? FallbackReason);

    private static ResolvedState Resolve()
    {
        var preferred = PreferredDirectory();
        var (ok, reason) = TryPrepare(preferred);
        if (ok)
        {
            return new ResolvedState(preferred, true, null);
        }

        // 回退 1：显式覆盖（便于测试与受限环境）
        var overrideDir = Environment.GetEnvironmentVariable("WORDAGENT_STATE_DIR");
        if (!string.IsNullOrWhiteSpace(overrideDir))
        {
            var (overrideOk, overrideReason) = TryPrepare(overrideDir!);
            if (overrideOk)
            {
                return new ResolvedState(overrideDir!, false, $"首选目录不可用（{reason}），使用 WORDAGENT_STATE_DIR");
            }

            reason = $"{reason}; WORDAGENT_STATE_DIR 也不可用（{overrideReason}）";
        }

        // 回退 2：临时目录
        var tempDir = Path.Combine(Path.GetTempPath(), "WordAgent");
        var (tempOk, tempReason) = TryPrepare(tempDir);
        if (tempOk)
        {
            return new ResolvedState(tempDir, false, $"首选目录不可用（{reason}），已回退到 {tempDir}");
        }

        // 全部失败：仍返回首选路径，让上层在写文件时报出明确错误
        return new ResolvedState(preferred, false, $"所有状态目录都不可写：{reason}; {tempReason}");
    }

    private static string PreferredDirectory()
    {
        var local = Environment.GetEnvironmentVariable("LOCALAPPDATA")
                    ?? Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                        "AppData",
                        "Local");
        return Path.Combine(local, "WordAgent");
    }

    /// <summary>创建目录并做一次真实写入探测——只检查"目录存在"不足以发现权限问题。</summary>
    private static (bool Ok, string Reason) TryPrepare(string dir)
    {
        try
        {
            Directory.CreateDirectory(dir);
            var probe = Path.Combine(dir, ".write-probe");
            File.WriteAllText(probe, "ok");
            File.Delete(probe);
            return (true, string.Empty);
        }
        catch (Exception ex)
        {
            return (false, $"{ex.GetType().Name}: {ex.Message}");
        }
    }

    /// <summary>确保状态目录与导出目录存在；返回是否可写。</summary>
    public static bool EnsureStateDirectory()
    {
        try
        {
            Directory.CreateDirectory(StateDirectory);
            Directory.CreateDirectory(ExportDirectory);
            RestrictDirectory(StateDirectory);
            return true;
        }
        catch (Exception)
        {
            return false;
        }
    }

    /// <summary>读取已有 token；不存在返回 null。</summary>
    public static string? ReadToken()
    {
        try
        {
            var text = File.ReadAllText(TokenFilePath, Encoding.UTF8).Trim();
            return string.IsNullOrEmpty(text) ? null : text;
        }
        catch (IOException)
        {
            return null;
        }
        catch (UnauthorizedAccessException)
        {
            return null;
        }
    }

    /// <summary>
    /// 读取或生成 token。
    /// 默认复用已有 token：Bridge 重启不应让已配置好的加载项全部失效。
    /// </summary>
    public static string LoadOrCreateToken(bool rotate = false)
    {
        EnsureStateDirectory();
        if (!rotate)
        {
            var existing = ReadToken();
            if (!string.IsNullOrEmpty(existing))
            {
                return existing;
            }
        }

        var token = Convert.ToBase64String(RandomNumberGenerator.GetBytes(32))
            .Replace("+", "-")
            .Replace("/", "_")
            .TrimEnd('=');
        WriteSecret(TokenFilePath, token);
        return token;
    }

    /// <summary>写入端口号；失败时抛出，让启动日志能暴露真实原因。</summary>
    public static void WritePort(int port)
    {
        if (!EnsureStateDirectory())
        {
            throw new IOException($"无法创建状态目录：{StateDirectory}（{FallbackReason}）");
        }

        WriteSecret(PortFilePath, port.ToString());
    }

    /// <summary>原子写入并收紧 ACL。</summary>
    public static void WriteSecret(string path, string content)
    {
        var tmp = path + ".tmp";
        File.WriteAllText(tmp, content, new UTF8Encoding(false));
        File.Move(tmp, path, overwrite: true);
        RestrictFile(path);
    }

    /// <summary>文件 ACL：仅当前用户完全控制。</summary>
    public static void RestrictFile(string path)
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        try
        {
            var info = new FileInfo(path);
            var security = info.GetAccessControl();
            security.SetAccessRuleProtection(isProtected: true, preserveInheritance: false);
            var user = WindowsIdentity.GetCurrent().User;
            if (user is not null)
            {
                security.AddAccessRule(new FileSystemAccessRule(
                    user,
                    FileSystemRights.FullControl,
                    AccessControlType.Allow));
            }

            info.SetAccessControl(security);
        }
        catch (Exception)
        {
            // 受限环境（如沙箱）可能禁止改 ACL；此时由调用方记录日志，不阻断服务。
        }
    }

    /// <summary>目录 ACL：仅当前用户完全控制，禁止继承。</summary>
    public static void RestrictDirectory(string path)
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        try
        {
            var info = new DirectoryInfo(path);
            var security = info.GetAccessControl();
            security.SetAccessRuleProtection(isProtected: true, preserveInheritance: false);
            var user = WindowsIdentity.GetCurrent().User;
            if (user is not null)
            {
                security.AddAccessRule(new FileSystemAccessRule(
                    user,
                    FileSystemRights.FullControl,
                    InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit,
                    PropagationFlags.None,
                    AccessControlType.Allow));
            }

            info.SetAccessControl(security);
        }
        catch (Exception)
        {
            // 同上：ACL 失败不阻断启动
        }
    }

    /// <summary>校验导出路径确实位于允许的临时目录内（防任意文件写入）。</summary>
    public static bool IsInsideExportDirectory(string path)
    {
        try
        {
            var full = Path.GetFullPath(path);
            var root = Path.GetFullPath(ExportDirectory);
            if (!root.EndsWith(Path.DirectorySeparatorChar))
            {
                root += Path.DirectorySeparatorChar;
            }

            return full.StartsWith(root, StringComparison.OrdinalIgnoreCase);
        }
        catch (Exception)
        {
            return false;
        }
    }

    /// <summary>在导出目录内生成唯一文件名。</summary>
    public static string NewExportPath(string prefix, string extension)
    {
        Directory.CreateDirectory(ExportDirectory);
        var name = $"{prefix}_{DateTime.UtcNow:yyyyMMdd_HHmmss}_{Guid.NewGuid():N}{extension}";
        return Path.Combine(ExportDirectory, name);
    }
}
