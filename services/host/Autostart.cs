using Microsoft.Win32;

namespace WordAgentHost;

/// <summary>
/// 开机自启开关（HKCU\Software\Microsoft\Windows\CurrentVersion\Run）。
///
/// 为什么用 HKCU 而不是计划任务/服务：个人本地安装场景下用户级自启不需要管理员权限，
/// 卸载时也只需删一个注册表值；真正的服务化留给 Phase 6 的安装包。
/// </summary>
public static class Autostart
{
    private const string RunKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
    private const string ValueName = "WordAgentHost";

    /// <summary>当前是否已开启自启。</summary>
    public static bool IsEnabled()
    {
        if (!OperatingSystem.IsWindows())
        {
            return false;
        }

        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(RunKeyPath, writable: false);
            return key?.GetValue(ValueName) is string value && !string.IsNullOrWhiteSpace(value);
        }
        catch (Exception)
        {
            return false;
        }
    }

    /// <summary>读取自启命令行。</summary>
    public static string? ReadCommand()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(RunKeyPath, writable: false);
            return key?.GetValue(ValueName) as string;
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>开启或关闭自启；返回是否成功。</summary>
    public static bool Set(bool enabled, string? executablePath = null)
    {
        if (!OperatingSystem.IsWindows())
        {
            return false;
        }

        try
        {
            using var key = Registry.CurrentUser.CreateSubKey(RunKeyPath, writable: true);
            if (key is null)
            {
                return false;
            }

            if (enabled)
            {
                var path = executablePath ?? Environment.ProcessPath;
                if (string.IsNullOrWhiteSpace(path))
                {
                    return false;
                }

                // 托盘模式自启：用户看不到黑窗口
                key.SetValue(ValueName, $"\"{path}\" --tray", RegistryValueKind.String);
            }
            else
            {
                key.DeleteValue(ValueName, throwOnMissingValue: false);
            }

            return true;
        }
        catch (Exception)
        {
            return false;
        }
    }
}
