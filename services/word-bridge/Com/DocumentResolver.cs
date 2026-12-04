using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Security.Cryptography;
using System.Text;
using WordBridge.Models;

namespace WordBridge.Com;

/// <summary>
/// 通过 OLE 运行对象表（ROT）枚举所有 Word.Application 实例与其文档。
///
/// 为什么不用 GetActiveObject / ActiveDocument：
/// 用户可能同时打开多个 Word 实例或切换活动窗口，活动文档并不等于"任务窗格所在的那个文档"。
/// 计划 4.9.4 明确要求：写入请求必须携带 sessionId + documentHash + operationKey，
/// Bridge 重新解析目标文档；无法唯一确定时返回 409，绝不写入。
///
/// <b>实测状态（本机 2026-12-02，Windows 11 + Word 16.0.20326）</b>：
/// 从独立 .NET 进程枚举 ROT 返回 TOTAL=0，即便 Word 实例正在运行；
/// 而同一台机器上 PowerShell 宿主内的 <c>Marshal.GetActiveObject</c> 可以拿到实例。
/// 因此本实现会在 ROT 为空时**如实返回空列表**，并在 /health 中给出降级说明，
/// 不伪造文档列表。
/// </summary>
public sealed class DocumentResolver
{
    [DllImport("ole32.dll")]
    private static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable pprot);

    /// <summary>
    /// 枚举 ROT 中所有 Word.Application 实例。
    /// 必须在 STA 线程上调用（由 <see cref="StaTaskQueue"/> 保证）。
    /// </summary>
    /// <param name="maxInstances">最多枚举的实例数，防止异常环境下无限循环。</param>
    public IReadOnlyList<WordInstanceHandle> EnumerateWordInstances(int maxInstances = 8)
    {
        var result = new List<WordInstanceHandle>();
        IRunningObjectTable? rot = null;
        IEnumMoniker? enumMoniker = null;
        try
        {
            if (GetRunningObjectTable(0, out rot) != 0 || rot is null)
            {
                return result;
            }

            rot.EnumRunning(out enumMoniker);
            if (enumMoniker is null)
            {
                return result;
            }

            var monikers = new IMoniker[1];
            while (result.Count < maxInstances && enumMoniker.Next(1, monikers, IntPtr.Zero) == 0)
            {
                var moniker = monikers[0];
                if (moniker is null)
                {
                    continue;
                }

                string displayName;
                try
                {
                    moniker.GetDisplayName(null, null, out displayName);
                }
                catch
                {
                    continue;
                }

                // Word 的 ROT 名形如 "!{00020906-0000-0000-C000-000000000046}"（Documents）
                // 或 "Word.Application.16" / 文档全名。只取 ProgID 匹配的 Application 项。
                if (!LooksLikeWordApplication(displayName))
                {
                    continue;
                }

                if (rot.GetObject(moniker, out var com) != 0 || com is null)
                {
                    continue;
                }

                result.Add(new WordInstanceHandle(displayName, com));
            }
        }
        catch
        {
            // ROT 枚举失败属于环境问题，交由上层记录并降级为空列表
        }
        finally
        {
            if (enumMoniker is not null && Marshal.IsComObject(enumMoniker))
            {
                Marshal.ReleaseComObject(enumMoniker);
            }

            if (rot is not null && Marshal.IsComObject(rot))
            {
                Marshal.ReleaseComObject(rot);
            }
        }

        return result;
    }

    /// <summary>
    /// 判断 ROT 显示名是否指向一个 Word.Application 实例。
    /// Word 在 ROT 中通常登记为 <c>!{00020906-...}</c>（文档级）或带 "Word.Application" 的字符串。
    /// </summary>
    private static bool LooksLikeWordApplication(string displayName)
    {
        if (string.IsNullOrEmpty(displayName))
        {
            return false;
        }

        return displayName.Contains("Word.Application", StringComparison.OrdinalIgnoreCase)
               || displayName.StartsWith("!{00020906-", StringComparison.OrdinalIgnoreCase)
               || displayName.StartsWith("!{000209FF-", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// 把一个 Word.Application 实例展开成文档会话列表。
    /// 任何单个文档读取失败都只跳过该文档，不影响其他文档（Word 可能正在弹模态框）。
    /// </summary>
    public IReadOnlyList<BridgeSessionInfo> DescribeInstance(WordInstanceHandle instance, string instanceId)
    {
        var sessions = new List<BridgeSessionInfo>();
        object? documents = null;
        try
        {
            documents = ComBridge.Get(instance.Application, "Documents");
            if (documents is null)
            {
                return sessions;
            }

            var count = ComBridge.GetInt(documents, "Count");
            for (var i = 1; i <= count; i++)
            {
                object? document = null;
                try
                {
                    document = ComBridge.Get(documents, "Item", i);
                    if (document is null)
                    {
                        continue;
                    }

                    sessions.Add(DescribeDocument(document, instanceId, i));
                }
                catch
                {
                    // 单个文档不可读（受保护视图/正在加载）时跳过
                }
                finally
                {
                    ComBridge.Release(document);
                }
            }
        }
        catch
        {
            // 实例不可访问（Word 忙/权限不足）时返回已收集到的部分
        }
        finally
        {
            ComBridge.Release(documents);
        }

        return sessions;
    }

    /// <summary>读取单个文档的身份信息。</summary>
    private static BridgeSessionInfo DescribeDocument(object document, string instanceId, int indexInInstance)
    {
        var rawFullName = ComBridge.GetString(document, "FullName");
        var paragraphCount = 0;
        try
        {
            var paragraphs = ComBridge.Get(document, "Paragraphs");
            if (paragraphs is not null)
            {
                paragraphCount = ComBridge.GetInt(paragraphs, "Count");
                ComBridge.Release(paragraphs);
            }
        }
        catch
        {
            paragraphCount = 0;
        }

        var saved = ComBridge.GetBool(document, "Saved", fallback: true);
        var readOnly = ComBridge.GetBool(document, "ReadOnly");
        var name = ComBridge.GetString(document, "Name") ?? $"document{indexInInstance}";

        // 未保存文档的 FullName 是 "文档1" 这样的显示名而非路径；用 IsPathLike 区分，
        // 否则 UI 会把显示名当成路径去匹配，导致误绑。
        var fullName = IsPathLike(rawFullName) ? rawFullName : null;

        return new BridgeSessionInfo
        {
            DocumentId = MakeDocumentId(instanceId, indexInInstance, fullName ?? name),
            FullName = fullName,
            Saved = saved,
            ReadOnly = readOnly,
            WindowHwnd = TryGetWindowHwnd(document),
            WordInstanceId = instanceId,
            ParagraphCount = paragraphCount,
            Fingerprint = ComputeFingerprint(document, paragraphCount),
        };
    }

    /// <summary>判断字符串是否是文件系统路径（含目录分隔符或盘符）。</summary>
    public static bool IsPathLike(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return false;
        }

        return value.Contains('\\') || value.Contains('/') || (value.Length > 2 && value[1] == ':');
    }

    /// <summary>
    /// 读取文档窗口句柄。Document.Windows[1].Hwnd 是 COM 层最可靠的窗口标识；
    /// 拿不到时返回 null，绝不猜。
    /// </summary>
    private static string? TryGetWindowHwnd(object document)
    {
        object? windows = null;
        object? window = null;
        try
        {
            windows = ComBridge.Get(document, "Windows");
            if (windows is null || ComBridge.GetInt(windows, "Count") < 1)
            {
                return null;
            }

            window = ComBridge.Get(windows, "Item", 1);
            if (window is null)
            {
                return null;
            }

            var hwnd = ComBridge.Get(window, "Hwnd");
            if (hwnd is null)
            {
                return null;
            }

            var value = Convert.ToInt64(hwnd);
            return value <= 0 ? null : $"0x{value:X8}";
        }
        catch
        {
            return null;
        }
        finally
        {
            ComBridge.Release(window);
            ComBridge.Release(windows);
        }
    }

    /// <summary>
    /// 对外暴露的文档指纹：写入前核对版本、写入后推进版本都用它。
    ///
    /// 与 <c>BridgeSessionInfo.Fingerprint</c> 是同一个函数——两处各算一遍的话，
    /// "写入前"与"会话列表里看到的"永远对不上，核对就变成了摆设。
    /// </summary>
    public static string? FingerprintOf(object document)
    {
        try
        {
            var paragraphs = ComBridge.Get(document, "Paragraphs");
            var count = paragraphs is null ? 0 : ComBridge.GetInt(paragraphs, "Count");
            ComBridge.Release(paragraphs);
            return ComputeFingerprint(document, count);
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// 内容指纹：对 (段落数, 首段哈希, 末段哈希, 样式集合哈希) 组合哈希。
    /// 与 <c>@word-agent/intel</c> 的 <c>documentFingerprint</c> 语义一致（计划 4.9.2 第 2 步）。
    /// </summary>
    private static string ComputeFingerprint(object document, int paragraphCount)
    {
        try
        {
            var first = ReadParagraphText(document, 1);
            var last = ReadParagraphText(document, Math.Max(1, paragraphCount));
            var styles = ReadStyleIds(document);
            var combined = $"{paragraphCount}|{HashText(first)}|{HashText(last)}|{HashText(styles)}";
            return "sha256:" + HashText(combined);
        }
        catch
        {
            return "sha256:unavailable";
        }
    }

    private static string ReadParagraphText(object document, int index)
    {
        object? paragraphs = null;
        object? paragraph = null;
        object? range = null;
        try
        {
            paragraphs = ComBridge.Get(document, "Paragraphs");
            if (paragraphs is null)
            {
                return string.Empty;
            }

            var count = ComBridge.GetInt(paragraphs, "Count");
            if (count < 1)
            {
                return string.Empty;
            }

            paragraph = ComBridge.Get(paragraphs, "Item", Math.Clamp(index, 1, count));
            if (paragraph is null)
            {
                return string.Empty;
            }

            range = ComBridge.Get(paragraph, "Range");
            var text = range is null ? null : ComBridge.GetString(range, "Text");
            return NormalizeText(text);
        }
        catch
        {
            return string.Empty;
        }
        finally
        {
            ComBridge.Release(range);
            ComBridge.Release(paragraph);
            ComBridge.Release(paragraphs);
        }
    }

    /// <summary>样式集合：只取样式名排序后拼接，不读取样式定义，避免大文档开销。</summary>
    private static string ReadStyleIds(object document)
    {
        object? styles = null;
        try
        {
            styles = ComBridge.Get(document, "Styles");
            if (styles is null)
            {
                return string.Empty;
            }

            var count = ComBridge.GetInt(styles, "Count");
            var names = new List<string>();
            for (var i = 1; i <= count; i++)
            {
                object? style = null;
                try
                {
                    style = ComBridge.Get(styles, "Item", i);
                    var name = style is null ? null : ComBridge.GetString(style, "NameLocal");
                    if (!string.IsNullOrWhiteSpace(name))
                    {
                        names.Add(name!);
                    }
                }
                catch
                {
                    // 个别样式不可读时忽略
                }
                finally
                {
                    ComBridge.Release(style);
                }
            }

            names.Sort(StringComparer.Ordinal);
            return string.Join("\u001f", names);
        }
        catch
        {
            return string.Empty;
        }
        finally
        {
            ComBridge.Release(styles);
        }
    }

    /// <summary>文本规范化：折叠空白并 trim，避免 Word 的段落标记影响哈希。</summary>
    public static string NormalizeText(string? text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return string.Empty;
        }

        var builder = new StringBuilder(text.Length);
        var lastWasSpace = false;
        foreach (var ch in text)
        {
            // Word 用 CR 表示段落标记、BEL 表示单元格标记，统一视为空白
            if (ch is '\r' or '\n' or '\t' or '\a' or ' ' || char.IsWhiteSpace(ch))
            {
                if (!lastWasSpace)
                {
                    builder.Append(' ');
                    lastWasSpace = true;
                }

                continue;
            }

            builder.Append(ch);
            lastWasSpace = false;
        }

        return builder.ToString().Trim();
    }

    /// <summary>SHA-256 小写十六进制。</summary>
    public static string HashText(string text)
    {
        var bytes = SHA256.HashData(Encoding.UTF8.GetBytes(text));
        return Convert.ToHexString(bytes).ToLowerInvariant();
    }

    /// <summary>文档标识：实例 ID + 序号 + 路径哈希，保证进程内稳定且不含正文信息。</summary>
    private static string MakeDocumentId(string instanceId, int index, string identity)
    {
        var digest = HashText($"{instanceId}|{index}|{identity}")[..8];
        return $"d_{digest}";
    }
}

/// <summary>一个 ROT 中发现的 Word.Application 实例。</summary>
public sealed class WordInstanceHandle : IDisposable
{
    public WordInstanceHandle(string displayName, object application)
    {
        DisplayName = displayName;
        Application = application;
        InstanceId = "w_" + DocumentResolver.HashText(displayName)[..6];
    }

    /// <summary>ROT 中的显示名，用于审计。</summary>
    public string DisplayName { get; }

    /// <summary>Word.Application COM 对象。</summary>
    public object Application { get; }

    /// <summary>实例标识，例如 "w_7f3c1a"。</summary>
    public string InstanceId { get; }

    public void Dispose()
    {
        ComBridge.Release(Application);
    }
}
