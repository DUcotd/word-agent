using System.Collections.Concurrent;
using WordBridge.Models;

namespace WordBridge.Com;

/// <summary>
/// 进程内的文档会话表：把 <c>documentId</c> 映射到"第几个 Word 实例的第几个文档"。
///
/// 为什么缓存 documentId 而不是缓存 COM 对象：
/// Word 的 Document 对象在文档关闭后失效，长期持有会阻止文档释放并可能崩溃 Word。
/// 因此每次请求都**重新从 ROT 解析**并核对指纹，缓存的只是"解析线索"。
/// </summary>
public sealed class WordSessionRegistry
{
    private readonly ConcurrentDictionary<string, SessionRecord> _sessions = new(StringComparer.Ordinal);

    /// <summary>最近一次枚举结果（供 /health 的 documentCount 使用，避免每次探活都打 COM）。</summary>
    public int LastDocumentCount { get; set; }

    /// <summary>记录或更新一个会话。</summary>
    public void Upsert(BridgeSessionInfo info, string bindingMethod)
    {
        _sessions[info.DocumentId] = new SessionRecord
        {
            Info = info,
            BindingMethod = bindingMethod,
            BoundAt = DateTimeOffset.UtcNow,
        };
    }

    /// <summary>按 documentId 取会话记录。</summary>
    public SessionRecord? TryGet(string documentId)
    {
        return _sessions.TryGetValue(documentId, out var record) ? record : null;
    }

    /// <summary>按路径查找已绑定会话（路径比较不区分大小写，Windows 语义）。</summary>
    public SessionRecord? FindByFullName(string fullName)
    {
        return _sessions.Values.FirstOrDefault(
            s => string.Equals(s.Info.FullName, fullName, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>按指纹查找已绑定会话。</summary>
    public IReadOnlyList<SessionRecord> FindByFingerprint(string fingerprint)
    {
        return _sessions.Values
            .Where(s => string.Equals(s.Info.Fingerprint, fingerprint, StringComparison.Ordinal))
            .ToList();
    }

    /// <summary>用一次完整枚举的结果刷新会话表：移除已关闭文档，更新仍在的文档。</summary>
    public void Refresh(IEnumerable<BridgeSessionInfo> current, string bindingMethod = "path")
    {
        var list = current.ToList();
        LastDocumentCount = list.Count;
        var alive = new HashSet<string>(list.Select(s => s.DocumentId), StringComparer.Ordinal);
        foreach (var key in _sessions.Keys)
        {
            if (!alive.Contains(key))
            {
                _sessions.TryRemove(key, out _);
            }
        }

        foreach (var info in list)
        {
            _sessions[info.DocumentId] = new SessionRecord
            {
                Info = info,
                BindingMethod = _sessions.TryGetValue(info.DocumentId, out var existing)
                    ? existing.BindingMethod
                    : bindingMethod,
                BoundAt = existing?.BoundAt ?? DateTimeOffset.UtcNow,
            };
        }
    }

    /// <summary>当前所有会话。</summary>
    public IReadOnlyList<SessionRecord> All()
    {
        return _sessions.Values.OrderBy(s => s.Info.DocumentId, StringComparer.Ordinal).ToList();
    }
}

/// <summary>会话记录：文档信息 + 绑定方式 + 绑定时间。</summary>
public sealed class SessionRecord
{
    public required BridgeSessionInfo Info { get; init; }

    public required string BindingMethod { get; init; }

    public required DateTimeOffset BoundAt { get; init; }
}
