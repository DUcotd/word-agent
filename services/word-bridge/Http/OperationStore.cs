using System.Collections.Concurrent;

namespace WordBridge.Http;

/// <summary>
/// 幂等记录：同一 operationKey 的重复请求必须返回首次结果，而不是再次执行 COM。
///
/// 为什么重要（计划 4.7.3 / 9.1「重放请求」）：网络重试、超时重发、用户重复点击
/// 都会让同一个 operationKey 到达多次；如果每次都执行，就会出现重复插入/重复分页。
/// 只缓存**成功**结果：失败不缓存，因为调用方需要能重试一次失败的操作。
/// </summary>
public sealed class OperationStore
{
    private readonly ConcurrentDictionary<string, Entry> _entries = new(StringComparer.Ordinal);
    private readonly TimeSpan _ttl;
    private readonly int _maxEntries;

    public OperationStore(TimeSpan? ttl = null, int maxEntries = 2048)
    {
        _ttl = ttl ?? TimeSpan.FromMinutes(30);
        _maxEntries = maxEntries;
    }

    /// <summary>缓存一个成功结果。</summary>
    public void Remember(string operationKey, object response)
    {
        if (string.IsNullOrWhiteSpace(operationKey))
        {
            return;
        }

        if (_entries.Count >= _maxEntries)
        {
            Evict();
        }

        _entries[operationKey] = new Entry(response, DateTimeOffset.UtcNow);
    }

    /// <summary>尝试取回首次结果。</summary>
    public bool TryGet(string? operationKey, out object? response)
    {
        response = null;
        if (string.IsNullOrWhiteSpace(operationKey))
        {
            return false;
        }

        if (!_entries.TryGetValue(operationKey!, out var entry))
        {
            return false;
        }

        if (DateTimeOffset.UtcNow - entry.StoredAt > _ttl)
        {
            _entries.TryRemove(operationKey!, out _);
            return false;
        }

        response = entry.Response;
        return true;
    }

    /// <summary>统计信息，供诊断页显示幂等缓存规模。</summary>
    public int Count => _entries.Count;

    private void Evict()
    {
        var now = DateTimeOffset.UtcNow;
        foreach (var pair in _entries)
        {
            if (now - pair.Value.StoredAt > _ttl)
            {
                _entries.TryRemove(pair.Key, out _);
            }
        }

        // 仍然超限时按时间淘汰最旧的一半，保证有界
        if (_entries.Count >= _maxEntries)
        {
            foreach (var key in _entries.OrderBy(p => p.Value.StoredAt).Take(_maxEntries / 2).Select(p => p.Key))
            {
                _entries.TryRemove(key, out _);
            }
        }
    }

    private sealed record Entry(object Response, DateTimeOffset StoredAt);
}
