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

    /// <summary>缓存一个成功结果（同时替换掉执行前的占位）。</summary>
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

        _entries[operationKey] = new Entry(response, DateTimeOffset.UtcNow, false);
    }

    /// <summary>清理过期条目；TryBegin 在登记前调用，避免占位把表撑满。</summary>
    private void Prune()
    {
        if (_entries.Count < _maxEntries)
        {
            return;
        }

        Evict();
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

        // 占位不算"有结果"：还在执行中的请求不能当成已完成返回 null。
        if (entry.IsPending)
        {
            response = null;
            return false;
        }

        response = entry.Response;
        return true;
    }

    /// <summary>
    /// 写入前**占位**：声明"这个 operationKey 正在执行"。
    ///
    /// 为什么必须在执行前登记：只在执行结束后 Remember 的话，
    /// 排队期间就超时的请求根本没进过表——客户端超时后重试同一个 key，
    /// 服务端会当作全新请求**再执行一遍**，于是同一个格式被写两次。
    /// 而 COM 超时的语义恰恰是"可能已经执行"，重试正是最危险的动作。
    ///
    /// 返回 false 表示这个 key 已经在执行或已有结果，调用方应直接返回 409
    /// （或返回已缓存的结果），**不要**再执行。
    /// </summary>
    public bool TryBegin(string? operationKey)
    {
        if (string.IsNullOrWhiteSpace(operationKey))
        {
            // 没有幂等键时无法去重；这不影响正确性，只是少一层保护。
            return true;
        }

        Prune();
        return _entries.TryAdd(operationKey!, Entry.Pending());
    }

    /// <summary>执行失败时释放占位：失败不缓存，调用方需要能重试一次失败的操作。</summary>
    public void Abandon(string? operationKey)
    {
        if (string.IsNullOrWhiteSpace(operationKey))
        {
            return;
        }

        if (_entries.TryGetValue(operationKey!, out var entry) && entry.IsPending)
        {
            _entries.TryRemove(operationKey!, out _);
        }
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

    /// <summary>一条幂等记录；IsPending=true 表示"正在执行，还没有结果"。</summary>
    private sealed record Entry(object? Response, DateTimeOffset StoredAt, bool IsPending)
    {
        public static Entry Pending() => new(null, DateTimeOffset.UtcNow, true);
    }
}
