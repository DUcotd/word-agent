using System.Collections.Concurrent;
using System.Security.Cryptography;
using System.Text;

namespace WordBridge.Security;

/// <summary>Bridge 安全配置。与 PDF Analyzer 保持同一套规则（契约「通用头」）。</summary>
public sealed class BridgeSecurityOptions
{
    /// <summary>允许的时钟偏差，毫秒。契约要求 60s。</summary>
    public long MaxClockSkewMs { get; set; } = 60_000;

    /// <summary>nonce 保留窗口，秒。契约要求 5 分钟。</summary>
    public int NonceTtlSeconds { get; set; } = 300;

    /// <summary>Origin 白名单前缀。</summary>
    public string[] AllowedOriginPrefixes { get; set; } =
    {
        "https://localhost:",
        "https://localhost/",
        "http://localhost:",
        "http://localhost/",
        "https://127.0.0.1:",
        "https://127.0.0.1/",
        "http://127.0.0.1:",
        "http://127.0.0.1/",
    };

    /// <summary>是否强制要求 Origin（默认 true；测试可用 curl 时关闭）。</summary>
    public bool RequireOrigin { get; set; } = true;
}

/// <summary>
/// nonce 去重缓存：线程安全、按时间窗口淘汰。
/// 为什么自己实现：只依赖 BCL，不引入额外包，且规则必须与 PDF Analyzer 完全一致。
/// </summary>
public sealed class NonceCache
{
    private readonly ConcurrentDictionary<string, long> _seen = new(StringComparer.Ordinal);
    private readonly long _ttlMs;
    private long _lastEvictMs;

    /// <summary>淘汰扫描的最小间隔，避免每个请求都全表扫描。</summary>
    private const long EvictIntervalMs = 1000;

    public NonceCache(int ttlSeconds)
    {
        _ttlMs = ttlSeconds * 1000L;
    }

    /// <summary>当前缓存条数（诊断用）。</summary>
    public int Count => _seen.Count;

    /// <summary>返回 true 表示首次出现；false 表示重放。</summary>
    public bool CheckAndAdd(string nonce, long nowMs)
    {
        EvictExpired(nowMs);
        return _seen.TryAdd(nonce, nowMs);
    }

    /// <summary>
    /// 清理超过 TTL 的 nonce。
    ///
    /// 必须按时间而不是按条目数触发：如果只在缓存很大时才清理，
    /// 小规模流量下过期 nonce 会一直留着，导致"5 分钟防重放窗口"被无限延长，
    /// 用户正常重发请求会被误判为重放。这里按时间节流（每秒最多一次扫描）。
    /// </summary>
    private void EvictExpired(long nowMs)
    {
        var last = Interlocked.Read(ref _lastEvictMs);
        if (nowMs - last < EvictIntervalMs)
        {
            return;
        }

        if (Interlocked.CompareExchange(ref _lastEvictMs, nowMs, last) != last)
        {
            return; // 其他线程已在扫描
        }

        foreach (var pair in _seen)
        {
            if (nowMs - pair.Value > _ttlMs)
            {
                _seen.TryRemove(pair.Key, out _);
            }
        }
    }
}

/// <summary>鉴权结果。</summary>
public readonly record struct AuthResult(bool Ok, string? Reason)
{
    public static AuthResult Success() => new(true, null);

    public static AuthResult Fail(string reason) => new(false, reason);
}

/// <summary>本地桥鉴权：token / 时间戳 / nonce / Origin。</summary>
public sealed class BridgeAuthenticator
{
    private readonly BridgeSecurityOptions _options;
    private readonly string _token;

    /// <summary>
    /// 当前生效的 token。
    ///
    /// 暴露它是为了让启动序列能"强制求值"——token 在 DI 工厂里创建，而 /health 不需要鉴权，
    /// 若没有别处触发工厂，token 文件就永远不会落盘，加载项拿不到凭证。
    /// </summary>
    public string Token => _token;
    private readonly NonceCache _nonces;

    public BridgeAuthenticator(BridgeSecurityOptions options, string token)
    {
        _options = options;
        _token = token;
        _nonces = new NonceCache(options.NonceTtlSeconds);
    }

    /// <summary>执行完整鉴权。</summary>
    public AuthResult Authenticate(string? origin, string? token, string? timestamp, string? nonce)
    {
        if (_options.RequireOrigin && !OriginAllowed(origin))
        {
            return AuthResult.Fail("Origin 不在白名单内");
        }

        if (!TokenMatches(token))
        {
            return AuthResult.Fail("X-WAI-Token 无效");
        }

        if (!TimestampFresh(timestamp, out var reason))
        {
            return AuthResult.Fail(reason);
        }

        if (string.IsNullOrWhiteSpace(nonce))
        {
            return AuthResult.Fail("缺少 X-WAI-Nonce");
        }

        var now = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
        if (!_nonces.CheckAndAdd(nonce!, now))
        {
            return AuthResult.Fail("nonce 重放");
        }

        return AuthResult.Success();
    }

    /// <summary>Origin 必须命中白名单前缀；缺省一律拒绝。</summary>
    public bool OriginAllowed(string? origin)
    {
        if (string.IsNullOrWhiteSpace(origin))
        {
            return false;
        }

        foreach (var prefix in _options.AllowedOriginPrefixes)
        {
            if (origin.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>常量时间比较，避免时间侧信道。</summary>
    private bool TokenMatches(string? provided)
    {
        if (string.IsNullOrEmpty(provided))
        {
            return false;
        }

        var a = Encoding.UTF8.GetBytes(_token);
        var b = Encoding.UTF8.GetBytes(provided.Trim());
        return CryptographicOperations.FixedTimeEquals(a, b);
    }

    private bool TimestampFresh(string? timestamp, out string reason)
    {
        if (string.IsNullOrWhiteSpace(timestamp) || !long.TryParse(timestamp, out var value))
        {
            reason = "缺少或非法的 X-WAI-Timestamp";
            return false;
        }

        var now = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
        if (Math.Abs(now - value) > _options.MaxClockSkewMs)
        {
            reason = $"X-WAI-Timestamp 偏差超过 {_options.MaxClockSkewMs}ms";
            return false;
        }

        reason = string.Empty;
        return true;
    }
}
