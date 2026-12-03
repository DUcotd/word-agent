using WordBridge.Security;

namespace WordBridge.Tests;

/// <summary>鉴权规则测试：与契约「通用头」逐条对应。</summary>
public sealed class SecurityTests
{
    private static BridgeAuthenticator MakeAuth(BridgeSecurityOptions? options = null)
    {
        return new BridgeAuthenticator(options ?? new BridgeSecurityOptions(), "test-token-fixed");
    }

    private static string Now() => DateTimeOffset.UtcNow.ToUnixTimeMilliseconds().ToString();

    [Fact]
    public void AuthenticateAcceptsValidRequest()
    {
        var auth = MakeAuth();
        var result = auth.Authenticate("https://localhost:3000", "test-token-fixed", Now(), Guid.NewGuid().ToString("N"));
        Assert.True(result.Ok, result.Reason);
    }

    [Fact]
    public void AuthenticateRejectsMissingToken()
    {
        var result = MakeAuth().Authenticate("https://localhost:3000", null, Now(), Guid.NewGuid().ToString("N"));
        Assert.False(result.Ok);
        Assert.Contains("Token", result.Reason);
    }

    [Fact]
    public void AuthenticateRejectsWrongToken()
    {
        var result = MakeAuth().Authenticate("https://localhost:3000", "wrong", Now(), Guid.NewGuid().ToString("N"));
        Assert.False(result.Ok);
    }

    [Fact]
    public void AuthenticateRejectsForeignOrigin()
    {
        var result = MakeAuth().Authenticate("https://evil.example.com", "test-token-fixed", Now(), Guid.NewGuid().ToString("N"));
        Assert.False(result.Ok);
        Assert.Contains("Origin", result.Reason);
    }

    [Fact]
    public void AuthenticateRejectsMissingOrigin()
    {
        var result = MakeAuth().Authenticate(null, "test-token-fixed", Now(), Guid.NewGuid().ToString("N"));
        Assert.False(result.Ok);
    }

    [Fact]
    public void AuthenticateRejectsStaleTimestamp()
    {
        var stale = (DateTimeOffset.UtcNow.ToUnixTimeMilliseconds() - 120_000).ToString();
        var result = MakeAuth().Authenticate("https://localhost:3000", "test-token-fixed", stale, Guid.NewGuid().ToString("N"));
        Assert.False(result.Ok);
        Assert.Contains("Timestamp", result.Reason);
    }

    [Fact]
    public void AuthenticateRejectsFutureTimestamp()
    {
        var future = (DateTimeOffset.UtcNow.ToUnixTimeMilliseconds() + 120_000).ToString();
        var result = MakeAuth().Authenticate("https://localhost:3000", "test-token-fixed", future, Guid.NewGuid().ToString("N"));
        Assert.False(result.Ok);
    }

    [Fact]
    public void AuthenticateRejectsNonNumericTimestamp()
    {
        var result = MakeAuth().Authenticate("https://localhost:3000", "test-token-fixed", "not-a-number", Guid.NewGuid().ToString("N"));
        Assert.False(result.Ok);
    }

    [Fact]
    public void AuthenticateRejectsMissingNonce()
    {
        var result = MakeAuth().Authenticate("https://localhost:3000", "test-token-fixed", Now(), null);
        Assert.False(result.Ok);
        Assert.Contains("Nonce", result.Reason);
    }

    [Fact]
    public void AuthenticateRejectsNonceReplay()
    {
        var auth = MakeAuth();
        var nonce = Guid.NewGuid().ToString("N");
        var first = auth.Authenticate("https://localhost:3000", "test-token-fixed", Now(), nonce);
        var second = auth.Authenticate("https://localhost:3000", "test-token-fixed", Now(), nonce);
        Assert.True(first.Ok);
        Assert.False(second.Ok);
        Assert.Contains("nonce", second.Reason!.ToLowerInvariant());
    }

    [Fact]
    public void OriginWhitelistAcceptsLoopbackVariants()
    {
        var auth = MakeAuth();
        Assert.True(auth.OriginAllowed("https://localhost:3000"));
        Assert.True(auth.OriginAllowed("http://localhost:5173"));
        Assert.True(auth.OriginAllowed("https://127.0.0.1:8443"));
        Assert.True(auth.OriginAllowed("http://127.0.0.1:8080"));
    }

    [Fact]
    public void OriginWhitelistRejectsEverythingElse()
    {
        var auth = MakeAuth();
        Assert.False(auth.OriginAllowed("https://example.com"));
        Assert.False(auth.OriginAllowed("https://localhost.evil.com"));
        Assert.False(auth.OriginAllowed(""));
        Assert.False(auth.OriginAllowed(null));
    }

    [Fact]
    public void NonceCacheRejectsReplayInsideWindow()
    {
        var cache = new NonceCache(ttlSeconds: 60);
        Assert.True(cache.CheckAndAdd("n1", 1_000_000));
        Assert.False(cache.CheckAndAdd("n1", 1_000_000));
        Assert.False(cache.CheckAndAdd("n1", 1_030_000));
    }

    [Fact]
    public void NonceCacheAcceptsReuseAfterTtl()
    {
        var cache = new NonceCache(ttlSeconds: 60);
        Assert.True(cache.CheckAndAdd("n1", 1_000_000));
        // 超过 TTL 后必须允许再次使用，否则合法重发会被误判为重放。
        // 注意淘汰按时间节流（每秒最多扫描一次），因此这里跨过 2 秒。
        Assert.True(cache.CheckAndAdd("n1", 1_000_000 + 61_000 + 2_000));
    }

    [Fact]
    public void NonceCacheDoesNotGrowUnbounded()
    {
        var cache = new NonceCache(ttlSeconds: 1);
        for (var i = 0; i < 50; i++)
        {
            cache.CheckAndAdd($"n{i}", 1_000_000 + i * 10);
        }

        // 跨过 TTL 与节流窗口后，旧条目应被清理
        cache.CheckAndAdd("fresh", 1_000_000 + 10_000);
        Assert.True(cache.Count < 50, $"过期 nonce 应被清理，当前仍有 {cache.Count} 条");
    }
}
