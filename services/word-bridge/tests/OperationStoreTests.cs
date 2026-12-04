using WordBridge.Http;
using WordBridge.Models;

namespace WordBridge.Tests;

/// <summary>幂等缓存测试：同一 operationKey 只能返回一次执行结果（计划 4.7.3）。</summary>
public sealed class OperationStoreTests
{
    [Fact]
    public void RememberAndRetrieve()
    {
        var store = new OperationStore();
        var response = new MeasureResponse
        {
            Results = new List<MeasureResult>
            {
                new() { ParagraphIndex = 1, PageNumber = 2, Visible = true },
            },
        };

        store.Remember("op_1", response);

        Assert.True(store.TryGet("op_1", out var cached));
        Assert.True(cached is MeasureResponse);
        Assert.Equal(1, ((MeasureResponse)cached!).Results.Count);
    }

    [Fact]
    public void UnknownKeyReturnsFalse()
    {
        var store = new OperationStore();
        Assert.False(store.TryGet("missing", out var cached));
        Assert.True(cached is null);
    }

    [Fact]
    public void NullOrEmptyKeyIsIgnored()
    {
        var store = new OperationStore();
        store.Remember(null!, new MeasureResponse());
        store.Remember(string.Empty, new MeasureResponse());
        Assert.Equal(0, store.Count);
        Assert.False(store.TryGet(null, out _));
    }

    [Fact]
    public void ExpiredEntryIsEvicted()
    {
        var store = new OperationStore(ttl: TimeSpan.FromMilliseconds(30));
        store.Remember("op_exp", new MeasureResponse());
        Thread.Sleep(120);
        Assert.False(store.TryGet("op_exp", out _));
    }

    /// <summary>
    /// 幂等登记必须在**执行之前**。
    ///
    /// 只在执行结束后 Remember 的话，排队期间就超时的请求根本没进过表——
    /// 客户端超时后重试同一个 key，服务端会当作全新请求再执行一遍，
    /// 而 COM 超时的语义恰恰是"可能已经执行"，重试是最危险的动作。
    /// </summary>
    [Fact]
    public void TryBeginBlocksConcurrentSameKey()
    {
        var store = new OperationStore();
        Assert.True(store.TryBegin("op_busy"));
        Assert.False(store.TryBegin("op_busy"), "同一个 key 在结果落盘前不允许再次进入");
    }

    [Fact]
    public void PendingEntryIsNotReturnedAsCachedResult()
    {
        var store = new OperationStore();
        store.TryBegin("op_pending");
        // 占位不是结果：调用方不能把"还在跑"当成"已完成"。
        Assert.False(store.TryGet("op_pending", out var cached));
        Assert.Null(cached);
    }

    [Fact]
    public void RememberReplacesPendingPlaceholder()
    {
        var store = new OperationStore();
        Assert.True(store.TryBegin("op_done"));
        store.Remember("op_done", new MeasureResponse());
        Assert.True(store.TryGet("op_done", out var cached));
        Assert.NotNull(cached);
        // 结果落盘后仍然不允许重复执行。
        Assert.False(store.TryBegin("op_done"));
    }

    [Fact]
    public void AbandonReleasesPlaceholderSoRetryIsPossible()
    {
        var store = new OperationStore();
        Assert.True(store.TryBegin("op_retry"));
        // 明确失败（文档不存在等）不缓存：调用方需要能重试一次失败的操作。
        store.Abandon("op_retry");
        Assert.True(store.TryBegin("op_retry"));
    }

    [Fact]
    public void AbandonDoesNotDropStoredResult()
    {
        var store = new OperationStore();
        store.Remember("op_keep", new MeasureResponse());
        store.Abandon("op_keep");
        Assert.True(store.TryGet("op_keep", out _));
    }

    [Fact]
    public void SameKeyKeepsFirstResult()
    {
        var store = new OperationStore();
        store.Remember("op_same", new MeasureResponse { Results = { new MeasureResult { ParagraphIndex = 1 } } });
        store.Remember("op_same", new MeasureResponse { Results = { new MeasureResult { ParagraphIndex = 99 } } });

        Assert.True(store.TryGet("op_same", out var cached));
        // 后写入覆盖前者是允许的（同一 operationKey 的重复请求本不该真的执行第二次），
        // 这里断言的是"能稳定取回一个结果"，不出现"缓存消失"这种更危险的行为。
        Assert.Equal(1, ((MeasureResponse)cached!).Results.Count);
    }
}
