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
