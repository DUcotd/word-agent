using WordBridge.Com;

namespace WordBridge.Tests;

/// <summary>
/// STA 队列测试：验证"所有工作项都在同一条 STA 线程上串行执行"，
/// 以及超时语义（超时不取消工作项，只让客户端放弃等待）。
/// </summary>
public sealed class StaQueueTests
{
    [Fact]
    public async Task WorkRunsOnStaThread()
    {
        await using var queue = new StaTaskQueue();
        await queue.WaitReadyAsync(TimeSpan.FromSeconds(5));

        var state = await queue.RunAsync(
            () => (ThreadId: Environment.CurrentManagedThreadId, Apartment: System.Threading.Thread.CurrentThread.GetApartmentState()),
            TimeSpan.FromSeconds(5));

        Assert.Equal(ApartmentState.STA, state.Apartment);
        Assert.Equal(queue.StaThreadId, state.ThreadId);
    }

    [Fact]
    public async Task AllWorkItemsShareOneThread()
    {
        await using var queue = new StaTaskQueue();
        await queue.WaitReadyAsync(TimeSpan.FromSeconds(5));

        var ids = new List<int>();
        for (var i = 0; i < 20; i++)
        {
            ids.Add(await queue.RunAsync(() => Environment.CurrentManagedThreadId, TimeSpan.FromSeconds(5)));
        }

        Assert.Equal(1, ids.Distinct().Count(), "所有工作项必须落在同一条 STA 线程");
    }

    [Fact]
    public async Task ExceptionsPropagate()
    {
        await using var queue = new StaTaskQueue();
        await queue.WaitReadyAsync(TimeSpan.FromSeconds(5));

        await Assert.ThrowsAsync<InvalidOperationException>(async () =>
        {
            await queue.RunAsync<int>(() => throw new InvalidOperationException("boom"), TimeSpan.FromSeconds(5));
        });
    }

    [Fact]
    public async Task TimeoutThrowsStaTimeoutButWorkContinues()
    {
        await using var queue = new StaTaskQueue();
        await queue.WaitReadyAsync(TimeSpan.FromSeconds(5));

        var completed = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        var timeout = Assert.Throws<StaTimeoutException>(() =>
        {
            // 同步等待一个必然超时的工作项
            queue.RunAsync(
                () =>
                {
                    Thread.Sleep(300);
                    completed.TrySetResult(true);
                    return 0;
                },
                TimeSpan.FromMilliseconds(50)).GetAwaiter().GetResult();
        });

        Assert.Contains("未返回", timeout.Message);

        // 关键语义：超时不取消工作项，它最终仍会完成（COM 可能已经执行了写操作）
        Assert.True(
            await Task.WhenAny(completed.Task, Task.Delay(3000)) == completed.Task,
            "超时后工作项应继续执行直至完成");
    }

    [Fact]
    public async Task WorkIsSerializedNotParallel()
    {
        await using var queue = new StaTaskQueue();
        await queue.WaitReadyAsync(TimeSpan.FromSeconds(5));

        var concurrent = 0;
        var maxConcurrent = 0;
        var tasks = Enumerable.Range(0, 10).Select(_ => queue.RunAsync(
            () =>
            {
                var current = Interlocked.Increment(ref concurrent);
                InterlockedMax(ref maxConcurrent, current);
                Thread.Sleep(10);
                Interlocked.Decrement(ref concurrent);
                return 0;
            },
            TimeSpan.FromSeconds(10))).ToList();

        await Task.WhenAll(tasks);
        Assert.Equal(1, maxConcurrent, "STA 队列不允许并行执行工作项");
    }

    private static void InterlockedMax(ref int target, int value)
    {
        int current;
        do
        {
            current = target;
            if (value <= current)
            {
                return;
            }
        }
        while (Interlocked.CompareExchange(ref target, value, current) != current);
    }
}
