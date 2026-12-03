using System.Collections.Concurrent;

namespace WordBridge.Com;

/// <summary>
/// 专用 STA 线程 + 任务队列。
///
/// 为什么必须这样：Word COM 对象有线程亲和性，只能在创建它的 STA 线程上调用；
/// 在线程池线程（MTA）上直接调 COM 会得到 RPC_E_WRONG_THREAD 或静默挂起。
/// 因此本服务把所有 COM 调用串行化到唯一一条 STA 线程，HTTP 线程只负责排队与等待。
///
/// 超时语义（计划 4.7.3）：<see cref="RunAsync"/> 的超时**只代表客户端放弃等待**，
/// 不代表 COM 调用没有执行。超时后工作项仍在 STA 线程上继续跑，
/// 因此调用方必须进入 Unknown 协调状态，禁止自动重试。
/// </summary>
public sealed class StaTaskQueue : IAsyncDisposable
{
    private readonly BlockingCollection<WorkItem> _queue = new(new ConcurrentQueue<WorkItem>());
    private readonly Thread _thread;
    private readonly CancellationTokenSource _shutdown = new();
    private readonly TaskCompletionSource _ready = new(TaskCreationOptions.RunContinuationsAsynchronously);

    /// <summary>STA 线程的托管线程 ID，用于审计日志证明"确实在 STA 上执行"。</summary>
    public int StaThreadId { get; private set; }

    /// <summary>STA 线程当前是否存活。</summary>
    public bool IsAlive => _thread.IsAlive;

    /// <summary>已入队但尚未完成的工作项数量（用于诊断 Word 是否卡死）。</summary>
    public int PendingCount => _queue.Count;

    public StaTaskQueue(string name = "WordBridge-STA")
    {
        _thread = new Thread(Pump)
        {
            Name = name,
            IsBackground = true,
        };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
    }

    /// <summary>等待 STA 线程完成初始化（OLE 初始化等）。</summary>
    public Task WaitReadyAsync(TimeSpan timeout)
    {
        return _ready.Task.WaitAsync(timeout);
    }

    private void Pump()
    {
        StaThreadId = Environment.CurrentManagedThreadId;
        try
        {
            // STA 线程必须先初始化 OLE，后期绑定的 IDispatch 调用才能稳定工作。
            NativeMethods.OleInitialize(IntPtr.Zero);
            _ready.TrySetResult();
        }
        catch (Exception ex)
        {
            _ready.TrySetException(ex);
            return;
        }

        try
        {
            foreach (var item in _queue.GetConsumingEnumerable(_shutdown.Token))
            {
                if (item.Cancelled)
                {
                    item.Completion.TrySetCanceled();
                    continue;
                }

                try
                {
                    var result = item.Work();
                    item.Completion.TrySetResult(result!);
                }
                catch (Exception ex)
                {
                    item.Completion.TrySetException(ex);
                }
            }
        }
        catch (OperationCanceledException)
        {
            // 正常关闭
        }
        finally
        {
            while (_queue.TryTake(out var leftover))
            {
                leftover.Completion.TrySetCanceled();
            }
        }
    }

    /// <summary>
    /// 在 STA 线程上执行一个工作项。
    /// </summary>
    /// <param name="work">要执行的工作。</param>
    /// <param name="timeout">客户端等待上限；超时抛 <see cref="StaTimeoutException"/>，但工作项仍在后台继续。</param>
    public async Task<T> RunAsync<T>(Func<T> work, TimeSpan timeout)
    {
        var item = new WorkItem(() => work()!, _shutdown.Token);
        if (!_queue.TryAdd(item))
        {
            throw new InvalidOperationException("STA 队列已关闭");
        }

        try
        {
            return (T)await item.Completion.Task.WaitAsync(timeout).ConfigureAwait(false);
        }
        catch (TimeoutException)
        {
            // 关键：不取消工作项——COM 调用可能仍在 Word 内执行，取消只会制造更混乱的状态。
            throw new StaTimeoutException(
                $"COM 调用在 {timeout.TotalMilliseconds:F0}ms 内未返回；操作可能仍在 Word 中执行，需协调状态");
        }
    }

    /// <summary>无返回值版本。</summary>
    public Task RunAsync(Action work, TimeSpan timeout)
    {
        return RunAsync<object?>(() =>
        {
            work();
            return null;
        }, timeout);
    }

    public async ValueTask DisposeAsync()
    {
        _shutdown.Cancel();
        _queue.CompleteAdding();
        // 给 STA 线程一点时间收尾；不 Join 太久，避免关闭时卡住进程。
        await Task.Run(() => _thread.Join(TimeSpan.FromSeconds(3))).ConfigureAwait(false);
        _shutdown.Dispose();
    }

    private sealed class WorkItem
    {
        public WorkItem(Func<object?> work, CancellationToken token)
        {
            Work = work;
            Cancelled = token.IsCancellationRequested;
        }

        public Func<object?> Work { get; }

        public bool Cancelled { get; }

        public TaskCompletionSource<object?> Completion { get; } =
            new(TaskCreationOptions.RunContinuationsAsynchronously);
    }
}

/// <summary>STA 调用超时。<b>不代表操作失败</b>，只代表客户端不再等待。</summary>
public sealed class StaTimeoutException : Exception
{
    public StaTimeoutException(string message) : base(message)
    {
    }
}

internal static class NativeMethods
{
    [System.Runtime.InteropServices.DllImport("ole32.dll")]
    internal static extern int OleInitialize(IntPtr pvReserved);
}
