namespace WordAgentHost;

/// <summary>
/// 单实例守卫：用全局命名 Mutex 保证同一用户会话只有一个 WordAgentHost。
///
/// 为什么用 Global\ 前缀：Host 可能被"开机自启"和"用户手动启动"各拉起一次，
/// 只有跨会话可见的全局命名才能可靠互斥；同名 Mutex 在第二个实例中会立即抛
/// <see cref="UnauthorizedAccessException"/> 或返回 false，据此判定重复启动。
/// </summary>
public sealed class SingleInstance : IDisposable
{
    private const string MutexName = @"Global\WordAgentHost-{6C1F2A64-3F5B-4A0E-9C2D-8B7E4F1A9D33}";
    private Mutex? _mutex;
    private bool _owned;

    /// <summary>是否成功取得所有权。</summary>
    public bool IsOwner => _owned;

    /// <summary>尝试取得单实例所有权。</summary>
    public bool TryAcquire()
    {
        try
        {
            _mutex = new Mutex(initiallyOwned: true, MutexName, out var createdNew);
            _owned = createdNew;
            if (!createdNew)
            {
                _mutex.Dispose();
                _mutex = null;
            }

            return _owned;
        }
        catch (UnauthorizedAccessException)
        {
            // 已有实例持有同名 Mutex 且权限不同：视为重复启动
            _owned = false;
            return false;
        }
        catch (Exception)
        {
            _owned = false;
            return false;
        }
    }

    public void Dispose()
    {
        if (_mutex is not null)
        {
            try
            {
                if (_owned)
                {
                    _mutex.ReleaseMutex();
                }
            }
            catch (ApplicationException)
            {
                // 未持有所有权时 ReleaseMutex 会抛异常，忽略
            }

            _mutex.Dispose();
            _mutex = null;
        }

        _owned = false;
    }
}
