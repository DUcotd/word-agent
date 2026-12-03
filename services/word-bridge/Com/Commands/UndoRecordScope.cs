namespace WordBridge.Com.Commands;

/// <summary>
/// UndoRecord 分组撤销：把一次 EditPlan 的多个 COM 写操作合并成**一个**撤销单元。
///
/// 为什么必须分组：一次格式修改可能触碰几十个段落，如果每步一个撤销记录，
/// 用户按一次 Ctrl+Z 只撤销一步，体验与"事务"语义都不成立（计划 Phase 4 任务 1）。
///
/// 用法：<c>using var scope = UndoRecordScope.Begin(document, "WordAgent: 调整分页");</c>
/// Dispose 时自动 EndCustomRecord；未成功 Start 时 Dispose 是空操作。
/// </summary>
public sealed class UndoRecordScope : IDisposable
{
    private readonly object? _undoRecord;
    private bool _started;
    private bool _disposed;

    private UndoRecordScope(object? undoRecord, bool started)
    {
        _undoRecord = undoRecord;
        _started = started;
    }

    /// <summary>当前嵌套深度（进程级）。Word 允许多层自定义记录，深度可用于排查泄漏。</summary>
    public static int Depth => _depth;

    private static int _depth;

    /// <summary>是否成功开启记录。</summary>
    public bool Started => _started;

    /// <summary>
    /// 开启一个自定义撤销记录。
    /// Word 在保护视图、只读文档或文档正在加载时会抛异常，此时返回"未开启"的空作用域而不是让调用失败。
    /// </summary>
    public static UndoRecordScope Begin(object application, string recordName)
    {
        object? undoRecord = null;
        try
        {
            // Application.UndoRecord 在 Word 2007+ 可用；后期绑定下不存在时 Get 会抛异常
            undoRecord = ComBridge.Get(application, "UndoRecord");
            if (undoRecord is null)
            {
                return new UndoRecordScope(null, false);
            }

            ComBridge.Call(undoRecord, "StartCustomRecord", recordName);
            Interlocked.Increment(ref _depth);
            return new UndoRecordScope(undoRecord, true);
        }
        catch
        {
            ComBridge.Release(undoRecord);
            return new UndoRecordScope(null, false);
        }
    }

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        if (_started && _undoRecord is not null)
        {
            try
            {
                ComBridge.Call(_undoRecord, "EndCustomRecord");
            }
            catch
            {
                // EndCustomRecord 失败时 Word 会把未闭合记录并入下一次撤销，
                // 这里只记录深度，不抛异常打断业务流程。
            }
            finally
            {
                Interlocked.Decrement(ref _depth);
            }
        }

        ComBridge.Release(_undoRecord);
    }
}
