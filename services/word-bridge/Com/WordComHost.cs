using WordBridge.Models;

namespace WordBridge.Com;

/// <summary>
/// Word COM 宿主：唯一持有 STA 队列与文档解析器的门面。
///
/// 所有 COM 调用都必须经过 <see cref="StaTaskQueue"/> 串行化，
/// HTTP 层不允许直接触碰 COM 对象（这是本服务最重要的工程约束）。
/// </summary>
public sealed class WordComHost : IAsyncDisposable
{
    private readonly StaTaskQueue _queue = new();
    private readonly DocumentResolver _resolver = new();
    private readonly WordSessionRegistry _registry = new();
    private readonly ILogger<WordComHost> _logger;

    public WordComHost(ILogger<WordComHost> logger)
    {
        _logger = logger;
    }

    /// <summary>默认 COM 超时。超时只代表客户端放弃等待，不代表操作失败。</summary>
    public TimeSpan DefaultTimeout { get; set; } = TimeSpan.FromSeconds(10);

    /// <summary>STA 线程是否存活。</summary>
    public bool StaAlive => _queue.IsAlive;

    /// <summary>STA 线程 ID（审计用）。</summary>
    public int StaThreadId => _queue.StaThreadId;

    /// <summary>仍在排队的 COM 工作项数；持续大于 0 说明 Word 可能卡死。</summary>
    public int PendingCount => _queue.PendingCount;

    /// <summary>会话表（只读用途）。</summary>
    public WordSessionRegistry Registry => _registry;

    /// <summary>等待 STA 线程初始化完成。</summary>
    public Task InitializeAsync(TimeSpan timeout) => _queue.WaitReadyAsync(timeout);

    /// <summary>在 STA 线程上执行任意 COM 工作项。</summary>
    public Task<T> RunAsync<T>(Func<T> work, TimeSpan? timeout = null)
        => _queue.RunAsync(work, timeout ?? DefaultTimeout);

    /// <summary>
    /// 枚举所有 Word 实例与文档。
    /// 返回 (instances, sessions)；instances 由调用方负责释放。
    /// </summary>
    public Task<(IReadOnlyList<WordInstanceHandle> Instances, IReadOnlyList<BridgeSessionInfo> Sessions)>
        EnumerateAsync(TimeSpan? timeout = null)
    {
        return RunAsync(
            () =>
            {
                var instances = _resolver.EnumerateWordInstances();
                var sessions = new List<BridgeSessionInfo>();
                foreach (var instance in instances)
                {
                    try
                    {
                        sessions.AddRange(_resolver.DescribeInstance(instance, instance.InstanceId));
                    }
                    catch (Exception ex)
                    {
                        _logger.LogWarning(ex, "枚举 Word 实例 {InstanceId} 的文档失败", instance.InstanceId);
                    }
                }

                return (instances, (IReadOnlyList<BridgeSessionInfo>)sessions);
            },
            timeout);
    }

    /// <summary>
    /// 按 documentId 重新解析到具体的 Document COM 对象，并在 STA 线程上执行命令。
    ///
    /// 每次执行都重新解析（计划 4.9.4）：不长期持有 Document 对象，
    /// 避免 Word 关闭文档后留下悬挂引用。
    /// </summary>
    public Task<TResult> ExecuteOnDocumentAsync<TResult>(
        string documentId,
        Func<object, TResult> action,
        TimeSpan? timeout = null)
    {
        return RunAsync(
            () =>
            {
                var instances = _resolver.EnumerateWordInstances();
                try
                {
                    foreach (var instance in instances)
                    {
                        var sessions = _resolver.DescribeInstance(instance, instance.InstanceId);
                        var target = sessions.FirstOrDefault(s => s.DocumentId == documentId);
                        if (target is null)
                        {
                            continue;
                        }

                        var document = ResolveDocumentObject(instance, documentId);
                        if (document is null)
                        {
                            continue;
                        }

                        try
                        {
                            return action(document);
                        }
                        finally
                        {
                            ComBridge.Release(document);
                        }
                    }
                }
                finally
                {
                    foreach (var instance in instances)
                    {
                        instance.Dispose();
                    }
                }

                throw new DocumentNotFoundException(documentId);
            },
            timeout);
    }

    /// <summary>在指定文档上执行命令对象。</summary>
    public Task<TResult> ExecuteAsync<TResult>(
        string documentId,
        Commands.IWordCommand<TResult> command,
        TimeSpan? timeout = null)
    {
        return ExecuteOnDocumentAsync(documentId, command.Execute, timeout);
    }

    /// <summary>在 Application 上执行工作项（UndoRecord 等应用级操作）。</summary>
    public Task<TResult> ExecuteOnApplicationAsync<TResult>(
        string documentId,
        Func<object, object, TResult> action,
        TimeSpan? timeout = null)
    {
        return RunAsync(
            () =>
            {
                var instances = _resolver.EnumerateWordInstances();
                try
                {
                    foreach (var instance in instances)
                    {
                        var sessions = _resolver.DescribeInstance(instance, instance.InstanceId);
                        if (sessions.All(s => s.DocumentId != documentId))
                        {
                            continue;
                        }

                        var document = ResolveDocumentObject(instance, documentId);
                        if (document is null)
                        {
                            continue;
                        }

                        try
                        {
                            return action(instance.Application, document);
                        }
                        finally
                        {
                            ComBridge.Release(document);
                        }
                    }
                }
                finally
                {
                    foreach (var instance in instances)
                    {
                        instance.Dispose();
                    }
                }

                throw new DocumentNotFoundException(documentId);
            },
            timeout);
    }

    /// <summary>从实例中按 documentId 找到 Document COM 对象。</summary>
    private object? ResolveDocumentObject(WordInstanceHandle instance, string documentId)
    {
        object? documents = null;
        try
        {
            documents = ComBridge.Get(instance.Application, "Documents");
            if (documents is null)
            {
                return null;
            }

            var count = ComBridge.GetInt(documents, "Count");
            for (var i = 1; i <= count; i++)
            {
                object? document = null;
                try
                {
                    document = ComBridge.Get(documents, "Item", i);
                    if (document is null)
                    {
                        continue;
                    }

                    var rawFullName = ComBridge.GetString(document, "FullName");
                    var name = ComBridge.GetString(document, "Name") ?? $"document{i}";
                    var fullName = DocumentResolver.IsPathLike(rawFullName) ? rawFullName : null;
                    var candidateId = MakeId(instance.InstanceId, i, fullName ?? name);
                    if (candidateId == documentId)
                    {
                        return document;
                    }
                }
                catch
                {
                    // 单个文档不可读时继续
                }

                ComBridge.Release(document);
            }
        }
        finally
        {
            ComBridge.Release(documents);
        }

        return null;
    }

    /// <summary>与 <see cref="DocumentResolver"/> 保持一致的 ID 生成规则。</summary>
    private static string MakeId(string instanceId, int index, string identity)
    {
        var digest = DocumentResolver.HashText($"{instanceId}|{index}|{identity}")[..8];
        return $"d_{digest}";
    }

    /// <summary>读取 Word 版本信息；无实例时返回 (null, null)。</summary>
    public Task<(string? Version, string? Build)> GetWordVersionAsync(TimeSpan? timeout = null)
    {
        return RunAsync<(string?, string?)>(
            () =>
            {
                var instances = _resolver.EnumerateWordInstances(maxInstances: 1);
                try
                {
                    var first = instances.FirstOrDefault();
                    if (first is null)
                    {
                        return (null, null);
                    }

                    var version = ComBridge.GetString(first.Application, "Version");
                    var build = ComBridge.GetString(first.Application, "Build");
                    return (version, build);
                }
                catch
                {
                    return (null, null);
                }
                finally
                {
                    foreach (var instance in instances)
                    {
                        instance.Dispose();
                    }
                }
            },
            timeout);
    }

    public async ValueTask DisposeAsync()
    {
        await _queue.DisposeAsync().ConfigureAwait(false);
    }
}

/// <summary>按 documentId 找不到文档时抛出；HTTP 层映射为 404 DocumentNotFound。</summary>
public sealed class DocumentNotFoundException : Exception
{
    public DocumentNotFoundException(string documentId)
        : base($"未找到文档 {documentId}；可能已关闭、被重命名或 Word 已退出")
    {
        DocumentId = documentId;
    }

    public string DocumentId { get; }
}
