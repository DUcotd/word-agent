using System.Diagnostics;
using WordBridge.Com;
using WordBridge.Com.Commands;
using WordBridge.Models;
using WordBridge.Security;

namespace WordBridge.Http;

/// <summary>
/// 所有 HTTP 端点的实现。
///
/// 统一约定：
/// - 除 /health 外全部要求鉴权（token + timestamp + nonce + Origin）；
/// - 错误一律返回 <see cref="BridgeError"/>，camelCase；
/// - COM 超时返回 <c>ComTimeout</c> + <c>requiresReconcile: true</c>，绝不自动重试；
/// - 写命令支持 operationKey 幂等。
/// </summary>
public static class ApiEndpoints
{
    /// <summary>注册所有端点。</summary>
    public static void MapWordBridgeEndpoints(this WebApplication app)
    {
        app.MapGet("/health", Health);
        app.MapGet("/sessions", Sessions);
        app.MapPost("/sessions/bind", Bind);
        app.MapPost("/doc/measure", Measure);
        app.MapPost("/doc/format", Format);
        app.MapPost("/doc/export-pdf", ExportPdf);
        app.MapPost("/doc/omath", OMath);
        app.MapPost("/doc/save-copy", SaveCopy);
        app.MapPost("/doc/undo-record", UndoRecord);
    }

    // -- /health ----------------------------------------------------------

    private static async Task<IResult> Health(
        HttpContext context,
        WordComHost host,
        BridgeRuntimeInfo runtime,
        AuditLog audit)
    {
        var started = Stopwatch.GetTimestamp();
        string? version = null;
        string? build = null;
        var documentCount = 0;
        try
        {
            // 探活也要有超时：Word 卡死时不能把 /health 一起拖垮
            var wordInfo = await host.GetWordVersionAsync(TimeSpan.FromSeconds(3));
            version = wordInfo.Version;
            build = wordInfo.Build;

            var (instances, sessions) = await host.EnumerateAsync(TimeSpan.FromSeconds(3));
            documentCount = sessions.Count;
            host.Registry.Refresh(sessions);
            foreach (var instance in instances)
            {
                instance.Dispose();
            }
        }
        catch (StaTimeoutException)
        {
            // Word 无响应：健康检查如实报告 documentCount=0 且 wordVersion=null
        }
        catch (Exception)
        {
            // COM 完全不可用（未安装 Word / 权限不足）时同样降级
        }

        var payload = new HealthEnvelope
        {
            Ok = true,
            Version = runtime.Version,
            WordVersion = version,
            WordBuild = build,
            StaThread = host.StaAlive,
            UptimeMs = runtime.UptimeMs,
            DocumentCount = documentCount,
            DegradedReason = runtime.DegradedReason,
            StaThreadId = host.StaThreadId,
            StateDirectory = runtime.StateDirectory,
            StateDirectoryFallback = runtime.StateDirectoryFallback,
            StateFileError = runtime.StateFileError,
            ListenPort = runtime.ListenPort,
        };

        audit.Record(new RequestAudit
        {
            Method = "GET",
            Route = "/health",
            Status = 200,
            DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
            StaThreadId = host.StaThreadId,
        });

        return Results.Json(payload, BridgeJsonContext.Default.HealthEnvelope);
    }

    // -- /sessions --------------------------------------------------------

    private static async Task<IResult> Sessions(
        HttpContext context,
        WordComHost host,
        BridgeAuthenticator auth,
        AuditLog audit)
    {
        var started = Stopwatch.GetTimestamp();
        var denied = Authorize(context, auth, audit, "GET", "/sessions", started);
        if (denied is not null)
        {
            return denied;
        }

        try
        {
            var (instances, sessions) = await host.EnumerateAsync();
            host.Registry.Refresh(sessions);
            foreach (var instance in instances)
            {
                instance.Dispose();
            }

            audit.Record(new RequestAudit
            {
                Method = "GET",
                Route = "/sessions",
                Status = 200,
                DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
                StaThreadId = host.StaThreadId,
            });

            return Results.Json(sessions.ToList(), BridgeJsonContext.Default.ListBridgeSessionInfo);
        }
        catch (StaTimeoutException)
        {
            return ComTimeout(context, audit, host, "GET", "/sessions", started);
        }
    }

    // -- /sessions/bind ---------------------------------------------------

    private static async Task<IResult> Bind(
        HttpContext context,
        WordComHost host,
        BridgeAuthenticator auth,
        AuditLog audit)
    {
        var started = Stopwatch.GetTimestamp();
        var denied = Authorize(context, auth, audit, "POST", "/sessions/bind", started);
        if (denied is not null)
        {
            return denied;
        }

        BindRequest? request;
        try
        {
            request = await context.Request.ReadFromJsonAsync(BridgeJsonContext.Default.BindRequest);
        }
        catch (Exception)
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "请求体不是合法 JSON");
        }

        if (request is null)
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "缺少请求体");
        }

        try
        {
            var (instances, sessions) = await host.EnumerateAsync();
            foreach (var instance in instances)
            {
                instance.Dispose();
            }

            host.Registry.Refresh(sessions);

            var (matched, reason, invalidRequest) = MatchSessions(sessions, request);
            if (invalidRequest)
            {
                // 缺参数属于调用方错误，必须与"文档找不到"区分开：
                // 前者应修请求，后者应刷新文档列表。
                return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, reason);
            }

            if (matched.Count == 0)
            {
                audit.Record(new RequestAudit
                {
                    Method = "POST",
                    Route = "/sessions/bind",
                    Status = 404,
                    DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
                    ErrorCode = BridgeErrorCodes.DocumentNotFound,
                    StaThreadId = host.StaThreadId,
                });

                return Results.Json(
                    new BridgeError
                    {
                        Code = BridgeErrorCodes.DocumentNotFound,
                        Message = reason,
                        Detail = new CandidateListDetail { Candidates = sessions },
                    },
                    BridgeJsonContext.Default.BridgeError,
                    statusCode: StatusCodes.Status404NotFound);
            }

            if (matched.Count > 1)
            {
                // 关键：多候选必须 409，绝不猜测、绝不写入（计划 4.9.4）
                audit.Record(new RequestAudit
                {
                    Method = "POST",
                    Route = "/sessions/bind",
                    Status = 409,
                    DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
                    ErrorCode = BridgeErrorCodes.AmbiguousDocument,
                    StaThreadId = host.StaThreadId,
                });

                return Results.Json(
                    new BridgeError
                    {
                        Code = BridgeErrorCodes.AmbiguousDocument,
                        Message = $"匹配到 {matched.Count} 个候选文档，无法唯一确定；请让用户选择后以 user-confirmed 方式重新绑定",
                        Detail = new CandidateListDetail { Candidates = matched },
                    },
                    BridgeJsonContext.Default.BridgeError,
                    statusCode: StatusCodes.Status409Conflict);
            }

            var target = matched[0];
            host.Registry.Upsert(target, request.Method.ToString().ToLowerInvariant());

            audit.Record(new RequestAudit
            {
                Method = "POST",
                Route = "/sessions/bind",
                Status = 200,
                DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
                DocumentId = target.DocumentId,
                StaThreadId = host.StaThreadId,
            });

            return Results.Json(
                new BindResponse
                {
                    DocumentId = target.DocumentId,
                    FullName = target.FullName,
                    WindowHwnd = target.WindowHwnd,
                    ParagraphCount = target.ParagraphCount,
                    Fingerprint = target.Fingerprint,
                    BindingMethod = request.Method.ToString().ToLowerInvariant(),
                },
                BridgeJsonContext.Default.BindResponse);
        }
        catch (StaTimeoutException)
        {
            return ComTimeout(context, audit, host, "POST", "/sessions/bind", started);
        }
    }

    /// <summary>
    /// 按绑定方式筛选候选文档。
    /// 返回 (候选列表, 说明, 是否为请求错误)；请求错误映射 400，无候选映射 404。
    /// </summary>
    private static (List<BridgeSessionInfo> Matched, string Reason, bool InvalidRequest) MatchSessions(
        IReadOnlyList<BridgeSessionInfo> sessions,
        BindRequest request)
    {
        switch (request.Method)
        {
            case BindMethod.Path:
            {
                if (string.IsNullOrWhiteSpace(request.FullName))
                {
                    return (new List<BridgeSessionInfo>(), "method=path 时 fullName 必填", true);
                }

                var matched = sessions
                    .Where(s => !string.IsNullOrEmpty(s.FullName)
                                && string.Equals(s.FullName, request.FullName, StringComparison.OrdinalIgnoreCase))
                    .ToList();
                return (matched, matched.Count == 0 ? "没有文档的 FullName 与请求一致" : string.Empty, false);
            }

            case BindMethod.Fingerprint:
            {
                if (string.IsNullOrWhiteSpace(request.Fingerprint))
                {
                    return (new List<BridgeSessionInfo>(), "method=fingerprint 时 fingerprint 必填", true);
                }

                var matched = sessions
                    .Where(s => string.Equals(s.Fingerprint, request.Fingerprint, StringComparison.Ordinal))
                    .ToList();
                return (matched, matched.Count == 0 ? "没有文档的指纹与请求一致" : string.Empty, false);
            }

            case BindMethod.UserConfirmed:
            {
                if (string.IsNullOrWhiteSpace(request.DocumentId))
                {
                    return (new List<BridgeSessionInfo>(), "method=user-confirmed 时 documentId 必填", true);
                }

                var matched = sessions
                    .Where(s => string.Equals(s.DocumentId, request.DocumentId, StringComparison.Ordinal))
                    .ToList();
                return (
                    matched,
                    matched.Count == 0 ? "指定的 documentId 已不存在（文档可能已关闭）" : string.Empty,
                    false);
            }

            default:
                return (new List<BridgeSessionInfo>(), "未知的绑定方式", true);
        }
    }

    // -- /doc/measure -----------------------------------------------------

    private static async Task<IResult> Measure(
        HttpContext context,
        WordComHost host,
        BridgeAuthenticator auth,
        OperationStore operations,
        AuditLog audit)
    {
        var started = Stopwatch.GetTimestamp();
        var denied = Authorize(context, auth, audit, "POST", "/doc/measure", started);
        if (denied is not null)
        {
            return denied;
        }

        MeasureRequest? request;
        try
        {
            request = await context.Request.ReadFromJsonAsync(BridgeJsonContext.Default.MeasureRequest);
        }
        catch (Exception)
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "请求体不是合法 JSON");
        }

        if (request?.ParagraphIndexes is null || request.ParagraphIndexes.Count == 0)
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "paragraphIndexes 不能为空");
        }

        if (string.IsNullOrWhiteSpace(request.DocumentId))
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "documentId 必填");
        }

        if (operations.TryGet(request.OperationKey, out var cached) && cached is MeasureResponse cachedResponse)
        {
            audit.Record(new RequestAudit
            {
                Method = "POST",
                Route = "/doc/measure",
                Status = 200,
                DocumentId = request.DocumentId,
                Command = "doc.measure",
                OperationKey = request.OperationKey,
                IdempotentHit = true,
                StaThreadId = host.StaThreadId,
            });
            return Results.Json(cachedResponse, BridgeJsonContext.Default.MeasureResponse);
        }

        try
        {
            var command = new MeasureCommand(request.ParagraphIndexes);
            var response = await host.ExecuteAsync(request.DocumentId!, command);
            operations.Remember(request.OperationKey!, response);

            audit.Record(new RequestAudit
            {
                Method = "POST",
                Route = "/doc/measure",
                Status = 200,
                DocumentId = request.DocumentId,
                Command = "doc.measure",
                OperationKey = request.OperationKey,
                DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
                StaThreadId = host.StaThreadId,
            });

            return Results.Json(response, BridgeJsonContext.Default.MeasureResponse);
        }
        catch (DocumentNotFoundException ex)
        {
            return DocumentNotFound(audit, host, "POST", "/doc/measure", started, ex);
        }
        catch (StaTimeoutException)
        {
            return ComTimeout(context, audit, host, "POST", "/doc/measure", started, request.DocumentId);
        }
    }

    // -- /doc/format ------------------------------------------------------

    private static async Task<IResult> Format(
        HttpContext context,
        WordComHost host,
        BridgeAuthenticator auth,
        OperationStore operations,
        AuditLog audit)
    {
        var started = Stopwatch.GetTimestamp();
        var denied = Authorize(context, auth, audit, "POST", "/doc/format", started);
        if (denied is not null)
        {
            return denied;
        }

        FormatRequest? request;
        try
        {
            request = await context.Request.ReadFromJsonAsync(BridgeJsonContext.Default.FormatRequest);
        }
        catch (Exception)
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "请求体不是合法 JSON");
        }

        if (request is null || string.IsNullOrWhiteSpace(request.DocumentId))
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "documentId 必填");
        }

        /*
         * 别名冲突必须失败关闭。
         *
         * 侧栏发 paragraphs、契约文档写 paragraphFormat，两个都收是为了不把
         * 「字段名对不上」变成用户眼里的「排版功能坏了」。但两个同时出现时，
         * 任选一个都等于替调用方猜——直接拒绝，让它自己说清楚。
         */
        if (request.HasConflictingParagraphAliases)
        {
            return Error(
                StatusCodes.Status400BadRequest,
                BridgeErrorCodes.InvalidRequest,
                "paragraphs 与 paragraphFormat 不能同时出现；请只使用 paragraphFormat");
        }

        if (request.HasConflictingTableRowAliases)
        {
            return Error(
                StatusCodes.Status400BadRequest,
                BridgeErrorCodes.InvalidRequest,
                "tableRows 与 tableRowFormat 不能同时出现；请只使用 tableRowFormat");
        }

        var paragraphFormat = request.EffectiveParagraphFormat;
        if (paragraphFormat is null && request.EffectiveTableRowFormat is null)
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "没有要修改的格式项");
        }

        if (operations.TryGet(request.OperationKey, out var cached) && cached is FormatResponse cachedResponse)
        {
            audit.Record(new RequestAudit
            {
                Method = "POST",
                Route = "/doc/format",
                Status = 200,
                DocumentId = request.DocumentId,
                Command = "doc.format",
                OperationKey = request.OperationKey,
                IdempotentHit = true,
                StaThreadId = host.StaThreadId,
            });
            return Results.Json(cachedResponse, BridgeJsonContext.Default.FormatResponse);
        }

        /*
         * 幂等登记必须**在写入之前**。
         *
         * 之前只在执行结束后 Remember：排队期间就超时的请求根本没进过表，
         * 客户端超时后重试同一个 operationKey，服务端会当作全新请求再执行一遍——
         * 而 COM 超时的语义恰恰是"可能已经执行"，重试是最危险的动作。
         */
        if (!operations.TryBegin(request.OperationKey))
        {
            audit.Record(new RequestAudit
            {
                Method = "POST",
                Route = "/doc/format",
                Status = 409,
                DocumentId = request.DocumentId,
                Command = "doc.format",
                OperationKey = request.OperationKey,
                ErrorCode = BridgeErrorCodes.WordBusy,
                StaThreadId = host.StaThreadId,
            });
            return Error(
                StatusCodes.Status409Conflict,
                BridgeErrorCodes.WordBusy,
                "同一个 operationKey 的请求正在执行中。上一次调用可能仍在 Word 里跑，请先核对文档状态，不要重试。");
        }

        /*
         * 版本校验必须发生在写入**之前**。
         *
         * 预览（dryRun）与真正写入之间可能隔了几分钟，期间用户完全可能自己改过文档：
         * 那时段落下标已经偏移，按预览时的下标写下去就是改错地方，
         * 而读回校验看的是刚写进去的内容，所以还会"通过"。
         *
         * 核对失败时释放占位：这不是"可能已执行"，调用方可以放心重新预览。
         */
        if (!request.DryRun && !string.IsNullOrWhiteSpace(request.ExpectedFingerprint))
        {
            string? current;
            try
            {
                current = await host.ExecuteAsync(
                    request.DocumentId!,
                    new FingerprintCommand(),
                    TimeSpan.FromSeconds(10));
            }
            catch (DocumentNotFoundException ex)
            {
                operations.Abandon(request.OperationKey);
                return DocumentNotFound(audit, host, "POST", "/doc/format", started, ex);
            }
            catch (StaTimeoutException)
            {
                /*
                 * 连"读指纹"都超时，说明 Word 已经卡住。
                 * 释放占位（这一步确实还没写），让调用方在 Word 恢复后重新预览。
                 */
                operations.Abandon(request.OperationKey);
                return ComTimeout(context, audit, host, "POST", "/doc/format", started, request.DocumentId);
            }

            if (current is not null && !string.Equals(current, request.ExpectedFingerprint, StringComparison.Ordinal))
            {
                operations.Abandon(request.OperationKey);
                audit.Record(new RequestAudit
                {
                    Method = "POST",
                    Route = "/doc/format",
                    Status = 409,
                    DocumentId = request.DocumentId,
                    Command = "doc.format",
                    OperationKey = request.OperationKey,
                    ErrorCode = BridgeErrorCodes.DocumentChanged,
                    StaThreadId = host.StaThreadId,
                });
                return Error(
                    StatusCodes.Status409Conflict,
                    BridgeErrorCodes.DocumentChanged,
                    "文档在预览之后发生了变化（指纹不一致）。段落下标可能已偏移，请重新预览再写入。");
            }
        }

        try
        {
            var command = new FormatCommand(request);
            // 写操作默认超时更长：Word 可能正在重排整篇文档
            var response = await host.ExecuteAsync(request.DocumentId!, command, TimeSpan.FromSeconds(20));
            // 写后指纹由命令自己读回（它在 STA 线程上已经拿到了 Document 对象）。
            response = response with { ObservedFingerprint = command.ObservedFingerprint };
            if (request.DryRun)
            {
                // 预览不写文档，也就不该占着幂等表：否则同一份预览重跑会被判成"正在执行"。
                operations.Abandon(request.OperationKey);
            }
            else
            {
                operations.Remember(request.OperationKey!, response);
            }

            audit.Record(new RequestAudit
            {
                Method = "POST",
                Route = "/doc/format",
                Status = 200,
                DocumentId = request.DocumentId,
                Command = "doc.format",
                OperationKey = request.OperationKey,
                DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
                StaThreadId = host.StaThreadId,
            });

            return Results.Json(response, BridgeJsonContext.Default.FormatResponse);
        }
        catch (DocumentNotFoundException ex)
        {
            operations.Abandon(request.OperationKey);
            return DocumentNotFound(audit, host, "POST", "/doc/format", started, ex);
        }
        catch (StaTimeoutException)
        {
            /*
             * 超时**不释放占位**：COM 可能仍在执行，此时放行重试等于让它写第二次。
             * 占位会在 TTL 后自然过期，调用方拿到 504 + requiresReconcile 后应先核对。
             */
            return ComTimeout(context, audit, host, "POST", "/doc/format", started, request.DocumentId);
        }
        catch (Exception)
        {
            operations.Abandon(request.OperationKey);
            throw;
        }
    }

    // -- /doc/export-pdf --------------------------------------------------

    private static async Task<IResult> ExportPdf(
        HttpContext context,
        WordComHost host,
        BridgeAuthenticator auth,
        OperationStore operations,
        AuditLog audit)
    {
        var started = Stopwatch.GetTimestamp();
        var denied = Authorize(context, auth, audit, "POST", "/doc/export-pdf", started);
        if (denied is not null)
        {
            return denied;
        }

        DocumentCommandRequest? request;
        try
        {
            request = await context.Request.ReadFromJsonAsync(BridgeJsonContext.Default.DocumentCommandRequest);
        }
        catch (Exception)
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "请求体不是合法 JSON");
        }

        if (request is null || string.IsNullOrWhiteSpace(request.DocumentId))
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "documentId 必填");
        }

        if (operations.TryGet(request.OperationKey, out var cached) && cached is ExportPdfResponse cachedResponse)
        {
            return Results.Json(cachedResponse, BridgeJsonContext.Default.ExportPdfResponse);
        }

        // 路径由服务端生成并强制校验，调用方无法指定任意路径
        var target = StateFiles.NewExportPath("export", ".pdf");
        if (!StateFiles.IsInsideExportDirectory(target))
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "导出路径不在临时目录内");
        }

        try
        {
            var command = new ExportPdfCommand(target);
            var response = await host.ExecuteAsync(request.DocumentId!, command, TimeSpan.FromSeconds(60));
            operations.Remember(request.OperationKey!, response);

            audit.Record(new RequestAudit
            {
                Method = "POST",
                Route = "/doc/export-pdf",
                Status = 200,
                DocumentId = request.DocumentId,
                Command = "doc.exportPdf",
                OperationKey = request.OperationKey,
                DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
                StaThreadId = host.StaThreadId,
            });

            return Results.Json(response, BridgeJsonContext.Default.ExportPdfResponse);
        }
        catch (DocumentNotFoundException ex)
        {
            return DocumentNotFound(audit, host, "POST", "/doc/export-pdf", started, ex);
        }
        catch (StaTimeoutException)
        {
            return ComTimeout(context, audit, host, "POST", "/doc/export-pdf", started, request.DocumentId);
        }
        catch (Exception ex)
        {
            return Error(StatusCodes.Status500InternalServerError, BridgeErrorCodes.Internal, $"导出失败：{ex.Message}");
        }
    }

    // -- /doc/omath -------------------------------------------------------

    private static async Task<IResult> OMath(
        HttpContext context,
        WordComHost host,
        BridgeAuthenticator auth,
        OperationStore operations,
        AuditLog audit)
    {
        var started = Stopwatch.GetTimestamp();
        var denied = Authorize(context, auth, audit, "POST", "/doc/omath", started);
        if (denied is not null)
        {
            return denied;
        }

        DocumentCommandRequest? request;
        try
        {
            request = await context.Request.ReadFromJsonAsync(BridgeJsonContext.Default.DocumentCommandRequest);
        }
        catch (Exception)
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "请求体不是合法 JSON");
        }

        if (request is null || string.IsNullOrWhiteSpace(request.DocumentId))
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "documentId 必填");
        }

        if (operations.TryGet(request.OperationKey, out var cached) && cached is OMathResponse cachedResponse)
        {
            return Results.Json(cachedResponse, BridgeJsonContext.Default.OMathResponse);
        }

        try
        {
            var command = new OMathCommand();
            var response = await host.ExecuteAsync(request.DocumentId!, command, TimeSpan.FromSeconds(30));
            operations.Remember(request.OperationKey!, response);

            audit.Record(new RequestAudit
            {
                Method = "POST",
                Route = "/doc/omath",
                Status = 200,
                DocumentId = request.DocumentId,
                Command = "doc.omath",
                OperationKey = request.OperationKey,
                DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
                StaThreadId = host.StaThreadId,
            });

            return Results.Json(response, BridgeJsonContext.Default.OMathResponse);
        }
        catch (DocumentNotFoundException ex)
        {
            return DocumentNotFound(audit, host, "POST", "/doc/omath", started, ex);
        }
        catch (StaTimeoutException)
        {
            return ComTimeout(context, audit, host, "POST", "/doc/omath", started, request.DocumentId);
        }
    }

    // -- /doc/save-copy ---------------------------------------------------

    private static async Task<IResult> SaveCopy(
        HttpContext context,
        WordComHost host,
        BridgeAuthenticator auth,
        OperationStore operations,
        AuditLog audit)
    {
        var started = Stopwatch.GetTimestamp();
        var denied = Authorize(context, auth, audit, "POST", "/doc/save-copy", started);
        if (denied is not null)
        {
            return denied;
        }

        DocumentCommandRequest? request;
        try
        {
            request = await context.Request.ReadFromJsonAsync(BridgeJsonContext.Default.DocumentCommandRequest);
        }
        catch (Exception)
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "请求体不是合法 JSON");
        }

        if (request is null || string.IsNullOrWhiteSpace(request.DocumentId))
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "documentId 必填");
        }

        if (operations.TryGet(request.OperationKey, out var cached) && cached is SaveCopyResponse cachedResponse)
        {
            return Results.Json(cachedResponse, BridgeJsonContext.Default.SaveCopyResponse);
        }

        var target = StateFiles.NewExportPath("snapshot", ".docx");
        if (!StateFiles.IsInsideExportDirectory(target))
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "快照路径不在临时目录内");
        }

        try
        {
            var command = new SaveCopyCommand(target);
            var response = await host.ExecuteAsync(request.DocumentId!, command, TimeSpan.FromSeconds(60));
            operations.Remember(request.OperationKey!, response);

            audit.Record(new RequestAudit
            {
                Method = "POST",
                Route = "/doc/save-copy",
                Status = 200,
                DocumentId = request.DocumentId,
                Command = "doc.saveCopy",
                OperationKey = request.OperationKey,
                DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
                StaThreadId = host.StaThreadId,
            });

            return Results.Json(response, BridgeJsonContext.Default.SaveCopyResponse);
        }
        catch (DocumentNotFoundException ex)
        {
            return DocumentNotFound(audit, host, "POST", "/doc/save-copy", started, ex);
        }
        catch (StaTimeoutException)
        {
            return ComTimeout(context, audit, host, "POST", "/doc/save-copy", started, request.DocumentId);
        }
        catch (Exception ex)
        {
            return Error(StatusCodes.Status500InternalServerError, BridgeErrorCodes.Internal, $"SaveCopyAs 失败：{ex.Message}");
        }
    }

    // -- /doc/undo-record -------------------------------------------------

    private static async Task<IResult> UndoRecord(
        HttpContext context,
        WordComHost host,
        BridgeAuthenticator auth,
        AuditLog audit)
    {
        var started = Stopwatch.GetTimestamp();
        var denied = Authorize(context, auth, audit, "POST", "/doc/undo-record", started);
        if (denied is not null)
        {
            return denied;
        }

        UndoRecordRequest? request;
        try
        {
            request = await context.Request.ReadFromJsonAsync(BridgeJsonContext.Default.UndoRecordRequest);
        }
        catch (Exception)
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "请求体不是合法 JSON");
        }

        if (request is null || string.IsNullOrWhiteSpace(request.DocumentId))
        {
            return Error(StatusCodes.Status400BadRequest, BridgeErrorCodes.InvalidRequest, "documentId 必填");
        }

        var recordName = string.IsNullOrWhiteSpace(request.RecordName)
            ? "WordAgent 修改"
            : request.RecordName!;

        try
        {
            // 这里演示分组撤销能力：开启记录 → 关闭记录，返回是否成功。
            // 真实事务中，UndoRecordScope 会包住整批写操作（见 FormatCommand 的调用方）。
            var response = await host.ExecuteOnApplicationAsync(
                request.DocumentId!,
                (application, _) =>
                {
                    using var scope = UndoRecordScope.Begin(application, recordName);
                    return new UndoRecordResponse
                    {
                        Ok = scope.Started,
                        RecordName = recordName,
                        Started = scope.Started,
                        Ended = scope.Started,
                        Depth = UndoRecordScope.Depth,
                    };
                });

            audit.Record(new RequestAudit
            {
                Method = "POST",
                Route = "/doc/undo-record",
                Status = 200,
                DocumentId = request.DocumentId,
                Command = "doc.undoRecord",
                DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
                StaThreadId = host.StaThreadId,
            });

            return Results.Json(response, BridgeJsonContext.Default.UndoRecordResponse);
        }
        catch (DocumentNotFoundException ex)
        {
            return DocumentNotFound(audit, host, "POST", "/doc/undo-record", started, ex);
        }
        catch (StaTimeoutException)
        {
            return ComTimeout(context, audit, host, "POST", "/doc/undo-record", started, request.DocumentId);
        }
    }

    // -- 公共辅助 ---------------------------------------------------------

    /// <summary>统一鉴权；失败时返回 401 响应。</summary>
    private static IResult? Authorize(
        HttpContext context,
        BridgeAuthenticator auth,
        AuditLog audit,
        string method,
        string route,
        long started)
    {
        var result = auth.Authenticate(
            context.Request.Headers["Origin"].FirstOrDefault(),
            context.Request.Headers["X-WAI-Token"].FirstOrDefault(),
            context.Request.Headers["X-WAI-Timestamp"].FirstOrDefault(),
            context.Request.Headers["X-WAI-Nonce"].FirstOrDefault());

        if (result.Ok)
        {
            return null;
        }

        audit.Record(new RequestAudit
        {
            Method = method,
            Route = route,
            Status = 401,
            DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
            ErrorCode = BridgeErrorCodes.Unauthorized,
        });

        return Error(StatusCodes.Status401Unauthorized, BridgeErrorCodes.Unauthorized, result.Reason ?? "未授权");
    }

    /// <summary>
    /// COM 超时响应。
    /// <b>语义</b>：客户端等待超时，不代表 Word 没有执行；requiresReconcile=true 要求调用方协调状态。
    /// </summary>
    private static IResult ComTimeout(
        HttpContext context,
        AuditLog audit,
        WordComHost host,
        string method,
        string route,
        long started,
        string? documentId = null)
    {
        audit.Record(new RequestAudit
        {
            Method = method,
            Route = route,
            Status = 504,
            DocumentId = documentId,
            ErrorCode = BridgeErrorCodes.ComTimeout,
            TimedOut = true,
            DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
            StaThreadId = host.StaThreadId,
        });

        return Results.Json(
            new BridgeError
            {
                Code = BridgeErrorCodes.ComTimeout,
                Message = "COM 调用在客户端等待上限内未返回。这不代表操作失败：Word 可能仍在执行。"
                          + "请进入 Unknown 状态，读取文档哈希/段落数核对实际结果，禁止自动重试。",
                RequiresReconcile = true,
                Detail = new ComTimeoutDetail
                {
                    TimeoutMs = host.DefaultTimeout.TotalMilliseconds,
                    PendingCount = host.PendingCount,
                },
            },
            BridgeJsonContext.Default.BridgeError,
            statusCode: StatusCodes.Status504GatewayTimeout);
    }

    private static IResult DocumentNotFound(
        AuditLog audit,
        WordComHost host,
        string method,
        string route,
        long started,
        DocumentNotFoundException ex)
    {
        audit.Record(new RequestAudit
        {
            Method = method,
            Route = route,
            Status = 404,
            DocumentId = ex.DocumentId,
            ErrorCode = BridgeErrorCodes.DocumentNotFound,
            DurationMs = Stopwatch.GetElapsedTime(started).TotalMilliseconds,
            StaThreadId = host.StaThreadId,
        });

        return Error(StatusCodes.Status404NotFound, BridgeErrorCodes.DocumentNotFound, ex.Message);
    }

    private static IResult Error(int status, string code, string message)
    {
        return Results.Json(
            new BridgeError { Code = code, Message = message },
            BridgeJsonContext.Default.BridgeError,
            statusCode: status);
    }
}

/// <summary>/health 响应：BridgeHealth + 降级说明。</summary>
public sealed record HealthEnvelope
{
    [System.Text.Json.Serialization.JsonPropertyName("ok")]
    public bool Ok { get; init; }

    [System.Text.Json.Serialization.JsonPropertyName("version")]
    public string Version { get; init; } = "0.1.0";

    [System.Text.Json.Serialization.JsonPropertyName("wordVersion")]
    public string? WordVersion { get; init; }

    [System.Text.Json.Serialization.JsonPropertyName("wordBuild")]
    public string? WordBuild { get; init; }

    [System.Text.Json.Serialization.JsonPropertyName("staThread")]
    public bool StaThread { get; init; }

    [System.Text.Json.Serialization.JsonPropertyName("uptimeMs")]
    public long UptimeMs { get; init; }

    [System.Text.Json.Serialization.JsonPropertyName("documentCount")]
    public int DocumentCount { get; init; }

    /// <summary>
    /// COM 能力降级说明。为 null 表示未检测到降级。
    /// 这是契约之外新增的字段：契约的 BridgeHealth 无法表达"服务健康但 COM 不可用"这一状态。
    /// </summary>
    [System.Text.Json.Serialization.JsonPropertyName("degradedReason")]
    public string? DegradedReason { get; init; }

    /// <summary>STA 线程 ID，用于诊断"COM 调用是否真的在 STA 上执行"。</summary>
    [System.Text.Json.Serialization.JsonPropertyName("staThreadId")]
    public int StaThreadId { get; init; }

    /// <summary>实际生效的状态目录（%LOCALAPPDATA%\WordAgent 或回退目录）。</summary>
    [System.Text.Json.Serialization.JsonPropertyName("stateDirectory")]
    public string? StateDirectory { get; init; }

    /// <summary>状态目录回退原因；使用首选目录时为 null。</summary>
    [System.Text.Json.Serialization.JsonPropertyName("stateDirectoryFallback")]
    public string? StateDirectoryFallback { get; init; }

    /// <summary>端口文件写入失败的原因；正常时为 null。</summary>
    [System.Text.Json.Serialization.JsonPropertyName("stateFileError")]
    public string? StateFileError { get; init; }

    /// <summary>实际监听端口（端口文件不可用时的兜底信息来源）。</summary>
    [System.Text.Json.Serialization.JsonPropertyName("listenPort")]
    public int ListenPort { get; init; }
}

/// <summary>进程级运行时信息。</summary>
public sealed class BridgeRuntimeInfo
{
    private readonly DateTimeOffset _startedAt = DateTimeOffset.UtcNow;

    /// <summary>Bridge 版本。</summary>
    public string Version { get; } = "0.1.0";

    /// <summary>启动至今毫秒数。</summary>
    public long UptimeMs => (long)(DateTimeOffset.UtcNow - _startedAt).TotalMilliseconds;

    /// <summary>COM 降级原因；null 表示未降级。</summary>
    public string? DegradedReason { get; set; }

    /// <summary>实际生效的状态目录（可能是回退目录）。</summary>
    public string? StateDirectory { get; set; }

    /// <summary>状态目录回退原因；使用首选目录时为 null。</summary>
    public string? StateDirectoryFallback { get; set; }

    /// <summary>端口文件写入失败的原因；正常时为 null。</summary>
    public string? StateFileError { get; set; }

    /// <summary>实际监听端口（便于端口文件不可用时仍能定位服务）。</summary>
    public int ListenPort { get; set; }
}
