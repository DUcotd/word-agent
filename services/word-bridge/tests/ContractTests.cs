using System.Text.Json;
using WordBridge.Http;
using WordBridge.Models;

namespace WordBridge.Tests;

/// <summary>
/// JSON 契约测试：字段名必须是 camelCase，且与 packages/protocol/src/events.ts 一致。
/// 这是跨进程契约，任何字段改名都会让加载项静默失败，所以必须有测试守住。
/// </summary>
public sealed class ContractTests
{
    // doc-fp-v1 指纹示例值（取自共享向量的空文档）；此处只验证 JSON 透传，算法由 DocumentFingerprintVectorTests 校验。
    private const string SampleFingerprint = "doc-fp-v1:035a1d6550f7017ff7d05c9f2b96fd894a286d518406813de07cde465908606b";

    [Fact]
    public void BridgeHealthUsesCamelCaseFields()
    {
        var health = new HealthEnvelope
        {
            Ok = true,
            Version = "0.2.0",
            WordVersion = "16.0",
            WordBuild = "16.0.20326.20318",
            StaThread = true,
            UptimeMs = 1234,
            DocumentCount = 2,
        };

        var json = JsonSerializer.Serialize(health, BridgeJsonContext.Default.HealthEnvelope);
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;

        Assert.True(root.TryGetProperty("ok", out _), json);
        Assert.True(root.TryGetProperty("version", out _), json);
        Assert.True(root.TryGetProperty("wordVersion", out _), json);
        Assert.True(root.TryGetProperty("wordBuild", out _), json);
        Assert.True(root.TryGetProperty("staThread", out _), json);
        Assert.True(root.TryGetProperty("uptimeMs", out _), json);
        Assert.True(root.TryGetProperty("documentCount", out _), json);
    }

    [Fact]
    public void BridgeSessionInfoUsesCamelCaseFields()
    {
        var session = new BridgeSessionInfo
        {
            DocumentId = "d_1a2b",
            FullName = @"C:\docs\thesis.docx",
            Saved = true,
            ReadOnly = false,
            WindowHwnd = "0x00120A3C",
            WordInstanceId = "w_7f3c",
            ParagraphCount = 842,
            Fingerprint = SampleFingerprint,
        };

        var json = JsonSerializer.Serialize(session, BridgeJsonContext.Default.BridgeSessionInfo);
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;

        foreach (var field in new[]
                 {
                     "documentId", "fullName", "saved", "readOnly",
                     "windowHwnd", "wordInstanceId", "paragraphCount", "fingerprint",
                 })
        {
            Assert.True(root.TryGetProperty(field, out _), $"缺少字段 {field}：{json}");
        }
    }

    [Fact]
    public void MeasureResultOmitsNullFieldsInsteadOfSendingMinusOne()
    {
        var notVisible = new MeasureResult
        {
            ParagraphIndex = 12,
            Visible = false,
            Error = new MeasureError { Code = BridgeErrorCodes.NotVisible, Message = "不可见" },
        };

        var json = JsonSerializer.Serialize(notVisible, BridgeJsonContext.Default.MeasureResult);
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;

        // 关键契约：不可见时绝不返回 pageNumber: -1，而是不返回 pageNumber 字段
        Assert.False(root.TryGetProperty("pageNumber", out _), json);
        Assert.False(root.TryGetProperty("verticalPosition", out _), json);
        Assert.True(root.TryGetProperty("visible", out var visible));
        Assert.False(visible.GetBoolean());
        Assert.True(root.TryGetProperty("error", out var error));
        Assert.Equal("NotVisible", error.GetProperty("code").GetString());
    }

    [Fact]
    public void ComTimeoutCarriesRequiresReconcile()
    {
        var error = new BridgeError
        {
            Code = BridgeErrorCodes.ComTimeout,
            Message = "超时",
            RequiresReconcile = true,
        };

        var json = JsonSerializer.Serialize(error, BridgeJsonContext.Default.BridgeError);
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;

        Assert.True(root.TryGetProperty("requiresReconcile", out var flag), json);
        Assert.True(flag.GetBoolean());
        Assert.Equal("ComTimeout", root.GetProperty("code").GetString());
    }

    [Fact]
    public void NonTimeoutErrorOmitsRequiresReconcile()
    {
        var error = new BridgeError { Code = BridgeErrorCodes.InvalidRequest, Message = "参数错误" };
        var json = JsonSerializer.Serialize(error, BridgeJsonContext.Default.BridgeError);
        using var doc = JsonDocument.Parse(json);
        Assert.False(doc.RootElement.TryGetProperty("requiresReconcile", out _), json);
    }

    [Fact]
    public void BindMethodSerializesAsContractValues()
    {
        var path = JsonSerializer.Serialize(BindMethod.Path, BridgeJsonContext.Default.BindMethod);
        var fingerprint = JsonSerializer.Serialize(BindMethod.Fingerprint, BridgeJsonContext.Default.BindMethod);
        var userConfirmed = JsonSerializer.Serialize(BindMethod.UserConfirmed, BridgeJsonContext.Default.BindMethod);

        Assert.Equal("\"path\"", path);
        Assert.Equal("\"fingerprint\"", fingerprint);
        Assert.Equal("\"user-confirmed\"", userConfirmed);
    }

    [Fact]
    public void BindRequestDeserializesContractPayload()
    {
        const string payload = """
            {"method":"path","fullName":"C:\\docs\\thesis.docx","officeSessionId":"s_9f2a"}
            """;
        var request = JsonSerializer.Deserialize(payload, BridgeJsonContext.Default.BindRequest);
        Assert.True(request is not null);
        Assert.Equal(BindMethod.Path, request!.Method);
        Assert.Equal(@"C:\docs\thesis.docx", request.FullName);
    }

    [Fact]
    public void FormatRequestDeserializesContractPayload()
    {
        const string payload = """
            {"documentId":"d_1a2b","operationKey":"op_uuid","dryRun":false,
             "paragraphFormat":[{"paragraphIndex":12,"pageBreakBefore":true,"keepWithNext":true}],
             "tableRowFormat":[{"tableIndex":0,"rowIndex":2,"allowBreakAcrossPages":false}]}
            """;
        var request = JsonSerializer.Deserialize(payload, BridgeJsonContext.Default.FormatRequest);
        Assert.True(request is not null);
        Assert.Equal(1, request!.ParagraphFormat!.Count);
        Assert.Equal(true, request.ParagraphFormat[0].PageBreakBefore);
        Assert.Equal(1, request.TableRowFormat!.Count);
        Assert.Equal(false, request.TableRowFormat[0].AllowBreakAcrossPages);
    }

    /// <summary>
    /// 契约测试必须**用侧栏真实发出的 JSON**，而不是手写一份"应该是对的"。
    ///
    /// 之前这条测试手写 paragraphFormat，而侧栏实际发的是 paragraphs——
    /// 于是"侧栏发错字段"这个 bug 在 52 个通过的契约测试里完全隐形。
    /// 下面两条用侧栏的两种写法各跑一遍，任何一边被改坏都会失败。
    /// </summary>
    [Fact]
    public void FormatRequestAcceptsSidebarParagraphsAlias()
    {
        const string payload = """
            {"documentId":"d_1a2b","operationKey":"op_uuid","dryRun":false,
             "paragraphs":[{"paragraphIndex":12,"pageBreakBefore":true,"keepWithNext":true}]}
            """;
        var request = JsonSerializer.Deserialize(payload, BridgeJsonContext.Default.FormatRequest);
        Assert.NotNull(request);
        Assert.Null(request!.ParagraphFormat);
        Assert.NotNull(request.Paragraphs);
        Assert.False(request.HasConflictingParagraphAliases);

        var effective = request.EffectiveParagraphFormat;
        Assert.NotNull(effective);
        Assert.Equal(12, effective![0].ParagraphIndex);
        Assert.True(effective[0].PageBreakBefore == true);
    }

    [Fact]
    public void FormatRequestRejectsConflictingAliases()
    {
        const string payload = """
            {"documentId":"d_1a2b","operationKey":"op_uuid",
             "paragraphs":[{"paragraphIndex":1,"pageBreakBefore":true}],
             "paragraphFormat":[{"paragraphIndex":2,"pageBreakBefore":true}]}
            """;
        var request = JsonSerializer.Deserialize(payload, BridgeJsonContext.Default.FormatRequest);
        Assert.NotNull(request);
        // 两个都给了：必须失败关闭，不能替调用方猜"到底用哪一份"。
        Assert.True(request!.HasConflictingParagraphAliases);
        Assert.False(new FormatRequest { Paragraphs = request.Paragraphs }.HasConflictingParagraphAliases);
    }

    [Fact]
    public void FormatResponseExposesOkAndRejectedForPartialSuccess()
    {
        // 部分生效：ok=false 但 applied>0。客户端必须能看出"改了一半"。
        var response = new FormatResponse
        {
            Ok = false,
            Applied = 2,
            DryRun = false,
            ChangedNodes = new List<string> { "p_1", "p_2" },
            Rejected = new List<RejectedChange> { new() { Target = "p_99", Reason = "段落索引越界" } },
        };

        var json = JsonSerializer.Serialize(response, BridgeJsonContext.Default.FormatResponse);
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;
        Assert.False(root.GetProperty("ok").GetBoolean());
        Assert.Equal(2, root.GetProperty("applied").GetInt32());
        Assert.Equal(1, root.GetProperty("rejectedCount").GetInt32());
        Assert.Equal(1, root.GetProperty("rejected").GetArrayLength());
        Assert.Equal("p_99", root.GetProperty("rejected")[0].GetProperty("target").GetString());
    }

    [Fact]
    public void FormatRequestCarriesExpectedFingerprintForVersionCheck()
    {
        var payload = "{\"documentId\":\"d_1a2b\",\"operationKey\":\"op_uuid\",\"expectedFingerprint\":\""
                      + SampleFingerprint + "\"}";
        var request = JsonSerializer.Deserialize(payload, BridgeJsonContext.Default.FormatRequest);
        Assert.Equal(SampleFingerprint, request!.ExpectedFingerprint);
    }

    [Fact]
    public void AmbiguousDocumentDetailSerializesCandidates()
    {
        // 回归守卫：Detail 曾用匿名类型，源生成序列化器不支持，
        // 导致 409 响应在写出时抛 NotSupportedException 变成 500。
        var error = new BridgeError
        {
            Code = BridgeErrorCodes.AmbiguousDocument,
            Message = "多候选",
            Detail = new CandidateListDetail
            {
                Candidates = new List<BridgeSessionInfo>
                {
                    new() { DocumentId = "d_1", FullName = @"C:\a.docx", WordInstanceId = "w_1" },
                    new() { DocumentId = "d_2", FullName = @"C:\a.docx", WordInstanceId = "w_2" },
                },
            },
        };

        var json = JsonSerializer.Serialize(error, BridgeJsonContext.Default.BridgeError);
        using var doc = JsonDocument.Parse(json);
        var candidates = doc.RootElement.GetProperty("detail").GetProperty("candidates");
        Assert.Equal(2, candidates.GetArrayLength());
        Assert.Equal("d_1", candidates[0].GetProperty("documentId").GetString());
    }

    [Fact]
    public void ComTimeoutDetailSerializes()
    {
        var error = new BridgeError
        {
            Code = BridgeErrorCodes.ComTimeout,
            Message = "超时",
            RequiresReconcile = true,
            Detail = new ComTimeoutDetail { TimeoutMs = 10000, PendingCount = 3 },
        };

        var json = JsonSerializer.Serialize(error, BridgeJsonContext.Default.BridgeError);
        using var doc = JsonDocument.Parse(json);
        var detail = doc.RootElement.GetProperty("detail");
        Assert.Equal(10000, detail.GetProperty("timeoutMs").GetDouble());
        Assert.Equal(3, detail.GetProperty("pendingCount").GetInt32());
    }

    [Fact]
    public void DocumentCommandRequestIsDeserializable()
    {
        // 回归守卫：该类型曾是 abstract，导致 /doc/export-pdf 等端点永远反序列化失败
        const string payload = """{"documentId":"d_1a2b","operationKey":"op_uuid"}""";
        var request = JsonSerializer.Deserialize(payload, BridgeJsonContext.Default.DocumentCommandRequest);
        Assert.True(request is not null);
        Assert.Equal("d_1a2b", request!.DocumentId);
        Assert.Equal("op_uuid", request.OperationKey);
    }

    [Fact]
    public void SaveCopyResponseExposesRealComparisonFlags()
    {
        // 契约要求这两个字段是真实比较结果，测试守住"字段存在且可序列化"
        var response = new SaveCopyResponse
        {
            Ok = true,
            Path = "C:\\tmp\\a.docx",
            ByteSize = 100,
            DocumentPathUnchanged = false,
            DocumentNameUnchanged = true,
            FullNameBefore = @"C:\docs\a.docx",
            FullNameAfter = @"C:\docs\b.docx",
            SavedFlagUnchanged = true,
        };

        var json = JsonSerializer.Serialize(response, BridgeJsonContext.Default.SaveCopyResponse);
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;

        Assert.True(root.TryGetProperty("documentPathUnchanged", out var pathUnchanged));
        Assert.False(pathUnchanged.GetBoolean(), "documentPathUnchanged 必须如实反映比较结果");
        Assert.True(root.TryGetProperty("documentNameUnchanged", out _));
        Assert.True(root.TryGetProperty("fullNameBefore", out _));
        Assert.True(root.TryGetProperty("fullNameAfter", out _));
    }
}
