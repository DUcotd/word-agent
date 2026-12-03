using System.Text.Json;
using System.Text.Json.Serialization;
using WordBridge.Models;

namespace WordBridge.Http;

/// <summary>
/// 源生成的 System.Text.Json 上下文。
///
/// 为什么用源生成而不是反射：序列化在每次请求的热路径上，
/// 源生成避免运行时反射并让 AOT/裁剪场景也能工作。
/// 命名策略统一 camelCase，与 packages/protocol/src/events.ts 对齐。
/// </summary>
[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
    WriteIndented = false)]
[JsonSerializable(typeof(BridgeHealth))]
[JsonSerializable(typeof(List<BridgeSessionInfo>))]
[JsonSerializable(typeof(BridgeSessionInfo))]
[JsonSerializable(typeof(BridgeError))]
[JsonSerializable(typeof(BindRequest))]
[JsonSerializable(typeof(BindResponse))]
[JsonSerializable(typeof(MeasureRequest))]
[JsonSerializable(typeof(MeasureResponse))]
[JsonSerializable(typeof(FormatRequest))]
[JsonSerializable(typeof(FormatResponse))]
[JsonSerializable(typeof(ExportPdfResponse))]
[JsonSerializable(typeof(OMathResponse))]
[JsonSerializable(typeof(SaveCopyResponse))]
[JsonSerializable(typeof(UndoRecordRequest))]
[JsonSerializable(typeof(UndoRecordResponse))]
[JsonSerializable(typeof(DocumentCommandRequest))]
[JsonSerializable(typeof(HealthEnvelope))]
[JsonSerializable(typeof(CandidateListDetail))]
[JsonSerializable(typeof(ComTimeoutDetail))]
public sealed partial class BridgeJsonContext : JsonSerializerContext
{
}
