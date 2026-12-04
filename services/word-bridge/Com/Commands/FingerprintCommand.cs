namespace WordBridge.Com.Commands;

/// <summary>
/// 读取文档当前指纹（只读）。
///
/// 为什么单独一个命令：版本校验必须发生在写入**之前**，而 FormatCommand 自己
/// 会先写后读——用它的输出来校验等于"先改再检查"，那是没有意义的。
/// </summary>
public sealed class FingerprintCommand : IWordCommand<string?>
{
    public string Name => "doc.fingerprint";

    public string? Execute(object document) => DocumentResolver.FingerprintOf(document);
}
