namespace WordBridge.Com.Commands;

/// <summary>
/// 一个受控的 Word 命令。
///
/// 为什么用命令对象而不是"任意方法名 + 参数"：
/// 计划 9.3 要求"只接受 JSON Schema 定义的命令，禁止任意 COM ProgID 或方法名"。
/// 每个命令都在编译期固定了它要访问的 Word 成员，外部只能选择命令与参数，
/// 无法让 Bridge 去调用任意 COM 方法。
/// </summary>
/// <typeparam name="TResult">命令的返回类型。</typeparam>
public interface IWordCommand<out TResult>
{
    /// <summary>命令名称，用于审计日志（不含任何文档内容）。</summary>
    string Name { get; }

    /// <summary>在 STA 线程上对指定文档执行命令。</summary>
    TResult Execute(object document);
}
