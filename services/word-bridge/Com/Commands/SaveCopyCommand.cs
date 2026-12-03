using WordBridge.Models;

namespace WordBridge.Com.Commands;

/// <summary>
/// POST /doc/save-copy：SaveCopyAs 无副作用备份。
///
/// Phase 0 要验证的核心命题（计划 4.7.2 / 附录 A）：
/// SaveCopyAs **不能**改变当前文档的路径、文件名或格式——这正是它区别于 SaveAs 的理由。
/// 因此本命令必须**真实读回** Document.FullName / Name / Saved 前后对比，
/// 把结果作为证据返回，不能写死 true。
/// </summary>
public sealed class SaveCopyCommand : IWordCommand<SaveCopyResponse>
{
    private readonly string _targetPath;

    public SaveCopyCommand(string targetPath)
    {
        _targetPath = targetPath;
    }

    public string Name => "doc.saveCopy";

    public SaveCopyResponse Execute(object document)
    {
        var directory = Path.GetDirectoryName(_targetPath);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        // 保存前快照：这些值构成"无副作用"的判定依据
        var fullNameBefore = ComBridge.GetString(document, "FullName");
        var nameBefore = ComBridge.GetString(document, "Name");
        var savedBefore = ComBridge.GetBool(document, "Saved", fallback: true);

        ComBridge.Call(document, "SaveCopyAs", _targetPath);

        // 保存后读回
        var fullNameAfter = ComBridge.GetString(document, "FullName");
        var nameAfter = ComBridge.GetString(document, "Name");
        var savedAfter = ComBridge.GetBool(document, "Saved", fallback: true);

        var info = new FileInfo(_targetPath);
        if (!info.Exists)
        {
            throw new InvalidOperationException("SaveCopyAs 未生成文件");
        }

        return new SaveCopyResponse
        {
            Ok = true,
            Path = _targetPath,
            ByteSize = info.Length,
            DocumentPathUnchanged = string.Equals(fullNameBefore, fullNameAfter, StringComparison.Ordinal),
            DocumentNameUnchanged = string.Equals(nameBefore, nameAfter, StringComparison.Ordinal),
            FullNameBefore = fullNameBefore,
            FullNameAfter = fullNameAfter,
            SavedFlagUnchanged = savedBefore == savedAfter,
        };
    }
}
