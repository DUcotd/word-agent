using WordBridge.Models;

namespace WordBridge.Com.Commands;

/// <summary>
/// POST /doc/omath：枚举文档中的原生公式（Range.OMaths）。
///
/// 为什么逐个段落扫描而不是遍历 Document.OMaths：
/// Document 级的 OMaths 集合在部分 Word 版本上不可用或性能极差（大文档会卡住 UI）；
/// 按段落取 Range.OMaths 可以分批、可中断，也便于给出"公式在第几段"这一关键信息。
/// </summary>
public sealed class OMathCommand : IWordCommand<OMathResponse>
{
    private readonly int _maxParagraphs;
    private readonly int _maxEquations;

    public OMathCommand(int maxParagraphs = 5000, int maxEquations = 500)
    {
        _maxParagraphs = maxParagraphs;
        _maxEquations = maxEquations;
    }

    public string Name => "doc.omath";

    public OMathResponse Execute(object document)
    {
        var equations = new List<OMathInfo>();
        object? paragraphs = null;
        var scanned = 0;
        var truncated = false;

        try
        {
            paragraphs = ComBridge.Get(document, "Paragraphs");
            var total = paragraphs is null ? 0 : ComBridge.GetInt(paragraphs, "Count");
            var limit = Math.Min(total, _maxParagraphs);
            truncated = total > limit;

            for (var index = 1; index <= limit; index++)
            {
                if (equations.Count >= _maxEquations)
                {
                    truncated = true;
                    break;
                }

                scanned++;
                CollectFromParagraph(paragraphs!, index, equations);
            }
        }
        finally
        {
            ComBridge.Release(paragraphs);
        }

        return new OMathResponse
        {
            Equations = equations,
            ScannedParagraphs = scanned,
            Truncated = truncated,
        };
    }

    private static void CollectFromParagraph(object paragraphs, int index, List<OMathInfo> equations)
    {
        object? paragraph = null;
        object? range = null;
        object? omaths = null;
        try
        {
            paragraph = ComBridge.Get(paragraphs, "Item", index);
            range = paragraph is null ? null : ComBridge.Get(paragraph, "Range");
            if (range is null)
            {
                return;
            }

            omaths = ComBridge.Get(range, "OMaths");
            if (omaths is null)
            {
                return;
            }

            var count = ComBridge.GetInt(omaths, "Count");
            for (var i = 1; i <= count; i++)
            {
                object? omath = null;
                object? omathRange = null;
                try
                {
                    omath = ComBridge.Get(omaths, "Item", i);
                    omathRange = omath is null ? null : ComBridge.Get(omath, "Range");
                    var text = omathRange is null ? string.Empty : ComBridge.GetString(omathRange, "Text") ?? string.Empty;
                    equations.Add(new OMathInfo
                    {
                        Index = equations.Count,
                        ParagraphIndex = index,
                        LinearText = text.Trim(),
                        Type = "OMML",
                    });
                }
                catch
                {
                    // 单个公式读取失败（受保护/损坏）时跳过，不影响其余公式
                }
                finally
                {
                    ComBridge.Release(omathRange);
                    ComBridge.Release(omath);
                }
            }
        }
        catch
        {
            // 段落不可读时跳过
        }
        finally
        {
            ComBridge.Release(omaths);
            ComBridge.Release(range);
            ComBridge.Release(paragraph);
        }
    }
}
