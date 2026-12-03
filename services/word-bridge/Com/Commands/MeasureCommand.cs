using WordBridge.Models;

namespace WordBridge.Com.Commands;

/// <summary>
/// POST /doc/measure：用 Range.Information 读取段落的页码与页面坐标。
///
/// 关键语义（计划 4.5.2 / 4.10.3）：不可见范围上 Range.Information 会返回 -1，
/// 这**不是**"第 -1 页"，必须显式转换为 <c>visible:false + error.code=NotVisible</c>。
/// </summary>
public sealed class MeasureCommand : IWordCommand<MeasureResponse>
{
    private readonly IReadOnlyList<int> _paragraphIndexes;

    public MeasureCommand(IReadOnlyList<int> paragraphIndexes)
    {
        _paragraphIndexes = paragraphIndexes;
    }

    public string Name => "doc.measure";

    public MeasureResponse Execute(object document)
    {
        var results = new List<MeasureResult>();
        object? paragraphs = null;
        try
        {
            paragraphs = ComBridge.Get(document, "Paragraphs");
            var total = paragraphs is null ? 0 : ComBridge.GetInt(paragraphs, "Count");

            foreach (var index in _paragraphIndexes)
            {
                if (index < 1 || index > total)
                {
                    results.Add(new MeasureResult
                    {
                        ParagraphIndex = index,
                        Visible = false,
                        Error = new MeasureError
                        {
                            Code = BridgeErrorCodes.InvalidRequest,
                            Message = $"段落索引越界：{index}（文档共 {total} 段）",
                        },
                    });
                    continue;
                }

                results.Add(MeasureParagraph(document, paragraphs!, index));
            }
        }
        finally
        {
            ComBridge.Release(paragraphs);
        }

        return new MeasureResponse { Results = results };
    }

    private static MeasureResult MeasureParagraph(object document, object paragraphs, int index)
    {
        object? paragraph = null;
        object? range = null;
        try
        {
            paragraph = ComBridge.Get(paragraphs, "Item", index);
            if (paragraph is null)
            {
                return NotVisible(index, "无法获取段落对象");
            }

            range = ComBridge.Get(paragraph, "Range");
            if (range is null)
            {
                return NotVisible(index, "无法获取段落范围");
            }

            var page = ReadInformation(range, WordConstants.WdActiveEndPageNumber);
            var vertical = ReadInformation(range, WordConstants.WdVerticalPositionRelativeToPage);
            var horizontal = ReadInformation(range, WordConstants.WdHorizontalPositionRelativeToPage);

            if (page == WordConstants.InvisibleInformationValue
                || vertical == WordConstants.InvisibleInformationValue
                || horizontal == WordConstants.InvisibleInformationValue)
            {
                // 只有部分字段为 -1 时同样按不可见处理：坐标不完整就无法用于版面判断。
                return NotVisible(
                    index,
                    $"Range.Information 返回 -1（page={page}, vertical={vertical}, horizontal={horizontal}）；"
                    + "该范围当前不可见或未分页，需先滚动到目标位置或改用 PDF 兜底");
            }

            return new MeasureResult
            {
                ParagraphIndex = index,
                PageNumber = page,
                VerticalPosition = vertical,
                HorizontalPosition = horizontal,
                Visible = true,
            };
        }
        catch (Exception ex)
        {
            return NotVisible(index, $"读取 Range.Information 失败：{ex.Message}");
        }
        finally
        {
            ComBridge.Release(range);
            ComBridge.Release(paragraph);
        }
    }

    private static int ReadInformation(object range, int infoIndex)
    {
        var information = ComBridge.Get(range, "Information");
        if (information is null)
        {
            return WordConstants.InvisibleInformationValue;
        }

        var value = ComBridge.Get(information, "Item", infoIndex);
        return value is null ? WordConstants.InvisibleInformationValue : Convert.ToInt32(value);
    }

    private static MeasureResult NotVisible(int index, string message)
    {
        return new MeasureResult
        {
            ParagraphIndex = index,
            Visible = false,
            Error = new MeasureError
            {
                Code = BridgeErrorCodes.NotVisible,
                Message = message,
            },
        };
    }
}
