namespace WordBridge.Com;

/// <summary>
/// Word 对象模型常量（对应 Word 类型库的枚举值）。
/// 后期绑定无法引用 WdInformation 等枚举，这里按官方文档固定值声明，并注明来源。
/// </summary>
public static class WordConstants
{
    // ---- WdInformation（Range.Information 的索引）----
    // https://learn.microsoft.com/office/vba/api/word.wdinformation

    /// <summary>wdActiveEndPageNumber = 3：活动结束位置所在页码。</summary>
    public const int WdActiveEndPageNumber = 3;

    /// <summary>wdVerticalPositionRelativeToPage = 6：相对于页面顶端的纵向位置（pt）。</summary>
    public const int WdVerticalPositionRelativeToPage = 6;

    /// <summary>wdHorizontalPositionRelativeToPage = 5：相对于页面左端的横向位置（pt）。</summary>
    public const int WdHorizontalPositionRelativeToPage = 5;

    // ---- WdExportFormat ----

    /// <summary>wdExportFormatPDF = 17。</summary>
    public const int WdExportFormatPdf = 17;

    // ---- WdExportOptimizeFor ----

    /// <summary>wdExportOptimizeForPrint = 0。</summary>
    public const int WdExportOptimizeForPrint = 0;

    // ---- WdExportRange ----

    /// <summary>wdExportAllDocument = 0。</summary>
    public const int WdExportAllDocument = 0;

    // ---- WdExportItem ----

    /// <summary>wdExportDocumentContent = 0。</summary>
    public const int WdExportDocumentContent = 0;

    // ---- WdSaveOptions ----

    /// <summary>wdDoNotSaveChanges = 0。</summary>
    public const int WdDoNotSaveChanges = 0;

    /// <summary>Range.Information 在"不可见范围"上的返回值。</summary>
    public const int InvisibleInformationValue = -1;

    /// <summary>段落范围结束位置需要回退的字符数（段落标记本身不可测）。</summary>
    public const int ParagraphMarkLength = 1;
}
