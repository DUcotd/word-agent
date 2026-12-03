using WordBridge.Models;

namespace WordBridge.Com.Commands;

/// <summary>
/// POST /doc/export-pdf：调用 ExportAsFixedFormat 导出 PDF。
///
/// 安全约束（计划 9.3）：导出路径由服务端在临时目录内生成，调用方不能指定任意路径，
/// 否则 Bridge 会变成"任意文件写入"工具。
/// </summary>
public sealed class ExportPdfCommand : IWordCommand<ExportPdfResponse>
{
    private readonly string _targetPath;

    public ExportPdfCommand(string targetPath)
    {
        _targetPath = targetPath;
    }

    public string Name => "doc.exportPdf";

    public ExportPdfResponse Execute(object document)
    {
        var directory = Path.GetDirectoryName(_targetPath);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        // ExportAsFixedFormat(OutputFileName, ExportFormat, OpenAfterExport, OptimizeFor,
        //                    Range, From, To, Item, IncludeDocProps, KeepIRM, ...)
        ComBridge.Call(
            document,
            "ExportAsFixedFormat",
            _targetPath,
            WordConstants.WdExportFormatPdf,
            false,
            WordConstants.WdExportOptimizeForPrint,
            WordConstants.WdExportAllDocument,
            0,
            0,
            WordConstants.WdExportDocumentContent,
            true,
            true,
            false,
            true,
            true,
            false);

        var info = new FileInfo(_targetPath);
        if (!info.Exists)
        {
            throw new InvalidOperationException("ExportAsFixedFormat 未生成文件");
        }

        return new ExportPdfResponse
        {
            Ok = true,
            Path = _targetPath,
            ByteSize = info.Length,
            PageCount = ReadPageCount(document),
        };
    }

    /// <summary>读取 Word 计算的页数（ComputeStatistics(2) = wdStatisticPages）。</summary>
    private static int ReadPageCount(object document)
    {
        try
        {
            var value = ComBridge.Call(document, "ComputeStatistics", 2);
            return value is null ? 0 : Convert.ToInt32(value);
        }
        catch
        {
            return 0;
        }
    }
}
