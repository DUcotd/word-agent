using WordBridge.Com;
using WordBridge.Models;

namespace WordBridge.Com.Commands;

/// <summary>
/// POST /doc/format：ParagraphFormat.PageBreakBefore 与 Row.AllowBreakAcrossPages。
///
/// 为什么这两个属性走 COM：Office.js 的 ParagraphFormat 没有 pageBreakBefore 的稳定支持，
/// 表格行的 cantSplit 也需要 OOXML 补丁；COM 直接读写属性最可靠（计划 4.5.2 路由表）。
/// </summary>
public sealed class FormatCommand : IWordCommand<FormatResponse>
{
    private readonly FormatRequest _request;

    public FormatCommand(FormatRequest request)
    {
        _request = request;
    }

    public string Name => "doc.format";

    /// <summary>本次执行后读回的文档指纹；调用方可据此推进自己的版本号。</summary>
    public string? ObservedFingerprint { get; private set; }

    public FormatResponse Execute(object document)
    {
        var changed = new List<string>();
        var rejected = new List<RejectedChange>();
        var applied = 0;

        var readOnly = ComBridge.GetBool(document, "ReadOnly");
        if (readOnly && !_request.DryRun)
        {
            // 失败关闭：只读文档不做任何写入，但 dryRun 仍可给出"将会修改什么"
            return new FormatResponse
            {
                Ok = false,
                Applied = 0,
                DryRun = _request.DryRun,
                ChangedNodes = changed,
                Rejected = new List<RejectedChange>
                {
                    new() { Target = "document", Reason = "文档为只读，拒绝写入" },
                },
            };
        }

        applied += ApplyParagraphFormats(document, changed, rejected);
        applied += ApplyTableRowFormats(document, changed, rejected);

        // 写后读回指纹：调用方用它推进 expectedCurrentVersion，
        // 否则"自己的合法修改"会被下一步误判成外部改动。
        ObservedFingerprint = DocumentResolver.FingerprintOf(document);

        return new FormatResponse
        {
            Ok = rejected.Count == 0,
            Applied = applied,
            DryRun = _request.DryRun,
            ChangedNodes = changed,
            Rejected = rejected.Count > 0 ? rejected : null,
            ObservedFingerprint = ObservedFingerprint,
        };
    }

    private int ApplyParagraphFormats(object document, List<string> changed, List<RejectedChange> rejected)
    {
        // 别名合并后才是"这一批到底要改什么"：契约名 paragraphFormat 与
        // 侧栏历史名 paragraphs 在这里收敛成同一份。
        var paragraphFormat = _request.EffectiveParagraphFormat;
        if (paragraphFormat is null || paragraphFormat.Count == 0)
        {
            return 0;
        }

        var applied = 0;
        object? paragraphs = null;
        try
        {
            paragraphs = ComBridge.Get(document, "Paragraphs");
            var total = paragraphs is null ? 0 : ComBridge.GetInt(paragraphs, "Count");

            foreach (var change in paragraphFormat)
            {
                if (change.ParagraphIndex < 1 || change.ParagraphIndex > total)
                {
                    rejected.Add(new RejectedChange
                    {
                        Target = $"p_{change.ParagraphIndex}",
                        Reason = $"段落索引越界（文档共 {total} 段）",
                    });
                    continue;
                }

                object? paragraph = null;
                object? format = null;
                try
                {
                    paragraph = ComBridge.Get(paragraphs!, "Item", change.ParagraphIndex);
                    format = paragraph is null ? null : ComBridge.Get(paragraph, "Format");
                    if (format is null)
                    {
                        rejected.Add(new RejectedChange
                        {
                            Target = $"p_{change.ParagraphIndex}",
                            Reason = "无法获取 ParagraphFormat",
                        });
                        continue;
                    }

                    var touched = false;
                    if (change.PageBreakBefore.HasValue)
                    {
                        if (!_request.DryRun)
                        {
                            ComBridge.Set(format, "PageBreakBefore", change.PageBreakBefore.Value ? 1 : 0);
                        }

                        touched = true;
                    }

                    if (change.KeepWithNext.HasValue)
                    {
                        if (!_request.DryRun)
                        {
                            ComBridge.Set(format, "KeepWithNext", change.KeepWithNext.Value ? 1 : 0);
                        }

                        touched = true;
                    }

                    if (change.KeepTogether.HasValue)
                    {
                        if (!_request.DryRun)
                        {
                            ComBridge.Set(format, "KeepTogether", change.KeepTogether.Value ? 1 : 0);
                        }

                        touched = true;
                    }

                    if (touched)
                    {
                        applied++;
                        changed.Add($"p_{change.ParagraphIndex}");
                    }
                }
                catch (Exception ex)
                {
                    rejected.Add(new RejectedChange
                    {
                        Target = $"p_{change.ParagraphIndex}",
                        Reason = ex.Message,
                    });
                }
                finally
                {
                    ComBridge.Release(format);
                    ComBridge.Release(paragraph);
                }
            }
        }
        finally
        {
            ComBridge.Release(paragraphs);
        }

        return applied;
    }

    private int ApplyTableRowFormats(object document, List<string> changed, List<RejectedChange> rejected)
    {
        var tableRowFormat = _request.EffectiveTableRowFormat;
        if (tableRowFormat is null || tableRowFormat.Count == 0)
        {
            return 0;
        }

        var applied = 0;
        object? tables = null;
        try
        {
            tables = ComBridge.Get(document, "Tables");
            var tableCount = tables is null ? 0 : ComBridge.GetInt(tables, "Count");

            foreach (var change in tableRowFormat)
            {
                if (change.TableIndex < 1 || change.TableIndex > tableCount)
                {
                    rejected.Add(new RejectedChange
                    {
                        Target = $"t{change.TableIndex}r{change.RowIndex}",
                        Reason = $"表格索引越界（文档共 {tableCount} 个表格）",
                    });
                    continue;
                }

                object? table = null;
                object? rows = null;
                object? row = null;
                try
                {
                    table = ComBridge.Get(tables!, "Item", change.TableIndex);
                    rows = table is null ? null : ComBridge.Get(table, "Rows");
                    var rowCount = rows is null ? 0 : ComBridge.GetInt(rows, "Count");
                    if (change.RowIndex < 1 || change.RowIndex > rowCount)
                    {
                        rejected.Add(new RejectedChange
                        {
                            Target = $"t{change.TableIndex}r{change.RowIndex}",
                            Reason = $"行索引越界（表格 {change.TableIndex} 共 {rowCount} 行）",
                        });
                        continue;
                    }

                    row = ComBridge.Get(rows!, "Item", change.RowIndex);
                    if (row is null)
                    {
                        rejected.Add(new RejectedChange
                        {
                            Target = $"t{change.TableIndex}r{change.RowIndex}",
                            Reason = "无法获取表格行",
                        });
                        continue;
                    }

                    if (change.AllowBreakAcrossPages.HasValue)
                    {
                        if (!_request.DryRun)
                        {
                            // AllowBreakAcrossPages = 0 等价于 OOXML 的 w:cantSplit
                            ComBridge.Set(row, "AllowBreakAcrossPages", change.AllowBreakAcrossPages.Value ? -1 : 0);
                        }

                        applied++;
                        changed.Add($"t{change.TableIndex}r{change.RowIndex}");
                    }
                }
                catch (Exception ex)
                {
                    rejected.Add(new RejectedChange
                    {
                        Target = $"t{change.TableIndex}r{change.RowIndex}",
                        Reason = ex.Message,
                    });
                }
                finally
                {
                    ComBridge.Release(row);
                    ComBridge.Release(rows);
                    ComBridge.Release(table);
                }
            }
        }
        finally
        {
            ComBridge.Release(tables);
        }

        return applied;
    }
}
