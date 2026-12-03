using WordBridge.Security;

namespace WordBridge.Tests;

/// <summary>状态目录与导出路径守卫测试。</summary>
public sealed class StateFilesTests
{
    [Fact]
    public void ExportDirectoryIsInsideStateDirectory()
    {
        var state = Path.GetFullPath(StateFiles.StateDirectory);
        var export = Path.GetFullPath(StateFiles.ExportDirectory);
        Assert.True(
            export.StartsWith(state, StringComparison.OrdinalIgnoreCase),
            $"导出目录 {export} 应在状态目录 {state} 内");
    }

    [Fact]
    public void IsInsideExportDirectoryAcceptsGeneratedPath()
    {
        var path = StateFiles.NewExportPath("test", ".pdf");
        Assert.True(StateFiles.IsInsideExportDirectory(path), path);
        try
        {
            File.Delete(path);
        }
        catch (IOException)
        {
            // 清理失败不影响断言结果
        }
    }

    [Fact]
    public void IsInsideExportDirectoryRejectsArbitraryPath()
    {
        Assert.False(StateFiles.IsInsideExportDirectory(@"C:\Windows\System32\evil.pdf"));
        Assert.False(StateFiles.IsInsideExportDirectory(Path.Combine(Path.GetTempPath(), "outside.pdf")));
    }

    [Fact]
    public void IsInsideExportDirectoryRejectsParentTraversal()
    {
        var traversal = Path.Combine(StateFiles.ExportDirectory, "..", "..", "escape.pdf");
        Assert.False(StateFiles.IsInsideExportDirectory(traversal));
    }

    [Fact]
    public void NewExportPathUsesRequestedExtension()
    {
        var path = StateFiles.NewExportPath("snapshot", ".docx");
        Assert.True(path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase), path);
        try
        {
            File.Delete(path);
        }
        catch (IOException)
        {
            // 忽略
        }
    }

    [Fact]
    public void NewExportPathIsUnique()
    {
        var first = StateFiles.NewExportPath("export", ".pdf");
        var second = StateFiles.NewExportPath("export", ".pdf");
        Assert.NotEqual(first, second);
    }
}
