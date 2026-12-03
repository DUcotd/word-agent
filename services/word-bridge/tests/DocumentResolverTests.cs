using WordBridge.Com;

namespace WordBridge.Tests;

/// <summary>
/// 文本规范化与指纹工具测试。
/// 这些是纯函数，不触碰 COM，因此可以在没有 Word 的环境里真实执行。
/// </summary>
public sealed class DocumentResolverTests
{
    [Fact]
    public void NormalizeTextCollapsesWhitespace()
    {
        Assert.Equal("a b c", DocumentResolver.NormalizeText("a   b\t\tc"));
    }

    [Fact]
    public void NormalizeTextStripsParagraphMarks()
    {
        // Word 用 \r 表示段落标记、\a 表示单元格标记
        Assert.Equal("hello world", DocumentResolver.NormalizeText("hello\r\nworld\a"));
    }

    [Fact]
    public void NormalizeTextTrims()
    {
        Assert.Equal("text", DocumentResolver.NormalizeText("   text   "));
    }

    [Fact]
    public void NormalizeTextHandlesNull()
    {
        Assert.Equal(string.Empty, DocumentResolver.NormalizeText(null));
        Assert.Equal(string.Empty, DocumentResolver.NormalizeText(string.Empty));
    }

    [Fact]
    public void NormalizeTextIsIdempotent()
    {
        var once = DocumentResolver.NormalizeText("a  b\r\nc");
        Assert.Equal(once, DocumentResolver.NormalizeText(once));
    }

    [Fact]
    public void HashTextIsStableSha256()
    {
        var hash = DocumentResolver.HashText("abc");
        Assert.Equal(64, hash.Length);
        // 已知 SHA-256("abc")
        Assert.Equal("ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad", hash);
    }

    [Fact]
    public void HashTextDiffersForDifferentInput()
    {
        Assert.NotEqual(DocumentResolver.HashText("a"), DocumentResolver.HashText("b"));
    }

    [Fact]
    public void IsPathLikeDetectsWindowsPaths()
    {
        Assert.True(DocumentResolver.IsPathLike(@"C:\docs\thesis.docx"));
        Assert.True(DocumentResolver.IsPathLike("/home/user/a.docx"));
        Assert.True(DocumentResolver.IsPathLike(@"\\server\share\a.docx"));
    }

    [Fact]
    public void IsPathLikeRejectsDisplayNames()
    {
        // 未保存文档的 FullName 是"文档1"这样的显示名，不能当路径用
        Assert.False(DocumentResolver.IsPathLike("文档1"));
        Assert.False(DocumentResolver.IsPathLike("Document1"));
        Assert.False(DocumentResolver.IsPathLike(null));
        Assert.False(DocumentResolver.IsPathLike(""));
    }
}
