using System.Text.RegularExpressions;
using WordBridge.Com;

namespace WordBridge.Tests;

/// <summary>
/// 文本规范化、文本哈希与 doc-fp-v1 文档指纹测试。
/// 这些是纯函数，不触碰真实 COM，因此可以在没有 Word 的环境里真实执行。
/// 契约：docs/engineering/FINGERPRINT-CONTRACT.md；跨端固定向量由 DocumentFingerprintVectorTests 逐条核对。
/// </summary>
public sealed class DocumentResolverTests
{
    private static readonly Regex LowerHex64 = new("^[0-9a-f]{64}$");
    private static readonly Regex DocFpV1 = new("^doc-fp-v1:[0-9a-f]{64}$");

    // ---------- NormalizeText ----------

    [Fact]
    public void NormalizeTextCollapsesWhitespace()
    {
        Assert.Equal("a b c", DocumentResolver.NormalizeText("a   b\t\tc"));
    }

    [Fact]
    public void NormalizeTextCollapsesEveryContractWhitespaceCharacter()
    {
        // 契约 §1 列出的全部空白：BEL、TAB/LF/VT/FF/CR、SPACE、NEL、NBSP、OGHAM SPACE、
        // U+2000–U+200A、行/段分隔符、窄 NBSP、数学空格、全角空格。
        var whitespace = "\u0007\u0009\u000A\u000B\u000C\u000D\u0020\u0085\u00A0\u1680"
                         + "\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200A"
                         + "\u2028\u2029\u202F\u205F\u3000";
        Assert.Equal("a b", DocumentResolver.NormalizeText("a" + whitespace + "b"));

        // 每种字符单独出现时也折叠为一个 ASCII 空格，而不是被删除或保留
        foreach (var ch in whitespace)
        {
            Assert.Equal("x y", DocumentResolver.NormalizeText("x" + ch + "y"), $"U+{(int)ch:X4}");
        }
    }

    [Fact]
    public void NormalizeTextStripsWordParagraphAndCellMarks()
    {
        // Word 用 CR 表示段落标记、BEL(\a) 表示表格单元格标记
        Assert.Equal("hello world", DocumentResolver.NormalizeText("hello\r\nworld\a"));
        Assert.Equal("a b", DocumentResolver.NormalizeText("a\ab"));
        Assert.Equal(string.Empty, DocumentResolver.NormalizeText("\a"));
    }

    [Fact]
    public void NormalizeTextTrimsAsciiSpaces()
    {
        Assert.Equal("text", DocumentResolver.NormalizeText("   text   "));
        Assert.Equal("text", DocumentResolver.NormalizeText("\t\u3000 text \u00A0\r\n"));
    }

    [Fact]
    public void NormalizeTextHandlesNullAndEmpty()
    {
        Assert.Equal(string.Empty, DocumentResolver.NormalizeText(null));
        Assert.Equal(string.Empty, DocumentResolver.NormalizeText(string.Empty));
        Assert.Equal(string.Empty, DocumentResolver.NormalizeText(" \t\u3000 "));
    }

    [Fact]
    public void NormalizeTextAppliesNfc()
    {
        // e + U+0301 组合附加符号 → 单码点 U+00E9
        Assert.Equal("\u00E9", DocumentResolver.NormalizeText("e\u0301"));
        Assert.Equal("Caf\u00E9", DocumentResolver.NormalizeText("Cafe\u0301"));
        // 组合字符与零宽字符混排：先 NFC，再删除零宽
        Assert.Equal("\u00E9", DocumentResolver.NormalizeText("e\u0301\u200B"));
    }

    [Fact]
    public void NormalizeTextRemovesZeroWidthAndBom()
    {
        Assert.Equal("abcdefgh", DocumentResolver.NormalizeText("a\u200Bb\u200Cc\u200Dd\u200Ee\u200Ff\u2060g\uFEFFh"));
        Assert.Equal("\u4E2D\u6587", DocumentResolver.NormalizeText("\u4E2D\u200B\u6587"));
        // 全是零宽/BOM 时结果为空，而不是一个空格
        Assert.Equal(string.Empty, DocumentResolver.NormalizeText("\u200B\u200C\u200D\u200E\u200F\u2060\uFEFF"));
        Assert.Equal(string.Empty, DocumentResolver.NormalizeText(" \u200B\uFEFF\t"));
    }

    [Fact]
    public void NormalizeTextFoldsFullwidthAndOtherUnicodeSpaces()
    {
        Assert.Equal("A B", DocumentResolver.NormalizeText("A\u3000\u3000B"));
        Assert.Equal("A B C", DocumentResolver.NormalizeText("A\u3000 B \n\t C"));
        Assert.Equal("a b c", DocumentResolver.NormalizeText("a\u00A0b\u2028c"));
    }

    [Fact]
    public void NormalizeTextOnlyFoldsTheExplicitContractSet()
    {
        // char.IsWhiteSpace 会把 U+001C–U+001F 等也当空白；契约没有列出它们，必须原样保留。
        Assert.Equal("a\u001Cb\u001Fc", DocumentResolver.NormalizeText("a\u001Cb\u001Fc"));
        Assert.Equal("\u001Fa\u001F", DocumentResolver.NormalizeText("\u001Fa\u001F"));
        Assert.Equal("a\u180Eb", DocumentResolver.NormalizeText("a\u180Eb"));
        Assert.Equal("a\0b\u0001c", DocumentResolver.NormalizeText("a\0b\u0001c"));
    }

    [Fact]
    public void NormalizeTextIsIdempotent()
    {
        var inputs = new[]
        {
            "a  b\r\nc",
            "  第一章\u200B\t绪论  ",
            "A\u3000 B \n\t C",
            "e\u0301",
            " \u200B\uFEFF\t\u3000 ",
            "a\u00A0b\u2028c",
            "\u200B\u200C\u200D\u200E\u200F\u2060\uFEFF",
            "",
        };

        foreach (var input in inputs)
        {
            var once = DocumentResolver.NormalizeText(input);
            Assert.Equal(once, DocumentResolver.NormalizeText(once), $"输入：{input}");
        }
    }

    // ---------- HashText / TextHash ----------

    [Fact]
    public void HashTextIsRawSha256WithLowercaseHex()
    {
        var hash = DocumentResolver.HashText("abc");
        Assert.Equal(64, hash.Length);
        Assert.True(LowerHex64.IsMatch(hash), hash);
        // 已知 SHA-256("abc")
        Assert.Equal("ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad", hash);
    }

    [Fact]
    public void HashTextDoesNotNormalizeItsInput()
    {
        // 原始字符串哈希语义保留给文档 ID/实例 ID：不删空白、不去零宽、不做 NFC
        Assert.NotEqual(DocumentResolver.HashText("abc"), DocumentResolver.HashText("  abc  "));
        Assert.NotEqual(DocumentResolver.HashText("ab"), DocumentResolver.HashText("a\u200Bb"));
        Assert.NotEqual(DocumentResolver.HashText("\u00E9"), DocumentResolver.HashText("e\u0301"));
        Assert.True(LowerHex64.IsMatch(DocumentResolver.HashText("  abc  ")));
    }

    [Fact]
    public void TextHashIsBareLowercaseHexOfNormalizedText()
    {
        var empty = DocumentResolver.TextHash(string.Empty);
        Assert.Equal("e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855", empty);
        Assert.Equal(empty, DocumentResolver.TextHash(null));
        Assert.Equal(empty, DocumentResolver.TextHash(" \t\u3000\u200B "));

        var abc = DocumentResolver.TextHash("abc");
        Assert.Equal("ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad", abc);
        Assert.Equal(64, abc.Length);
        Assert.True(LowerHex64.IsMatch(abc), abc);
        Assert.False(abc.Contains(':'), "TextHash 不得带 sha256: 或 doc-fp-v1: 之类前缀");
        Assert.Equal(DocumentResolver.HashText("abc"), abc);
    }

    [Fact]
    public void TextHashNormalizesBeforeHashing()
    {
        Assert.Equal(DocumentResolver.TextHash("abc"), DocumentResolver.TextHash("  \u200Babc\t"));
        Assert.Equal(DocumentResolver.TextHash("\u00E9"), DocumentResolver.TextHash("e\u0301"));
        Assert.Equal(DocumentResolver.TextHash("a b"), DocumentResolver.TextHash("a\u3000\u00A0b"));
        Assert.NotEqual(DocumentResolver.TextHash("abc"), DocumentResolver.TextHash("abd"));
    }

    // ---------- DocumentFingerprint ----------

    [Fact]
    public void DocumentFingerprintHasVersionPrefixAndBareSha256Hex()
    {
        var fp = DocumentResolver.DocumentFingerprint(2, "第一章 绪论", "本章 小结。");
        Assert.True(fp.StartsWith("doc-fp-v1:", StringComparison.Ordinal), fp);
        Assert.True(DocFpV1.IsMatch(fp), fp);
        Assert.Equal(74, fp.Length);
        Assert.False(fp.Contains("sha256:"), "doc-fp-v1 外层不再套 sha256: 前缀");
        Assert.Equal("doc-fp-v1:", DocumentResolver.FingerprintPrefix);
    }

    [Fact]
    public void DocumentFingerprintMatchesPayloadFormula()
    {
        const int count = 2;
        const string first = "第一章 绪论";
        const string last = "本章 小结。";
        var expectedPayload = "doc-fp-v1\n" + count + "\n"
                              + DocumentResolver.TextHash(first) + "\n"
                              + DocumentResolver.TextHash(last) + "\n";
        var expected = "doc-fp-v1:" + DocumentResolver.HashText(expectedPayload);

        Assert.Equal(expected, DocumentResolver.DocumentFingerprint(count, first, last));
    }

    [Fact]
    public void DocumentFingerprintIsDeterministicAndNormalizesInputs()
    {
        var a = DocumentResolver.DocumentFingerprint(2, "第一章 绪论", "本章 小结。");
        var b = DocumentResolver.DocumentFingerprint(2, "第一章 绪论", "本章 小结。");
        var variant = DocumentResolver.DocumentFingerprint(2, "  第一章\u200B\t绪论  ", "本章\u3000小结。\r\n");

        Assert.Equal(a, b);
        Assert.Equal(a, variant);
    }

    [Fact]
    public void DocumentFingerprintChangesWithParagraphCount()
    {
        var zero = DocumentResolver.DocumentFingerprint(0, "第一章 绪论", "本章 小结。");
        var one = DocumentResolver.DocumentFingerprint(1, "第一章 绪论", "本章 小结。");
        var two = DocumentResolver.DocumentFingerprint(2, "第一章 绪论", "本章 小结。");

        Assert.NotEqual(zero, one);
        Assert.NotEqual(one, two);
        Assert.NotEqual(zero, two);
    }

    [Fact]
    public void DocumentFingerprintChangesWithFirstParagraph()
    {
        var a = DocumentResolver.DocumentFingerprint(2, "第一章 绪论", "本章 小结。");
        var b = DocumentResolver.DocumentFingerprint(2, "第一章 引言", "本章 小结。");

        Assert.NotEqual(a, b);
    }

    [Fact]
    public void DocumentFingerprintChangesWithLastParagraph()
    {
        var a = DocumentResolver.DocumentFingerprint(2, "第一章 绪论", "本章 小结。");
        var b = DocumentResolver.DocumentFingerprint(2, "第一章 绪论", "本章 总结。");

        Assert.NotEqual(a, b);
    }

    [Fact]
    public void DocumentFingerprintTreatsNullBoundaryTextsAsEmpty()
    {
        Assert.Equal(DocumentResolver.DocumentFingerprint(0, "", ""), DocumentResolver.DocumentFingerprint(0, null, null));
        Assert.Equal(DocumentResolver.DocumentFingerprint(1, "", ""), DocumentResolver.DocumentFingerprint(1, null, "\u200B"));
        Assert.Equal("doc-fp-v1:035a1d6550f7017ff7d05c9f2b96fd894a286d518406813de07cde465908606b", DocumentResolver.DocumentFingerprint(0, null, null));
    }

    [Fact]
    public void DocumentFingerprintRejectsNegativeParagraphCount()
    {
        var ex = Assert.Throws<ArgumentOutOfRangeException>(() => DocumentResolver.DocumentFingerprint(-1, "a", "b"));
        Assert.Equal("paragraphCount", ex.ParamName);
        Assert.Throws<ArgumentOutOfRangeException>(() => DocumentResolver.DocumentFingerprint(int.MinValue, null, null));

        // 0 是合法值（空文档）
        Assert.True(DocFpV1.IsMatch(DocumentResolver.DocumentFingerprint(0, "", "")));
    }

    [Fact]
    public void FingerprintUnavailableMarkerIsDocFpV1()
    {
        Assert.Equal("doc-fp-v1:unavailable", DocumentResolver.FingerprintUnavailable);
    }

    [Fact]
    public void FingerprintOfUsesOnlyParagraphCountAndBoundaryText()
    {
        // FakeDocument.Styles 一旦被读取就会抛异常并计数；v1 不应触碰样式集合。
        var document = new FakeDocument("  第一章\u200B\t绪论  ", "中间段落", "本章\u3000小结。\r\n");
        var actual = DocumentResolver.FingerprintOf(document);
        var expected = DocumentResolver.DocumentFingerprint(3, "第一章 绪论", "本章 小结。");

        Assert.Equal(expected, actual);
        Assert.Equal(0, document.StylesAccessCount, "doc-fp-v1 不应读取 Styles 集合");
    }

    [Fact]
    public void FingerprintOfReturnsUnavailableWhenCountIsInvalid()
    {
        // 段落数非法使 DocumentFingerprint 抛异常，ComputeFingerprint 必须吞掉并返回不可用标记，而不是编造指纹。
        var actual = DocumentResolver.FingerprintOf(new InvalidCountDocument());
        Assert.Equal("doc-fp-v1:unavailable", actual);
        Assert.Equal(DocumentResolver.FingerprintUnavailable, actual);
    }

    [Fact]
    public void FingerprintOfReturnsNullWhenParagraphsCannotBeRead()
    {
        Assert.Equal(null, DocumentResolver.FingerprintOf(new UnreadableDocument()));
        Assert.Equal(null, DocumentResolver.FingerprintOf(null!));
    }

    // ---------- IsPathLike ----------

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

    // ---------- 测试替身：让纯逻辑测试覆盖 ComputeFingerprint/FingerprintOf 的接线 ----------

    private sealed class FakeRange
    {
        public FakeRange(string text) => Text = text;

        public string Text { get; }
    }

    private sealed class FakeParagraph
    {
        public FakeParagraph(string text) => Range = new FakeRange(text);

        public FakeRange Range { get; }
    }

    private sealed class FakeParagraphs
    {
        private readonly FakeParagraph[] _items;

        public FakeParagraphs(params string[] texts) => _items = texts.Select(t => new FakeParagraph(t)).ToArray();

        public int Count => _items.Length;

        public FakeParagraph this[int index] => _items[index - 1];
    }

    private sealed class FakeDocument
    {
        private readonly FakeParagraphs _paragraphs;

        public FakeDocument(params string[] paragraphs) => _paragraphs = new FakeParagraphs(paragraphs);

        public FakeParagraphs Paragraphs => _paragraphs;

        public int StylesAccessCount { get; private set; }

        public object? Styles
        {
            get
            {
                StylesAccessCount++;
                throw new InvalidOperationException("doc-fp-v1 不应读取样式集合");
            }
        }
    }

    private sealed class InvalidParagraphs
    {
        public int Count => -3;
    }

    private sealed class InvalidCountDocument
    {
        public InvalidParagraphs Paragraphs => new();
    }

    private sealed class UnreadableDocument
    {
        public object Paragraphs => throw new InvalidOperationException("Word 忙");
    }
}
