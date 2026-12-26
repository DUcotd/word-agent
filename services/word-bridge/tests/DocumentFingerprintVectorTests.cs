using System.Text.Json;
using System.Text.Json.Serialization;
using WordBridge.Com;

namespace WordBridge.Tests;

/// <summary>
/// 跨端共享固定向量对拍：从测试输出目录逐级向上定位 packages/protocol/vectors/doc-fp-v1.json，
/// 用 System.Text.Json 读取后逐条断言 NormalizeText / TextHash / DocumentFingerprint。
/// 向量文件是 TS 与 C# 共同遵守的只读契约产物；这里不复制期望值。
/// </summary>
public sealed class DocumentFingerprintVectorTests
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNameCaseInsensitive = true,
    };

    /// <summary>从 AppContext.BaseDirectory 向上查找共享向量文件，不硬编码盘符或绝对路径。</summary>
    private static string FindVectorFile()
    {
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            var candidate = Path.Combine(dir.FullName, "packages", "protocol", "vectors", "doc-fp-v1.json");
            if (File.Exists(candidate))
            {
                return candidate;
            }
        }

        throw new FileNotFoundException(
            "未找到共享向量 packages/protocol/vectors/doc-fp-v1.json（已从 AppContext.BaseDirectory 逐级向上查找）。",
            AppContext.BaseDirectory);
    }

    private static DocFpVectors LoadVectors()
    {
        var path = FindVectorFile();
        var json = File.ReadAllText(path);
        var vectors = JsonSerializer.Deserialize<DocFpVectors>(json, JsonOptions);
        Assert.True(vectors is not null, $"向量文件无法解析：{path}");
        return vectors!;
    }

    [Fact]
    public void VectorFileIsLocatableFromTestOutputAndDeclaresDocFpV1()
    {
        var path = FindVectorFile();
        Assert.True(File.Exists(path), path);
        Assert.Equal("doc-fp-v1.json", Path.GetFileName(path));
        Assert.Equal("vectors", Path.GetFileName(Path.GetDirectoryName(path)));
        Assert.Equal("protocol", Path.GetFileName(Path.GetDirectoryName(Path.GetDirectoryName(path))));
        Assert.Equal("packages", Path.GetFileName(Path.GetDirectoryName(Path.GetDirectoryName(Path.GetDirectoryName(path)))));

        var vectors = LoadVectors();
        Assert.Equal("doc-fp-v1", vectors.Spec);
        Assert.True(vectors.NormalizationVectors.Count > 0, "normalizationVectors 不能为空");
        Assert.True(vectors.TextHashVectors.Count > 0, "textHashVectors 不能为空");
        Assert.True(vectors.FingerprintVectors.Count > 0, "fingerprintVectors 不能为空");
    }

    [Fact]
    public void NormalizationVectorsMatchCSharpImplementation()
    {
        var vectors = LoadVectors();
        foreach (var vector in vectors.NormalizationVectors)
        {
            var actual = DocumentResolver.NormalizeText(vector.Input);
            Assert.Equal(
                vector.Normalized,
                actual,
                $"normalizationVectors/{vector.Name}: input={JsonSerializer.Serialize(vector.Input)}");
        }
    }

    [Fact]
    public void TextHashVectorsMatchCSharpImplementation()
    {
        var vectors = LoadVectors();
        foreach (var vector in vectors.TextHashVectors)
        {
            var actual = DocumentResolver.TextHash(vector.Input);
            Assert.Equal(
                vector.Expected,
                actual,
                $"textHashVectors/{vector.Name}: input={JsonSerializer.Serialize(vector.Input)}");
        }
    }

    [Fact]
    public void FingerprintVectorsMatchCSharpImplementation()
    {
        var vectors = LoadVectors();
        foreach (var vector in vectors.FingerprintVectors)
        {
            var actual = DocumentResolver.DocumentFingerprint(vector.ParagraphCount, vector.FirstText, vector.LastText);
            Assert.Equal(
                vector.Expected,
                actual,
                $"fingerprintVectors/{vector.Name}: count={vector.ParagraphCount}, "
                + $"first={JsonSerializer.Serialize(vector.FirstText)}, last={JsonSerializer.Serialize(vector.LastText)}");
        }
    }

    // 显式 JsonPropertyName 固定字段名；PropertyNameCaseInsensitive 额外容忍大小写差异。
    private sealed class DocFpVectors
    {
        [JsonPropertyName("spec")]
        public string Spec { get; set; } = string.Empty;

        [JsonPropertyName("normalizationVectors")]
        public List<NormalizationVector> NormalizationVectors { get; set; } = new();

        [JsonPropertyName("textHashVectors")]
        public List<TextHashVector> TextHashVectors { get; set; } = new();

        [JsonPropertyName("fingerprintVectors")]
        public List<FingerprintVector> FingerprintVectors { get; set; } = new();
    }

    private sealed class NormalizationVector
    {
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        [JsonPropertyName("input")]
        public string? Input { get; set; }

        [JsonPropertyName("normalized")]
        public string Normalized { get; set; } = string.Empty;
    }

    private sealed class TextHashVector
    {
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        [JsonPropertyName("input")]
        public string? Input { get; set; }

        [JsonPropertyName("expected")]
        public string Expected { get; set; } = string.Empty;
    }

    private sealed class FingerprintVector
    {
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        [JsonPropertyName("paragraphCount")]
        public int ParagraphCount { get; set; }

        [JsonPropertyName("firstText")]
        public string? FirstText { get; set; }

        [JsonPropertyName("lastText")]
        public string? LastText { get; set; }

        [JsonPropertyName("expected")]
        public string Expected { get; set; } = string.Empty;
    }
}
