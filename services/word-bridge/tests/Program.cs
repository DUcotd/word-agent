namespace WordBridge.Tests;

/// <summary>测试入口。</summary>
public static class Program
{
    public static int Main()
    {
        Console.WriteLine("Word Bridge 单元测试（纯逻辑，不触碰 COM）");
        Console.WriteLine();
        return TestRunner.Run();
    }
}
