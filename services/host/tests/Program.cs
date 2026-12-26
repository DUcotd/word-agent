namespace WordAgentHost.Tests;

/// <summary>测试入口。</summary>
public static class Program
{
    public static int Main()
    {
        Console.WriteLine("WordAgentHost 行为测试（临时目录 + 回环 mock + node 子进程；不触碰真实服务/注册表）");
        Console.WriteLine();
        return TestRunner.Run();
    }
}
