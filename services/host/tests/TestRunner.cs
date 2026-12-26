using System.Reflection;

namespace WordAgentHost.Tests;

/// <summary>
/// 极简测试框架：用 <see cref="FactAttribute"/> 标记用例，反射发现并执行。
/// 不引入 xunit/NUnit：与 word-bridge/tests 一致，保证离线 restore 不会失败。
/// </summary>
public static class TestRunner
{
    public static int Run(Assembly? assembly = null)
    {
        assembly ??= Assembly.GetExecutingAssembly();
        var cases = assembly.GetTypes()
            .SelectMany(t => t.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static))
            .Where(m => m.GetCustomAttribute<FactAttribute>() is not null)
            .OrderBy(m => m.DeclaringType?.Name, StringComparer.Ordinal)
            .ThenBy(m => m.Name, StringComparer.Ordinal)
            .ToList();

        var passed = 0;
        var failed = 0;
        var failures = new List<string>();

        foreach (var method in cases)
        {
            var name = $"{method.DeclaringType?.Name}.{method.Name}";
            object? instance = null;
            try
            {
                if (!method.IsStatic)
                {
                    instance = Activator.CreateInstance(method.DeclaringType!);
                }

                var result = method.Invoke(instance, null);
                if (result is Task task)
                {
                    task.GetAwaiter().GetResult();
                }

                passed++;
                Console.WriteLine($"  PASS  {name}");
            }
            catch (Exception ex)
            {
                failed++;
                var inner = ex is TargetInvocationException tie && tie.InnerException is not null
                    ? tie.InnerException
                    : ex;
                failures.Add($"{name}: {inner.GetType().Name}: {inner.Message}");
                Console.WriteLine($"  FAIL  {name}");
                Console.WriteLine($"        {inner.GetType().Name}: {inner.Message}");
                if (Environment.GetEnvironmentVariable("WA_TEST_VERBOSE") == "1")
                {
                    Console.WriteLine(inner);
                }
            }
            finally
            {
                if (instance is IDisposable disposable)
                {
                    disposable.Dispose();
                }
            }
        }

        Console.WriteLine();
        Console.WriteLine($"Ran {cases.Count} tests: {passed} passed, {failed} failed");

        if (failures.Count > 0)
        {
            Console.WriteLine();
            Console.WriteLine("Failures:");
            foreach (var failure in failures)
            {
                Console.WriteLine("  " + failure);
            }
        }

        return failed == 0 ? 0 : 1;
    }
}

/// <summary>标记一个测试用例。</summary>
[AttributeUsage(AttributeTargets.Method)]
public sealed class FactAttribute : Attribute
{
}

/// <summary>断言失败。</summary>
public sealed class AssertionException : Exception
{
    public AssertionException(string message) : base(message)
    {
    }
}

/// <summary>最小断言集。</summary>
public static class Assert
{
    public static void True(bool condition, string? message = null)
    {
        if (!condition)
        {
            throw new AssertionException(message ?? "期望 true，实际 false");
        }
    }

    public static void False(bool condition, string? message = null)
    {
        if (condition)
        {
            throw new AssertionException(message ?? "期望 false，实际 true");
        }
    }

    public static void Equal<T>(T expected, T actual, string? message = null)
    {
        if (!EqualityComparer<T>.Default.Equals(expected, actual))
        {
            throw new AssertionException(message ?? $"期望 {expected}，实际 {actual}");
        }
    }

    public static void Null(object? value, string? message = null)
    {
        if (value is not null)
        {
            throw new AssertionException(message ?? $"期望 null，实际 {value}");
        }
    }

    public static void NotNull(object? value, string? message = null)
    {
        if (value is null)
        {
            throw new AssertionException(message ?? "期望非 null，实际 null");
        }
    }

    public static void NotEqual<T>(T unexpected, T actual, string? message = null)
    {
        if (EqualityComparer<T>.Default.Equals(unexpected, actual))
        {
            throw new AssertionException(message ?? $"不应等于 {unexpected}");
        }
    }

    public static void Contains(string expected, string? actual, string? message = null)
    {
        if (actual is null || !actual.Contains(expected, StringComparison.Ordinal))
        {
            throw new AssertionException(message ?? $"期望包含 \"{expected}\"，实际 \"{actual}\"");
        }
    }
}
