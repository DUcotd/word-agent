using System.Reflection;

namespace WordBridge.Tests;

/// <summary>
/// 极简测试框架：用 <see cref="FactAttribute"/> 标记用例，反射发现并执行。
///
/// 为什么不用 xunit/NUnit：目标环境需要离线可构建，任何 NuGet 依赖都可能让 restore 失败；
/// 而本项目的测试对象是纯逻辑（指纹、幂等、鉴权、路径守卫、JSON 契约），
/// 一个 200 行的运行器足够，且能真实输出通过/失败计数。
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

    public static T Throws<T>(Action action, string? message = null) where T : Exception
    {
        try
        {
            action();
        }
        catch (T ex)
        {
            return ex;
        }
        catch (Exception ex)
        {
            throw new AssertionException(message ?? $"期望抛出 {typeof(T).Name}，实际 {ex.GetType().Name}");
        }

        throw new AssertionException(message ?? $"期望抛出 {typeof(T).Name}，但没有异常");
    }

    public static async Task<T> ThrowsAsync<T>(Func<Task> action, string? message = null) where T : Exception
    {
        try
        {
            await action();
        }
        catch (T ex)
        {
            return ex;
        }
        catch (Exception ex)
        {
            throw new AssertionException(message ?? $"期望抛出 {typeof(T).Name}，实际 {ex.GetType().Name}: {ex.Message}");
        }

        throw new AssertionException(message ?? $"期望抛出 {typeof(T).Name}，但没有异常");
    }
}
