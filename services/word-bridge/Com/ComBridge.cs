using System.Reflection;

namespace WordBridge.Com;

/// <summary>
/// 后期绑定（IDispatch / reflection）COM 调用封装。
///
/// 为什么不用 Microsoft.Office.Interop.Word：
/// 1. .NET 10 的 MSBuild 不支持 ResolveComReference（实测 MSB4803）；
/// 2. NuGet 版 Interop 程序集在运行时需要 GAC 的 office.dll，加载路径不可靠；
/// 3. 后期绑定不需要任何 interop 程序集，跨 Word 版本更稳。
/// 代价：没有编译期类型检查，属性名写错要到运行时才暴露，因此所有调用都经过本类集中封装。
/// </summary>
public static class ComBridge
{
    /// <summary>按 ProgID 创建一个 COM 对象（仅限白名单 ProgID，见 <see cref="AllowedProgIds"/>）。</summary>
    public static object CreateInstance(string progId)
    {
        if (!AllowedProgIds.Contains(progId))
        {
            throw new InvalidOperationException($"ProgID 不在白名单内: {progId}");
        }

        var type = Type.GetTypeFromProgID(progId, throwOnError: false);
        if (type is null)
        {
            throw new InvalidOperationException($"系统未注册 ProgID: {progId}");
        }

        return Activator.CreateInstance(type)
               ?? throw new InvalidOperationException($"无法创建 COM 实例: {progId}");
    }

    /// <summary>只允许创建 Word 与 OLE 运行对象表相关对象，杜绝"任意 ProgID"攻击面。</summary>
    public static readonly HashSet<string> AllowedProgIds = new(StringComparer.OrdinalIgnoreCase)
    {
        "Word.Application",
    };

    /// <summary>读取属性。</summary>
    public static object? Get(object target, string name)
    {
        try
        {
            return target.GetType().InvokeMember(
                name,
                BindingFlags.GetProperty,
                binder: null,
                target,
                args: null);
        }
        catch (TargetInvocationException ex) when (ex.InnerException is not null)
        {
            throw ex.InnerException;
        }
    }

    /// <summary>读取带索引的属性（例如 Documents[1]、Information[wdActiveEndPageNumber]）。</summary>
    public static object? Get(object target, string name, params object?[] args)
    {
        try
        {
            return target.GetType().InvokeMember(
                name,
                BindingFlags.GetProperty,
                binder: null,
                target,
                args: args);
        }
        catch (TargetInvocationException ex) when (ex.InnerException is not null)
        {
            throw ex.InnerException;
        }
    }

    /// <summary>设置属性。</summary>
    public static void Set(object target, string name, object? value)
    {
        try
        {
            target.GetType().InvokeMember(
                name,
                BindingFlags.SetProperty,
                binder: null,
                target,
                args: new[] { value });
        }
        catch (TargetInvocationException ex) when (ex.InnerException is not null)
        {
            throw ex.InnerException;
        }
    }

    /// <summary>调用方法。</summary>
    public static object? Call(object target, string name, params object?[] args)
    {
        try
        {
            return target.GetType().InvokeMember(
                name,
                BindingFlags.InvokeMethod,
                binder: null,
                target,
                args: args);
        }
        catch (TargetInvocationException ex) when (ex.InnerException is not null)
        {
            throw ex.InnerException;
        }
    }

    /// <summary>安全读取 int 属性，类型不符或异常时返回默认值。</summary>
    public static int GetInt(object target, string name, int fallback = 0)
    {
        try
        {
            var value = Get(target, name);
            return value is null ? fallback : Convert.ToInt32(value);
        }
        catch
        {
            return fallback;
        }
    }

    /// <summary>安全读取 bool 属性。</summary>
    public static bool GetBool(object target, string name, bool fallback = false)
    {
        try
        {
            var value = Get(target, name);
            return value is null ? fallback : Convert.ToBoolean(value);
        }
        catch
        {
            return fallback;
        }
    }

    /// <summary>安全读取 string 属性。</summary>
    public static string? GetString(object target, string name)
    {
        try
        {
            return Get(target, name) as string;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>释放 COM 对象引用（不抛异常）。</summary>
    public static void Release(object? target)
    {
        if (target is null || !System.Runtime.InteropServices.Marshal.IsComObject(target))
        {
            return;
        }

        try
        {
            System.Runtime.InteropServices.Marshal.ReleaseComObject(target);
        }
        catch
        {
            // 释放失败不应影响业务结果
        }
    }
}
