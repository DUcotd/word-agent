using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.Extensions.Logging;

namespace WordAgentHost;

/// <summary>
/// Windows Job Object：保证子进程随 Host 一起结束。
///
/// 为什么必须有：Host 被任务管理器强杀、崩溃或断电重启时，
/// <c>ProcessExit</c> 与 <c>Process.Kill</c> 都不会执行，node/python 子进程会变成孤儿，
/// 继续占用端口并持有 token。Job Object 的 <c>JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE</c>
/// 由内核在句柄关闭时统一终止整棵进程树，这是唯一可靠的兜底。
/// </summary>
public sealed class ProcessJob : IDisposable
{
    private IntPtr _handle;
    private bool _disposed;

    private ProcessJob(IntPtr handle)
    {
        _handle = handle;
    }

    /// <summary>创建 Job 并设置"关闭即杀"。</summary>
    public static ProcessJob? TryCreate(ILogger? logger = null)
    {
        if (!OperatingSystem.IsWindows())
        {
            return null;
        }

        var handle = CreateJobObject(IntPtr.Zero, null);
        if (handle == IntPtr.Zero)
        {
            logger?.LogWarning("创建 Job Object 失败（Win32 错误 {Error}），子进程可能成为孤儿", Marshal.GetLastWin32Error());
            return null;
        }

        var info = new JOBOBJECT_EXTENDED_LIMIT_INFORMATION
        {
            BasicLimitInformation = new JOBOBJECT_BASIC_LIMIT_INFORMATION
            {
                LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE,
            },
        };

        var length = Marshal.SizeOf<JOBOBJECT_EXTENDED_LIMIT_INFORMATION>();
        var infoPtr = Marshal.AllocHGlobal(length);
        try
        {
            Marshal.StructureToPtr(info, infoPtr, false);
            if (!SetInformationJobObject(handle, JobObjectExtendedLimitInformation, infoPtr, (uint)length))
            {
                logger?.LogWarning("设置 Job Object 限制失败（Win32 错误 {Error}）", Marshal.GetLastWin32Error());
            }
        }
        finally
        {
            Marshal.FreeHGlobal(infoPtr);
        }

        return new ProcessJob(handle);
    }

    /// <summary>把子进程加入 Job。</summary>
    public bool TryAssign(Process process, ILogger? logger = null)
    {
        if (_handle == IntPtr.Zero || _disposed)
        {
            return false;
        }

        try
        {
            if (AssignProcessToJobObject(_handle, process.Handle))
            {
                return true;
            }

            logger?.LogWarning(
                "把进程 {Pid} 加入 Job 失败（Win32 错误 {Error}）",
                process.Id,
                Marshal.GetLastWin32Error());
            return false;
        }
        catch (Exception ex)
        {
            logger?.LogWarning(ex, "把进程 {Pid} 加入 Job 时异常", process.Id);
            return false;
        }
    }

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        if (_handle != IntPtr.Zero)
        {
            // 关闭句柄会触发 KILL_ON_JOB_CLOSE，终止所有受管子进程
            CloseHandle(_handle);
            _handle = IntPtr.Zero;
        }
    }

    // ---- Win32 互操作 ----

    private const uint JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x2000;
    private const int JobObjectExtendedLimitInformation = 9;

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr CreateJobObject(IntPtr lpJobAttributes, string? lpName);

    [DllImport("kernel32.dll")]
    private static extern bool SetInformationJobObject(
        IntPtr hJob,
        int jobObjectInformationClass,
        IntPtr lpJobObjectInformation,
        uint cbJobObjectInformationLength);

    [DllImport("kernel32.dll")]
    private static extern bool AssignProcessToJobObject(IntPtr hJob, IntPtr hProcess);

    [DllImport("kernel32.dll")]
    private static extern bool CloseHandle(IntPtr hObject);

    [StructLayout(LayoutKind.Sequential)]
    private struct JOBOBJECT_BASIC_LIMIT_INFORMATION
    {
        public long PerProcessUserTimeLimit;
        public long PerJobUserTimeLimit;
        public uint LimitFlags;
        public UIntPtr MinimumWorkingSetSize;
        public UIntPtr MaximumWorkingSetSize;
        public uint ActiveProcessLimit;
        public UIntPtr Affinity;
        public uint PriorityClass;
        public uint SchedulingClass;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct IO_COUNTERS
    {
        public ulong ReadOperationCount;
        public ulong WriteOperationCount;
        public ulong OtherOperationCount;
        public ulong ReadTransferCount;
        public ulong WriteTransferCount;
        public ulong OtherTransferCount;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION
    {
        public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation;
        public IO_COUNTERS IoInfo;
        public UIntPtr ProcessMemoryLimit;
        public UIntPtr JobMemoryLimit;
        public UIntPtr PeakProcessMemoryUsed;
        public UIntPtr PeakJobMemoryUsed;
    }
}
