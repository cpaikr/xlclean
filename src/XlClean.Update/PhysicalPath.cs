namespace XlClean.Update;

using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using Microsoft.Win32.SafeHandles;

/// <summary>
/// The path the file system actually opened for a file, after junctions,
/// symbolic links, and the private-storage redirection that Windows applies
/// to AppData writes from processes started by packaged desktop apps.
/// </summary>
/// <remarks>
/// This is the only Windows API outside the desktop app. Without it, an
/// upgrade run from such a process would report success while other programs
/// keep running the old executable; the release installer refuses the same
/// case.
/// </remarks>
[SupportedOSPlatform("windows")]
internal static partial class PhysicalPath
{
    public static string Of(string path)
    {
        using SafeFileHandle handle = File.OpenHandle(
            path,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete);
        char[] buffer = new char[512];
        while (true)
        {
            uint length;
            unsafe
            {
                fixed (char* pointer = buffer)
                {
                    length = GetFinalPathNameByHandleW(handle, pointer, (uint)buffer.Length, 0);
                }
            }

            if (length == 0)
            {
                throw new Win32Exception(Marshal.GetLastPInvokeError());
            }

            if (length < buffer.Length)
            {
                return Normalize(new string(buffer, 0, (int)length));
            }

            buffer = new char[checked((int)length + 1)];
        }
    }

    private static string Normalize(string path) =>
        path.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase) ? @"\\" + path[8..]
        : path.StartsWith(@"\\?\", StringComparison.OrdinalIgnoreCase) ? path[4..]
        : path;

    [LibraryImport("kernel32.dll", SetLastError = true)]
    private static unsafe partial uint GetFinalPathNameByHandleW(
        SafeFileHandle file,
        char* filePath,
        uint filePathLength,
        uint flags);
}
