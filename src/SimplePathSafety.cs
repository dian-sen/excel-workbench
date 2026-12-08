using System;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace ExcelWorkbench
{
    // Path.GetFullPath alone does not resolve junctions, 8.3 names, symlinks or hard links.
    // Do not fall back to lexical comparisons when Windows cannot establish identity.
    internal static class SimplePathSafety
    {
        private const uint ShareReadWriteDelete = 7;
        private const uint OpenExisting = 3;
        private const uint BackupSemantics = 0x02000000;
        private const uint DirectoryAttribute = 0x10;
        private const int FileNotFound = 2;
        private const int PathNotFound = 3;

        private sealed class ResolvedPath
        {
            public bool Exists;
            public string FinalPath;
            public string Identity;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct FileInformation
        {
            public uint FileAttributes;
            public uint CreationTimeLow, CreationTimeHigh;
            public uint LastAccessTimeLow, LastAccessTimeHigh;
            public uint LastWriteTimeLow, LastWriteTimeHigh;
            public uint VolumeSerialNumber;
            public uint FileSizeHigh, FileSizeLow;
            public uint NumberOfLinks;
            public uint FileIndexHigh, FileIndexLow;
        }

        [DllImport("kernel32.dll", EntryPoint = "CreateFileW", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        private static extern SafeFileHandle CreateFile(string name, uint access, uint sharing, IntPtr security, uint creation, uint flags, IntPtr template);

        [DllImport("kernel32.dll", EntryPoint = "GetFinalPathNameByHandleW", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        private static extern uint GetFinalPathNameByHandle(SafeFileHandle file, StringBuilder path, uint capacity, uint flags);

        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetFileInformationByHandle(SafeFileHandle file, out FileInformation information);

        // Existing files compare by both final path and volume/file identity. A missing output
        // compares its existing parent's final path plus the requested final component.
        internal static bool SamePath(string a, string b)
        {
            ResolvedPath left = Resolve(a), right = Resolve(b);
            return String.Equals(left.FinalPath, right.FinalPath, StringComparison.OrdinalIgnoreCase) ||
                (left.Exists && right.Exists && String.Equals(left.Identity, right.Identity, StringComparison.Ordinal));
        }

        // Only existing regular files can be source keys. The identity also detects hard links.
        internal static string Key(string path)
        {
            ResolvedPath resolved = Resolve(path);
            if (!resolved.Exists) throw new IOException("无法确认源文件的真实身份，文件可能已移动或删除：" + path + "。请重新选择文件后重试。");
            return resolved.Identity;
        }

        private static ResolvedPath Resolve(string path)
        {
            try
            {
                if (String.IsNullOrWhiteSpace(path)) throw new ArgumentException("路径为空。");
                string full = Path.GetFullPath(path);
                ValidateOrdinaryPath(full);
                using (SafeFileHandle handle = Open(full))
                {
                    if (!handle.IsInvalid) return ReadHandle(handle, full, false);
                    int error = Marshal.GetLastWin32Error();
                    if (error != FileNotFound && error != PathNotFound) throw NativeFailure(full, error);
                }
                string parent = Path.GetDirectoryName(full), name = Path.GetFileName(full);
                if (String.IsNullOrEmpty(parent) || String.IsNullOrEmpty(name)) throw new IOException("找不到可确认真实位置的上级文件夹。");
                using (SafeFileHandle handle = Open(parent))
                {
                    if (handle.IsInvalid) throw NativeFailure(parent, Marshal.GetLastWin32Error());
                    ResolvedPath directory = ReadHandle(handle, parent, true);
                    return new ResolvedPath { Exists = false, FinalPath = directory.FinalPath.TrimEnd('\\') + "\\" + name, Identity = "" };
                }
            }
            catch (DllNotFoundException ex) { throw Unresolved(path, ex); }
            catch (EntryPointNotFoundException ex) { throw Unresolved(path, ex); }
            catch (BadImageFormatException ex) { throw Unresolved(path, ex); }
            catch (UnauthorizedAccessException ex) { throw Unresolved(path, ex); }
            catch (ArgumentException ex) { throw Unresolved(path, ex); }
            catch (NotSupportedException ex) { throw Unresolved(path, ex); }
            catch (System.Security.SecurityException ex) { throw Unresolved(path, ex); }
            catch (IOException ex) { throw Unresolved(path, ex); }
        }

        private static SafeFileHandle Open(string path)
        {
            // Access 0 asks only for metadata and does not open or rewrite workbook content.
            // OpenExisting follows file/directory reparse points rather than opening the link itself.
            return CreateFile(path, 0, ShareReadWriteDelete, IntPtr.Zero, OpenExisting, BackupSemantics, IntPtr.Zero);
        }

        private static ResolvedPath ReadHandle(SafeFileHandle handle, string requested, bool directory)
        {
            FileInformation information;
            if (!GetFileInformationByHandle(handle, out information)) throw NativeFailure(requested, Marshal.GetLastWin32Error());
            if (((information.FileAttributes & DirectoryAttribute) != 0) != directory)
                throw new IOException(directory ? "上级路径不是文件夹。" : "所选路径不是普通文件。");
            if (information.FileIndexHigh == 0 && information.FileIndexLow == 0)
                throw new IOException("文件系统未提供可靠的文件标识，不能安全判断是否会覆盖源文件。");
            StringBuilder result = new StringBuilder(512);
            uint length = GetFinalPathNameByHandle(handle, result, (uint)result.Capacity, 0);
            if (length == 0) throw NativeFailure(requested, Marshal.GetLastWin32Error());
            if (length >= result.Capacity)
            {
                if (length > 65535) throw new IOException("真实路径过长，不能安全处理。");
                result = new StringBuilder((int)length + 1);
                length = GetFinalPathNameByHandle(handle, result, (uint)result.Capacity, 0);
                if (length == 0) throw NativeFailure(requested, Marshal.GetLastWin32Error());
                if (length >= result.Capacity) throw new IOException("真实路径在检查过程中发生变化，请重试。");
            }
            string final = result.ToString();
            if (final.Length == 0 || !final.StartsWith("\\\\?\\", StringComparison.Ordinal))
                throw new IOException("Windows未返回完整的真实文件路径。");
            string identity = information.VolumeSerialNumber.ToString("X8", CultureInfo.InvariantCulture) + ":" +
                information.FileIndexHigh.ToString("X8", CultureInfo.InvariantCulture) + information.FileIndexLow.ToString("X8", CultureInfo.InvariantCulture);
            return new ResolvedPath { Exists = true, FinalPath = final, Identity = identity };
        }

        private static void ValidateOrdinaryPath(string full)
        {
            // Ordinary .NET FileStream paths are used by the rest of this application. Reject
            // device/ADS and trailing-dot/space forms rather than resolve different native semantics.
            if (full.StartsWith("\\\\?\\", StringComparison.Ordinal) || full.StartsWith("\\\\.\\", StringComparison.Ordinal))
                throw new IOException("请使用普通磁盘路径或网络共享路径，不支持设备路径。");
            string root = Path.GetPathRoot(full);
            if (String.IsNullOrEmpty(root)) throw new IOException("文件路径没有有效的根目录。");
            string[] parts = full.Substring(root.Length).Split(new char[] { '\\', '/' }, StringSplitOptions.RemoveEmptyEntries);
            char[] invalid = Path.GetInvalidFileNameChars();
            foreach (string part in parts)
            {
                if (part.EndsWith(".", StringComparison.Ordinal) || part.EndsWith(" ", StringComparison.Ordinal) || part.IndexOfAny(invalid) >= 0)
                    throw new IOException("路径包含设备流、非法字符或末尾空格/句点，无法可靠保护源文件。");
            }
        }

        private static IOException NativeFailure(string path, int code)
        {
            return new IOException("Windows路径核验失败（错误" + code.ToString(CultureInfo.InvariantCulture) + "）：" + path, new Win32Exception(code));
        }

        private static IOException Unresolved(string path, Exception cause)
        {
            return new IOException("无法安全确认文件的真实路径或身份：" + (path ?? "") + "。为避免覆盖源文件或重复追加，已停止操作。请使用可访问的普通磁盘路径后重试。原因：" + cause.Message, cause);
        }
    }
}
