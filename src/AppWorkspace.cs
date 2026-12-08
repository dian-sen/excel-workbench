using System;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Security;
using System.Text;

namespace ExcelWorkbench
{
    // Distinguish program-owned storage failures from access to a source workbook.
    internal class AppWorkspaceException : IOException
    {
        internal AppWorkspaceException(string message, Exception cause) : base(message, cause) { }
    }

    // Portable defaults are derived from the executable, never the current directory,
    // a source workbook, AppData, or the process TEMP/TMP variables.
    internal static class AppWorkspace
    {
        internal static string BaseDirectory { get { return Current.BaseDirectory; } }
        internal static string ResultsDirectory { get { return Current.ResultsDirectory; } }
        internal static string TempDirectory { get { return Current.TempDirectory; } }
        internal static AppWorkspacePaths Current { get { return ForBaseDirectory(AppDomain.CurrentDomain.BaseDirectory); } }
        internal static AppWorkspacePaths ForBaseDirectory(string baseDirectory) { return new AppWorkspacePaths(baseDirectory); }
        internal static void EnsureDirectories() { Current.EnsureDirectories(); }
        internal static string CreateOutputPath(string mode) { return Current.CreateOutputPath(mode); }
        internal static string DescribeAccessFailure(Exception ex) { return Current.DescribeAccessFailure(ex); }
        internal static string DescribeFailureDetails(Exception ex) { return Current.DescribeFailureDetails(ex); }

        internal static bool IsWorkspaceFailure(Exception ex)
        {
            if (ex == null) return false;
            if (ex is AppWorkspaceException) return true;
            AggregateException aggregate = ex as AggregateException;
            if (aggregate != null)
            {
                foreach (Exception inner in aggregate.InnerExceptions) if (IsWorkspaceFailure(inner)) return true;
                return false;
            }
            return IsWorkspaceFailure(ex.InnerException);
        }

        internal static bool IsAccessFailure(Exception ex)
        {
            if (ex == null) return false;
            if (ex is UnauthorizedAccessException || ex is SecurityException || ex.HResult == unchecked((int)0x80070005)) return true;
            Win32Exception native = ex as Win32Exception;
            if (native != null && native.NativeErrorCode == 5) return true;
            AggregateException aggregate = ex as AggregateException;
            if (aggregate != null)
            {
                foreach (Exception inner in aggregate.InnerExceptions) if (IsAccessFailure(inner)) return true;
                return false;
            }
            return IsAccessFailure(ex.InnerException);
        }
    }

    // Immutable, injectable paths: constructing this helper or proposing a name has no I/O.
    internal sealed class AppWorkspacePaths
    {
        private readonly string baseDirectory;
        internal AppWorkspacePaths(string directory)
        {
            if (string.IsNullOrWhiteSpace(directory)) throw new ArgumentException("请提供程序所在目录的完整路径。", "directory");
            if (!IsAbsolutePath(directory))
                throw new ArgumentException("程序所在目录必须是绝对路径，不能使用依赖当前目录的路径。", "directory");
            string full = Path.GetFullPath(directory);
            string root = Path.GetPathRoot(full);
            baseDirectory = full.Length > root.Length ? full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) : full;
        }
        private static bool IsAbsolutePath(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !Path.IsPathRooted(path)) return false;
            if (path.Length >= 2 && path[1] == Path.VolumeSeparatorChar)
                return path.Length >= 3 && (path[2] == Path.DirectorySeparatorChar || path[2] == Path.AltDirectorySeparatorChar);
            return path.Length >= 2 && (path[0] == Path.DirectorySeparatorChar || path[0] == Path.AltDirectorySeparatorChar) && path[1] == path[0];
        }

        internal string BaseDirectory { get { return baseDirectory; } }
        internal string ResultsDirectory { get { return Path.Combine(baseDirectory, "结果"); } }
        internal string TempDirectory { get { return Path.Combine(baseDirectory, "工作目录"); } }

        internal void EnsureDirectories()
        {
            try
            {
                Directory.CreateDirectory(ResultsDirectory);
                Directory.CreateDirectory(TempDirectory);
            }
            catch (Exception ex)
            {
                if (!(ex is IOException) && !(ex is UnauthorizedAccessException) && !(ex is SecurityException)) throw;
                throw new AppWorkspaceException("无法创建程序结果或工作目录。请将整个程序移动到可写目录后重试。" + Environment.NewLine +
                    "程序目录：" + BaseDirectory + Environment.NewLine + "结果目录：" + ResultsDirectory + Environment.NewLine +
                    "工作目录：" + TempDirectory, ex);
            }
        }

        internal string CreateOutputPath(string mode)
        {
            string name = string.IsNullOrWhiteSpace(mode) ? "查重" : mode.Trim();
            char[] invalid = Path.GetInvalidFileNameChars();
            StringBuilder safe = new StringBuilder();
            foreach (char c in name)
            {
                bool blocked = Array.IndexOf(invalid, c) >= 0;
                safe.Append(blocked ? '_' : c);
                if (safe.Length == 64) break;
            }
            return Path.Combine(ResultsDirectory, safe.ToString() + "结果-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff", CultureInfo.InvariantCulture) + ".xlsx");
        }

        internal string GetSuggestedOutputPath(string previousPath, string mode)
        {
            if (!string.IsNullOrWhiteSpace(previousPath))
            {
                try
                {
                    // Preserve only an absolute xlsx name under this portable result tree.
                    // This is a navigation hint, not a read/write permission probe.
                    if (IsAbsolutePath(previousPath))
                    {
                        string full = Path.GetFullPath(previousPath);
                        string parent = Path.GetDirectoryName(full);
                        string prefix = ResultsDirectory + Path.DirectorySeparatorChar;
                        if (string.Equals(Path.GetExtension(full), ".xlsx", StringComparison.OrdinalIgnoreCase) &&
                            !string.IsNullOrEmpty(Path.GetFileName(full)) && full.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) &&
                            Directory.Exists(parent) && !Directory.Exists(full)) return full;
                    }
                }
                catch (ArgumentException) { }
                catch (NotSupportedException) { }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
                catch (SecurityException) { }
            }
            return CreateOutputPath(mode);
        }

        internal string DescribeAccessFailure(Exception ex)
        {
            if (AppWorkspace.IsWorkspaceFailure(ex)) return DescribeFailureDetails(ex);
            string message = AppWorkspace.IsAccessFailure(ex)
                ? "文件访问被拒绝。请将所操作的文件移动至程序所在路径后重新选择并重试。"
                : "操作未完成，请查看原始错误详情。";
            return message + Environment.NewLine + DescribeFailureDetails(ex);
        }

        internal string DescribeFailureDetails(Exception ex)
        {
            StringBuilder text = new StringBuilder();
            if (AppWorkspace.IsWorkspaceFailure(ex))
                text.AppendLine("程序结果或工作目录操作未完成。请将整个程序移动到可写目录后重试。");
            text.AppendLine("程序所在路径：" + BaseDirectory).AppendLine("原始详情：");
            AppendExceptionCodes(text, ex);
            text.Append(ex == null ? "（未提供异常）" : ex.ToString());
            return text.ToString();
        }

        private static void AppendExceptionCodes(StringBuilder text, Exception ex)
        {
            if (ex == null) return;
            text.Append(ex.GetType().FullName).Append(" HResult=0x").Append(ex.HResult.ToString("X8", CultureInfo.InvariantCulture));
            Win32Exception native = ex as Win32Exception;
            if (native != null) text.Append(" Win32Error=").Append(native.NativeErrorCode.ToString(CultureInfo.InvariantCulture));
            text.AppendLine();
            AggregateException aggregate = ex as AggregateException;
            if (aggregate != null)
                foreach (Exception inner in aggregate.InnerExceptions) AppendExceptionCodes(text, inner);
            else if (ex.InnerException != null) AppendExceptionCodes(text, ex.InnerException);
        }
    }
}
