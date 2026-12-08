using System;
using System.Collections.Generic;
using System.IO;
using System.Security;

namespace ExcelWorkbench
{
    // Keep the failing temporary path visible even when workbook I/O adds source-file context.
    internal sealed class TemporaryStorageException : AppWorkspaceException
    {
        internal TemporaryStorageException(string message, Exception cause) : base(message, cause) { }
    }

    internal static class AppTemp
    {
        internal static string CreateDirectory(string requestedParent, string prefix)
        {
            return CreateDirectory(requestedParent, prefix, AppWorkspace.Current);
        }

        internal static string CreateDirectory(string requestedParent, string prefix, AppWorkspacePaths workspace)
        {
            if (workspace == null) throw new ArgumentNullException("workspace");
            if (!String.IsNullOrWhiteSpace(requestedParent))
                return CreateDirectoryFromCandidates(new string[] { requestedParent }, prefix);
            try
            {
                // No AppData/system TEMP fallback: the default cache stays with this executable.
                return CreateDirectoryFromCandidates(new string[] { workspace.TempDirectory }, prefix);
            }
            catch (TemporaryStorageException ex)
            {
                throw new TemporaryStorageException("无法创建程序缓存工作目录。请将整个程序移动到可写目录后重试。缓存路径：" + workspace.TempDirectory, ex);
            }
        }

        internal static string CreateDirectoryFromCandidates(IList<string> parents, string prefix)
        {
            if (String.IsNullOrEmpty(prefix) || prefix.Length > 64 || prefix.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                throw new ArgumentException("临时目录名称无效。", "prefix");
            List<string> failures = new List<string>();
            HashSet<string> tried = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Exception last = null;
            foreach (string parent in parents)
            {
                if (String.IsNullOrWhiteSpace(parent)) continue;
                string directory = null; bool created = false;
                try
                {
                    string full = Path.GetFullPath(parent);
                    if (!tried.Add(full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar))) continue;
                    directory = Path.Combine(full, prefix + Guid.NewGuid().ToString("N"));
                    if (Directory.Exists(directory) || File.Exists(directory)) throw new IOException("临时目录名称已被占用。请重试。");
                    Directory.CreateDirectory(directory); created = true;
                    string probe = Path.Combine(directory, ".write-check");
                    using (FileStream stream = new FileStream(probe, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
                    {
                        stream.WriteByte(1); stream.Flush(); stream.Position = 0;
                        if (stream.ReadByte() != 1) throw new IOException("临时目录写入后读取校验失败。");
                    }
                    File.Delete(probe);
                    return directory;
                }
                catch (Exception ex)
                {
                    if (!(ex is IOException) && !(ex is UnauthorizedAccessException) && !(ex is SecurityException) && !(ex is ArgumentException) && !(ex is NotSupportedException)) throw;
                    last = ex; failures.Add((directory ?? parent) + "：" + ex.Message);
                    // Delete only this invocation's unique child, never an input or a candidate parent.
                    if (created)
                    {
                        try { Directory.Delete(directory, true); }
                        catch (IOException) { }
                        catch (UnauthorizedAccessException) { }
                        catch (SecurityException) { }
                    }
                }
            }
            throw new TemporaryStorageException("无法创建或写入程序缓存工作目录。此错误发生在程序缓存目录，不代表所选 Excel 文件没有读取权限。" +
                Environment.NewLine + String.Join(Environment.NewLine, failures.ToArray()) + Environment.NewLine +
                "请将整个程序移动到可写目录后重试。", last);
        }

        internal static Exception ExplainWriteFailure(Exception cause, string directory)
        {
            if (cause is TemporaryStorageException) return cause;
            if (cause is IOException || cause is UnauthorizedAccessException || cause is SecurityException)
                return new TemporaryStorageException("无法写入程序缓存目录：" + directory + "。此错误不代表源 Excel 没有读取权限。请将整个程序移动到可写目录后重试。", cause);
            return cause;
        }
    }
}
