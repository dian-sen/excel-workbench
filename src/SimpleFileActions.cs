using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    // UI file actions only: selecting a name never probes write access or changes a workbook.
    // Keep this compatible with .NET Framework 4.6 / C# 5 and the Server 2008 shell.
    internal static class SimpleFileActions
    {
        internal static string ChooseOutputPath(IWin32Window owner, string previousPath, string outputMode)
        {
            return ChooseOutputPath(previousPath, outputMode, delegate(SaveFileDialog dialog) { return dialog.ShowDialog(owner); });
        }

        internal static string ChooseOutputPath(string previousPath, string outputMode, Func<SaveFileDialog, DialogResult> showDialog)
        {
            return ChooseOutputPath(previousPath, outputMode, AppWorkspace.Current, showDialog);
        }

        internal static string ChooseOutputPath(string previousPath, string outputMode, AppWorkspacePaths workspace, Func<SaveFileDialog, DialogResult> showDialog)
        {
            if (workspace == null) throw new ArgumentNullException("workspace");
            if (showDialog == null) throw new ArgumentNullException("showDialog");
            string selected;
            try { selected = ShowOutputDialog(previousPath, outputMode, false, workspace, showDialog); }
            catch (Exception firstFailure)
            {
                if (IsUserCancellation(firstFailure)) return null;
                if (!IsDialogCompatibilityFailure(firstFailure)) throw;
                Trace.WriteLine(DescribeFailure("保存对话框首次打开失败，尝试经典对话框", previousPath, firstFailure));
                try
                {
                    // Do not seed the retry with the old path: an unavailable share/profile or
                    // a shell extension can be the reason the first dialog failed to initialize.
                    selected = ShowOutputDialog(null, outputMode, true, workspace, showDialog);
                }
                catch (Exception fallbackFailure)
                {
                    if (IsUserCancellation(fallbackFailure)) return null;
                    throw new AggregateException("保存位置对话框无法打开；可以直接在保存位置框输入完整的 .xlsx 路径。", firstFailure, fallbackFailure);
                }
            }
            // Cancel leaves the previous path, existing result and error state untouched.
            return selected == null ? null : NormalizeOutputPath(selected);
        }

        private static string ShowOutputDialog(string previousPath, string outputMode, bool legacyDialog, AppWorkspacePaths workspace, Func<SaveFileDialog, DialogResult> showDialog)
        {
            using (SaveFileDialog dialog = CreateSaveDialog(previousPath, outputMode, legacyDialog, workspace))
                return showDialog(dialog) == DialogResult.OK ? dialog.FileName : null;
        }

        internal static SaveFileDialog CreateSaveDialog(string previousPath, string outputMode, bool legacyDialog)
        {
            return CreateSaveDialog(previousPath, outputMode, legacyDialog, AppWorkspace.Current);
        }

        internal static SaveFileDialog CreateSaveDialog(string previousPath, string outputMode, bool legacyDialog, AppWorkspacePaths workspace)
        {
            if (workspace == null) throw new ArgumentNullException("workspace");
            string suggested = workspace.GetSuggestedOutputPath(legacyDialog ? null : previousPath, outputMode);
            SaveFileDialog dialog = new SaveFileDialog();
            dialog.Filter = "Excel 工作簿 (*.xlsx)|*.xlsx"; dialog.DefaultExt = "xlsx"; dialog.AddExtension = true;
            dialog.OverwritePrompt = true; dialog.CheckPathExists = true; dialog.CheckFileExists = false;
            dialog.RestoreDirectory = true; dialog.AutoUpgradeEnabled = !legacyDialog;
            dialog.Title = "另存结果（不会改动原文件）";
            // UI startup creates the portable directories. Naming a result itself writes no file.
            dialog.FileName = Path.GetFileName(suggested);
            dialog.InitialDirectory = Path.GetDirectoryName(suggested);
            return dialog;
        }

        private static bool IsDialogCompatibilityFailure(Exception ex)
        {
            return ex is Win32Exception || ex is COMException || ex is UnauthorizedAccessException || ex is SecurityException;
        }

        internal static bool IsUserCancellation(Exception ex)
        {
            if (ex is OperationCanceledException) return true;
            Win32Exception native = ex as Win32Exception;
            if (native != null && native.NativeErrorCode == 1223) return true; // ERROR_CANCELLED, not ERROR_ACCESS_DENIED.
            COMException com = ex as COMException;
            if (com != null && com.ErrorCode == unchecked((int)0x800704c7)) return true;
            AggregateException aggregate = ex as AggregateException;
            return aggregate != null && aggregate.InnerExceptions.Count == 1 && IsUserCancellation(aggregate.InnerExceptions[0]);
        }

        internal static string NormalizeOutputPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("请先选择结果保存位置，或输入完整的 .xlsx 文件路径。");
            string full = Path.GetFullPath(path);
            if (string.IsNullOrEmpty(Path.GetFileName(full))) throw new ArgumentException("保存位置必须包含结果文件名，不能只填写文件夹。");
            if (!string.Equals(Path.GetExtension(full), ".xlsx", StringComparison.OrdinalIgnoreCase)) throw new ArgumentException("结果文件请保存为 .xlsx。");
            if (Directory.Exists(full)) throw new ArgumentException("保存位置指向一个文件夹，请填写新的 .xlsx 文件名。");
            return full;
        }

        internal static string GetOpenTarget(string outputPath, bool folder)
        {
            if (string.IsNullOrWhiteSpace(outputPath)) throw new ArgumentException("没有可打开的结果路径，请重新导出。");
            string full = Path.GetFullPath(outputPath);
            if (string.IsNullOrEmpty(Path.GetFileName(full))) throw new ArgumentException("结果路径没有文件名：" + full);
            if (!folder) return full;
            string directory = Path.GetDirectoryName(full);
            if (string.IsNullOrEmpty(directory)) throw new ArgumentException("无法确定结果所在文件夹：" + full);
            return directory;
        }

        internal static void ValidateOpenTarget(string target, bool folder)
        {
            // Unlike File.Exists, GetAttributes preserves missing/invalid/denied errors and their
            // actual paths. A folder action checks only the folder, even if the result was moved.
            FileAttributes attributes = File.GetAttributes(target);
            bool directory = (attributes & FileAttributes.Directory) != 0;
            if (folder && !directory) throw new DirectoryNotFoundException("结果所在文件夹不可用：" + target);
            if (!folder && directory) throw new IOException("结果路径是文件夹，不是结果文件：" + target);
        }

        internal static ProcessStartInfo CreateOpenStartInfo(string target, bool folder)
        {
            if (!folder) return new ProcessStartInfo(target) { UseShellExecute = true, Verb = "open", ErrorDialog = false };
            string windowsDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            if (string.IsNullOrEmpty(windowsDirectory)) windowsDirectory = Path.GetDirectoryName(Environment.SystemDirectory);
            // Start the known Windows executable rather than ShellExecuting a directory. This
            // avoids folder associations and does not request elevation or bypass an actual ACL.
            string argument = target;
            if (argument.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal) ||
                argument.EndsWith(Path.AltDirectorySeparatorChar.ToString(), StringComparison.Ordinal)) argument += ".";
            return new ProcessStartInfo(Path.Combine(windowsDirectory, "explorer.exe"), "\"" + argument + "\"")
            {
                UseShellExecute = false, WorkingDirectory = windowsDirectory, ErrorDialog = false
            };
        }

        internal static string DescribeFailure(string action, string path, Exception ex)
        {
            StringBuilder text = new StringBuilder();
            text.AppendLine("操作：" + action);
            text.AppendLine("路径：" + (string.IsNullOrWhiteSpace(path) ? "（尚未选择）" : path));
            text.AppendLine("以下为原始异常；选择位置/打开外壳失败不等于结果文件无写入权限。");
            text.Append(AppWorkspace.DescribeAccessFailure(ex));
            return text.ToString();
        }

    }
}
