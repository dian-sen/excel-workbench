using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    /// <summary>STA helper tests: injected dialogs only; never call ShowDialog or Process.Start.</summary>
    public static class SimpleFileActionsTests
    {
        private static int checks;
        private static Type Helper
        {
            get
            {
                Type type = typeof(TestRunner).Assembly.GetType("ExcelWorkbench.SimpleFileActions", false);
                if (type == null) throw new TypeLoadException("Required source API missing: ExcelWorkbench.SimpleFileActions");
                return type;
            }
        }
        private static object Call(string name, Type[] parameters, params object[] values)
        {
            MethodInfo method = Helper.GetMethod(name, BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic, null, parameters, null);
            if (method == null) throw new MissingMethodException("Required source API missing: SimpleFileActions." + name);
            try { return method.Invoke(null, values); } catch (TargetInvocationException ex) { if (ex.InnerException != null) throw ex.InnerException; throw; }
        }
        private static string Choose(string previous, string mode, Func<SaveFileDialog, DialogResult> show)
        {
            AppWorkspacePaths paths = PortableDialogWorkspace();
            try { return Choose(previous, mode, paths, show); }
            finally { if (Directory.Exists(paths.BaseDirectory)) Directory.Delete(paths.BaseDirectory, true); }
        }
        private static SaveFileDialog Dialog(string previous, string mode, bool legacy, AppWorkspacePaths workspace)
        { return (SaveFileDialog)Call("CreateSaveDialog", new[] { typeof(string), typeof(string), typeof(bool), typeof(AppWorkspacePaths) }, previous, mode, legacy, workspace); }
        private static string Choose(string previous, string mode, AppWorkspacePaths workspace, Func<SaveFileDialog, DialogResult> show)
        { return (string)Call("ChooseOutputPath", new[] { typeof(string), typeof(string), typeof(AppWorkspacePaths), typeof(Func<SaveFileDialog, DialogResult>) }, previous, mode, workspace, show); }
        private static AppWorkspacePaths PortableDialogWorkspace()
        {
            string root = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sfd-" + Guid.NewGuid().ToString("N"));
            AppWorkspacePaths paths = AppWorkspace.ForBaseDirectory(root); Directory.CreateDirectory(paths.ResultsDirectory); return paths;
        }
        private static string Normalize(string path)
        { return (string)Call("NormalizeOutputPath", new[] { typeof(string) }, path); }
        private static string Target(string path, bool folder)
        { return (string)Call("GetOpenTarget", new[] { typeof(string), typeof(bool) }, path, folder); }
        private static void Validate(string path, bool folder)
        { Call("ValidateOpenTarget", new[] { typeof(string), typeof(bool) }, path, folder); }
        private static ProcessStartInfo StartInfo(string path, bool folder)
        { return (ProcessStartInfo)Call("CreateOpenStartInfo", new[] { typeof(string), typeof(bool) }, path, folder); }
        private static bool Cancelled(Exception failure)
        { return (bool)Call("IsUserCancellation", new[] { typeof(Exception) }, failure); }
        private static string Describe(string action, string path, Exception failure)
        { return (string)Call("DescribeFailure", new[] { typeof(string), typeof(string), typeof(Exception) }, action, path, failure); }
        private static void Check(bool value, string reason)
        { checks++; if (!value) throw new InvalidOperationException("SimpleFileActionsTests: " + reason); }
        private static T Throws<T>(Action action, string reason) where T : Exception
        {
            Exception failure = null; try { action(); } catch (Exception ex) { failure = ex; }
            Check(failure is T, reason + " expected " + typeof(T).Name + ", actual " + (failure == null ? "success" : failure.ToString())); return (T)failure;
        }
        private static string[] Entries(string root)
        { string[] entries = Directory.GetFileSystemEntries(root, "*", SearchOption.AllDirectories); Array.Sort(entries, StringComparer.Ordinal); return entries; }
        private static void SameEntries(string root, string[] before, string reason)
        {
            string[] after = Entries(root); Check(after.Length == before.Length, reason + " entry count"); for (int i = 0; i < before.Length; i++) Check(after[i] == before[i], reason + " entry " + i);
        }
        public static void Run()
        {
            checks = 0; Check(Thread.CurrentThread.GetApartmentState() == ApartmentState.STA, "test runner uses STA for SaveFileDialog objects");
            string root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sfa-" + Guid.NewGuid().ToString("N"))); Directory.CreateDirectory(root);
            try
            {
                DialogConfiguration(root); CancelPaths(root); ClassicFallback(root); FailuresRemainOriginal(root); PathNormalization(root); OpenTargets(root); Diagnostics(root);
                Console.WriteLine("SimpleFileActionsTests PASS assertions=" + checks.ToString(CultureInfo.InvariantCulture) + " (injected dialogs and pure ProcessStartInfo/path checks; no native dialogs or external processes)");
            }
            finally { if (Directory.Exists(root)) Directory.Delete(root, true); }
        }
        private static void DialogConfiguration(string root)
        {
            AppWorkspacePaths portable = PortableDialogWorkspace(); string resultRoot = portable.ResultsDirectory;
            try
            {
                string previous = Path.Combine(root, "old.xlsx"); string cwd = Environment.CurrentDirectory;
                using (SaveFileDialog modern = Dialog(previous, "合并", false, portable))
                {
                    Check(modern.AutoUpgradeEnabled, "modern shell dialog is attempted first"); Check(modern.DefaultExt == "xlsx" && modern.AddExtension && modern.Filter.Contains("*.xlsx"), "xlsx-only save configuration");
                    Check(modern.OverwritePrompt && modern.CheckPathExists && !modern.CheckFileExists, "confirm overwrites and allow a new file"); Check(modern.RestoreDirectory, "dialog must restore process working directory");
                    Check(modern.InitialDirectory == resultRoot && modern.FileName.StartsWith("合并结果-", StringComparison.Ordinal) && modern.FileName.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase), "first dialog defaults to portable result directory, not an external previous path");
                }
                using (SaveFileDialog classic = Dialog(null, null, true, portable)) Check(!classic.AutoUpgradeEnabled && classic.InitialDirectory == resultRoot && classic.FileName.StartsWith("查重结果-", StringComparison.Ordinal), "classic fallback has portable result directory and a safe default name");
                foreach (string invalid in new[] { "bad\0path.xlsx", Path.Combine(root, "never-created", "old.xlsx"), "" }) using (SaveFileDialog dialog = Dialog(invalid, "合并", false, portable)) Check(dialog.InitialDirectory == resultRoot, "invalid/missing old directory falls back to portable results");
                Check(Environment.CurrentDirectory == cwd, "constructing dialogs never changes current directory");
                string child = Path.Combine(resultRoot, "已有子目录"); Directory.CreateDirectory(child); string nested = Path.Combine(child, "保留结果.xlsx");
                using (SaveFileDialog dialog = Dialog(nested, "合并", false, portable)) Check(dialog.InitialDirectory == child && dialog.FileName == "保留结果.xlsx", "existing app-result child and previous result filename are retained");
                using (SaveFileDialog dialog = Dialog(Path.Combine(root, "external-source.xlsx"), "合并", false, portable)) Check(dialog.InitialDirectory == resultRoot, "external previous path never determines output location");
                Directory.Delete(child);
            }
            finally { if (Directory.Exists(portable.BaseDirectory)) Directory.Delete(portable.BaseDirectory, true); }
        }
        private static void CancelPaths(string root)
        {
            string previous = Path.Combine(root, "cancel-previous.xlsx"); File.WriteAllText(previous, "previous result bytes", new UTF8Encoding(false)); byte[] before = File.ReadAllBytes(previous); string[] entries = Entries(root); int calls = 0;
            string result = Choose(previous, "合并", delegate(SaveFileDialog dialog) { calls++; dialog.FileName = Path.Combine(root, "ignored.xlsx"); return DialogResult.Cancel; });
            Check(result == null && calls == 1, "ordinary Cancel returns null without retry or selecting a path"); Check(Encoding.UTF8.GetString(File.ReadAllBytes(previous)) == Encoding.UTF8.GetString(before), "Cancel leaves previous result bytes untouched");
            foreach (Exception cancellation in new Exception[] { new Win32Exception(1223, "user cancelled"), new COMException("user cancelled", unchecked((int)0x800704c7)), new OperationCanceledException("user cancelled") })
            {
                int count = 0; string path = Choose(previous, "查重", delegate(SaveFileDialog dialog) { count++; throw cancellation; }); Check(path == null && count == 1, "native/managed cancellation is not retried");
            }
            Check(Cancelled(new AggregateException(new OperationCanceledException())) && !Cancelled(new AggregateException(new OperationCanceledException(), new Win32Exception(5))), "only a cancellation-only aggregate is cancellation");
            Check(!Cancelled(new Win32Exception(5)) && !Cancelled(new UnauthorizedAccessException("real deny")) && !Cancelled(null), "access denied and absent exception are not misclassified as cancel"); SameEntries(root, entries, "Cancel creates no result/probe files");
        }
        private static void ClassicFallback(string root)
        {
            string previous = Path.Combine(root, "old.xlsx"), chosen = Path.Combine(root, "新目录 (空格)", "结果.xlsx"); string[] entries = Entries(root); AppWorkspacePaths portable = PortableDialogWorkspace(); string resultRoot = portable.ResultsDirectory;
            try
            {
                foreach (Exception initial in new Exception[] { new Win32Exception(5, "shell init denied"), new COMException("shell registration", unchecked((int)0x80040154)), new UnauthorizedAccessException("shell init"), new SecurityException("shell init") })
                {
                    int count = 0;
                    string result = Choose(previous, "合并", portable, delegate(SaveFileDialog dialog)
                    {
                        count++; if (count == 1) { Check(dialog.AutoUpgradeEnabled && dialog.InitialDirectory == resultRoot, "first attempt is modern with portable result directory"); throw initial; }
                        Check(count == 2 && !dialog.AutoUpgradeEnabled && dialog.InitialDirectory == resultRoot, "retry is classic and keeps the portable result directory"); dialog.FileName = chosen; return DialogResult.OK;
                    });
                    Check(result == Path.GetFullPath(chosen) && count == 2, "one compatibility retry returns chosen absolute path"); Check(!Directory.Exists(Path.GetDirectoryName(chosen)) && !File.Exists(chosen), "selecting a path does not create directory/file or probe write permission");
                }
                int cancelCalls = 0; Check(Choose(previous, "合并", portable, delegate(SaveFileDialog dialog) { cancelCalls++; if (cancelCalls == 1) throw new Win32Exception(5); return DialogResult.Cancel; }) == null && cancelCalls == 2, "classic Cancel is terminal, not a third attempt");
                int nativeCancelCalls = 0; Check(Choose(previous, "合并", portable, delegate(SaveFileDialog dialog) { nativeCancelCalls++; if (nativeCancelCalls == 1) throw new Win32Exception(5); throw new COMException("cancel", unchecked((int)0x800704c7)); }) == null && nativeCancelCalls == 2, "classic native cancellation is terminal"); SameEntries(root, entries, "fallback helpers have no filesystem write effects");
            }
            finally { if (Directory.Exists(portable.BaseDirectory)) Directory.Delete(portable.BaseDirectory, true); }
        }
        private static void FailuresRemainOriginal(string root)
        {
            Exception first = new Win32Exception(5, "first native shell failure"), second = new COMException("second classic shell failure", unchecked((int)0x80040154)); int calls = 0; string previous = Path.Combine(root, "old.xlsx");
            AggregateException aggregate = Throws<AggregateException>(delegate { Choose(previous, "合并", delegate(SaveFileDialog dialog) { calls++; if (calls == 1) throw first; throw second; }); }, "both dialog attempts fail");
            Check(calls == 2 && aggregate.InnerExceptions.Count == 2 && Object.ReferenceEquals(aggregate.InnerExceptions[0], first) && Object.ReferenceEquals(aggregate.InnerExceptions[1], second), "aggregate retains both original exception objects and their order");
            Exception logic = new InvalidOperationException("not a shell compatibility error"); int logicCalls = 0; InvalidOperationException original = Throws<InvalidOperationException>(delegate { Choose(previous, "合并", delegate(SaveFileDialog dialog) { logicCalls++; throw logic; }); }, "non-shell exception"); Check(Object.ReferenceEquals(original, logic) && logicCalls == 1, "unrelated failure is propagated without shell retry");
            Throws<ArgumentNullException>(delegate { Choose(previous, "合并", null); }, "missing injected dialog callback");
            int invalidCalls = 0; Throws<ArgumentException>(delegate { Choose(previous, "合并", delegate(SaveFileDialog dialog) { invalidCalls++; dialog.FileName = Path.Combine(root, "bad.xls"); return DialogResult.OK; }); }, "invalid selected extension"); Check(invalidCalls == 1, "invalid selected filename is not treated as a dialog initialization retry");
        }
        private static void PathNormalization(string root)
        {
            string chosen = Path.Combine(root, "not-created", "中文 结果 (一).XLSX"); string[] entries = Entries(root); Check(Normalize(chosen) == Path.GetFullPath(chosen), "xlsx case-insensitive filename accepts a nonexistent destination without creating it");
            string relative = Path.Combine("relative-not-created", "result.xlsx"); Check(Normalize(relative) == Path.GetFullPath(relative), "manual relative path is made absolute");
            foreach (string invalid in new[] { "", " \t", Path.GetPathRoot(root), Path.Combine(root, "result.xls"), Path.Combine(root, "result.csv"), Path.Combine(root, "result.xlsm") }) Throws<ArgumentException>(delegate { Normalize(invalid); }, "output path must contain an xlsx filename");
            string directoryNamedXlsx = Path.Combine(root, "folder.xlsx"); Directory.CreateDirectory(directoryNamedXlsx); Throws<ArgumentException>(delegate { Normalize(directoryNamedXlsx); }, "existing xlsx-named directory is not a result file"); Directory.Delete(directoryNamedXlsx);
            string existing = Path.Combine(root, "readonly-result.xlsx"); File.WriteAllText(existing, "do not probe or rewrite", new UTF8Encoding(false)); FileAttributes attributes = File.GetAttributes(existing);
            try { File.SetAttributes(existing, attributes | FileAttributes.ReadOnly); Check(Normalize(existing) == existing && File.ReadAllText(existing) == "do not probe or rewrite", "choosing an existing read-only result is not a write probe"); } finally { File.SetAttributes(existing, attributes); }
            Check(!Directory.Exists(Path.GetDirectoryName(chosen)) && !File.Exists(chosen), "normalization creates nothing");
            // Only the explicit synthetic readonly-result fixture was added by this test, not a probe.
            Check(Entries(root).Length == entries.Length + 1, "normalization has no hidden filesystem artifacts");
        }
        private static void OpenTargets(string root)
        {
            string folder = Path.Combine(root, "中文 空格 (目录)"); Directory.CreateDirectory(folder); string missing = Path.Combine(folder, "moved-result.xlsx");
            Check(Target(missing, true) == folder && Target(missing, false) == missing, "file and folder actions resolve independently"); Validate(Target(missing, true), true); Check(!File.Exists(missing), "folder validation does not require an exported file to still exist");
            FileNotFoundException missingFile = Throws<FileNotFoundException>(delegate { Validate(Target(missing, false), false); }, "missing result preserves actual file-not-found exception"); Check(missingFile.HResult == unchecked((int)0x80070002), "missing result keeps Win32 file-not-found HResult");
            Throws<IOException>(delegate { Validate(folder, false); }, "file action rejects a directory"); string fixture = Path.Combine(folder, "actual.xlsx"); File.WriteAllText(fixture, "fixture", new UTF8Encoding(false)); Validate(fixture, false); Throws<DirectoryNotFoundException>(delegate { Validate(fixture, true); }, "folder action rejects a file");
            foreach (string invalid in new[] { "", " \t", Path.GetPathRoot(root) }) Throws<ArgumentException>(delegate { Target(invalid, true); }, "open target needs a filename");
            ProcessStartInfo directoryInfo = StartInfo(folder, true); Check(Path.IsPathRooted(directoryInfo.FileName) && String.Equals(Path.GetFileName(directoryInfo.FileName), "explorer.exe", StringComparison.OrdinalIgnoreCase), "folder action selects known absolute Explorer executable"); Check(!directoryInfo.UseShellExecute && !directoryInfo.ErrorDialog && directoryInfo.Verb != "runas", "folder action does not elevate or bypass ACLs via shell association"); Check(directoryInfo.Arguments == "\"" + folder + "\"", "Unicode/spaces/parentheses remain one quoted directory argument");
            ProcessStartInfo rootInfo = StartInfo(Path.GetPathRoot(root), true); Check(rootInfo.Arguments == "\"" + Path.GetPathRoot(root) + ".\"", "root directory trailing slash is quoted without consuming closing quote");
            ProcessStartInfo fileInfo = StartInfo(fixture, false); Check(fileInfo.FileName == fixture && fileInfo.UseShellExecute && fileInfo.Verb == "open" && !fileInfo.ErrorDialog, "file open remains a normal user shell association");
            Check(File.ReadAllText(fixture) == "fixture" && !File.Exists(missing), "start-info construction never launches a process or changes source/result files");
        }
        private static void Diagnostics(string root)
        {
            Win32Exception native; try { throw new Win32Exception(5, "native shell failure with original context"); } catch (Win32Exception ex) { native = ex; }
            COMException com = new COMException("classic shell context", unchecked((int)0x80040154)); AggregateException aggregate = new AggregateException("two original attempts", native, com); string path = Path.Combine(root, "中文 路径.xlsx"); string text = Describe("选择保存位置", path, aggregate);
            Check(text.Contains(path) && text.Contains("选择保存位置"), "diagnostic includes the actual action and path"); Check(text.Contains("Win32Error=5") && text.Contains("0x80040154") && text.Contains(native.HResult.ToString("X8", CultureInfo.InvariantCulture)), "diagnostic preserves native codes and each original HResult");
            Check(text.Contains(native.ToString()) && text.Contains(com.ToString()), "both original exception messages/stack context remain visible"); Check(!Cancelled(aggregate), "two real shell failures cannot be reported as user cancellation"); Check(Describe("打开文件夹", null, null).Length > 0, "diagnostic handles no selected path or exception without losing the action");
        }
    }
}
