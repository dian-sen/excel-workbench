using System;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Reflection;
using System.Security;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    // Injected portable roots only. No environment/CWD/ACL changes, native dialogs or shell launches.
    public static class PortableWorkspaceTests
    {
        private static int checks;
        private static void Check(bool value, string reason)
        { checks++; if (!value) throw new InvalidOperationException("PortableWorkspaceTests: " + reason); }
        private static bool SamePath(string first, string second)
        { return String.Equals(Path.GetFullPath(first).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar), Path.GetFullPath(second).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar), StringComparison.OrdinalIgnoreCase); }
        private static T Throws<T>(Action action, string reason) where T : Exception
        {
            Exception failure = null; try { action(); } catch (Exception ex) { failure = ex; }
            Check(failure is T, reason + " expected " + typeof(T).Name + ", actual " + (failure == null ? "success" : failure.ToString())); return (T)failure;
        }
        public static void Run()
        {
            checks = 0; Check(Thread.CurrentThread.GetApartmentState() == ApartmentState.STA, "SaveFileDialog configuration runs on STA");
            string baseBefore = AppWorkspace.BaseDirectory, cwdBefore = Environment.CurrentDirectory;
            string tempBefore = Environment.GetEnvironmentVariable("TEMP"), tmpBefore = Environment.GetEnvironmentVariable("TMP");
            string root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "pwt-" + Guid.NewGuid().ToString("N").Substring(0, 12)));
            Check(SamePath(Path.GetDirectoryName(root), baseBefore), "fixtures stay in one unique directory beside this test executable");
            Directory.CreateDirectory(root);
            try
            {
                PurePaths(root); DirectoriesAndCache(root); SaveDefaults(root); FailureDetails(root);
                SharedStringCacheFailures(root); SnapshotCopyFailures(root); SnapshotDirectoryFailure(root);
                Check(AppWorkspace.BaseDirectory == baseBefore && Environment.CurrentDirectory == cwdBefore, "injection never changes static base or process CWD");
                Check(Environment.GetEnvironmentVariable("TEMP") == tempBefore && Environment.GetEnvironmentVariable("TMP") == tmpBefore, "tests never change TEMP/TMP");
                Console.WriteLine("PortableWorkspaceTests PASS assertions=" + checks.ToString(CultureInfo.InvariantCulture) + " (real isolated directory/file conflicts; injected access exceptions; no ACL/native-shell changes)");
            }
            finally
            {
                if (!SamePath(Path.GetDirectoryName(root), baseBefore) || !Path.GetFileName(root).StartsWith("pwt-", StringComparison.Ordinal))
                    throw new InvalidOperationException("Refusing to clean a non-owned test directory: " + root);
                if (Directory.Exists(root)) Directory.Delete(root, true);
            }
        }
        private static void PurePaths(string root)
        {
            Check(SamePath(AppWorkspace.BaseDirectory, AppDomain.CurrentDomain.BaseDirectory), "production base comes from executable/AppDomain, not CWD");
            Check(AppWorkspace.ResultsDirectory == Path.Combine(AppWorkspace.BaseDirectory, "结果") && AppWorkspace.TempDirectory == Path.Combine(AppWorkspace.BaseDirectory, "工作目录"), "production defaults are direct children of the program directory");
            string defaultOutput = AppWorkspace.CreateOutputPath("查重");
            Check(SamePath(Path.GetDirectoryName(defaultOutput), AppWorkspace.ResultsDirectory) && !File.Exists(defaultOutput), "static output proposal names a result without writing a file");
            foreach (string invalid in new[] { null, "", " ", "relative-base", "C:relative-base", "file:///C:/program", "https://example.invalid/program", Path.DirectorySeparatorChar + "root-relative-base" })
                Throws<ArgumentException>(delegate { AppWorkspace.ForBaseDirectory(invalid); }, "base must not depend on process CWD");
            string basePath = Path.Combine(root, "独立 程序 路径"); AppWorkspacePaths paths = AppWorkspace.ForBaseDirectory(basePath + Path.DirectorySeparatorChar);
            Check(paths.BaseDirectory == Path.GetFullPath(basePath), "injected absolute base normalizes trailing separators");
            Check(paths.ResultsDirectory == Path.Combine(paths.BaseDirectory, "结果") && paths.TempDirectory == Path.Combine(paths.BaseDirectory, "工作目录"), "injected base controls both directories");
            string driveRoot = Path.GetPathRoot(basePath); Check(AppWorkspace.ForBaseDirectory(driveRoot).BaseDirectory == driveRoot, "drive root does not become drive-relative C:");
            string unc = @"\\portable-workspace.invalid\share\程序 路径"; AppWorkspacePaths network = AppWorkspace.ForBaseDirectory(unc);
            Check(network.BaseDirectory == unc && network.ResultsDirectory == Path.Combine(unc, "结果") && network.TempDirectory == Path.Combine(unc, "工作目录"), "complete UNC paths normalize purely without accessing the share");
            Check(network.CreateOutputPath("合并").StartsWith(network.ResultsDirectory + Path.DirectorySeparatorChar, StringComparison.Ordinal), "UNC output proposal remains beside its injected executable");
            foreach (string mode in new[] { null, "", " ", "合并", "../坏:名称?*", new string('长', 200) })
            {
                string path = paths.CreateOutputPath(mode), name = Path.GetFileName(path);
                Check(SamePath(Path.GetDirectoryName(path), paths.ResultsDirectory) && Path.GetExtension(path) == ".xlsx", "mode cannot escape portable results");
                Check(name.IndexOfAny(Path.GetInvalidFileNameChars()) < 0 && name.Length <= 100, "generated filename is valid and bounded");
                Check(!File.Exists(path), "proposing output creates no workbook");
            }
            Check(!Directory.Exists(basePath), "constructing paths and proposing names creates no directories");
        }
        private static void DirectoriesAndCache(string root)
        {
            AppWorkspacePaths paths = AppWorkspace.ForBaseDirectory(Path.Combine(root, "可写 程序")); paths.EnsureDirectories();
            Check(Directory.Exists(paths.ResultsDirectory) && Directory.Exists(paths.TempDirectory), "first use creates results and workspace beside executable");
            string marker = Path.Combine(paths.ResultsDirectory, "caller-marker.txt"); File.WriteAllText(marker, "keep", new UTF8Encoding(false)); paths.EnsureDirectories();
            Check(File.ReadAllText(marker) == "keep" && Directory.GetDirectories(paths.BaseDirectory).Length == 2, "repeated ensure is idempotent and retains caller files");
            string first = AppTemp.CreateDirectory(null, "cache-", paths), second = AppTemp.CreateDirectory(" ", "cache-", paths);
            Check(SamePath(Path.GetDirectoryName(first), paths.TempDirectory) && SamePath(Path.GetDirectoryName(second), paths.TempDirectory), "missing cache parent uses only injected portable workspace");
            Check(first != second && Directory.GetFileSystemEntries(first).Length == 0 && Directory.GetFileSystemEntries(second).Length == 0, "cache children are unique and write-check is removed");
            Check(!File.Exists(Path.Combine(first, ".write-check")) && !File.Exists(Path.Combine(second, ".write-check")), "no write-check artifacts are left behind");
            Directory.Delete(first); Directory.Delete(second);
            string explicitParent = Path.Combine(root, "explicit-cache"); Directory.CreateDirectory(explicitParent); string explicitMarker = Path.Combine(explicitParent, "keep.txt"); File.WriteAllText(explicitMarker, "keep");
            string child = AppTemp.CreateDirectory(explicitParent, "explicit-", paths);
            Check(SamePath(Path.GetDirectoryName(child), explicitParent), "explicit caller cache directory remains supported"); Directory.Delete(child);
            Check(File.ReadAllText(explicitMarker) == "keep" && Directory.GetFileSystemEntries(explicitParent).Length == 1, "cache helper never removes a caller parent or its contents");
        }
        private static void SaveDefaults(string root)
        {
            AppWorkspacePaths paths = AppWorkspace.ForBaseDirectory(Path.Combine(root, "保存框 程序"));
            using (SaveFileDialog dialog = SimpleFileActions.CreateSaveDialog(null, "合并", false, paths))
                Check(dialog.InitialDirectory == paths.ResultsDirectory && dialog.FileName.StartsWith("合并结果-", StringComparison.Ordinal), "first save defaults to portable results");
            Check(!Directory.Exists(paths.BaseDirectory), "dialog configuration itself does not write directories"); paths.EnsureDirectories();
            string nested = Path.Combine(paths.ResultsDirectory, "既有 中文 子目录"); Directory.CreateDirectory(nested); string previous = Path.Combine(nested, "用户结果.xlsx");
            using (SaveFileDialog dialog = SimpleFileActions.CreateSaveDialog(previous, "合并", false, paths))
                Check(dialog.InitialDirectory == nested && dialog.FileName == Path.GetFileName(previous), "valid old app-result child/name is retained");
            using (SaveFileDialog dialog = SimpleFileActions.CreateSaveDialog(previous, "合并", true, paths))
                Check(!dialog.AutoUpgradeEnabled && dialog.InitialDirectory == paths.ResultsDirectory, "classic retry deliberately drops the old path and uses portable results");
            string outside = Path.Combine(root, "外部 源文件.xlsx"); File.WriteAllText(outside, "read-only source fixture", new UTF8Encoding(false)); FileAttributes attributes = File.GetAttributes(outside);
            try
            {
                File.SetAttributes(outside, attributes | FileAttributes.ReadOnly); SimpleFileActions.ValidateOpenTarget(outside, false);
                Check(File.ReadAllText(outside) == "read-only source fixture", "external read-only file is still readable; no source relocation");
                using (SaveFileDialog dialog = SimpleFileActions.CreateSaveDialog(outside, "合并", false, paths))
                    Check(dialog.InitialDirectory == paths.ResultsDirectory && File.ReadAllText(outside) == "read-only source fixture", "read-only source never chooses output location or gets modified");
            }
            finally { File.SetAttributes(outside, attributes); }
            string sibling = paths.ResultsDirectory + "-外部"; Directory.CreateDirectory(sibling);
            string directoryAsFile = Path.Combine(paths.ResultsDirectory, "目录.xlsx"); Directory.CreateDirectory(directoryAsFile);
            foreach (string old in new[] { "bad\0path.xlsx", "relative.xlsx", "C:relative.xlsx", Path.Combine(nested, "old.xls"), Path.Combine(paths.ResultsDirectory, "未创建目录", "old.xlsx"), Path.Combine(sibling, "old.xlsx"), Path.Combine(paths.ResultsDirectory, "..", "outside.xlsx"), directoryAsFile })
                using (SaveFileDialog dialog = SimpleFileActions.CreateSaveDialog(old, "合并", false, paths))
                    Check(dialog.InitialDirectory == paths.ResultsDirectory, "invalid/missing/external old path safely defaults to results");
            int calls = 0; string selected = Path.Combine(nested, "新 中文 结果.xlsx");
            string chosen = SimpleFileActions.ChooseOutputPath(previous, "合并", paths, delegate(SaveFileDialog dialog) { calls++; dialog.FileName = selected; return DialogResult.OK; });
            Check(chosen == selected && calls == 1 && !File.Exists(selected), "selection returns exact path without writing a result or probing permissions");
            calls = 0; string cancelled = SimpleFileActions.ChooseOutputPath(previous, "合并", paths, delegate(SaveFileDialog dialog) { calls++; dialog.FileName = Path.Combine(paths.ResultsDirectory, "ignored.xls"); return DialogResult.Cancel; });
            Check(cancelled == null && calls == 1 && !File.Exists(previous), "Cancel never validates an ignored filename or changes a result");
            calls = 0; cancelled = SimpleFileActions.ChooseOutputPath(previous, "合并", paths, delegate(SaveFileDialog dialog)
            {
                calls++; if (calls == 1) throw new Win32Exception(5, "injected shell initialization denied");
                Check(!dialog.AutoUpgradeEnabled && dialog.InitialDirectory == paths.ResultsDirectory, "compatibility fallback keeps portable result location"); return DialogResult.Cancel;
            });
            Check(cancelled == null && calls == 2, "Cancel after fallback is terminal and not a permission exception");
        }
        private static void FailureDetails(string root)
        {
            string blocked = Path.Combine(root, "blocked-program-path"); File.WriteAllText(blocked, "caller-owned blocking file"); AppWorkspacePaths paths = AppWorkspace.ForBaseDirectory(blocked);
            IOException ensure = Throws<IOException>(delegate { paths.EnsureDirectories(); }, "blocked portable base fails without an external fallback");
            Check(ensure is AppWorkspaceException, "EnsureDirectories marks program storage failures without losing IOException compatibility");
            Check(ensure.InnerException != null && ensure.Message.Contains(paths.BaseDirectory) && ensure.Message.Contains(paths.ResultsDirectory) && ensure.Message.Contains(paths.TempDirectory), "creation error retains attempted paths and original exception");
            Check(ensure.Message.Contains("请将整个程序移动到可写目录后重试。") && !ensure.Message.Contains(ensure.InnerException.ToString()), "creation message contains remediation without embedding raw exception text");
            string ensureDetails = paths.DescribeFailureDetails(ensure);
            Check(ensureDetails.Contains(ensure.InnerException.ToString()) && ensureDetails.Contains("HResult=0x"), "central creation diagnostics retain exact inner exception and codes");
            Check(ensureDetails.IndexOf("程序所在路径：", StringComparison.Ordinal) >= 0 && ensureDetails.IndexOf("程序所在路径：", StringComparison.Ordinal) == ensureDetails.LastIndexOf("程序所在路径：", StringComparison.Ordinal) && ensureDetails.IndexOf("原始详情：", StringComparison.Ordinal) == ensureDetails.LastIndexOf("原始详情：", StringComparison.Ordinal), "real creation failure has one program path and raw detail block");
            TemporaryStorageException cache = Throws<TemporaryStorageException>(delegate { AppTemp.CreateDirectory(null, "blocked-", paths); }, "default cache cannot fall back to AppData or TEMP");
            Check(cache.Message.Contains(paths.BaseDirectory) && cache.Message.Contains(paths.TempDirectory) && cache.InnerException != null, "cache error preserves base, failed workspace and cause");
            Check(File.ReadAllText(blocked) == "caller-owned blocking file" && !Directory.Exists(paths.TempDirectory), "failed creation never modifies caller file or silently selects another directory");
            Throws<TemporaryStorageException>(delegate { AppTemp.CreateDirectory(blocked, "explicit-failure-", AppWorkspace.ForBaseDirectory(Path.Combine(root, "unused-base"))); }, "explicit parent failure cannot fall back to workspace");
            Check(!Directory.Exists(Path.Combine(root, "unused-base")), "failed explicit parent does not initialize unused workspace");
            Win32Exception native; try { throw new Win32Exception(5, "native denied context"); } catch (Win32Exception ex) { native = ex; }
            Exception[] denied = { new UnauthorizedAccessException("source denied"), new SecurityException("security denied"), native, new COMException("HRESULT denied", unchecked((int)0x80070005)), new IOException("wrapped", new UnauthorizedAccessException("inner denied")), new AggregateException(new IOException("non-access error"), native) };
            foreach (Exception ex in denied)
            {
                string details = paths.DescribeAccessFailure(ex);
                Check(AppWorkspace.IsAccessFailure(ex), "actual access exception types/codes are recognized");
                Check(!AppWorkspace.IsWorkspaceFailure(ex) && !details.Contains("请将整个程序移动"), "source-file refusals are not reclassified as program storage failures");
                Check(details.StartsWith("文件访问被拒绝。请将所操作的文件移动至程序所在路径后重新选择并重试。", StringComparison.Ordinal) && details.Contains(paths.BaseDirectory), "access refusal gives exact move-file advice and complete program path");
                Check(details.Contains(ex.ToString()) && details.Contains("HResult=0x"), "access details retain original exception and diagnostic code");
            }
            Check(paths.DescribeAccessFailure(native).Contains("Win32Error=5"), "native error code remains copyable");
            UnauthorizedAccessException cacheCause = new UnauthorizedAccessException("cache denied context");
            Exception cacheWrite = AppTemp.ExplainWriteFailure(cacheCause, paths.TempDirectory);
            Check(cacheWrite is TemporaryStorageException && Object.ReferenceEquals(cacheWrite.InnerException, cacheCause), "cache write refusal retains the original exception object");
            Check(cacheWrite.Message.Contains("请将整个程序移动到可写目录后重试。") && !cacheWrite.Message.Contains("请将所操作的文件移动"), "cache refusal never tells the user to move a readable source workbook");
            Check(cacheWrite.Message.Contains(paths.TempDirectory) && !cacheWrite.Message.Contains(cacheCause.ToString()) && !cacheWrite.Message.Contains("HResult=0x"), "cache message preserves failed path without embedding raw diagnostics");
            string cacheDetails = paths.DescribeFailureDetails(cacheWrite);
            Check(cacheDetails.Contains(cacheCause.ToString()) && cacheDetails.Contains("HResult=0x80070005"), "central cache diagnostics retain original text and access code");
            Check(cacheWrite is AppWorkspaceException && cacheWrite is IOException, "cache marker keeps existing TemporaryStorageException and IOException contracts");
            AppWorkspaceException ensureDenied = new AppWorkspaceException("injected ensure refused", native);
            Exception[] workspaceFailures = { ensure, cache, cacheWrite, ensureDenied,
                new IOException("outer workbook context", cacheWrite),
                new AggregateException(native, new IOException("nested workspace context", ensureDenied)),
                new IOException("outer aggregate context", new AggregateException(new FileNotFoundException("unrelated source"), cache)) };
            foreach (Exception ex in workspaceFailures) CheckWorkspaceAdvice(paths, ex);
            Check(Object.ReferenceEquals(ensureDenied.InnerException, native) && paths.DescribeAccessFailure(ensureDenied).Contains("Win32Error=5"), "workspace classification preserves original native refusal and error code");
            Check(AppWorkspace.IsAccessFailure(cacheWrite) && AppWorkspace.IsAccessFailure(ensureDenied), "workspace classification does not erase the underlying access-denied fact");
            string rawDetails = paths.DescribeFailureDetails(native);
            Check(rawDetails.Contains("Win32Error=5") && rawDetails.Contains(paths.BaseDirectory) && !rawDetails.Contains("请将"), "raw diagnostics can be reused without inappropriate relocation advice");
            foreach (Exception ex in new Exception[] { null, new OperationCanceledException(), new Win32Exception(1223), new COMException("cancel", unchecked((int)0x800704c7)), new FileNotFoundException("missing workbook", "missing.xlsx"), new IOException("disk full context") })
            {
                Check(!AppWorkspace.IsAccessFailure(ex), "cancel/missing/disk errors are not access denials");
                Check(!AppWorkspace.IsWorkspaceFailure(ex) && !paths.DescribeAccessFailure(ex).Contains("请将整个程序移动"), "ordinary non-workspace errors do not acquire program relocation advice");
                Check(!paths.DescribeAccessFailure(ex).Contains("请将所操作的文件移动"), "non-access failures never falsely demand moving a source file");
            }
            string shellDetails = SimpleFileActions.DescribeFailure("选择保存位置", "fixture.xlsx", native);
            Check(shellDetails.Contains("文件访问被拒绝") && shellDetails.Contains(AppWorkspace.BaseDirectory) && shellDetails.Contains(native.ToString()), "file-action diagnostics integrate portable remediation without discarding the original");
        }
        private sealed class FaultStream : MemoryStream
        {
            internal Exception WriteFailure, FlushFailure, ReadFailure, LengthFailure, DisposeFailure;
            internal int DisposeCalls;
            internal FaultStream() { }
            internal FaultStream(byte[] bytes) : base(bytes) { }
            public override long Length { get { if (LengthFailure != null) throw LengthFailure; return base.Length; } }
            public override void Write(byte[] buffer, int offset, int count)
            { if (WriteFailure != null) throw WriteFailure; base.Write(buffer, offset, count); }
            public override void WriteByte(byte value)
            { if (WriteFailure != null) throw WriteFailure; base.WriteByte(value); }
            public override int Read(byte[] buffer, int offset, int count)
            { if (ReadFailure != null) throw ReadFailure; return base.Read(buffer, offset, count); }
            public override int ReadByte()
            { if (ReadFailure != null) throw ReadFailure; return base.ReadByte(); }
            public override void Flush() { if (FlushFailure != null) throw FlushFailure; base.Flush(); }
            protected override void Dispose(bool disposing)
            {
                if (disposing) DisposeCalls++;
                base.Dispose(disposing);
                if (disposing && DisposeFailure != null) throw DisposeFailure;
            }
        }
        private static object Call(object owner, string name, params object[] arguments)
        {
            MethodInfo method = owner.GetType().GetMethod(name, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance);
            Check(method != null, "narrow production method exists: " + name);
            try { return method.Invoke(owner, arguments); }
            catch (TargetInvocationException ex) { throw ex.InnerException; }
        }
        private static void Set(object owner, string name, object value)
        {
            FieldInfo field = owner.GetType().GetField(name, BindingFlags.NonPublic | BindingFlags.Instance);
            Check(field != null, "narrow production field exists: " + name); field.SetValue(owner, value);
        }
        private static object Field(object owner, string name)
        { return owner.GetType().GetField(name, BindingFlags.NonPublic | BindingFlags.Instance).GetValue(owner); }
        private static object SharedCache(string root)
        {
            Type type = typeof(WorkbookIO).GetNestedType("SharedStrings", BindingFlags.NonPublic);
            Check(type != null, "actual WorkbookIO.SharedStrings is tested, not a duplicate implementation");
            return Activator.CreateInstance(type, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance,
                null, new object[] { root, 1048576L }, CultureInfo.InvariantCulture);
        }
        private static string SharedCachePath(object strings)
        { return (string)Field(strings, "temporary").GetType().GetProperty("DirectoryPath").GetValue(Field(strings, "temporary"), null); }
        private static void ReplaceCacheField(object strings, string name, IDisposable value)
        { ((IDisposable)Field(strings, name)).Dispose(); Set(strings, name, value); }
        private static void CheckCacheFailure(Exception failure, Exception original, string path)
        {
            Check(failure is TemporaryStorageException && Object.ReferenceEquals(failure.InnerException, original), "cache failure retains the exact original exception object");
            Check(failure.Message.Contains(path) && !failure.Message.Contains(original.ToString()) && !failure.Message.Contains("HResult=0x"), "cache message retains destination without a second raw detail block");
            string details = AppWorkspace.DescribeFailureDetails(failure);
            Check(details.Contains(original.ToString()) && details.Contains("HResult=0x" + original.HResult.ToString("X8", CultureInfo.InvariantCulture)), "central cache diagnostics retain exact original text and HResult");
            Check(failure.Message.Contains("请将整个程序移动到可写目录后重试。") &&
                !failure.Message.Contains("请将所操作的文件移动"), "cache failure recommends moving program, not readable source");
        }
        private static void SharedStringCacheFailures(string root)
        {
            object strings = SharedCache(root); string directory = SharedCachePath(strings);
            try
            {
                Call(strings, "Append", "中文共享字符串"); Call(strings, "Append", "second"); Call(strings, "Finish");
                Check((string)Call(strings, "Get", 0) == "中文共享字符串" && (string)Call(strings, "Get", 1) == "second", "healthy actual cache still round-trips UTF8 strings");
                InvalidDataException invalid = Throws<InvalidDataException>(delegate { Call(strings, "Get", -1); }, "source shared-string index validation remains data error");
                Check(!AppWorkspace.IsWorkspaceFailure(invalid), "invalid source index is not cache write error");
            }
            finally { ((IDisposable)strings).Dispose(); }
            Check(!Directory.Exists(directory), "healthy shared cache closes all handles and removes only own child");
            foreach (string writerField in new[] { "dataWriter", "offsetWriter" })
            {
                strings = SharedCache(root); directory = SharedCachePath(strings);
                UnauthorizedAccessException original = new UnauthorizedAccessException("injected shared string write denied: " + directory);
                FaultStream fault = new FaultStream { WriteFailure = original, DisposeFailure = new IOException("secondary cleanup failure") };
                try
                {
                    ReplaceCacheField(strings, writerField, new BinaryWriter(fault, Encoding.UTF8, false));
                    Exception failure = Throws<TemporaryStorageException>(delegate { Call(strings, "Append", "value"); }, "shared cache writer failure");
                    CheckCacheFailure(failure, original, directory);
                }
                finally { ((IDisposable)strings).Dispose(); }
                Check(fault.DisposeCalls > 0 && !Directory.Exists(directory), "writer cleanup failures do not prevent remaining handles and child cleanup");
            }
            foreach (string writerField in new[] { "dataWriter", "offsetWriter" })
            {
                strings = SharedCache(root); directory = SharedCachePath(strings);
                IOException original = new IOException("injected shared string flush failure: " + directory, unchecked((int)0x80070070));
                FaultStream fault = new FaultStream { FlushFailure = original };
                try
                {
                    ReplaceCacheField(strings, writerField, new BinaryWriter(fault, Encoding.UTF8, true));
                    Exception failure = Throws<TemporaryStorageException>(delegate { Call(strings, "Finish"); }, "explicit cache flush failure");
                    CheckCacheFailure(failure, original, directory);
                }
                finally { ((IDisposable)strings).Dispose(); fault.Dispose(); }
                Check(!Directory.Exists(directory), "flush failure cleanup still removes own cache directory");
            }
            foreach (string readerField in new[] { "dataReader", "offsetReader" })
            {
                strings = SharedCache(root); directory = SharedCachePath(strings);
                UnauthorizedAccessException original = new UnauthorizedAccessException("injected cache read denied: " + directory);
                FaultStream fault = new FaultStream { ReadFailure = original };
                try
                {
                    Call(strings, "Append", "value"); Call(strings, "Finish");
                    ReplaceCacheField(strings, readerField, new BinaryReader(fault, Encoding.UTF8, false));
                    Exception failure = Throws<TemporaryStorageException>(delegate { Call(strings, "Get", 0); }, "cache read failure is not source workbook denial");
                    CheckCacheFailure(failure, original, directory);
                }
                finally { ((IDisposable)strings).Dispose(); }
                Check(!Directory.Exists(directory), "read failure cleanup closes and removes actual cache");
            }
            strings = SharedCache(root); directory = SharedCachePath(strings);
            try
            {
                Call(strings, "Append", "truncated"); Call(strings, "Finish");
                ((FileStream)Field(strings, "data")).SetLength(4);
                Exception failure = Throws<TemporaryStorageException>(delegate { Call(strings, "Get", 0); }, "truncated own cache record is marked");
                Check(failure.InnerException is EndOfStreamException && failure.Message.Contains(directory), "truncation retains original cache-record diagnostic");
            }
            finally { ((IDisposable)strings).Dispose(); }
            strings = SharedCache(root); directory = SharedCachePath(strings);
            UnauthorizedAccessException sourceFailure = new UnauthorizedAccessException("source parsing failed before Finish");
            FaultStream first = new FaultStream { DisposeFailure = new IOException("first writer cleanup failure") };
            FaultStream second = new FaultStream { DisposeFailure = new IOException("second writer cleanup failure") };
            ReplaceCacheField(strings, "dataWriter", new BinaryWriter(first, Encoding.UTF8, false));
            ReplaceCacheField(strings, "offsetWriter", new BinaryWriter(second, Encoding.UTF8, false));
            Exception actual = Throws<UnauthorizedAccessException>(delegate { using ((IDisposable)strings) { throw sourceFailure; } }, "source failure survives shared cache cleanup");
            Check(Object.ReferenceEquals(actual, sourceFailure) && first.DisposeCalls > 0 && second.DisposeCalls > 0 && !Directory.Exists(directory), "cleanup never masks source error and continues through all resources");
        }
        private static void SnapshotCopyFailures(string root)
        {
            string destination = Path.Combine(root, "snapshot-fixture.xlsx"); byte[] bytes = Encoding.UTF8.GetBytes("read-only source bytes");
            FaultStream source = new FaultStream(bytes), output = new FaultStream(); int reports = 0;
            SimpleWorkflow.CopySnapshot(destination, delegate { return source; }, delegate { return output; },
                delegate(long copied, long total) { reports++; Check(total == bytes.Length, "snapshot progress reads original length"); }, CancellationToken.None);
            Check(Convert.ToBase64String(output.ToArray()) == Convert.ToBase64String(bytes) && reports == 2 && source.DisposeCalls == 1 && output.DisposeCalls == 1, "healthy snapshot copies exactly and closes both streams");
            foreach (string stage in new[] { "create", "write", "flush", "dispose" })
            {
                IOException original = new IOException("injected snapshot " + stage + " failure: " + destination, new Win32Exception(5, "underlying native denied"));
                source = new FaultStream(bytes) { DisposeFailure = new IOException("secondary source cleanup failure") };
                output = new FaultStream { DisposeFailure = new IOException("secondary destination cleanup failure") };
                if (stage == "write") output.WriteFailure = original;
                if (stage == "flush") output.FlushFailure = original;
                if (stage == "dispose") output.DisposeFailure = original;
                Exception failure = Throws<TemporaryStorageException>(delegate
                {
                    SimpleWorkflow.CopySnapshot(destination, delegate { return source; },
                        delegate { if (stage == "create") throw original; return output; }, null, CancellationToken.None);
                }, "snapshot destination " + stage + " failure");
                CheckCacheFailure(failure, original, destination);
                Check(AppWorkspace.DescribeFailureDetails(failure).Contains("Win32Error=5") && source.DisposeCalls == 1 && (stage == "create" || output.DisposeCalls == 1), "central native code preserved and cleanup cannot replace destination original");
                if (stage == "create") { output.DisposeFailure = null; output.Dispose(); }
            }
            foreach (string stage in new[] { "open", "read", "length", "dispose", "progress-before", "progress-after" })
            {
                UnauthorizedAccessException original = new UnauthorizedAccessException("injected source/callback " + stage + " failure");
                source = new FaultStream(bytes) { DisposeFailure = new IOException("secondary source cleanup failure") };
                output = new FaultStream { DisposeFailure = new IOException("secondary destination cleanup failure") };
                if (stage == "read") source.ReadFailure = original;
                if (stage == "length") source.LengthFailure = original;
                if (stage == "dispose") { source.DisposeFailure = original; output.DisposeFailure = null; }
                bool created = false;
                Exception failure = Throws<UnauthorizedAccessException>(delegate
                {
                    SimpleWorkflow.CopySnapshot(destination, delegate { if (stage == "open") throw original; return source; },
                        delegate { created = true; return output; }, delegate(long copied, long total)
                        { if (stage == "progress-before" || (stage == "progress-after" && copied > 0)) throw original; }, CancellationToken.None);
                }, "source/callback " + stage + " failure");
                Check(Object.ReferenceEquals(failure, original) && !AppWorkspace.IsWorkspaceFailure(failure), "source and callback exception object remains original, not cache-classified");
                Check(stage != "open" || !created, "source open failure never creates a destination");
                if (stage == "open") { source.DisposeFailure = null; output.DisposeFailure = null; source.Dispose(); output.Dispose(); }
            }
            using (CancellationTokenSource cancellation = new CancellationTokenSource())
            {
                cancellation.Cancel(); int factories = 0;
                OperationCanceledException failure = Throws<OperationCanceledException>(delegate
                {
                    SimpleWorkflow.CopySnapshot(destination, delegate { factories++; return new MemoryStream(bytes); },
                        delegate { factories++; return new MemoryStream(); }, null, cancellation.Token);
                }, "cancel before copy");
                Check(factories == 0 && !AppWorkspace.IsWorkspaceFailure(failure), "cancel before copy opens nothing and is not storage failure");
            }
            using (CancellationTokenSource cancellation = new CancellationTokenSource())
            {
                source = new FaultStream(bytes) { DisposeFailure = new IOException("source cleanup on cancel") };
                output = new FaultStream { DisposeFailure = new IOException("destination cleanup on cancel") };
                OperationCanceledException failure = Throws<OperationCanceledException>(delegate
                {
                    SimpleWorkflow.CopySnapshot(destination, delegate { return source; }, delegate { return output; },
                        delegate(long copied, long total) { cancellation.Cancel(); }, cancellation.Token);
                }, "cancel after destination is open");
                Check(!AppWorkspace.IsWorkspaceFailure(failure) && source.DisposeCalls == 1 && output.DisposeCalls == 1, "cancel survives both secondary disposal failures");
            }
            Check(!File.Exists(destination), "stream injection never creates a source/output workbook or touches ACLs");
        }
        private static void SnapshotDirectoryFailure(string root)
        {
            string work = Path.Combine(root, "snapshot-dir"); Directory.CreateDirectory(work);
            string source = Path.Combine(root, "source-snapshot.xlsx"), blocked = Path.Combine(work, "input-1");
            File.WriteAllText(source, "own source fixture"); File.WriteAllText(blocked, "caller-owned blocker");
            SimpleSheet selected = new SimpleSheet { FilePath = source, SheetName = "Sheet1" }; selected.Headers.Add("Header");
            SimpleRequest request = new SimpleRequest { Mode = SimpleMode.Append }; request.Sheets.Add(selected);
            Type contextType = typeof(SimpleWorkflow).GetNestedType("RunContext", BindingFlags.NonPublic);
            object context = Activator.CreateInstance(contextType, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance,
                null, new object[] { request, null, CancellationToken.None }, CultureInfo.InvariantCulture);
            Set(context, "workDirectory", work);
            Exception failure = Throws<TemporaryStorageException>(delegate { Call(context, "SnapshotInputs"); }, "real own snapshot directory conflict");
            Check(failure.Message.Contains(blocked) && failure.InnerException != null && File.ReadAllText(blocked) == "caller-owned blocker" && File.ReadAllText(source) == "own source fixture", "directory error preserves failed path/cause and neither source nor blocker changes");
            File.Delete(blocked); FileAttributes attributes = File.GetAttributes(source);
            try
            {
                File.SetAttributes(source, attributes | FileAttributes.ReadOnly); Call(context, "SnapshotInputs");
                System.Collections.IDictionary snapshots = (System.Collections.IDictionary)Field(context, "snapshots");
                SimpleSheet copy = (SimpleSheet)snapshots[selected];
                Check(File.ReadAllText(copy.FilePath) == "own source fixture" && SamePath(Path.GetDirectoryName(copy.FilePath), blocked), "actual SnapshotInputs/CopyInput reads read-only external file into own cache");
                Check(File.ReadAllText(source) == "own source fixture" && (File.GetAttributes(source) & FileAttributes.ReadOnly) != 0, "snapshot never moves, rewrites or unlocks source fixture");
            }
            finally { File.SetAttributes(source, attributes); }
        }

        private static void CheckWorkspaceAdvice(AppWorkspacePaths paths, Exception failure)
        {
            Check(AppWorkspace.IsWorkspaceFailure(failure), "program storage marker is recognized directly and recursively");
            string[] descriptions = { paths.DescribeAccessFailure(failure), paths.DescribeFailureDetails(failure),
                AppWorkspace.DescribeAccessFailure(failure), AppWorkspace.DescribeFailureDetails(failure) };
            foreach (string description in descriptions)
            {
                Check(description.Contains("请将整个程序移动到可写目录后重试。") && !description.Contains("请将所操作的文件移动"), "all common diagnostic entry points use only move-program advice for workspace failures");
                Check(description.Contains(failure.ToString()) && description.Contains("HResult=0x"), "workspace classification retains complete original exception text and diagnostic codes");
            }
            Check(descriptions[0].Contains(paths.BaseDirectory) && descriptions[1].Contains(paths.BaseDirectory) &&
                descriptions[2].Contains(AppWorkspace.BaseDirectory) && descriptions[3].Contains(AppWorkspace.BaseDirectory), "instance and static workspace descriptions retain the appropriate absolute program path");
        }
    }
}
