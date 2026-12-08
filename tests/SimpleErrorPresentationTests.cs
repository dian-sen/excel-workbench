using System;
using System.ComponentModel;
using System.IO;
using System.Reflection;

namespace ExcelWorkbench
{
    // Pure presentation tests: no windows, source edits, or permission changes.
    public static class SimpleErrorPresentationTests
    {
        private static int assertions;
        public static void Run()
        {
            assertions = 0;
            string reason = "扩展节点「mc:AlternateContent」不是已确认的无坐标元数据，不能安全移动行列。";
            NotSupportedException unsupported = new NotSupportedException(reason);
            Check(Friendly(unsupported) == "当前操作暂不支持：" + reason, "direct structural rejection displays the actionable cause");
            Check(Friendly(new IOException("检查源表失败", unsupported)) == "当前操作暂不支持：" + reason, "wrapped structural rejection keeps the specific reason");
            Exception wrapped = new AggregateException(new IOException("检查源表失败", unsupported));
            Check(Friendly(wrapped).Contains("mc:AlternateContent"), "aggregate rejection is not hidden by a generic message");
            Details(wrapped, Friendly(wrapped));

            TemporaryStorageException temporary = new TemporaryStorageException("缓存目录无法写入，不代表源文件读取权限。", new UnauthorizedAccessException("cache denied"));
            Exception temporaryWrapped = new AggregateException(new UnauthorizedAccessException("outer denied", temporary));
            Check(Friendly(temporaryWrapped) == temporary.Message, "cache failure retains priority over source permission and aggregate wrappers");
            Details(temporaryWrapped, Friendly(temporaryWrapped));

            string source = Path.Combine(AppWorkspace.BaseDirectory, "未读取的源表.xlsx");
            Exception denied = new IOException("无法读取源文件：" + source, new UnauthorizedAccessException("Access is denied."));
            string access = Friendly(denied);
            Check(access.Contains("请将所操作的文件移动至程序所在路径") && access.Contains(source), "permission hint and original path remain available");
            Details(denied, access);
            Check(Format(access, denied) == access, "a helper containing raw details is returned unchanged, not duplicated");
            Exception native = new Win32Exception(5, "native denied");
            Check(Friendly(native).Contains("移动至程序所在路径"), "native access-denied code remains a permission error");
            Details(native, Friendly(native));
            Check(Format(Friendly(native), native).Contains("Win32Error=5"), "raw native code remains copyable");
            foreach (Exception fileError in new Exception[] { new IOException("synthetic shell failure"), native })
            {
                string report = SimpleFileActions.DescribeFailure("选择保存位置", source, fileError);
                Check(report.Contains("操作：选择保存位置") && report.Contains("路径：" + source), "actual file-action formatter retains action and path");
                Check(Format(report, fileError) == report, "actual file-action details are not appended a second time by the UI");
                Details(fileError, report);
                Check(Count(report, "HResult=0x" + fileError.HResult.ToString("X8")) == 1, "actual file-action HResult appears once");
            }
            UnauthorizedAccessException actualCause = new UnauthorizedAccessException("actual cache writer denied");
            Exception actualCache = AppTemp.ExplainWriteFailure(actualCause, Path.Combine(AppWorkspace.BaseDirectory, "工作目录", "synthetic"));
            Check(actualCache is TemporaryStorageException && Object.ReferenceEquals(actualCache.InnerException, actualCause), "actual cache wrapper preserves the original cause object");
            Check(!actualCache.Message.Contains(actualCause.ToString()) && !actualCache.Message.Contains("HResult=0x"), "actual cache message contains context without raw duplication");
            Check(Friendly(actualCache) == actualCache.Message && !Friendly(actualCache).Contains("请将所操作的文件移动"), "actual cache wrapper retains actionable program relocation priority");
            Details(actualCache, Friendly(actualCache));
            Check(Count(Format(Friendly(actualCache), actualCache), "HResult=0x80070005") == 1, "actual cache denial code is rendered once");
            Check(Object.ReferenceEquals(AppTemp.ExplainWriteFailure(actualCache, "unused"), actualCache), "already classified cache errors retain identity");

            Exception missing = new IOException("无法读取源文件", new FileNotFoundException("not found", source));
            Check(Friendly(missing) == "找不到文件或文件夹，请重新选择。", "missing source remains a concise actionable message");
            Details(missing, Friendly(missing));
            Exception workspace = new AppWorkspaceException("无法创建程序工作目录", new UnauthorizedAccessException("workspace denied"));
            string workspaceText = Friendly(workspace);
            Check(workspaceText.Contains("整个程序") && !workspaceText.Contains("请将所操作的文件移动"), "program workspace is not misclassified as source permission");
            Details(workspace, workspaceText);
            Exception conflict = new AggregateException(unsupported, new UnauthorizedAccessException("real denial"));
            Check(Friendly(conflict).Contains("移动至程序所在路径"), "real access denial takes priority over a parallel unsupported cause");
            Details(conflict, Friendly(conflict));

            InvalidDataException invalid = new InvalidDataException("数据格式无效；保留原始细节。");
            string invalidText = Friendly(invalid);
            Check(!invalidText.Contains("文件访问被拒绝"), "format errors are not presented as permission denial");
            Details(invalid, invalidText);
            Check(Format(null, invalid) == AppWorkspace.DescribeFailureDetails(invalid), "null description still preserves full raw details");
            Check(Format("额外操作上下文", invalid).StartsWith("额外操作上下文" + Environment.NewLine, StringComparison.Ordinal), "extra context is not discarded");
            Details(null, Friendly(null));
            Check(WorkbookIO.GetSimpleHeaderEditWarnings(null).Count == 0, "no preview produces no invented warning");
            Check(WorkbookIO.GetSimpleHeaderEditWarnings(new SimpleHeaderEditPlan()).Count == 0, "plain legacy plans have no invented compatibility warning");
            Console.WriteLine("SimpleErrorPresentationTests PASS assertions=" + assertions + " (specific rejection cause, single raw block, exact permission/cache/missing semantics)");
        }
        private static string Friendly(Exception ex)
        { return Invoke("FriendlyError", new object[] { ex }); }
        private static string Format(string description, Exception ex)
        { return Invoke("ErrorDetailsText", new object[] { description, ex }); }
        private static string Invoke(string name, object[] values)
        {
            MethodInfo method = typeof(SimpleForm).GetMethod(name, BindingFlags.NonPublic | BindingFlags.Static);
            Check(method != null, "presentation helper exists: " + name);
            return (string)method.Invoke(null, values);
        }
        private static void Details(Exception ex, string description)
        {
            string raw = AppWorkspace.DescribeFailureDetails(ex), actual = Format(description, ex);
            Check(actual.EndsWith(raw, StringComparison.Ordinal), "full raw block retained exactly");
            Check(Count(actual, "程序所在路径：") == 1 && Count(actual, "原始详情：") == 1, "program path and original detail section appear once");
            if (ex != null) Check(actual.Contains("HResult=0x") && actual.Contains(ex.ToString()), "error codes and exception chain retained");
        }
        private static int Count(string text, string value)
        {
            int count = 0, start = 0, found;
            while ((found = text.IndexOf(value, start, StringComparison.Ordinal)) >= 0) { count++; start = found + value.Length; }
            return count;
        }
        private static void Check(bool condition, string why)
        { assertions++; if (!condition) throw new InvalidOperationException("SimpleErrorPresentationTests: " + why); }
    }
}
