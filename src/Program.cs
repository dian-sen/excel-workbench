using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    internal static class Program
    {
        [DllImport("kernel32.dll", SetLastError = true)] private static extern bool AttachConsole(uint processId);
        private const uint AttachParentProcess = 0xffffffff;
        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length > 0) return RunCommandLine(args);
            Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += delegate(object sender, ThreadExceptionEventArgs e)
            {
                string detail = AppWorkspace.IsAccessFailure(e.Exception) ? AppWorkspace.DescribeAccessFailure(e.Exception) : e.Exception.ToString();
                MessageBox.Show("界面操作未完成：\r\n" + detail, "Excel 查重与合并", MessageBoxButtons.OK, MessageBoxIcon.Error);
            };
            try { AppWorkspace.EnsureDirectories(); Application.Run(new SimpleForm()); return 0; }
            catch (Exception ex) { MessageBox.Show("程序无法启动：\r\n" + AppWorkspace.DescribeAccessFailure(ex), "Excel 查重与合并", MessageBoxButtons.OK, MessageBoxIcon.Error); return 1; }
        }
        private sealed class Arguments
        {
            internal string Run = "";
            internal string Inspect = "";
            internal string Output = "";
            internal string Report = "";
            internal int HeaderRow = 1;
            internal int Preview = 30;
            internal bool Help;
            internal bool Version;
        }
        private static Arguments Parse(string[] args)
        {
            Arguments parsed = new Arguments(); HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < args.Length; i++)
            {
                string key = args[i].ToLowerInvariant(); if (!seen.Add(key)) throw new ArgumentException("参数重复：" + args[i]);
                if (key == "--help" || key == "-h" || key == "/?") { parsed.Help = true; continue; }
                if (key == "--version") { parsed.Version = true; continue; }
                if (key != "--run" && key != "--inspect" && key != "--output" && key != "--report" && key != "--header-row" && key != "--preview") throw new ArgumentException("未知参数：" + args[i]);
                if (++i >= args.Length || args[i].StartsWith("--", StringComparison.Ordinal)) throw new ArgumentException(key + " 缺少参数值。");
                switch (key)
                {
                    case "--run": parsed.Run = Path.GetFullPath(args[i]); break;
                    case "--inspect": parsed.Inspect = Path.GetFullPath(args[i]); break;
                    case "--output": parsed.Output = Path.GetFullPath(args[i]); break;
                    case "--report": parsed.Report = Path.GetFullPath(args[i]); break;
                    case "--header-row": if (!int.TryParse(args[i], out parsed.HeaderRow) || parsed.HeaderRow < 1 || parsed.HeaderRow > 1048576) throw new ArgumentException("表头行必须在 1 到 1048576 之间。"); break;
                    case "--preview": if (!int.TryParse(args[i], out parsed.Preview) || parsed.Preview < 1 || parsed.Preview > 200) throw new ArgumentException("预览行数必须在 1 到 200 之间。"); break;
                }
            }
            if (!parsed.Help && !parsed.Version && string.IsNullOrEmpty(parsed.Run) && string.IsNullOrEmpty(parsed.Inspect)) throw new ArgumentException("请指定 --run <规则.json> 或 --inspect <工作簿>。");
            if (!string.IsNullOrEmpty(parsed.Run) && !string.IsNullOrEmpty(parsed.Inspect)) throw new ArgumentException("--run 与 --inspect 不能同时使用。");
            if (!string.IsNullOrEmpty(parsed.Inspect) && !string.IsNullOrEmpty(parsed.Output)) throw new ArgumentException("--output 仅用于 --run。");
            return parsed;
        }
        private static void ConfigureConsole()
        {
            // WinExe also supports a parent terminal; redirected handles remain usable when attachment fails.
            try { AttachConsole(AttachParentProcess); } catch { }
            try { Console.OutputEncoding = new UTF8Encoding(false); Console.InputEncoding = new UTF8Encoding(false); } catch { }
        }
        private static JavaScriptSerializer Json() { return new JavaScriptSerializer { MaxJsonLength = int.MaxValue, RecursionLimit = 256 }; }
        private static void WriteReport(string path, object report)
        {
            if (string.IsNullOrEmpty(path)) return;
            string target = Path.GetFullPath(path); string directory = Path.GetDirectoryName(target);
            if (!Directory.Exists(directory)) Directory.CreateDirectory(directory);
            File.WriteAllText(target, Json().Serialize(report), new UTF8Encoding(false));
        }
        private sealed class ConsoleProgress : IProgress<WorkProgress>
        {
            private DateTime last = DateTime.MinValue;
            private string stage = "";
            private readonly object gate = new object();
            public void Report(WorkProgress value)
            {
                lock (gate)
                {
                    DateTime now = DateTime.UtcNow; if (value.Stage == stage && (now - last).TotalMilliseconds < 500) return;
                    last = now; stage = value.Stage;
                    Console.Error.WriteLine(value.Stage + " | 已处理=" + value.Processed + (value.Total > 0 ? " | 总数=" + value.Total : " | 总数待定") + " | 问题=" + value.Issues + " | " + value.Message);
                }
            }
        }
        private static int RunCommandLine(string[] args)
        {
            ConfigureConsole(); Arguments options = null; JobResult result = null; JobConfig config = null; bool reportSafe = false;
            using (CancellationTokenSource cancel = new CancellationTokenSource())
            {
                ConsoleCancelEventHandler handler = delegate(object sender, ConsoleCancelEventArgs e) { e.Cancel = true; cancel.Cancel(); };
                try
                {
                    Console.CancelKeyPress += handler; options = Parse(args);
                    if (options.Help) { PrintHelp(); return 0; }
                    if (options.Version) { Console.WriteLine("ExcelWorkbench " + Assembly.GetExecutingAssembly().GetName().Version); return 0; }
                    IWorkbookIO io = new WorkbookIO();
                    if (!string.IsNullOrEmpty(options.Inspect))
                    {
                        ValidateArtifactPaths(options, null, options.Inspect); reportSafe = true;
                        WorkbookMetadata book = io.Inspect(options.Inspect, options.HeaderRow, options.Preview, cancel.Token);
                        WriteReport(options.Report, new { Success = true, Mode = "Inspect", Metadata = book }); Console.WriteLine(Json().Serialize(book)); return 0;
                    }
                    config = ConfigStore.Load(options.Run); if (!string.IsNullOrEmpty(options.Output)) config.OutputPath = options.Output;
                    if (string.IsNullOrWhiteSpace(config.OutputPath)) throw new ArgumentException("规则没有导出路径；请使用 --output <完整路径.xlsx>。");
                    config.OutputPath = Path.GetFullPath(config.OutputPath);
                    ValidateArtifactPaths(options, config, null); reportSafe = true;
                    List<string> errors = ConfigStore.Validate(config); if (errors.Count > 0) throw new ArgumentException(string.Join(Environment.NewLine, errors));
                    IProgress<WorkProgress> progress = new ConsoleProgress(); result = new Engine(io).Run(config, progress, cancel.Token);
                    cancel.Token.ThrowIfCancellationRequested(); io.Export(config.OutputPath, result.Tables, config, progress, cancel.Token); result.OutputPath = config.OutputPath;
                    ConfigStore.Save(config.OutputPath + ".rules.json", config);
                    string reportPath = string.IsNullOrEmpty(options.Report) ? config.OutputPath + ".summary.json" : options.Report;
                    WriteReport(reportPath, new { Success = true, Partial = result.Partial, ExitCode = 0, ConfigPath = options.Run, OutputPath = config.OutputPath, Config = config, Result = result });
                    Console.WriteLine((result.Partial ? "【部分结果 / PARTIAL】" : "处理完成") + " 输入=" + result.InputRows + " 输出=" + result.OutputRows + " 问题=" + result.IssueCount + " 风险=" + result.RiskRows);
                    Console.WriteLine(result.Summary); Console.WriteLine("导出：" + config.OutputPath); Console.WriteLine("报告：" + reportPath); return 0;
                }
                catch (OperationCanceledException ex) { WriteFailure(options, result, 130, ex.Message, reportSafe); Console.Error.WriteLine("已取消。"); return 130; }
                catch (Exception ex)
                {
                    string detail = AppWorkspace.IsAccessFailure(ex) ? AppWorkspace.DescribeAccessFailure(ex) : ex.ToString();
                    WriteFailure(options, result, 1, detail, reportSafe); Console.Error.WriteLine("错误：" + detail); return 1;
                }
                finally { Console.CancelKeyPress -= handler; CleanupWorkDirectory(result, config); }
            }
        }
        private static string CanonicalPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return "";
            string full = Path.GetFullPath(path);
            return full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }
        private static void ValidateArtifactPaths(Arguments options, JobConfig config, string inspectPath)
        {
            if (options == null) return;
            Dictionary<string, string> artifacts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            Action<string, string> add = delegate(string path, string label)
            {
                if (string.IsNullOrWhiteSpace(path)) return;
                string full = CanonicalPath(path); string prior;
                if (artifacts.TryGetValue(full, out prior)) throw new ArgumentException("路径冲突：" + label + "不能覆盖" + prior + "：" + full);
                artifacts.Add(full, label);
            };
            add(options.Run, "规则文件");
            add(inspectPath, "检查输入文件");
            if (config != null)
            {
                if (config.Inputs != null) foreach (InputSource input in config.Inputs) if (input != null) add(input.Path, "输入文件");
                add(config.OutputPath, "导出文件");
                add(config.OutputPath + ".rules.json", "规则副本");
                add(config.OutputPath + ".summary.json", "统计报告");
            }
            if (!string.IsNullOrWhiteSpace(options.Report)) add(options.Report, "指定报告");
        }
        private static void CleanupWorkDirectory(JobResult result, JobConfig config)
        {
            if (result == null || config == null || string.IsNullOrEmpty(result.WorkDirectory)) return;
            try
            {
                string path = Path.GetFullPath(result.WorkDirectory).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                string temp = Path.GetFullPath(string.IsNullOrWhiteSpace(config.TempDirectory) ? AppWorkspace.TempDirectory : config.TempDirectory).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                string name = Path.GetFileName(path); Guid id;
                if (!string.Equals(Path.GetDirectoryName(path), temp, StringComparison.OrdinalIgnoreCase) || !name.StartsWith("ExcelWorkbench-", StringComparison.Ordinal) || !Guid.TryParseExact(name.Substring("ExcelWorkbench-".Length), "N", out id)) { Console.Error.WriteLine("警告：未清理无法验证归属的临时目录。" ); return; }
                if (!Directory.Exists(path)) return;
                if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0) { Console.Error.WriteLine("警告：临时目录是重解析点，未自动清理。" ); return; }
                Directory.Delete(path, true);
            }
            catch (Exception ex) { Console.Error.WriteLine("警告：输出状态不变，但临时目录未能清理：" + ex.Message); }
        }
        private static void WriteFailure(Arguments options, JobResult result, int exitCode, string message, bool reportSafe)
        {
            if (!reportSafe || options == null || string.IsNullOrEmpty(options.Report)) return;
            try { WriteReport(options.Report, new { Success = false, Canceled = exitCode == 130, ExitCode = exitCode, Error = message, Partial = result != null && result.Partial, Result = result }); }
            catch (Exception ex) { Console.Error.WriteLine("错误报告写入失败：" + ex.Message); }
        }
        private static void PrintHelp()
        {
            Console.WriteLine("Excel 数据整理工作台 — 无参数启动中文图形界面");
            Console.WriteLine("ExcelWorkbench.exe --run <规则.json> [--output <完整路径.xlsx>] [--report <报告.json>]");
            Console.WriteLine("ExcelWorkbench.exe --inspect <工作簿.xlsx|xls> [--header-row <行号>] [--preview <1..200>] [--report <报告.json>]");
            Console.WriteLine("ExcelWorkbench.exe --version");
            Console.WriteLine("Ctrl+C 取消；错误退出码 1，取消退出码 130；部分结果通过报告 Partial=true 明确标记。");
        }
    }
}
