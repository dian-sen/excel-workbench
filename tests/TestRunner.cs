using System;
using System.Diagnostics;
using System.Reflection;
using System.Text;

namespace ExcelWorkbench
{
    public static class TestRunner
    {
        [STAThread]
        public static int Main(string[] args)
        {
            Console.OutputEncoding = new UTF8Encoding(false);
            Console.WriteLine("ExcelWorkbench automated tests | " + DateTime.Now.ToString("s") +
                " | CLR " + Environment.Version + " | " + (Environment.Is64BitProcess ? "x64" : "x86") +
                " | " + Environment.OSVersion);
            try
            {
                // Configure once before any suite creates WinForms controls.
                System.Windows.Forms.Application.SetUnhandledExceptionMode(System.Windows.Forms.UnhandledExceptionMode.ThrowException);
                if (args.Length == 2 && args[0] == "--samples") { IntegrationTests.GenerateSamples(args[1]); return 0; }
                if (args.Length > 0 && args[0] == "--performance")
                {
                    IntegrationTests.RunPerformance(args.Length > 1 ? args[1] : "all");
                    return 0;
                }
                if (args.Length > 0 && args[0] == "--simple-performance") { SimpleWorkflowTests.RunScale(); return 0; }
                string[] suites = args.Length > 0 ? args : new[] { "NormalizationTests", "EngineTests", "IOTests", "IntegrationTests", "SimpleWorkflowTests", "HeaderEditingTests", "SimpleFileActionsTests", "SimpleXlsHeaderTests", "SimplePathSafetyTests", "TemporaryStorageTests", "SimpleDateConversionTests", "SimpleDataEditingTests", "SimpleSelfSortTests", "PortableWorkspaceTests", "HeaderCompatibilityUnitTests", "HeaderCompatibilityAcceptanceTests", "HeaderAlternateContentTests", "SimpleErrorPresentationTests", "LateColumnInspectionTests", "PortableIntegrationTests", "SimpleFillWorkflowTests" };
                foreach (string suite in suites) RunSuite(suite);
                Console.WriteLine("ALL REQUESTED TEST SUITES PASSED");
                return 0;
            }
            catch (Exception ex)
            {
                TargetInvocationException invocation = ex as TargetInvocationException;
                if (invocation != null && invocation.InnerException != null) ex = invocation.InnerException;
                Console.Error.WriteLine(ex.ToString());
                return 1;
            }
        }

        private static void RunSuite(string suite)
        {
            Type type = typeof(TestRunner).Assembly.GetType("ExcelWorkbench." + suite, true);
            MethodInfo method = type.GetMethod("Run", BindingFlags.Public | BindingFlags.Static);
            if (method == null) throw new InvalidOperationException("Suite must expose public static void Run(): " + suite);
            Stopwatch clock = Stopwatch.StartNew();
            method.Invoke(null, null);
            Console.WriteLine(suite + " PASS " + clock.Elapsed.TotalSeconds.ToString("F3", System.Globalization.CultureInfo.InvariantCulture) + "s");
        }
    }
}
