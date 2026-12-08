using System;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    // Explicit opt-in: tests real handlers under a WinForms STA message loop, not native file dialogs.
    public static class UIWorkflowTests
    {
        private static object Get(object o,string n) { return o.GetType().GetField(n,BindingFlags.Instance|BindingFlags.NonPublic).GetValue(o); }
        private static object Call(object o,string n,params object[] a) { return o.GetType().GetMethod(n,BindingFlags.Instance|BindingFlags.NonPublic).Invoke(o,a); }
        private static void Check(bool ok,string why) { if(!ok) throw new Exception("UIWorkflowTests: "+why); }
        public static void Run()
        {
            Exception failure=null;
            string root=Path.Combine(Path.GetTempPath(),"ExcelWorkbench-UItest-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(root);
            Application.EnableVisualStyles();
            using(MainForm form=new MainForm())
            using(System.Windows.Forms.Timer heartbeat=new System.Windows.Forms.Timer())
            {
                int ticks=0; heartbeat.Interval=25; heartbeat.Tick+=delegate { ticks++; };
                form.ShowInTaskbar=false; form.Opacity=0;
                form.Shown+=async delegate
                {
                    form.Hide(); heartbeat.Start();
                    try
                    {
                        string samples=Path.Combine(Environment.CurrentDirectory,"samples");
                        JobConfig c=ConfigStore.Load(Path.Combine(samples,"duplicates.rules.json"));
                        c.OutputPath=Path.Combine(root,"ui-output.xlsx"); c.TempDirectory=root;
                        form.GetType().GetField("config",BindingFlags.Instance|BindingFlags.NonPublic).SetValue(form,c);
                        Call(form,"LoadConfigIntoControls"); Call(form,"InvalidateConfig",new object[]{"test"});
                        Button run=(Button)Get(form,"run"), export=(Button)Get(form,"export");
                        Check(!run.Enabled && !export.Enabled,"new configuration requires preflight");
                        await (Task)Call(form,"PreflightAsync");
                        Check(run.Enabled,"preflight enables processing");
                        await (Task)Call(form,"RunAsync");
                        JobResult result=(JobResult)Get(form,"jobResult");
                        Check(result!=null && result.OutputRows==8,"real engine result rows");
                        Check(export.Enabled && ((DataGridView)Get(form,"resultGrid")).RowCount>0,"paged results visible in grid model");
                        ((TextBox)Get(form,"keyword")).Text="Alice";
                        await (Task)Call(form,"FilterResultsAsync",false);
                        Check(((DataGridView)Get(form,"resultGrid")).RowCount>0,"keyword filter");
                        await (Task)Call(form,"FilterResultsAsync",true);
                        await (Task)Call(form,"ChangePageAsync",0);
                        await (Task)Call(form,"ExportAsync");
                        Check(File.Exists(c.OutputPath),"GUI handler export creates file");
                        WorkbookMetadata m=new WorkbookIO().Inspect(c.OutputPath,1,2,CancellationToken.None);
                        Check(m.Sheets.Count>=3,"export reopened with detail sheets");
                        Call(form,"InvalidateConfig",new object[]{"changed"});
                        Check(!run.Enabled && !export.Enabled,"changed rules invalidate run/export");
                        Check(ticks>0,"STA message loop remained active during asynchronous operations");
                        Console.WriteLine("UIWorkflowTests PASS: real preflight/process/filter/page/export/reopen/invalidation; heartbeatTicks="+ticks+" (not a latency benchmark or native-dialog test)");
                    }
                    catch(Exception ex) { failure=ex; }
                    finally { heartbeat.Stop(); form.Close(); }
                };
                Application.Run(form);
            }
            try { Directory.Delete(root,true); } catch(IOException) { } catch(UnauthorizedAccessException) { }
            if(failure!=null) throw failure;
        }
    }
}
