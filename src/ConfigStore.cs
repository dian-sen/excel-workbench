using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;

namespace ExcelWorkbench
{
    public static class ConfigStore
    {
        public static string Serialize(object value) { return new JavaScriptSerializer { MaxJsonLength=33554432, RecursionLimit=64 }.Serialize(value); }
        public static T Deserialize<T>(string text) { return new JavaScriptSerializer { MaxJsonLength=33554432, RecursionLimit=64 }.Deserialize<T>(text); }
        public static void Save(string path, JobConfig config) { File.WriteAllText(path, Serialize(config),new UTF8Encoding(true)); }
        public static JobConfig Load(string path)
        {
            JobConfig c=Deserialize<JobConfig>(File.ReadAllText(path,Encoding.UTF8));
            if(c==null)throw new InvalidDataException("规则为空"); string root=Path.GetDirectoryName(Path.GetFullPath(path));
            if(c.Inputs!=null)foreach(var i in c.Inputs)if(i!=null&&!String.IsNullOrEmpty(i.Path)&&!Path.IsPathRooted(i.Path))i.Path=Path.GetFullPath(Path.Combine(root,i.Path));
            if(!String.IsNullOrEmpty(c.OutputPath)&&!Path.IsPathRooted(c.OutputPath))c.OutputPath=Path.GetFullPath(Path.Combine(root,c.OutputPath));
            if(!String.IsNullOrEmpty(c.TempDirectory)&&!Path.IsPathRooted(c.TempDirectory))c.TempDirectory=Path.GetFullPath(Path.Combine(root,c.TempDirectory)); return c;
        }
        public static List<string> Validate(JobConfig c)
        {
            List<string> errors=new List<string>(); if(c==null){errors.Add("规则为空");return errors;}
            if(c.SchemaVersion!=1)errors.Add("不支持此规则版本");
            if(!Enum.IsDefined(typeof(TaskMode),c.Mode))errors.Add("任务类型无效");
            if(c.Columns==null||c.Columns.Count==0){errors.Add("至少配置一列");return errors;}
            if(c.MaxColumns<1||c.MaxColumns>256||c.Columns.Count>c.MaxColumns)errors.Add("列数上限为256");
            if(c.MemoryBudgetMb<8||c.MemoryBudgetMb>512)errors.Add("索引/排序缓冲预算应为8至512MiB（不代表进程总内存）");
            if(c.MaxRowsPerRole<1||c.MaxRowsPerRole>100000)errors.Add("每侧行数限制应为1至100000");
            if(c.MaxExpandedBytes<1048576||c.MaxExpandedBytes>4294967296L)errors.Add("解压安全上限应为1MiB至4GiB");
            HashSet<string> names=new HashSet<string>(StringComparer.Ordinal); int keys=0;
            foreach(var col in c.Columns)
            {
                if(col==null){errors.Add("列规则为空");continue;}
                if(String.IsNullOrWhiteSpace(col.Name)||col.Name.Length>200||!names.Add(col.Name))errors.Add("列名应唯一、非空且不超过200字符："+col.Name);
                if(!Enum.IsDefined(typeof(ColumnKind),col.Kind)||!Enum.IsDefined(typeof(AggregateKind),col.Aggregate))errors.Add("列类型或归并规则无效："+col.Name);
                if(col.Key)keys++;
                if(col.Clean==null)errors.Add("清洗规则为空："+col.Name);
                if(col.FixedWidth<0||col.FixedWidth>32767)errors.Add("固定宽度超出范围："+col.Name);
                if(col.Kind==ColumnKind.Date&&String.IsNullOrWhiteSpace(col.DateFormat))errors.Add("日期列须指定格式："+col.Name);
                if(c.Mode==TaskMode.Merge&&!col.Key)
                {
                    if(col.Aggregate==AggregateKind.Sum&&col.Kind!=ColumnKind.Number)errors.Add("求和列必须为数值："+col.Name);
                    if((col.Aggregate==AggregateKind.Min||col.Aggregate==AggregateKind.Max)&&col.Kind!=ColumnKind.Number&&col.Kind!=ColumnKind.Date)errors.Add("最小/最大规则用于数值或日期列："+col.Name);
                    if(col.Aggregate==AggregateKind.Latest)
                    { var time=c.Columns.Find(x=>x!=null&&x.Name==col.LatestBy);if(time==null||time.Kind!=ColumnKind.Date)errors.Add("取最新须指定日期列："+col.Name); }
                }
            }
            if(c.Mode!=TaskMode.Append&&keys==0)errors.Add("查重、查询或归并至少选择一个键列");
            if(c.Inputs==null||c.Inputs.Count==0)errors.Add("请选择输入文件");
            else
            {
                bool hasA=false,hasB=false;
                foreach(var i in c.Inputs)
                {
                    if(i==null){errors.Add("输入为空");continue;}
                    if(i.Role=="A")hasA=true;if(i.Role=="B")hasB=true;
                    if(c.Mode==TaskMode.Lookup&&i.Role!="A"&&i.Role!="B")errors.Add("查询任务的每个文件须指定A或B");
                    if(String.IsNullOrWhiteSpace(i.Path)||!File.Exists(i.Path))errors.Add("输入文件不存在："+i.Path);
                    else
                    {
                        string ext=Path.GetExtension(i.Path).ToLowerInvariant();if(ext!=".xlsx"&&ext!=".xlsm"&&ext!=".xls")errors.Add("不支持的文件格式："+i.Path);
                        if(!String.IsNullOrWhiteSpace(c.OutputPath)&&String.Equals(Path.GetFullPath(i.Path),Path.GetFullPath(c.OutputPath),StringComparison.OrdinalIgnoreCase))errors.Add("输出不能覆盖源文件");
                    }
                    if(i.Sheets==null||i.Sheets.Count==0){errors.Add("请选择工作表："+i.Path);continue;}
                    HashSet<string> sheetNames=new HashSet<string>(StringComparer.Ordinal);
                    foreach(var s in i.Sheets)
                    {
                        if(s==null){errors.Add("工作表规则为空");continue;}
                        if(String.IsNullOrWhiteSpace(s.Name)||!sheetNames.Add(s.Name))errors.Add("工作表名为空或重复："+i.Path);
                        if(s.HeaderRow<1||s.HeaderRow>1048576)errors.Add("表头行无效："+s.Name);
                        if(s.Columns==null){errors.Add("列映射为空："+s.Name);continue;}
                        foreach(var col in c.Columns)
                        {if(col==null)continue;int index;if(!s.Columns.TryGetValue(col.Name,out index)||index<0||index>=c.MaxColumns)errors.Add("缺少有效列映射："+s.Name+" / "+col.Name);}
                    }
                }
                if(c.Mode==TaskMode.Lookup&&(!hasA||!hasB))errors.Add("B查询A需要同时配置A参照库和B待查文件");
            }
            if(!String.IsNullOrWhiteSpace(c.OutputPath)&&Path.GetExtension(c.OutputPath).ToLowerInvariant()!=".xlsx")errors.Add("输出格式为.xlsx");
            CheckFilter(c.Filter,names,errors,0);return errors;
        }
        private static void CheckFilter(FilterNode n,HashSet<string> names,List<string> e,int depth)
        {
            if(n==null)return;if(depth>16){e.Add("条件嵌套最多16层");return;}
            if(n.IsGroup){if(n.Children==null){e.Add("条件组为空");return;}foreach(var child in n.Children)CheckFilter(child,names,e,depth+1);}
            else {if(!names.Contains(n.Column))e.Add("条件引用了未知列："+n.Column);if(!Enum.IsDefined(typeof(FilterOperator),n.Operator))e.Add("条件操作无效");}
        }
    }
}
