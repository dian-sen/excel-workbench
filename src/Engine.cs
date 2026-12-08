using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;

namespace ExcelWorkbench
{
    /// <summary>Disk-first deterministic engine; payloads never form an in-memory DataTable.</summary>
    public sealed class Engine
    {
        private readonly IWorkbookIO io;
        private static readonly CultureInfo Inv=CultureInfo.InvariantCulture;
        public Engine(IWorkbookIO workbookIO) { if(workbookIO==null)throw new ArgumentNullException("workbookIO");io=workbookIO; }
        public JobResult Run(JobConfig config,IProgress<WorkProgress> progress,CancellationToken token)
        {
            var errors=ConfigStore.Validate(config);if(errors.Count>0)throw new InvalidDataException(String.Join(Environment.NewLine,errors));
            var context=new Context(config,progress,token);return context.Execute(io);
        }
        private sealed class Record
        {
            public string[] Fields;
            public int N;
            public string Key {get{return Fields[0];}}
            public string Sequence {get{return Fields[1];}}
            public string Role {get{return Fields[2];}}
            public string State {get{return Fields[6];}}
            public string Location {get{return Fields[3]+" | "+Fields[4]+"!"+Fields[5];}}
            public string Raw(int i){return Fields[10+i];}
            public string Canon(int i){return Fields[10+N+i];}
            public string Clean(int i){return Fields[10+N*2+i];}
            public bool Valid(int i){return ((Fields[9][i]-'0')&1)!=0;}
            public bool Empty(int i){return ((Fields[9][i]-'0')&2)!=0;}
            public bool Risk(int i){return ((Fields[9][i]-'0')&4)!=0;}
            public string Notes {get{return Fields[8];}}
            public bool RowRisk {get{return Fields[7]=="1";}}
        }
        private sealed class Context
        {
            private readonly JobConfig c;
            private readonly IProgress<WorkProgress> progress;
            private readonly CancellationToken token;
            private readonly Stopwatch watch=Stopwatch.StartNew();
            private readonly JobResult result=new JobResult();
            private DiskRows.Writer issues,longs;
            private string root,rawPath,indexPath,issuesPath,longPath;
            private long longId,lastReport;
            private int n;
            private long sortBudget;
            public Context(JobConfig config,IProgress<WorkProgress> sink,CancellationToken cancellation){c=config;progress=sink;token=cancellation;n=c.Columns.Count;sortBudget=(long)c.MemoryBudgetMb*1048576/2;}
            public JobResult Execute(IWorkbookIO io)
            {
                root=AppTemp.CreateDirectory(c.TempDirectory,"ExcelWorkbench-");
                result.WorkDirectory=root;result.OutputPath=c.OutputPath;
                rawPath=Path.Combine(root,"input.rows");indexPath=Path.Combine(root,"index.rows");issuesPath=Path.Combine(root,"issues.rows");longPath=Path.Combine(root,"long.rows");
                try
                {
                    using(issues=new DiskRows.Writer(issuesPath))using(longs=new DiskRows.Writer(longPath))
                    {
                        ReadAll(io);
                        string main=Path.Combine(root,"result.rows");
                        if(c.Mode==TaskMode.Append)Append(main);
                        else if(c.Mode==TaskMode.Merge)Merge(main);
                        else Annotate(main);
                        result.ResultRowsPath=main;result.ResultHeaders=Headers();
                        result.Tables.Insert(0,new ExportTable{Name="结果",Headers=result.ResultHeaders,RowsPath=main});
                        result.Tables.Add(new ExportTable{Name="异常与冲突",Headers=new List<string>{"类型","源文件","源表","源行","列名","原值可见","比较值可见","说明"},RowsPath=issuesPath});
                        result.Tables.Add(new ExportTable{Name="超长字段明细",Headers=new List<string>{"引用编号","来源","片段序号","文本"},RowsPath=longPath});
                    }
                    result.ElapsedSeconds=watch.Elapsed.TotalSeconds;
                    result.Summary=(result.Partial?"部分完成；存在跳过文件或行。":"处理完成。")+" 输入 "+result.InputRows+" 行，输出 "+result.OutputRows+" 行，筛选未通过 "+result.FilteredRows+" 行，异常/清洗/冲突 "+result.IssueCount+" 项，风险行 "+result.RiskRows+"。";
                    WriteAudit();Report("完成",result.InputRows,result.InputRows,result.Summary,true);return result;
                }
                catch
                {
                    try{Directory.Delete(root,true);}catch(IOException){}catch(UnauthorizedAccessException){}throw;
                }
            }
            private void ReadAll(IWorkbookIO io)
            {
                long sequence=0;var counts=new Dictionary<string,long>(StringComparer.Ordinal);
                using(var raw=new DiskRows.Writer(rawPath))using(var index=new DiskRows.Writer(indexPath))
                foreach(var input in c.Inputs)
                {
                    token.ThrowIfCancellationRequested();string role=c.Mode==TaskMode.Lookup?input.Role:"Input";
                    try
                    {
                        foreach(var source in io.Read(input,c,root,token))
                        {
                            token.ThrowIfCancellationRequested();long count;counts.TryGetValue(role,out count);counts[role]=++count;
                            if(count>c.MaxRowsPerRole)throw new RowLimitException("每侧数据超过配置上限 "+c.MaxRowsPerRole+"；请拆分任务。");
                            result.InputRows++;sequence++;
                            if(source.Cells==null||source.Cells.Count!=n)throw new InvalidDataException("读取列数与映射不一致："+source.File+" / "+source.Sheet);
                            var cells=new List<NormalizedCell>();var notes=new StringBuilder();bool rowRisk=false;
                            for(int i=0;i<n;i++)
                            {
                                var cell=Normalizer.Normalize(source.Cells[i],c.Columns[i],c.UseFormulaCache);cells.Add(cell);rowRisk|=cell.Risk||!cell.Valid;
                                if(cell.Notes.Count>0||cell.Risk||!cell.Valid||cell.Original!=cell.Canonical)
                                {
                                    string note=String.Join("; ",cell.Notes);Issue(!cell.Valid?"数据无效":cell.Risk?"精度或来源风险":"标准化",source.File,source.Sheet,source.RowNumber.ToString(Inv),c.Columns[i].Name,Normalizer.Visible(cell.Original),Normalizer.Visible(cell.Canonical),note);
                                    if(cell.Risk||!cell.Valid)notes.Append(c.Columns[i].Name).Append(": ").Append(note).Append("; ");
                                }
                            }
                            bool eligible,keyRisk;string key=Normalizer.BuildKey(cells,c.Columns,c.IncludeEmptyKeys,out eligible,out keyRisk);
                            string filterError;bool selected=Filters.Match(c.Filter,c.Columns,cells,out filterError);
                            if(!String.IsNullOrEmpty(filterError)){rowRisk=true;Issue("筛选无效",source.File,source.Sheet,source.RowNumber.ToString(Inv),"","","",filterError);notes.Append("筛选异常: ").Append(filterError);}
                            if(!selected)result.FilteredRows++;
                            string state=!selected?"F":keyRisk?"R":eligible?"S":"E";
                            if(rowRisk)result.RiskRows++;
                            if(role=="A"&&state=="R")result.ReferenceRiskRows++;
                            string[] fields=new string[10+n*3];fields[0]=key;fields[1]=sequence.ToString("D12",Inv);fields[2]=role;fields[3]=source.File;fields[4]=source.Sheet;fields[5]=source.RowNumber.ToString(Inv);fields[6]=state;fields[7]=rowRisk?"1":"0";fields[8]=Limit(notes.ToString(),source.File+" / "+source.Sheet+"!"+source.RowNumber+" 行说明");
                            char[] flags=new char[n];for(int i=0;i<n;i++){var cell=cells[i];flags[i]=(char)('0'+(cell.Valid?1:0)+(cell.Empty?2:0)+(cell.Risk?4:0));fields[10+i]=cell.Original;fields[10+n+i]=cell.Canonical;fields[10+n*2+i]=cell.Cleaned;}fields[9]=new String(flags);
                            raw.Add(fields);
                            if(state=="S"||state=="R")index.Add(key,fields[1],state,role,Limit(source.File+" | "+source.Sheet+"!"+source.RowNumber,"源位置"),RawKey(cells));
                            Report("读取/标准化",result.InputRows,0,Path.GetFileName(input.Path));
                        }
                    }
                    catch(OperationCanceledException){throw;}
                    catch(RowLimitException){throw;}
                    catch(Exception ex)
                    {
                        if(!c.AllowPartial)throw new InvalidDataException("读取失败："+input.Path+"。"+ex.Message,ex);
                        result.Partial=true;if(role=="A")result.ReferenceRiskRows++;
                        Issue("文件部分失败",input.Path,"","","","","","明确启用了部分结果；可能已有部分行被读取："+ex.Message);
                    }
                }
            }
            private string RawKey(IList<NormalizedCell> cells)
            {
                var b=new StringBuilder();for(int i=0;i<n;i++)if(c.Columns[i].Key){string value=cells[i].Original;b.Append(value.Length.ToString(Inv)).Append(':').Append(value);}return b.ToString();
            }
            private List<string> Headers()
            {
                var h=new List<string>();foreach(var col in c.Columns)h.Add(col.Name);foreach(var col in c.Columns)h.Add("原值::"+col.Name);foreach(var col in c.Columns)h.Add("比较值::"+col.Name);
                h.AddRange(new[]{"状态","组编号","出现或匹配次数","首次位置","是否首次","源文件","源表","源行","说明","参考库风险记录数"});return h;
            }
            private string[] Output(Record r,string status,string group,long count,string first,bool isFirst,string note,string[] chosenRaw,string[] chosenCanonical,string[] business)
            {
                var row=new List<string>();for(int i=0;i<n;i++)row.Add(business!=null?business[i]:c.ExportCleanValues?r.Canon(i):r.Raw(i));
                for(int i=0;i<n;i++)row.Add(chosenRaw==null?r.Raw(i):chosenRaw[i]);for(int i=0;i<n;i++)row.Add(chosenCanonical==null?r.Canon(i):chosenCanonical[i]);
                row.AddRange(new[]{status,group,count.ToString(Inv),first,isFirst?"是":"否",r.Fields[3],r.Fields[4],r.Fields[5],Limit((r.Notes+" "+note).Trim(),r.Location+" 输出说明"),result.ReferenceRiskRows.ToString(Inv)});return row.ToArray();
            }
            private void Append(string output)
            {
                using(var w=new DiskRows.Writer(output))foreach(var fields in DiskRows.Read(rawPath))
                {
                    token.ThrowIfCancellationRequested();var r=new Record{Fields=fields,N=n};if(r.State=="F")continue;
                    w.Add(Output(r,r.RowRisk?"追加_风险":"追加","",1,r.Location,true,"",null,null,null));result.OutputRows++;Report("条件追加",result.OutputRows,result.InputRows,"");
                }
            }
            private string SortedIndex()
            {Report("磁盘排序",0,0,"按比较键建立磁盘索引",true);return DiskRows.Sort(indexPath,root,delegate(string[]a,string[]b){int x=String.CompareOrdinal(a[0],b[0]);return x!=0?x:String.CompareOrdinal(a[1],b[1]);},sortBudget,token);}
            private void Annotate(string output)
            {
                string sorted=SortedIndex(),summary=Path.Combine(root,"groups.rows");
                using(var w=new DiskRows.Writer(summary))
                {
                    string key=null,first="",firstSeq="",firstA="",firstASeq="",firstRaw="";long safe=0,risk=0,safeA=0,riskA=0;bool collision=false;
                    foreach(var p in DiskRows.Read(sorted))
                    {
                        token.ThrowIfCancellationRequested();if(key!=null&&key!=p[0]){w.Add(key,safe.ToString(Inv),risk.ToString(Inv),safeA.ToString(Inv),riskA.ToString(Inv),first,firstSeq,firstA,firstASeq,collision?"1":"0");safe=risk=safeA=riskA=0;first=firstSeq=firstA=firstASeq=firstRaw="";collision=false;}
                        key=p[0];if(p[2]=="S")
                        {safe++;if(firstSeq.Length==0){first=p[4];firstSeq=p[1];firstRaw=p[5];}else if(firstRaw!=p[5])collision=true;if(p[3]=="A"){safeA++;if(firstASeq.Length==0){firstA=p[4];firstASeq=p[1];}}}
                        else{risk++;if(p[3]=="A")riskA++;}
                    }
                    if(key!=null)w.Add(key,safe.ToString(Inv),risk.ToString(Inv),safeA.ToString(Inv),riskA.ToString(Inv),first,firstSeq,firstA,firstASeq,collision?"1":"0");
                }
                string marks=Path.Combine(root,"marks.rows");
                using(var w=new DiskRows.Writer(marks))using(var groups=DiskRows.Read(summary).GetEnumerator())
                {
                    bool has=groups.MoveNext();foreach(var p in DiskRows.Read(sorted))
                    {
                        token.ThrowIfCancellationRequested();while(has&&String.CompareOrdinal(groups.Current[0],p[0])<0)has=groups.MoveNext();if(!has||groups.Current[0]!=p[0])throw new InvalidDataException("磁盘索引不一致");
                        string[] g=groups.Current;long safe=Int64.Parse(g[1],Inv),risk=Int64.Parse(g[2],Inv),safeA=Int64.Parse(g[3],Inv),riskA=Int64.Parse(g[4],Inv);string note=g[9]=="1"?"清洗或类型标准化后原始键不同，已归入相同比较键；请检查异常与冲突表。":"";
                        string status,first,seq;long matches;
                        if(c.Mode==TaskMode.Duplicates){matches=safe;first=g[5];seq=g[6];status=p[2]=="R"?(safe+risk>1?"风险_候选重复":"风险_待复核"):safe>1?"重复":risk>0?"唯一_存在风险候选":"唯一";}
                        else {matches=safeA;first=g[7];seq=g[8];status=p[3]=="A"?(p[2]=="R"?"参照风险":"参照有效"):p[2]=="R"?(safeA+riskA>0?"风险_候选命中":"风险_待复核"):safeA>0?"已找到":riskA>0?"风险_候选命中":(result.ReferenceRiskRows>0||result.Partial)?"未找到_参照库含风险":"未找到";if(riskA>0)note+=" 本键A侧风险候选 "+riskA+" 条；不计入可靠匹配。";}
                        w.Add(p[1],status,"G"+(seq.Length>0?seq:p[1]),matches.ToString(Inv),first,p[1]==seq?"1":"0",note);
                    }
                }
                string ordered=DiskRows.Sort(marks,root,delegate(string[]a,string[]b){return String.CompareOrdinal(a[0],b[0]);},sortBudget,token);
                string references=Path.Combine(root,"references.rows");
                using(var w=new DiskRows.Writer(output))using(var aw=new DiskRows.Writer(references))using(var it=DiskRows.Read(ordered).GetEnumerator())
                {
                    bool has=it.MoveNext();foreach(var fields in DiskRows.Read(rawPath))
                    {
                        token.ThrowIfCancellationRequested();var r=new Record{Fields=fields,N=n};string[] mark=null;
                        if(r.State=="S"||r.State=="R"){if(!has||it.Current[0]!=r.Sequence)throw new InvalidDataException("行标记与输入不一致");mark=it.Current;has=it.MoveNext();}
                        string status=mark==null?(r.State=="F"?"已排除_筛选":"已排除_空键"):mark[1];
                        string[] row=Output(r,status,mark==null?"":mark[2],mark==null?0:Int64.Parse(mark[3],Inv),mark==null?"":mark[4],mark!=null&&mark[5]=="1",mark==null?"":mark[6],null,null,null);
                        if(c.Mode==TaskMode.Lookup&&r.Role=="A")aw.Add(row);else{w.Add(row);result.OutputRows++;}
                        Report(c.Mode==TaskMode.Lookup?"B逐行查询A":"重复标注",result.OutputRows,result.InputRows,"");
                    }
                }
                if(c.Mode==TaskMode.Lookup)result.Tables.Add(new ExportTable{Name="A索引明细",Headers=Headers(),RowsPath=references});
            }
            private sealed class Aggregate
            {
                public Record First;
                public long Count;
                public string[] Raw,Canonical,Business,Time;
                public bool[] Set,Bad;
                public bool Conflict,Risk;
            }
            private void Merge(string output)
            {
                string joinResults=BuildJoins();
                string sorted=DiskRows.Sort(rawPath,root,delegate(string[]a,string[]b){int x=String.CompareOrdinal(a[0],b[0]);return x!=0?x:String.CompareOrdinal(a[1],b[1]);},sortBudget,token);
                string unordered=Path.Combine(root,"merged-unordered.rows"),sources=Path.Combine(root,"sources.rows");
                using(var w=new DiskRows.Writer(unordered))using(var sw=new DiskRows.Writer(sources))using(var ji=DiskRows.Read(joinResults).GetEnumerator())
                {
                    bool hasJoin=ji.MoveNext();Aggregate a=null;
                    foreach(var fields in DiskRows.Read(sorted))
                    {
                        token.ThrowIfCancellationRequested();var r=new Record{Fields=fields,N=n};if(r.State=="F")continue;
                        if(r.State!="S")
                        {var outrow=Output(r,r.State=="R"?"未归并_风险":"未归并_空键","",1,r.Location,true,"此行未并入可靠分组。",null,null,null);w.Add(Prefix(r.Sequence,outrow));result.OutputRows++;continue;}
                        if(a!=null&&a.First.Key!=r.Key){Finish(a,w,ji,ref hasJoin);a=null;}
                        if(a==null)a=new Aggregate{First=r,Raw=new string[n],Canonical=new string[n],Business=new string[n],Time=new string[n],Set=new bool[n],Bad=new bool[n]};
                        a.Count++;a.Risk|=r.RowRisk;
                        sw.Add(Output(r,r.RowRisk?"归并来源_风险":"归并来源","G"+a.First.Sequence,0,a.First.Location,r.Sequence==a.First.Sequence,"",null,null,null));
                        for(int i=0;i<n;i++)Accumulate(a,r,i);
                        Report("按键归并",a.Count,result.InputRows,r.Location);
                    }
                    if(a!=null)Finish(a,w,ji,ref hasJoin);
                }
                string ordered=DiskRows.Sort(unordered,root,delegate(string[]a,string[]b){return String.CompareOrdinal(a[0],b[0]);},sortBudget,token);
                using(var w=new DiskRows.Writer(output))foreach(var row in DiskRows.Read(ordered)){token.ThrowIfCancellationRequested();string[] rest=new string[row.Length-1];Array.Copy(row,1,rest,0,rest.Length);w.Add(rest);}
                result.Tables.Add(new ExportTable{Name="来源明细",Headers=Headers(),RowsPath=sources});
            }
            private void Accumulate(Aggregate a,Record r,int i)
            {
                var col=c.Columns[i];var rule=col.Key?AggregateKind.First:col.Aggregate;
                if(rule==AggregateKind.Count){a.Raw[i]=a.Canonical[i]=a.Business[i]=a.Count.ToString(Inv);a.Set[i]=true;return;}
                if(rule==AggregateKind.DistinctJoin)return;
                if(rule==AggregateKind.First){if(!a.Set[i])Choose(a,r,i);return;}
                if(rule==AggregateKind.Last){Choose(a,r,i);return;}
                if(rule==AggregateKind.PreferNonEmpty)
                {
                    if(r.Empty(i))return;
                    if(!a.Set[i])Choose(a,r,i);else if(a.Canonical[i]!=r.Canon(i))Conflict(a,r,i,"优先非空遇到不同非空值；保留来源顺序第一项。");return;
                }
                if(rule==AggregateKind.Latest)
                {
                    int t=c.Columns.FindIndex(x=>x.Name==col.LatestBy);
                    if(t<0||!r.Valid(t)||r.Empty(t)||r.Risk(t)){a.Bad[i]=true;Conflict(a,r,i,"最新规则的时间列为空、无效或含风险；该列不能确定最新值。");return;}
                    if(!a.Set[i]||String.CompareOrdinal(r.Canon(t),a.Time[i])>0){Choose(a,r,i);a.Time[i]=r.Canon(t);}
                    else if(a.Time[i]==r.Canon(t)&&a.Canonical[i]!=r.Canon(i))Conflict(a,r,i,"最新时间相同但值不同；保留来源顺序第一项。");return;
                }
                if(r.Empty(i))return;
                if(!r.Valid(i)||r.Risk(i)){a.Bad[i]=true;Conflict(a,r,i,"聚合值无效或含风险；该列聚合失败，不输出部分数值。");return;}
                if(rule==AggregateKind.Sum)
                {
                    decimal value,total;string canonical;
                    if(!Normalizer.TryDecimal(r.Canon(i),out value)||!Normalizer.TryDecimal(a.Set[i]?a.Canonical[i]:"0",out total)){a.Bad[i]=true;Conflict(a,r,i,"数值超出decimal精确范围；该列求和失败。");return;}
                    try{string exact,error; if(!Normalizer.TryAddNumbers(a.Set[i]?a.Canonical[i]:"0",r.Canon(i),out exact,out error)) {a.Bad[i]=true;Conflict(a,r,i,"无法精确求和："+error);return;} total=checked(total+value);canonical=total.ToString("G29",Inv); if(Normalizer.CompareNumbers(canonical,exact)!=0){a.Bad[i]=true;Conflict(a,r,i,"decimal求和会舍入；该列求和失败，不输出近似值。");return;}a.Raw[i]=a.Canonical[i]=a.Business[i]=canonical;a.Set[i]=true;}
                    catch(OverflowException){a.Bad[i]=true;Conflict(a,r,i,"decimal求和溢出；该列求和失败。");}return;
                }
                if(!a.Set[i])Choose(a,r,i);
                else
                {
                    int comparison=col.Kind==ColumnKind.Number?Normalizer.CompareNumbers(r.Canon(i),a.Canonical[i]):String.CompareOrdinal(r.Canon(i),a.Canonical[i]);
                    if((rule==AggregateKind.Min&&comparison<0)||(rule==AggregateKind.Max&&comparison>0))Choose(a,r,i);
                }
            }
            private void Choose(Aggregate a,Record r,int i)
            {a.Raw[i]=r.Raw(i);a.Canonical[i]=r.Canon(i);a.Business[i]=c.ExportCleanValues?r.Canon(i):r.Raw(i);a.Set[i]=true;if(!r.Valid(i)||r.Risk(i))a.Risk=true;}
            private void Conflict(Aggregate a,Record r,int i,string note)
            {a.Conflict=true;Issue("归并冲突",r.Fields[3],r.Fields[4],r.Fields[5],c.Columns[i].Name,Normalizer.Visible(r.Raw(i)),Normalizer.Visible(r.Canon(i)),note+" 分组首行："+a.First.Location);}
            private void Finish(Aggregate a,DiskRows.Writer writer,IEnumerator<string[]> joins,ref bool hasJoin)
            {
                for(int i=0;i<n;i++)if(!c.Columns[i].Key&&c.Columns[i].Aggregate==AggregateKind.DistinctJoin)
                {
                    while(hasJoin&&String.CompareOrdinal(joins.Current[0],a.First.Key)<0)hasJoin=joins.MoveNext();
                    string col=i.ToString("D4",Inv);
                    if(hasJoin&&joins.Current[0]==a.First.Key&&joins.Current[1]==col){a.Raw[i]=joins.Current[2];a.Canonical[i]=joins.Current[3];a.Business[i]=c.ExportCleanValues?a.Canonical[i]:a.Raw[i];a.Set[i]=true;hasJoin=joins.MoveNext();}
                }
                for(int i=0;i<n;i++)
                {
                    if(a.Bad[i]){a.Raw[i]=a.Canonical[i]="";a.Business[i]="[聚合失败，见异常与冲突]";}
                    else if(!a.Set[i])a.Raw[i]=a.Canonical[i]=a.Business[i]="";
                }
                string note="共 "+a.Count+" 条来源，详见来源明细。"+(a.Conflict?"存在归并冲突，需复核。":"")+(a.Risk?"存在数据风险。":"");
                string status=a.Conflict?"已归并_冲突":a.Risk?"已归并_风险":"已归并";
                writer.Add(Prefix(a.First.Sequence,Output(a.First,status,"G"+a.First.Sequence,a.Count,a.First.Location,true,note,a.Raw,a.Canonical,a.Business)));result.OutputRows++;
            }
            private string BuildJoins()
            {
                string input=Path.Combine(root,"join-items.rows"),output=Path.Combine(root,"joins.rows");bool needed=c.Columns.Exists(x=>!x.Key&&x.Aggregate==AggregateKind.DistinctJoin);
                if(!needed){using(var empty=new DiskRows.Writer(output)){}return output;}
                using(var w=new DiskRows.Writer(input))foreach(var fields in DiskRows.Read(rawPath))
                {
                    token.ThrowIfCancellationRequested();var r=new Record{Fields=fields,N=n};if(r.State!="S")continue;
                    for(int i=0;i<n;i++)if(!c.Columns[i].Key&&c.Columns[i].Aggregate==AggregateKind.DistinctJoin&&!r.Empty(i))w.Add(r.Key,i.ToString("D4",Inv),r.Canon(i),r.Sequence,r.Raw(i));
                }
                string sorted=DiskRows.Sort(input,root,delegate(string[]a,string[]b){for(int i=0;i<4;i++){int x=String.CompareOrdinal(a[i],b[i]);if(x!=0)return x;}return 0;},sortBudget,token);
                string unique=Path.Combine(root,"join-unique.rows");
                using(var w=new DiskRows.Writer(unique))
                {
                    string key=null,col=null,value=null;
                    foreach(var p in DiskRows.Read(sorted)){token.ThrowIfCancellationRequested();if(p[0]==key&&p[1]==col&&p[2]==value)continue;key=p[0];col=p[1];value=p[2];w.Add(p[0],p[1],p[3],p[4],p[2]);}
                }
                string ordered=DiskRows.Sort(unique,root,delegate(string[]a,string[]b){for(int i=0;i<3;i++){int x=String.CompareOrdinal(a[i],b[i]);if(x!=0)return x;}return 0;},sortBudget,token);
                using(var w=new DiskRows.Writer(output))
                {
                    string key=null,col=null;JoinBuffer raw=null,canonical=null;
                    foreach(var p in DiskRows.Read(ordered))
                    {
                        token.ThrowIfCancellationRequested();if(key!=null&&(p[0]!=key||p[1]!=col))w.Add(key,col,raw.Finish(),canonical.Finish());
                        if(key==null||p[0]!=key||p[1]!=col){key=p[0];col=p[1];int i=Int32.Parse(col,Inv);string sep=c.Columns[i].JoinSeparator??"";raw=new JoinBuffer(this,c.Columns[i].Name+" 原值去重拼接",sep);canonical=new JoinBuffer(this,c.Columns[i].Name+" 比较值去重拼接",sep);}
                        raw.Add(p[3]);canonical.Add(p[4]);
                    }
                    if(key!=null)w.Add(key,col,raw.Finish(),canonical.Finish());
                }
                return output;
            }
            private sealed class JoinBuffer
            {
                private readonly Context owner;private readonly string source,separator;private readonly StringBuilder b=new StringBuilder();private string id;private int segment;private bool any;
                public JoinBuffer(Context context,string label,string sep){owner=context;source=label;separator=sep;}
                public void Add(string value)
                {
                    string addition=(any?separator:"")+(value??"");any=true;
                    if(id==null&&b.Length+addition.Length<=32767){b.Append(addition);return;}
                    if(id==null){id="L"+(++owner.longId).ToString("D10",Inv);Write(b.ToString());b.Clear();}
                    Write(addition);
                }
                private void Write(string value)
                {
                    for(int start=0;start<value.Length;){owner.token.ThrowIfCancellationRequested();int length=Math.Min(30000,value.Length-start);if(start+length<value.Length&&Char.IsHighSurrogate(value[start+length-1]))length--;owner.longs.Add(id,source,(++segment).ToString(Inv),value.Substring(start,length));start+=length;}
                }
                public string Finish(){return id==null?b.ToString():"[超出Excel单元格32767字符；见超长字段明细 "+id+"]";}
            }
            private static string[] Prefix(string value,string[] row){string[] p=new string[row.Length+1];p[0]=value;Array.Copy(row,0,p,1,row.Length);return p;}
            private void Issue(string type,string file,string sheet,string row,string column,string original,string canonical,string note)
            {result.IssueCount++;issues.Add(type,Limit(file,"异常文件"),Limit(sheet,"异常工作表"),row,column,Limit(original,"异常原值"),Limit(canonical,"异常比较值"),Limit(note,"异常说明"));}
            private string Limit(string value,string label)
            {
                value=value??"";if(value.Length<=32767)return value;
                string id="L"+(++longId).ToString("D10",Inv);int part=0;
                for(int start=0;start<value.Length;){token.ThrowIfCancellationRequested();int len=Math.Min(30000,value.Length-start);if(start+len<value.Length&&Char.IsHighSurrogate(value[start+len-1]))len--;longs.Add(id,label,(++part).ToString(Inv),value.Substring(start,len));start+=len;}
                return "[超长文本；见超长字段明细 "+id+"]";
            }
            private void WriteAudit()
            {
                string path=Path.Combine(root,"audit.rows");using(var w=new DiskRows.Writer(path))
                {
                    w.Add("产品","ExcelWorkbench 1.0 / net46 / WinForms");w.Add("任务",c.Mode.ToString());w.Add("状态",result.Summary);w.Add("处理耗时秒（不含独立导出）",result.ElapsedSeconds.ToString("F3",Inv));
                    w.Add("风险说明","大于15位的数值型编号可能已丢失原始精度；应用仅读取存储值，不恢复未知原始数字。风险候选不算可靠命中。公式不计算，仅显式启用缓存，且标记风险。");
                    w.Add("比较规则","默认仅裁剪ASCII边缘空白，统一CRLF/CR为LF，保留内部空白；文本序号不隐式去零。所有导出单元格为真实字符串。");
                    string json=ConfigStore.Serialize(c);for(int i=0,part=1;i<json.Length;part++){int len=Math.Min(30000,json.Length-i);if(i+len<json.Length&&Char.IsHighSurrogate(json[i+len-1]))len--;w.Add("规则JSON片段"+part.ToString(Inv),json.Substring(i,len));i+=len;}
                }
                result.Tables.Add(new ExportTable{Name="规则与统计",Headers=new List<string>{"项目","内容"},RowsPath=path});
                File.WriteAllText(Path.Combine(root,"rules.json"),ConfigStore.Serialize(c),new UTF8Encoding(true));
            }
            private void Report(string stage,long done,long total,string message,bool force=false)
            {if(progress!=null&&(force||watch.ElapsedMilliseconds-lastReport>=150)){lastReport=watch.ElapsedMilliseconds;progress.Report(new WorkProgress{Stage=stage,Processed=done,Total=total,Issues=(int)Math.Min(Int32.MaxValue,result.IssueCount),Message=message});}}
        }
        private sealed class RowLimitException:Exception{public RowLimitException(string message):base(message){}}
    }
}
