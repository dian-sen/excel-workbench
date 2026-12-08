using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    public sealed partial class MainForm
    {
        private UiPreflight CheckJob(JobConfig snapshot, CancellationToken token)
        {
            UiPreflight check = new UiPreflight();
            List<string> errors = ConfigStore.Validate(snapshot);
            if (string.IsNullOrWhiteSpace(snapshot.OutputPath)) errors.Add("请选择完整的 .xlsx 导出路径。");
            else if (!Path.IsPathRooted(snapshot.OutputPath)) errors.Add("导出路径必须是完整路径，例如 C:\\结果\\整理结果.xlsx。");
            foreach (string error in errors) { check.Valid = false; check.Notes.Add("错误：" + error); }
            check.Notes.Add("预检只检查每表前 40 行，界面最多展示 200 个单元格样本；全量检查在处理阶段执行。");
            check.Notes.Add("内存预算 " + snapshot.MemoryBudgetMb + " MB 为排序/索引缓冲预算，进程总内存会包含工作簿读取等额外开销。");
            check.Notes.Add("每侧最多 " + snapshot.MaxRowsPerRole.ToString("N0") + " 行；最多 " + snapshot.MaxColumns + " 列。未知总量不显示百分比。");
            if (snapshot.UseFormulaCache) check.Notes.Add("注意：允许读取公式缓存值，程序不重新计算公式；缓存可能陈旧。");
            else check.Notes.Add("公式缓存未启用；遇到公式值会按核心校验规则记录问题。");
            if (snapshot.AllowPartial) check.Notes.Add("注意：已允许部分结果。发生可恢复错误或超限时可能产生不完整结果；完成后会醒目标记。");
            if (snapshot.IncludeEmptyKeys) check.Notes.Add("注意：已包含空键；空键可能形成同一组，请核对键列必填设置。");
            if (snapshot.ExportCleanValues) check.Notes.Add("导出选择清洗值；原值和比较值仍在明细字段中可追溯。");
            foreach (ColumnSpec column in snapshot.Columns)
            {
                if (column.Kind == ColumnKind.Identifier && column.AllowNumericIdentifier) check.Notes.Add("标识符“" + column.Name + "”允许数值单元格；Excel 已丢失的长数字精度和前导零不能恢复。");
                if (column.FixedWidth > 0) check.Notes.Add("列“" + column.Name + "”显式使用固定宽度 " + column.FixedWidth + "，请核对补零含义。");
            }
            foreach (InputSource input in snapshot.Inputs)
            {
                token.ThrowIfCancellationRequested();
                foreach (IGrouping<int, SheetInput> group in input.Sheets.GroupBy(s => s.HeaderRow))
                {
                    token.ThrowIfCancellationRequested();
                    WorkbookMetadata book;
                    try
                    {
                        book = io.Inspect(input.Path, group.Key, 40, token);
                        check.Books[MetadataKey(input.Path, group.Key)] = book;
                        foreach (string warning in book.Warnings) check.Notes.Add("文件提示（" + Path.GetFileName(input.Path) + "）：" + warning);
                    }
                    catch (OperationCanceledException) { throw; }
                    catch (Exception ex) { check.Valid = false; check.Notes.Add("文件错误（" + input.Path + "）：" + ex.Message); continue; }
                    foreach (SheetInput selection in group)
                    {
                        SheetMetadata sheet = book.Sheets.FirstOrDefault(s => s.Name == selection.Name);
                        if (sheet == null) { check.Valid = false; check.Notes.Add("错误：工作表不存在：" + input.Path + " / " + selection.Name); continue; }
                        check.Notes.Add("数据源 [" + input.Role + "] " + Path.GetFileName(input.Path) + " / " + sheet.Name + "；表头行 " + selection.HeaderRow + "；列 " + sheet.Headers.Count + (sheet.RowHint > 0 ? "；行提示 " + sheet.RowHint.ToString("N0") : "；行总数待定"));
                        foreach (ColumnSpec column in snapshot.Columns)
                        {
                            int physical;
                            if (!selection.Columns.TryGetValue(column.Name, out physical) || physical < 0 || physical >= sheet.Headers.Count) { check.Valid = false; check.Notes.Add("错误：无效映射 " + selection.Name + " / " + column.Name); continue; }
                            foreach (List<CellData> row in sheet.Preview)
                            {
                                token.ThrowIfCancellationRequested(); if (check.Samples.Count >= 200) break;
                                CellData cell = physical < row.Count ? row[physical] : new CellData();
                                List<string> notes = new List<string>();
                                if (!string.IsNullOrEmpty(cell.Warning)) notes.Add(cell.Warning);
                                if (cell.Formula) notes.Add(cell.HasCachedValue ? "公式缓存；未重算" : "公式缺少缓存");
                                if (column.Kind == ColumnKind.Identifier && cell.Kind == "Number") notes.Add("数值型标识符：精度/前导零风险");
                                if (cell.Kind == "Error") notes.Add("Excel 错误值");
                                check.Samples.Add(new object[] { Path.GetFileName(input.Path), sheet.Name, column.Name, UiText.ColumnLetter(physical) + " · " + sheet.Headers[physical], cell.Kind, cell.Raw, string.Join("；", notes) });
                            }
                        }
                    }
                }
            }
            check.Notes.Insert(0, check.Valid ? "预检通过。请阅读风险与样本，确认后点击“开始处理”。" : "预检未通过。请修正下列错误，再次预检。");
            return check;
        }

        private async Task PreflightAsync()
        {
            if (busy) return;
            try { CommitEditors(); } catch (Exception ex) { ShowError("编辑值无效", ex); return; }
            JobConfig snapshot = CopyConfig(config); long version = revision;
            SetBusy(true, "后台预检文件、映射和有限样本…");
            try
            {
                CancellationToken token = cancellation.Token;
                UiPreflight check = await Task.Run(() => CheckJob(snapshot, token), token);
                foreach (KeyValuePair<string, WorkbookMetadata> item in check.Books) metadata[item.Key] = item.Value;
                preflightNotes.Text = string.Join(Environment.NewLine, check.Notes);
                preflightGrid.Rows.Clear(); foreach (object[] sample in check.Samples) preflightGrid.Rows.Add(sample);
                checkedRevision = check.Valid && version == revision ? version : -1;
                tabs.SelectedTab = runTab;
                statusLabel.Text = check.Valid ? "预检通过，请阅读样本与风险后开始处理。" : "预检未通过，请修正规则。";
            }
            catch (OperationCanceledException) { checkedRevision = -1; statusLabel.Text = "预检已取消。"; }
            catch (Exception ex) { checkedRevision = -1; ShowError("预检失败", ex); }
            finally { SetBusy(false, null); }
        }

        private async Task RunAsync()
        {
            if (busy) return;
            CommitEditors();
            if (checkedRevision != revision) { ShowNotice("规则已更改，请先预检。 "); return; }
            JobConfig snapshot = CopyConfig(config); long version = revision; bool completed = false;
            ClearResults(); SetBusy(true, "后台处理；总量未知时仅报告计数…");
            try
            {
                CancellationToken token = cancellation.Token; IProgress<WorkProgress> progress = ProgressSink();
                JobResult result = await Task.Run(() => new Engine(io).Run(snapshot, progress, token), token);
                token.ThrowIfCancellationRequested(); jobResult = result; resultConfig = snapshot; resultRevision = version;
                summary.Text = ResultSummary(result); loading = true;
                foreach (ExportTable table in result.Tables) resultTable.Items.Add(new UiChoice<ExportTable>(table, table.Name));
                if (resultTable.Items.Count == 0 && !string.IsNullOrEmpty(result.ResultRowsPath)) resultTable.Items.Add(new UiChoice<ExportTable>(new ExportTable { Name = "结果", Headers = result.ResultHeaders, RowsPath = result.ResultRowsPath }, "结果"));
                if (resultTable.Items.Count > 0) resultTable.SelectedIndex = 0;
                loading = false; tabs.SelectedTab = resultsTab; completed = true;
                statusLabel.Text = result.Partial ? "【部分结果】处理结束，请检查异常、风险及统计后再决定是否导出。" : "处理完成。请检查结果，再单独导出。";
            }
            catch (OperationCanceledException) { statusLabel.Text = "处理已取消，没有生成可导出的新结果。"; }
            catch (Exception ex) { ShowError("处理失败", ex); }
            finally { loading = false; SetBusy(false, null); }
            if (completed && !closeAfterCancel && !IsDisposed) await OpenSelectedResultAsync();
        }

        private static string ResultSummary(JobResult result)
        {
            return (result.Partial ? "【部分结果 / PARTIAL — 不是全量结果】" : "【处理完成】") + "  输入 " + result.InputRows.ToString("N0") + "  输出 " + result.OutputRows.ToString("N0") + "  筛除 " + result.FilteredRows.ToString("N0") + "  问题 " + result.IssueCount.ToString("N0") + "  风险行 " + result.RiskRows.ToString("N0") + "  参考库风险 " + result.ReferenceRiskRows.ToString("N0") + "  用时 " + result.ElapsedSeconds.ToString("0.00") + " 秒" + Environment.NewLine + result.Summary;
        }

        private async Task ExportAsync()
        {
            if (busy || jobResult == null) return;
            CommitEditors();
            if (resultRevision != revision || resultConfig == null) { ShowNotice("规则已更改，旧结果不能导出。请重新预检并处理。"); return; }
            JobResult result = jobResult; JobConfig snapshot = CopyConfig(resultConfig);
            if (result.Partial && MessageBox.Show(this, "当前是部分结果，不能视为全量完成。仍要导出所有已生成的结果及异常表吗？", "确认导出部分结果", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
            if (File.Exists(snapshot.OutputPath) && MessageBox.Show(this, "文件已存在，是否覆盖？" + Environment.NewLine + snapshot.OutputPath, "确认导出", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            SetBusy(true, "后台导出所有结果表；界面筛选不影响导出…");
            try
            {
                CancellationToken token = cancellation.Token; IProgress<WorkProgress> progress = ProgressSink();
                string warning = await Task.Run(() =>
                {
                    io.Export(snapshot.OutputPath, result.Tables, snapshot, progress, token);
                    result.OutputPath = snapshot.OutputPath;
                    List<string> warnings = new List<string>();
                    try { ConfigStore.Save(snapshot.OutputPath + ".rules.json", snapshot); } catch (Exception ex) { warnings.Add("规则副本写入失败：" + ex.Message); }
                    try
                    {
                        JavaScriptSerializer serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue, RecursionLimit = 256 };
                        File.WriteAllText(snapshot.OutputPath + ".summary.json", serializer.Serialize(new { Success = true, Partial = result.Partial, Config = snapshot, Result = result }), new UTF8Encoding(false));
                    }
                    catch (Exception ex) { warnings.Add("统计报告写入失败：" + ex.Message); }
                    return string.Join(Environment.NewLine, warnings);
                }, token);
                summary.Text = ResultSummary(result) + Environment.NewLine + "导出：" + snapshot.OutputPath + Environment.NewLine + "规则与统计：同路径 .rules.json / .summary.json" + (warning.Length > 0 ? Environment.NewLine + warning : "");
                statusLabel.Text = (result.Partial ? "【部分结果】" : "") + "导出完成：" + snapshot.OutputPath;
                if (warning.Length > 0) ShowNotice("工作簿已导出，但附加文件未全部保存：" + Environment.NewLine + warning);
            }
            catch (OperationCanceledException) { statusLabel.Text = "导出已取消，请检查输出路径；处理结果仍可查看。"; }
            catch (Exception ex) { ShowError("导出失败，处理结果仍保留", ex); }
            finally { SetBusy(false, null); }
        }

        private sealed class UiOpenedTable
        {
            internal IUiPager Pager;
            internal string[] Statuses;
            internal string[][] Rows;
        }
        private async Task OpenSelectedResultAsync()
        {
            if (busy) return;
            UiChoice<ExportTable> item = resultTable.SelectedItem as UiChoice<ExportTable>; if (item == null) return;
            ExportTable table = item.Value; int size = (int)pageSize.Value;
            SetBusy(true, "后台建立分页索引并读取状态…");
            try
            {
                CancellationToken token = cancellation.Token; int statusIndex = table.Headers.IndexOf("状态"); IProgress<WorkProgress> progress = ProgressSink();
                UiOpenedTable opened = await Task.Run(() =>
                {
                    IUiPager next = new UiResultPager(table.RowsPath);
                    try
                    {
                        token.ThrowIfCancellationRequested(); HashSet<string> states = new HashSet<string>(StringComparer.OrdinalIgnoreCase); long scanned = 0;
                        if (statusIndex >= 0) foreach (string[] row in DiskRows.Read(table.RowsPath))
                        {
                            token.ThrowIfCancellationRequested(); if (row.Length > statusIndex && !string.IsNullOrEmpty(row[statusIndex]) && states.Count < 100) states.Add(row[statusIndex]);
                            scanned++; if (scanned % 1024 == 0) progress.Report(new WorkProgress { Stage = "索引结果", Processed = scanned, Total = next.Count, Message = table.Name });
                        }
                        return new UiOpenedTable { Pager = next, Statuses = states.OrderBy(s => s).ToArray(), Rows = next.GetPage(0, size) };
                    }
                    catch { next.Dispose(); throw; }
                }, token);
                DisposePager(); pager = opened.Pager; activeHeaders = new List<string>(table.Headers); activeRowsPath = table.RowsPath; activeStatusIndex = statusIndex;
                loading = true; statusFilter.Items.Clear(); statusFilter.Items.Add("全部状态"); foreach (string state in opened.Statuses) statusFilter.Items.Add(state); statusFilter.SelectedIndex = 0; keyword.Clear(); loading = false;
                resultGrid.RowCount = 0; resultGrid.Columns.Clear();
                for (int i = 0; i < activeHeaders.Count; i++) resultGrid.Columns.Add(new DataGridViewTextBoxColumn { Name = "ResultField" + i, HeaderText = activeHeaders[i], Width = activeHeaders[i].StartsWith("原值::", StringComparison.Ordinal) ? 200 : 155, SortMode = DataGridViewColumnSortMode.NotSortable });
                DisplayPage(0, opened.Rows); statusLabel.Text = "已载入表“" + table.Name + "”，共 " + pager.Count.ToString("N0") + " 行。";
            }
            catch (OperationCanceledException) { statusLabel.Text = "结果表索引已取消。"; }
            catch (Exception ex) { ShowError("无法读取结果表", ex); }
            finally { loading = false; SetBusy(false, null); }
        }

        private async Task FilterResultsAsync(bool reset)
        {
            if (busy || pager == null || string.IsNullOrEmpty(activeRowsPath)) return;
            if (reset) { statusFilter.SelectedIndex = 0; keyword.Clear(); }
            string text = keyword.Text.Trim(); string state = statusFilter.SelectedIndex == 0 || statusFilter.Text == "全部状态" ? "" : statusFilter.Text.Trim();
            if (state.Length > 0 && activeStatusIndex < 0) { ShowNotice("当前表没有状态列，请清空状态或切换结果表。"); return; }
            int size = (int)pageSize.Value; string path = activeRowsPath; int statusIndex = activeStatusIndex;
            SetBusy(true, "后台扫描结果并建立独立筛选缓存…");
            try
            {
                CancellationToken token = cancellation.Token; IProgress<WorkProgress> progress = ProgressSink();
                UiOpenedTable opened = await Task.Run(() =>
                {
                    IUiPager next = text.Length == 0 && state.Length == 0 ? (IUiPager)new UiResultPager(path) : UiFilteredPager.Create(path, text, statusIndex, state, token, (scanned, kept) => progress.Report(new WorkProgress { Stage = "筛选结果", Processed = scanned, Message = "已保留 " + kept.ToString("N0") + " 行" }));
                    try { token.ThrowIfCancellationRequested(); return new UiOpenedTable { Pager = next, Rows = next.GetPage(0, size) }; } catch { next.Dispose(); throw; }
                }, token);
                DisposePager(); pager = opened.Pager; DisplayPage(0, opened.Rows);
                statusLabel.Text = "筛选后 " + pager.Count.ToString("N0") + " 行。导出仍包含全部原始结果表。";
            }
            catch (OperationCanceledException) { statusLabel.Text = "筛选已取消，保留此前视图。"; }
            catch (Exception ex) { ShowError("筛选结果失败", ex); }
            finally { SetBusy(false, null); }
        }

        private async Task ChangePageAsync(int page)
        {
            if (busy || pager == null) return;
            int size = (int)pageSize.Value; long pages = Math.Max(1L, (pager.Count + size - 1) / size);
            page = Math.Max(0, Math.Min(page, (int)Math.Min(int.MaxValue, pages - 1)));
            IUiPager current = pager; SetBusy(true, "后台读取结果页…");
            try { string[][] rows = await Task.Run(() => current.GetPage(page, size)); DisplayPage(page, rows); }
            catch (Exception ex) { ShowError("读取结果页失败", ex); }
            finally { SetBusy(false, null); }
        }
        private void DisplayPage(int page, string[][] rows)
        {
            pageRows = rows ?? new string[0][]; currentPage = page; resultGrid.RowCount = pageRows.Length; resultGrid.Invalidate();
            int size = (int)pageSize.Value; long pages = Math.Max(1L, (pager.Count + size - 1) / size);
            pageNumber.Maximum = Math.Min(int.MaxValue, pages); pageNumber.Value = Math.Min(pageNumber.Maximum, (decimal)page + 1);
            long start = pageRows.Length == 0 ? 0 : (long)page * size + 1;
            pageLabel.Text = "第 " + (page + 1) + " / " + pages.ToString("N0") + " 页 · " + start.ToString("N0") + "–" + ((long)page * size + pageRows.Length).ToString("N0") + " / " + pager.Count.ToString("N0") + " 行";
            if (pageRows.Length > 0 && resultGrid.Columns.Count > 0) resultGrid.CurrentCell = resultGrid.Rows[0].Cells[0];
            ShowRowDetail();
        }
        private void ShowRowDetail()
        {
            int index = resultGrid.CurrentCell == null ? -1 : resultGrid.CurrentCell.RowIndex;
            if (index < 0 || index >= pageRows.Length) { detail.Text = "当前视图没有选中行。原值、比较值及风险可在结果与异常明细表中查看。"; return; }
            string[] row = pageRows[index]; StringBuilder text = new StringBuilder();
            text.AppendLine("视图行 " + ((long)currentPage * (int)pageSize.Value + index + 1).ToString("N0") + " · 全部字段（原值 / 比较值 / 风险）");
            for (int i = 0; i < activeHeaders.Count; i++) text.AppendLine(activeHeaders[i] + "：" + (i < row.Length ? row[i] : ""));
            detail.Text = text.ToString();
        }
        private void DisposePager() { if (pager != null) { pager.Dispose(); pager = null; } }
        private void ClearResults()
        {
            DisposePager(); pageRows = new string[0][]; resultGrid.RowCount = 0; resultGrid.Columns.Clear(); resultTable.Items.Clear(); activeHeaders.Clear(); activeRowsPath = ""; activeStatusIndex = -1;
            jobResult = null; resultConfig = null; resultRevision = -1; currentPage = 0;
            summary.Text = "尚无当前结果。处理与导出是两个独立步骤。"; detail.Clear(); pageLabel.Text = "尚无结果页"; UpdateActions();
        }
        private void OnClosing(object sender, FormClosingEventArgs e)
        {
            if (busy) { e.Cancel = true; closeAfterCancel = true; if (cancellation != null) cancellation.Cancel(); cancel.Enabled = false; statusLabel.Text = "正在取消当前操作，安全结束后关闭…"; return; }
            progressTimer.Stop(); progressTimer.Dispose(); DisposePager();
        }
        private void ShowNotice(string message) { MessageBox.Show(this, message, "Excel 数据整理工作台", MessageBoxButtons.OK, MessageBoxIcon.Information); }
        private void ShowError(string title, Exception error) { statusLabel.Text = title + "：" + error.Message; MessageBox.Show(this, error.Message, title, MessageBoxButtons.OK, MessageBoxIcon.Error); }
    }
}
