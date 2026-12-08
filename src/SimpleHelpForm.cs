using System;
using System.Drawing;
using System.Windows.Forms;

namespace ExcelWorkbench
{
    /// <summary>Offline, concise help for first-time users. No browser or external links.</summary>
    public sealed class SimpleHelpForm : Form
    {
        private readonly ListBox topics = SimpleUi.Identify(new ListBox(), "HelpTopics", "选择帮助分类");
        private readonly RichTextBox content = SimpleUi.Identify(new RichTextBox(), "HelpContent", "离线帮助正文，可复制");
        private readonly string[] titles = new string[] { "第一次使用", "查重和合并", "表头编辑与备份", "整理列数据", "同文件排序", "结果与访问限制" };
        private readonly string[] bodies = new string[]
        {
            @"第一次使用

1. 在“配置任务”中选择文件、工作表、表头行和比较列。
2. 选择保存位置；默认是程序目录下的“结果”文件夹。
3. 点击“开始”，等待状态栏显示完成；结果会在“结果与详情”中自动显示。
4. 要按编号把其他表的一列填到目标表，点主窗口上方“匹配回填（VLOOKUP）…”。先选目标和多个来源、匹配列/取值列/筛选，再预览、另存结果。
5. 需要帮助时按 F1，或点击“帮助 / F1”。

输入文件只读导入；程序只在明确确认后写回源文件。",
            @"查重和合并

“查重并标记”：第一张表是要检查的表，第二张表是对照名单。相同内容会在导出结果中标记。

“合并多个表”：添加文件，确认工作表和清洗后的表头一致，再按列表顺序合并。结果另存，不改原文件。

“匹配回填（VLOOKUP）…”：表1/A是目标；表2可勾选多个工作表，各自指定匹配列、取值列和筛选条件，把通过筛选且匹配的值填入目标列（默认Q）。默认只填空白，同键不同值保留并标记；可显式选首条/末条或覆盖已有值。先完整预览，再另存新的结果，不改源文件。筛选由本窗口条件决定，不使用Excel现有隐藏行/筛选状态。

回填保持目标行序和其他值，追加“回填状态”。公式/错误/超15位numeric等风险不强行回填；长数字文本仍是文本。更改配置须重新预览，源文件变化后须重新读取。结果仅保留值及数字/日期格式，不保留原排版、其他工作表、公式表达式或宏。

看不到按钮时，先在“配置任务”页向下滚动；底部保存位置、开始和取消始终固定可见。",
            @"表头编辑与备份

“编辑 / 插入表头…”可查看导入表头、编辑列名，或选择任意插入表头行。
“删除后续无表头列…”只删除最后一个具名表头右侧连续的空表头尾列，这些列的全部数据也会删除；中间空表头列不会删除。务必核对确认框中的列范围及受影响行数。

这是源文件写回操作：确认框默认选择“否”。插入会下移原有行，不覆盖插入位置的数据。确认后先验证临时副本，再安全提交，并保留修改前的完整备份。提交前取消或选择“否”不会修改源文件；提交后取消不能撤销。

仅删除尾列时，部分已确认的扩展元数据、常量列表验证和不含单元格引用的数字四则公式可通过预检。规则范围按保留列裁剪；不重新计算公式。确认框可能提示移除失效协作保存指针，请先核对。批注 / VML、复杂公式和未知扩展仍可能拒绝；这不是任意工作簿引用修复。

完成后请复制备份路径。需要恢复时先关闭 Excel，保留当前文件，再把备份复制一份并改回原文件扩展名；不要删除唯一备份。",
            @"整理列数据

“整理列数据…”提供两种规则：
• 补齐两列：同一行只有一侧为空时补齐；不会覆盖两侧已有内容。安全单元格可能调整显示格式。
• 日期转换：先预览，再统一日期显示。七位数字可按 2026123 → 2026-1-23 或 2026123 → 2026-12-3 解释；两位年份按所选整百基数解释。

默认严格模式遇到风险会阻止写回；明确允许部分处理后，异常原文保持不变。",
            @"同文件排序

查重时只有确认两侧是同一物理文件，才可勾选“同文件：重复组优先并整行排序”。
排序按待查列自身的重复组，整行一起移动，其他行保持原序。同表同列会排除自身命中；不同表或不同列仍按对照规则标记。",
            @"结果与访问限制

默认结果：程序目录下的“结果”文件夹；临时工作文件在“工作目录”。程序启动时会尝试创建这两个目录。

结果另存不会修改输入文件。若程序目录不可写，请将整个程序移动到有写入权限的位置后重新启动。若选择结果、打开结果或写回源文件被拒绝，请查看“结果与详情”中的完整原始错误、程序路径和实际文件路径，请手动将正在操作的文件移动至程序所在路径后重新选择并重试；程序不会自动搬动文件或修改权限。"
        };
        public SimpleHelpForm()
        {
            
            Name = "SimpleHelpForm"; AccessibleName = "Excel 查重与合并新手帮助"; Text = "Excel 查重与合并 · 新手帮助";
            Font = new Font("Microsoft YaHei UI", 9F); AutoScaleDimensions = new SizeF(96F, 96F); AutoScaleMode = AutoScaleMode.Dpi;
            MinimumSize = new Size(720, 480); Size = new Size(860, 580); StartPosition = FormStartPosition.CenterParent; ShowInTaskbar = false;
            TableLayoutPanel layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(10), ColumnCount = 2, RowCount = 2 };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 170)); layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
            topics.Dock = DockStyle.Fill; topics.IntegralHeight = false; topics.SelectedIndexChanged += delegate { ShowTopic(); };
            foreach (string title in titles) topics.Items.Add(title);
            layout.Controls.Add(topics, 0, 0);
            content.Dock = DockStyle.Fill; content.ReadOnly = true; content.BackColor = Color.White; content.BorderStyle = BorderStyle.FixedSingle; content.ScrollBars = RichTextBoxScrollBars.Vertical; content.DetectUrls = false;
            layout.Controls.Add(content, 1, 0);
            FlowLayoutPanel actions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
            Button close = new Button { Name = "HelpClose", AccessibleName = "关闭帮助", Text = "关闭", AutoSize = true, MinimumSize = new Size(84, 29) }; close.Click += delegate { Close(); }; actions.Controls.Add(close); layout.Controls.Add(actions, 1, 1);
            // Populate native rich text only after it has its final parent and display settings.
            Controls.Add(layout); topics.SelectedIndex = 0;
        }
        protected override void OnShown(EventArgs e) { base.OnShown(e); SimpleUi.FitToWorkingArea(this); }
        private void ShowTopic() { int index = topics.SelectedIndex; content.Text = index >= 0 && index < bodies.Length ? bodies[index] : "请选择左侧主题。"; content.Select(0, 0); }
    }
}
