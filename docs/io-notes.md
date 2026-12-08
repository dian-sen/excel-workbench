# 工作簿 I/O 实现说明

> 历史 v1 设计/实现资料，按原要求留档。当前 v2 已改为“查重并标记”和“合并多个表”两个简单入口，实际功能、限制和验收结果以 [v2 说明](../README.md)、[界面操作](ui-usage.md)和[当前测试报告](test-report.md)为准；本文中的高级规则与旧性能目标不作为 v2 已实现或已通过的声明。

实现位置：[WorkbookIO.cs](../src/WorkbookIO.cs)，公开类型为 ExcelWorkbench.WorkbookIO : IWorkbookIO；接口沿用 [Contracts.cs](../src/Contracts.cs)，未更改契约。源码使用 C# 5，目标为 .NET Framework 4.6；读取不调用 Excel、COM、ACE 或 AsDataSet，不执行宏或公式。

## 格式、文件与数值边界

| 输入 | 实现与行为 |
|---|---|
| .xlsx / .xlsm | ZipArchive + XmlReader 顺序读取工作表 XML；识别 transitional / strict SpreadsheetML 命名空间。通过包关系定位工作簿、工作表、样式和共享字符串，不假定固定 ZIP 路径。 |
| .xls | 固定 ExcelDataReader 3.6.0 的 net45 程序集，使用 CreateBinaryReader 的前向迭代接口；额外校验 OLE 复合文档并扫描标准 BIFF5/8 的公式和错误记录。 |
| 输出 .xlsx | 使用 ZipArchive 创建容器，固定 DocumentFormat.OpenXml 2.20.0 的 net46 程序集，通过 OpenXmlWriter.Create(Stream) 直接向工作表 ZIP 条目顺序写单元格。 |

读取前同时检查扩展名、ZIP/OLE 魔数；拒绝扩展名与容器不符、XLSB、CSV、非 Excel ZIP、加密 OOXML/OLE、带 FILEPASS 的 XLS，以及不支持的旧 BIFF 版本。.xlsm 中的宏部件只产生警告，不加载执行；导出不保留 VBA、签名、外链、图表、原样式、合并定义或工作簿业务对象。

OOXML 数字的 CellData.Raw 直接保留 v 元素的 XML 字面值，例如 1.23E+2 不先转换成 double 再格式化。只以 double 做有限性/语法验证，不用其结果替换原文。标准数值、布尔、错误、字符串和 ISO 日期分别设置 Kind；数值日期仍为 Number，由上层使用 Format 与 Date1904 识别转换；t=d 保留 ISO 日期文字并标为 Date。

读取 numFmts、cellXfs 和内置格式标识。自定义格式保留原代码；常用内置格式给出对应代码，部分区域日期格式归为日期/时间代码，未知内置格式记为 builtin:<id>。本层不模拟 Excel 的区域化显示文本，也不恢复 Excel 已损失的数值精度。

## 字符串、公式、坐标与空行

共享字符串按顺序写入独立临时目录中的 UTF-8 数据文件及 Int64 偏移索引；索引本身也存磁盘，随机读取不需要把全部偏移保存在内存。FIFO 小缓存同时限制为 64 项和 262144 个 UTF-16 字符。共享字符串索引越界或损坏立即报错。内联字符串和共享富文本连接各个 t 元素，忽略拼音标注 rPh；不保留字体等富文本样式。

OOXML 的 _xHHHH_ 按一次转义规则解码；输出对文字中原有的这类序列保护下划线，并编码 XML 不允许的控制字符与 CR，避免 CR/CRLF 被 XML 换行规范化改变。LF、TAB、空格、前导零、长数字文字、完整 Unicode 代理对可原样保存。不完整代理对、解码后的文本超过 32767 个 UTF-16 代码单元、异常字符串记录均明确失败，不截断。字节预算不等同于可处理任意恶意巨大 XML 文本节点的硬内存承诺。

Formula 表示检测到公式，HasCachedValue 表示存有可读取的缓存值；缺失缓存带明确警告。本层始终保留公式身份和现有缓存，不按 UseFormulaCache 改写数据，也不计算公式；是否可用缓存由上层决定。错误单元格保留错误类型与错误文字，不能当空白跳过。

单元格用实际列坐标组成稀疏行，不把第 N 个存储单元格误认为第 N 列；拒绝重复/倒退坐标与越界行列。SheetInput.Columns 为从 0 开始的源列索引，SourceRow.Cells 严格按 JobConfig.Columns 的顺序返回，未映射或缺失的列补 Empty。文件、工作表和原始 1 基行号保留。

只有不含公式、错误或非空存储值的行才视为真正空行并跳过；空格不在 I/O 层清洗。即使一行只有未映射列有内容，也保留该源行，避免把清洗/业务空值规则混入读取层。合并单元格只读实际存储值，通常只有左上角有值，不向其他单元格填充；元数据统一给出此限制的警告。

## XLS 的补充识别和限制

XLS 数字按 double.ToString("R", InvariantCulture) 输出；日期使用 ExcelDataReader 返回的 DateTime，以无时区 ISO 文本输出，另带格式及 1904 日期系统标记；TimeSpan 使用总天数的 roundtrip 数值。XLS 中已存储为浮点数的长编号无法恢复到原始十进制输入，不得把 roundtrip 表示解释为精度恢复。

ExcelDataReader 本身不公开所有公式/错误身份。辅助扫描器从经过 FAT/DIFAT、目录链、MiniFAT 与短流边界校验的 Workbook/Book 流中提取标准 BIFF5/8 FORMULA、BOOLERR 和公式缓存错误标记。标记以磁盘行头与链接记录索引保存，读取时只加载当前行的标记。标准公式缓存数字与标准错误可区分；不保证识别非标准扩展中的全部公式。每个 XLS 单元格及预览警告都明确附带“只读取存储值、不计算公式；非标准扩展不保证识别”的说明。

XLS 预览虽然只保存有限行，但 OLE/BIFF 安全扫描仍需顺序扫描工作簿流；ExcelDataReader 也可能在创建或切表时读取其自身索引或共享字符串。不会创建整个工作表 DataTable；其内部 SST、CFB FAT、ZIP 目录、样式及表名元数据仍可能占用与文件相关的内存，不能把 MemoryBudgetMb 当作本层可强制执行的进程内存上限。

## 预览与正式读取

Inspect(path, headerRow, previewRows, token) 枚举所有可读取的数据工作表，包括隐藏工作表，不把图表页当数据页。每张表最多保存表头加 199 条后续物理行，合计最多 200 行；请求值被限制到此范围。表头之前的行需顺序跳过；数据很稀疏时，原行号窗口内实际预览可能更少。RowHint 来自维度或读取器元数据，不作为准确总量或正式校验依据。损坏在未预览部分的工作表会在正式读取时报告，预览成功不代表全量通过。

接口没有预览用 JobConfig，故 Inspect 使用 1 GiB 展开预算、16384 列格式上限和系统临时目录。正式 Read 按传入 MaxExpandedBytes、MaxColumns、MaxRowsPerRole 校验；OOXML 行列上限为 1048576 / 16384，XLS 为 65536 / 256。MaxRowsPerRole 在本层累计当前输入文件所有选中表的非空数据行；同角色跨文件累计仍由父处理流程负责。

OOXML 先核对 ZIP 全部条目的声明展开总量，再对实际读取的 XML 部件做字节上限校验；禁止 DTD，关闭 XML 解析器的外部解析。重复条目、包路径逃逸、外部工作表关系、无效样式索引等明确失败。共享字符串磁盘副本与 BIFF 辅助索引另按同一预算约束。本层不会遇错悄悄丢行；是否允许文件级部分结果由父流程处理。

本层打开调用方提供的路径；当前 Engine 直接读取配置源文件，尚未实现原设计的整批输入快照。预检与执行之间、不同源文件读取之间的更改不受整批快照保护，请使用不再修改的独立输入副本。所有源流为只读且 FileShare.Read，读取期间不允许其他进程以通常共享方式写入/删除该路径。Read 为惰性迭代器，异常可能出现在 MoveNext；调用方提前结束枚举时须 Dispose 枚举器（foreach / using 会处理），使文件和临时索引及时关闭。

## 导出契约与原子提交

ExportTable.Headers 写为第 1 行，RowsPath 使用父流程提供的 [DiskRows.Read](../src/DiskRows.cs) 顺序读取长度前缀 UTF-8 二进制行；不把整个结果载入内存。行比表头短则补空字符串，比表头长则报错，以免隐藏数据。结果列可以比输入 MaxColumns 多，最多遵守 XLSX 的 16384 列格式上限；输入展开预算不错误限制本程序生成的结果 ZIP。

所有表头和业务单元格都写成真实 inlineStr，统一使用一个文本单元格样式（numFmtId 49），不生成公式。因此 =...、+...、@...、-... 开头的值仍为文字，前导零及长数字不会被导出过程数值化。超过 32767 字符立即抛出 InvalidDataException 并清理临时文件；需要保留长拼接结果时，上层须先拆到明细行/表，I/O 不自行改变结果结构。

每张结果表超过 1048575 条数据行时继续创建分片，并重复表头；每个实际工作表最多 1048576 行。表名删除 Excel 禁止字符，限制为 31 个 UTF-16 代码单元，不拆代理对，去除边缘引号，并以不区分大小写的编号后缀消除重复。分片名也经过同一规则处理；最多 65535 张导出页。

输出只允许 .xlsx；按规范化绝对路径、Windows 不区分大小写比较，拒绝覆盖 config.Inputs 中配置的源路径或任何 RowsPath。父流程必须保留原始输入路径用于此保护，不应只把快照路径留在配置。用户确认覆盖已有结果的 UI 由父流程负责。

先在目标目录用随机唯一名称创建 .tmp.xlsx；ZipArchive 与 SDK 流写入器直接写各工作表、工作簿和样式，另写内容类型与包关系。关闭全部 ZIP 条目及归档后重新打开，核对实际表数、名称、连续行号、列数、单元格数量、全部为文本且无公式。通过后对已有目标使用 File.Replace，新目标使用同目录 File.Move。不使用“先删目标再写”的回退。该实现依赖目标文件系统支持相应的同卷原子操作；如果 Replace 不受支持或文件被占用，就报错并保留现有目标。

取消在源扫描、XML/BIFF 记录、行、写出批次及提交前检查。提交前取消或校验失败保留原目标，并在 finally 清理本次临时输出。提交完成后的取消不回滚已提交文件。临时索引目录只删除本次创建的 io_<GUID>；关闭流后清理属于尽力操作，文件被外部程序锁住或权限变化时可能留待人工清理。异常保留取消、参数、不支持、数据损坏、权限和一般 I/O 等类别，并提供中文上下文。

Read 的工作目录参数用于存放磁盘索引；Inspect 因契约无工作目录参数使用 Path.GetTempPath()。运行账户需要可写临时目录与目标目录；不得依赖提升权限。测试机系统 TEMP 曾拒绝写入，实测使用仅对测试进程生效的 workspace 私有 TEMP/TMP，没有修改主机权限。

## 已执行的针对性验证

[IOTests.cs](../tests/IOTests.cs) 提供 IOTests.Run()，以实际 ZIP/OOXML 与自行构造的 OLE/BIFF 常规流、短流文件验证，不只用内存 mock。2026-12-05 在开发机使用 Framework 编译器 /langversion:5 完成独立构建，并得到：

    IOTests PASS: 77 assertions (real OOXML/OLE/BIFF files)

覆盖：数字 XML 原文、1900/1904 与格式、共享/内联富文本、公式有/无缓存、错误、布尔、稀疏坐标与映射顺序、多表预览上限、提前释放迭代器、签名/扩展名/加密拒绝、展开/行/列/长度限制、DTD、取消保留原目标与临时文件清理；输出通过 OpenXmlValidator，全部为 inlineStr，表头、表名和输出宽度正确；文字 _xNNNN_、CR/LF/CRLF/TAB、控制字符、32767 字符、中文与补充平面字符精确往返。BIFF 测试覆盖标准公式缓存数字、BOOLERR、公式缓存错误和 1904 日期，以及 FILEPASS 拒绝。

此次导出修复同时避开 Framework System.IO.Packaging 在大部件写出时触发的账户级 IsolatedStorage 溢写路径。旧实现的 x86 100000×24 探针约在 90000 行触发 IsolatedStorageException，而非内存耗尽；没有修改系统权限。新实现重复同一规模，导出、内部校验、Inspect 与全量 Read 读回 100000 行成功，耗时 116.96 秒，探针采样峰值工作集 24.66 MiB，exit 0；[正式记录](../records/io-export-100k-x86.log) 说明了口径和诊断。修复后 x86 的 77 条 I/O 断言再次通过，包括 SDK OpenXmlValidator。

现有四模式 100000×20 性能测试的实际结果记录在 [performance-x86-iozip.log](../records/performance-x86-iozip.log)。百万行分片分支已实现，但上述 I/O 断言和 100k 探针未实际生成百万行分片。开发机测量不代表 Server 2008 SP2 目标机或跨系统存储环境验收；x86/x64 全应用最终构建与目标机验证由主流程另行记录。
