# v2.5.1 离线安装与目标机验证

本页用于安装“Excel 查重与合并”以及记录目标机验收。**Windows Server 2008 SP2 / 实际 .NET Framework 4.6 尚未完成实机或虚拟机验收。** 本轮开发机为 Windows 10 / .NET Framework 4.8.1（Release 533325）；2.5.1 仅调整界面并构建应用，未运行自动化测试。v2.5 功能构建、回归和回填边界见[2.5验证记录](<v2-5-test-report.md>)；本轮界面改动见[2.5.1记录](<v2-5-1-ui-repair.md>)。尾列删除历史修复见[2.4.1记录](<v2-4-1-header-repair.md>)，未记录的项目仍为待验证。

## 平台和包的选择

- 技术基线：**C# 5、WinForms、完整 .NET Framework 4.6**。编译固定 net46 参考程序集；目标系统为 **Windows Server 2008 SP2 完整桌面安装，非 R2、非 Server Core**。未装 SP2 的 Server 2008 不在目标范围。
- 运行无需 Microsoft Office、ACE/OLEDB、Excel COM、浏览器或 WebView2。输出可在有查看软件的另一台机器打开；“打开结果文件”按钮依赖 Windows 的 `.xlsx` 文件关联。
- x86 应用包：用于 32 位 Windows，也可在具备 WOW64 的 64 位 Windows 运行；分为 `ExcelWorkbench-x86-no-net46.zip` 与 `ExcelWorkbench-x86-with-net46.zip`。
- x64 应用包：只用于 64 位 Windows；分为 `ExcelWorkbench-x64-no-net46.zip` 与 `ExcelWorkbench-x64-with-net46.zip`。x86/x64 功能相同，都保留 100000 行 / 256 输入列等限制。架构选择看 Windows 位数，不看 Excel 位数。
- 源码和构建资源在[公开仓库](https://github.com/dian-sen/excel-workbench/tree/main)，也可下载[GitHub 自动生成的 main 源码归档](https://github.com/dian-sen/excel-workbench/archive/refs/heads/main.zip)。终端使用者不需要 SDK、NuGet 或编译器；源码归档不是编译程序。

应用包应完整解压，保留主程序 `ExcelWorkbench.exe`、`ExcelWorkbench.exe.config`、`DocumentFormat.OpenXml.dll`、`ExcelDataReader.dll`、`NPOI.dll`、`ICSharpCode.SharpZipLib.dll`，以及文档、示例和许可证；仅 with-net46 版另含原始离线运行时安装器。v2.5.1 应用包不含测试执行文件；测试源码在源码包与本仓库的 `tests/` 中。不要混用不同构建目录的 EXE 和 DLL。固定依赖与来源详见[离线依赖证据](dependency-evidence.md)。

## v2.4 默认目录和访问限制

启动时自动尝试在**主程序所在目录**创建“结果”和“工作目录”。默认 `.xlsx` 输出放在“结果”，输入快照和处理中间文件放在“工作目录”。路径不依赖启动时的当前目录；v2.4 不再沿用旧版 AppData / 系统 TEMP 的自动回退，也不修改全局 TEMP/TMP。请为整个程序目录保留正常读写和足够空间，不要解压到只读介质。

普通查重 / 合并可读取程序目录外的可读源文件，包括只读源；不要求先移动文件。源写回才要求源及其目录可写。实际源访问被拒绝时，界面应保留原始异常、实际文件路径和程序路径，请**手动把正在操作的文件移到程序所在路径**，重新选择后重试；外部结果路径被拒绝可改存默认“结果”目录。若程序的“结果”或“工作目录”创建 / 写入被拒绝，请手动移动整个程序目录到有写权限的短路径后重启。程序不会自动移动文件、改 ACL 或自动提权。占用文件还须先关闭占用程序。

使用完整同版本解压包，标题末尾为“2.5.1”；不要混放不同版本的 EXE、DLL 或配置。按 F1 或“帮助 / F1”可打开离线帮助，随包[新手帮助](新手帮助.md)和[帮助.txt](../帮助.txt)说明日常步骤。历史实现见[2.1 修复记录](permission-fix.md)、[2.2 变更说明](v2-2-changes.md)与[2.3 数据工具规则](v2-3-data-tools.md)，不能替代本轮验证。

## 首次安装

1. 在传输前后核对 ZIP 外层 `SHA256SUMS`，解压后再核对包内清单。旧系统没有 `Get-FileHash` 时，可在验证机使用可信的 SHA256 工具，或使用目标机可用的 `certutil -hashfile <文件> SHA256`；命令不可用时记录未核验，不把它写为通过。
2. 完整解压到普通账号可读写的短路径目录，例如 `C:\ExcelWorkbench`（仅为路径示例，仍以本机权限为准），以便创建“结果”“工作目录”及相应文件。避免目录层级过深；.NET 4.6 仍受传统 Windows 路径长度限制。保留输入快照、磁盘中间结果、临时输出、校验及源文件完整备份空间，所需空间会随表格宽度和内容增长。
3. 检查目标机是否已有兼容的完整 .NET Framework 4.x。若已有能在该系统运行的版本（包括较高版本），这个应用无需再运行包内的 NDP46 安装器；不要把较新兼容版本降级。该应用不会自动安装或替用户更改系统运行时。
4. 如果没有兼容的完整运行时，ExcelWorkbench.exe 将无法启动，Windows 会提示缺少 .NET Framework；先按管理员维护流程安装兼容运行时，再启动程序。确需安装 .NET 4.6 时，no-net46 包需另由管理员获取安装器；with-net46 包中可核对[微软原始离线安装器](../vendor/runtime/NDP46-KB3045557-x86-x64-AllOS-ENU.exe)的哈希与签名，由管理员运行并按提示完成前置条件和必要重启。安装器包含 x86/x64；微软下载页列出 Windows Server 2008 SP2 支持，但本项目尚未在该系统实机验证。
5. 使用普通业务账号双击主程序，应进入“Excel 查重与合并 · 2.5.1”。在“配置任务”选择查重 / 合并；底部保存位置、开始、取消保持固定，在“结果与详情”查看预览或原始错误。检查默认目录创建和 F1 / 帮助按钮，再按[示例入门](../samples/README.md)完成一次小数据导出。此处是验收步骤，并非已运行的证明。

原始运行时文件 SHA256：

```text
b21d33135e67e3486b154b11f7961d8e1cfd7a603267fb60febb4a6feab5cf87
```

已有签名证据显示开发机返回 `Valid`，且记录 `Executed=false`，即核验时未执行安装器。离线目标机的根证书、时钟、补丁和安装状态可能不同，必须另留目标机结果；签名和哈希正确也不代表目标机安装成功。不要关闭签名校验来替代问题排查。

## 安装后如何确认能用

1. “查重并标记”：待查表 B 与对照表 A 分别选文件、工作表、比较列；确认默认路径或另选 `.xlsx`；点击“开始查重并导出”。默认排序关闭，确认结果保留 B 的原列和顺序，末尾新增“查重结果”。另用后段 P9742 等才出现数据的样本，确认扫描完整范围、空表头列占位与醒目警告，导出不丢列；超过 256 列应明确拒绝。
2. “合并多个表”：加入至少两张表，确认表头一致、工作表正确、列表顺序正确；点击“开始合并并导出”。确认只输出一个“结果”工作表、一个表头，数据依次接入。
3. “结果与详情”→“导出预览”只显示前 100 行，“原始错误”提供可复制详情。验证完整文件时使用独立读取工具核对所有数据；v2.5.1 应用包没有测试程序，维护者可按本页末尾步骤从测试源码另行构建。不能只凭预览截图认定所有数据正确。F1 / 帮助按钮应打开六分类离线帮助，不依赖浏览器。
4. 确认普通查重和合并仍拒绝覆盖输入，提交前取消不会替换已有结果。分别验证“选择保存位置”的取消、经典对话框回退、手填完整路径以及“打开所在文件夹”；真实拒绝时应保留具体路径及 HResult／Win32 错误码。对只读目录、被其他程序占用的文件和空间不足场景，记录错误信息及原结果是否完整。
5. 在独立测试副本上验证“编辑／插入表头”和“删除后续无表头列”：确认预览范围、默认取消、原文件写回、旁置 `.header-backup-...bak` 字节与修改前完全相同；重新读取及后续导出使用新表头。插入位置及其后的原有行应下移，上方行保持不动；在首行插入时原首行成为数据行，删除应保留中间空表头列，并明确尾列内数据一并删除。2.4.1 的尾列删除仅兼容已确认保存路径 / 计算特性、常量列表 DV、无引用的重复 / 唯一值条件格式、本地筛选范围及纯数字四则公式和一致的 calcChain；确认框会警告移除失效协作保存指针，不重新计算公式。批注 / VML、实际修订、未知扩展、复杂公式等仍拒绝；不把删尾列兼容当作任意插行或引用修复。只读／占用／不支持结构应明确拒绝，源字节保持不变，错误原因及原始异常块应只显示一次。恢复时关闭 Excel，用备份副本替换对应原文件并保留原扩展名。

6. 在独立测试副本上验证“数据整理”：两列只有一侧是空值或全不可见文本时，补到空侧；双方都有内容则保留双方。确认 18 位文本编号与前导零、普通数值和日期的显示。预览列出无法安全处理的数据，默认严格模式阻止写回；仅在明确勾选部分处理后保留问题单元格并记录数量。日期用 `260120`、`2026120`、`26.1.20`、文本 `1.20`、`2026-1-20` 核对 2026-01-20，缺年默认年须明确设为 2026；普通数值 1.2 不应猜测为 1 月 20 日。确认不合理年份、歧义和无效日期被拒绝，1904 原书不偏移 1462 天，并检查原件 `.data-backup-...bak`。
7. 选择同一物理工作簿作 A/B，启用“同文件：重复组优先并整行排序”。同表同列排除记录与自身的命中，重复组置顶、组内维持原次序，其余记录维持原次序；关闭选项应保持原来的查重及行顺序。使用远距离成对记录核对整行内容没有错位，源文件不因结果排序而改变。不同工作簿不能启用此选项。

输入范围为 `.xlsx/.xlsm/标准 OLE-BIFF .xls`，输出仅 `.xlsx`。不支持加密文件、`.xlsb` 或 CSV；普通另存输出不执行、不保留宏。源表头仅改名通路可在安全检查通过时保留 XLSM 的未修改宏部件，但不执行宏；含宏工作簿的插行／删列会拒绝。查重 A、B 各最多 100000 个数据区域物理行，合并累计最多 100000 行（不含表头、含表内空白行）；每张输入最多 256 列。查重另加标记列可达到 257 输出列。长数字、不可见字符、公式缓存和日期风险的处理见[界面说明](ui-usage.md)。

还须验证主窗口顶栏“匹配回填（VLOOKUP）…”：目标表1/A和多张来源表2、各自匹配列/取值列/筛选、Q列新增/已有、冲突同值/首末、仅空/覆盖、长数字与不可见字符、风险不自动回填、预览改配置失效、另存与取消、十万行目标及累计十万行来源。按[回填用法](<v2-5-fill.md>)记录真实结果，不能以新系统通过代替旧系统验收。

## Server 2008 SP2 验收记录表

下面是**待执行清单，不是通过记录**。至少在实际部署位数对应的环境执行；若要声称同时支持 32 位和 64 位部署，应分别保留结果。64 位系统上的 x86/WOW64 测试不能替代 32 位系统验收。

| 验收项 | 需要保留的证据 | 当前目标机状态 |
|---|---|---|
| 环境身份 | 系统版本/Build、SP2、非 R2、完整桌面、位数、补丁、CPU/内存、工作卷和临时卷 | 未测 |
| .NET 安装 | 安装前状态、安装器哈希/签名、安装日志、退出状态、重启及安装后版本 | 未测 |
| 启动与依赖 | 普通账号能启动；无 Office/ACE；DLL 无缺失；自动创建程序“结果”“工作目录” | 未测 |
| x86/x64 | 各目标位数的实际包哈希、启动日志；64 位系统还记录 WOW64 情况 | 未测 |
| 匹配回填 | 多来源勾选与筛选、键和值列、Q列回填、冲突/风险保护、预览与另存、逐格核对 | 未测 |
| 双入口正常路径 | 查重状态、合并顺序、不可见字符表头、后段 P9742 无表头列占位警告、原列与完整回读 | 未测 |
| 表头源文件编辑 | XLSX／普通 BIFF8 改名、任意位置插行、尾部无名列删除；安全元数据 / 冻结窗格坐标；复杂结构具体拒绝；备份、刷新、失败与取消 | 未测 |
| 数据整理写回 | 两列补齐与原格式风险、日期五例／歧义／1904、严格及部分处理、备份和同源刷新 | 未测 |
| 同文件重复组排序 | 物理自身排除、远距离重复整行相邻置顶、默认关闭、源字节不变 | 未测 |
| 文件动作 | 默认路径、保存对话框正常／取消／回退、中文空格目录、打开结果文件夹、真实拒绝详情和手动移文件提示 | 未测 |
| 边界与风险 | 文本长编号/前导零、数值精度、不同行内空白、公式有/无缓存、1900/1904 日期 | 未测 |
| 错误与取消 | 表头不一致、文件占用、无写权限、路径别名、取消后的原结果和临时文件 | 未测 |
| 界面可用性 | 目标分辨率/DPI、中文、焦点；单层配置滚动、固定按钮、独立结果 / 错误页、F1 六分类帮助；进度、取消与关闭 | 未测 |
| 规模和性能 | 100000 行确定性数据、完整回读、墙钟/CPU/内存/磁盘、重复运行与取消延迟 | 未测 |

归档时记录日期、执行人、机器配置、应用 ZIP 和 EXE 的 SHA256、所用命令、退出码、原始日志、输出校验和未解决问题。仅记录 CLR `4.0.30319` 不足以确定 .NET 产品版本，还需记录注册表 Release/Version。

## 维护者：离线构建与测试入口

以下命令在源码根目录、具备既有 PowerShell 与编译器的开发/封装机执行。它们不是普通用户日常操作，也不构成已经执行的证明。

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\build.ps1
.\artifacts\x86\ExcelWorkbench.Tests.exe
.\artifacts\x64\ExcelWorkbench.Tests.exe
.\artifacts\x86\ExcelWorkbench.Tests.exe SimpleUIWorkflowTests SimpleHeaderUIWorkflowTests SimpleDataUIWorkflowTests SimpleUsabilityUIWorkflowTests SimpleFillUIWorkflowTests
.\artifacts\x64\ExcelWorkbench.Tests.exe SimpleUIWorkflowTests SimpleHeaderUIWorkflowTests SimpleDataUIWorkflowTests SimpleUsabilityUIWorkflowTests SimpleFillUIWorkflowTests
.\artifacts\x86\ExcelWorkbench.Tests.exe SimpleFillScaleTests
.\artifacts\x64\ExcelWorkbench.Tests.exe SimpleFillScaleTests
.\artifacts\x86\ExcelWorkbench.Tests.exe --simple-performance
.\artifacts\x64\ExcelWorkbench.Tests.exe --simple-performance
.\artifacts\x86\ExcelWorkbench.Tests.exe SimpleHeaderScaleTests
.\artifacts\x64\ExcelWorkbench.Tests.exe SimpleHeaderScaleTests
.\artifacts\x86\ExcelWorkbench.Tests.exe SimpleDataScaleTests
.\artifacts\x64\ExcelWorkbench.Tests.exe SimpleDataScaleTests
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\package.ps1 -SkipBuild
```

GUI 测试需要交互式完整桌面。性能用例需单独运行，并在[2.5 验证记录](<v2-5-test-report.md>)记录方法、命令与实际结果；普通回归通过不等于规模性能已经测过。[2.3 测试报告](v2-3-test-report.md)仅是历史记录。`-ExecutionPolicy Bypass` 仅作用于本次进程，不持久修改主机策略。

构建使用 C# 5、`/noconfig /nostdlib+` 和固定 net46 引用，不下载、不 restore、不运行安装器。维护者可在源码仓库执行离线构建；打包脚本在完整 Windows 项目树中默认输出 x86、x64 和 source 三个本地 ZIP 及各自清单。当前 GitHub Release 只附四种 x86/x64 已编译应用包；源码由仓库 main 分支和 GitHub 自动归档提供。已有同名 ZIP 时脚本拒绝覆盖，重复封装应使用新的 `-OutputRoot`。v2.5.1 的应用构建和归档核验见[本轮核验日志](../records/v2-5-1-final-verification.log)和[界面修订范围](v2-5-1-ui-repair.md)，本轮未编译或执行测试程序。[2.5 验证记录](v2-5-test-report.md)与[2.4 报告](v2-4-test-report.md)均为历史记录；未记录的项目保持待验证。
