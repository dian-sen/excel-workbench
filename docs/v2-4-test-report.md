# 2.4 测试报告

记录日期：2026-12-06（Asia/Shanghai）。本轮对应程序目录下的结果 / 工作目录、访问错误提示、后段无表头数据列保留、安全元数据与窗格处理、离线帮助及配置 / 结果布局。

**当前状态：最终 r3 的 x86 / x64 构建、各 18 个核心套件、4 个 STA 界面套件、十万行规模回归和一次正式 EXE 启动检查全部通过；三包已生成并完成解压回归与源码离线重建。** 包结果以[外置发布验证日志](../records/history-v2.4/final-verification.log)为准。本报告仅记录本次开发机日志，不把它当作 Windows Server 2008 SP2、实际 .NET 4.6 或目标机原生 DPI 验收。

## 环境与冻结输入

[本轮主机记录](../records/v2-portable-host.log)：Windows 10 专业版 10.0.19045 x64；Intel Core i5-7200U，2 核 / 4 线程，8253672 KiB 可见内存（约 7.87 GiB）；.NET Framework 4.8.09037，Release 533325；工作区位于 C: NTFS。不是原设计的 Server 2008 / 4 GiB / HDD 基线机。

技术基线仍为 C# 5、WinForms、完整 .NET Framework 4.6。最终[构建日志](../records/v2-final-r3-build.log)显示 Framework csc、`/langversion:5 /noconfig /nostdlib+`、18 个固定 net46 引用、30 份应用源码，分别生成 x86 / x64 的应用和测试 EXE。固定 Open XML SDK 2.20.0 net46、ExcelDataReader 3.6.0 net45、NPOI 2.4.1 net45、SharpZipLib 1.3.3 net45；依据见[离线依赖证据](dependency-evidence.md)。

[应用与测试冻结清单](../records/v2-portable-source-freeze.log)覆盖 58 个源码 / 配置 / manifest 输入；[构建输入冻结](../records/v2-portable-build-inputs.log)覆盖 368 个 scripts / vendor 文件。发布时须重新核对摘要与完整文件集合。冻结后仅编辑报告及用户说明，不改变这些构建输入。测试进程 TEMP/TMP 只指向独立工作区，不修改全局环境、ACL、信任策略或安装运行时。

## 最终核心回归

[x86 核心日志](../records/v2-final-r3-tests-x86.log)和[x64 核心日志](../records/v2-final-r3-tests-x64.log)均以 `ALL REQUESTED TEST SUITES PASSED` 结束。每架构 18 个套件全部通过：Normalization、Engine、IO、Integration、SimpleWorkflow、HeaderEditing、SimpleFileActions、SimpleXlsHeader、SimplePathSafety、TemporaryStorage、SimpleDateConversion、SimpleDataEditing、SimpleSelfSort、PortableWorkspace、HeaderCompatibilityUnit、HeaderCompatibilityAcceptance、LateColumnInspection、PortableIntegration。

| 本轮专项 | 每架构检查数 | 已验证范围 |
|---|---:|---|
| PortableWorkspace | 321 | EXE 路径独立于当前目录；结果 / 工作目录；默认缓存无外部回退；源与缓存错误分类；原异常与代码保留 |
| HeaderCompatibilityUnit | 17 | 冻结整数边界、拆分 twips、元数据允许项与拒绝项 |
| HeaderCompatibilityAcceptance | 2550 | 9 个聚合真实 ZIP/XML 用例；冻结行列、选区坐标、空扩展 / 已知属性、复杂引用拒绝、精确备份和未修改部件 |
| LateColumnInspection | 57 | P9742 后段列、空 / 重复原始表头、样式空尾列、256 / 257 边界、超过十万行的元数据扫描、XLS 与取消 |
| PortableIntegration | 897 | 1900 / 1904 原书的晚列补齐和日期；原表头 / 空尾占位过期保护；引擎默认 / 显式缓存；分页器筛选、取消、释放与失败清理 |
| 既有功能 | SimpleWorkflow 11244；HeaderEditing 1331；XLS 表头 91 | 查重、合并、长编号、不可见字符、格式和类型、表头改名 / 插行 / 删尾列及完整回读 |
| 其他回归 | IO 77；文件动作 81；路径 261；缓存 367；日期 1225；列写回 295；整行排序 194170 | 真实 OOXML / BIFF8、硬链接 / junction（原生组无跳过）、输入保护、备份、严格 / 部分处理、取消与顺序 |

计数是各套件的断言或检查，含完整单元格遍历，不解释为独立业务场景数。权限拒绝包含注入的异常以及真实目录 / 文件冲突；没有以修改主机 ACL 的方式模拟所有拒绝。旧缓存套件中的候选链属于显式 helper 测试，不能解释为产品默认仍回退系统 TEMP；新默认路径由 PortableWorkspace / PortableIntegration 单独验证。

### 行为与安全边界

- 默认在 EXE 目录创建“结果”和“工作目录”。外部可读 / 只读源可用于普通查重和合并；实际源拒绝提示手动移文件，程序工作区失败提示移动整个程序。源读取、进度及取消异常不冒充缓存写入失败；HResult、Win32 原因及实际路径保留。程序不自动移动文件、改权限或提权。
- 导入检查扫描所有物理行后确定含值列范围；晚出现的列补空表头占位并警告，不按前 5 行推断完整宽度；256 列以外的真实值 / 公式 / 错误明确拒绝。只有样式的空尾格不扩宽。执行阶段的十万行上限独立保留。
- 元数据只允许明确的无坐标属性：row / sheetFormatPr 的有限非负 x14ac:dyDescent、worksheet 的合法 xr:uid、mc:Ignorable 等；目标 / 工作簿非空 extLst 仍拒绝，不因命名空间熟悉而自动放行。普通 frozen / frozenSplit 按整数行列数调整，split 原始 twips 字符串保留；pane 与普通 selection 的坐标规则区分。
- 表头或列数据写回仍先预览、确认、冻结请求和源身份，再验证临时副本、原子替换并保留整个原件备份。取消 / 失败保持原源及已有结果；过期表头、源变化、复杂引用和未知关系不静默修改。
- 长数字文本 / 前导零保留真实文本；numeric 超过安全精度只提示风险，不声称恢复丢失数字。清洗选项与原文分离，日期系统、公式 / error、风险参考名单和 B 逐行查询继续回归。

## 最终 STA 界面回归

[x86 界面日志](../records/v2-final-r3-ui-x86.log)、[x64 界面日志](../records/v2-final-r3-ui-x64.log)均有四套通过和总通过结束标记。

| 套件 | 每架构断言 | x86 秒 / 心跳 | x64 秒 / 心跳 |
|---|---:|---:|---:|
| 基础查重 / 合并 | 50 | 14.722 / 287 | 67.469 / 62 |
| 表头与同源刷新 | 173 | 24.047 / 546 | 22.268 / 462 |
| 补齐 / 日期 / 排序开关 | 159 | 8.467 / 91 | 7.056 / 44 |
| 帮助、布局和结果 / 错误导航 | 638 | 24.658 / 75 | 20.741 / 74 |

真实 STA 消息循环覆盖导入、执行、确认默认 No、源备份提交、取消和同源刷新；主窗与整理列数据子窗帮助按钮、F1 复用、关闭再开和六类内容都运行。每架构 18 个布局组合覆盖主窗 / 子窗在 960×640、1180×700、1366×768 与模拟 100 / 125 / 150% 字体 / 布局缩放：单层配置滚动、固定操作区、独立结果 / 原始错误页、完整可复制错误。

另外检查了本次 DrawToBitmap 产出的部分截图，确认整理子窗长源路径可横向滚动、工作表说明不再被换行挤压。截图来自测试控件绘制，不等同于生产 EXE 的原生桌面截图。模拟缩放不是更改 Windows DPI；最小尺寸与较大字体组合下可见表格区域有限。心跳仅证明消息循环曾执行，不能宣称 200ms 延迟、帧率或人工 / 原生 DPI 全面验收。原生保存框点击、Explorer 打开、完整字段往返及目标机视觉均未在本轮完成。

[正式 EXE 启动记录](../records/v2-final-r3-native-startup.log)：从 `C:\` 当前目录独立启动最终 x86 / x64 主程序，均观察到版本 2.4.0.0 的实际主窗口句柄与正确标题；核对 EXE 目录下的“结果”和“工作目录”，正常关窗退出码均为 0，EXE 摘要前后相同。本次观察窗口出现为 2.203 / 6.776 秒，仅为一次检查器观测，不是启动 SLA 或人工视觉验收。首轮检查器在 WaitForInputIdle 后立即读窗口而过早判失败；[首轮记录](../records/v2-final-r3-native-startup-before-wait-fix.log)保留，修正为有界等待实际窗口后重新通过，未改产品二进制。检查只关闭自己启动的进程。

## 十万行方法与结果

最终 r3 的两架构依次运行 `--simple-performance` 和 `SimpleHeaderScaleTests SimpleDataScaleTests`，架构之间不并行。确定性数据在测试中生成为 .xlsx，随后独立全量回读，来源不是用户工作簿；本轮规模耗时不外推为 .xls / .xlsm 的性能验收。规模阶段已全部完成，下面的数字来自四份最终日志。

普通查重使用 A / B 各 100000 行 × 20 列，预计 80000 命中 / 20000 未命中；合并为两张各 50000 行 × 20 列。包含 18 位文本、前导零、数值和以等号开头的普通文本。操作计时含读取、快照、处理、导出和内部校验；数据生成在计时外，独立全量回读另列。CPU 覆盖操作与独立回读；Working Set 在进度与结尾采样，进程生命周期峰值不是单阶段峰值，未测单阶段 Private Bytes 硬峰值。

普通查重 / 合并的最终两架构数据已完成：[x86 普通规模日志](../records/v2-final-r3-simple-scale-x86.log)、[x64 普通规模日志](../records/v2-final-r3-simple-scale-x64.log)。

| 操作 | x86 操作秒 / 独立回读秒 | x64 操作秒 / 独立回读秒 | x86 Working Set 最大采样 MiB | x64 Working Set 最大采样 MiB |
|---|---:|---:|---:|---:|
| B 对 A 逐条查询并导出 | 114.956 / 49.236 | 123.625 / 56.694 | 28.2 | 31.7 |
| 两表各 50000 行追加导出 | 87.961 / 44.299 | 88.490 / 61.462 | 25.6 | 28.6 |

每架构两项均独立验证全部行及 2100000 / 2000000 个单元格。查重 CPU 为 x86 140.938 / x64 145.359 秒，合并 CPU 为 110.938 / 111.016 秒，均含操作与独立回读，不能当作纯处理 CPU。进程生命周期 Working Set 峰值为 x86 28.2 / x64 32.1 MiB，不是各操作峰值。

表头与列整理分别覆盖 100000×20（另有尾列 / 插行边界），修改源表头、删除尾列、修改后合并、插入表头、双向补齐、五种日期输入、40000 对远距离重复组及 20000 唯一行整行排序。每阶段含预览、写入、内部校验和提交；生成及独立全量回读另计。Private Bytes / Working Set 每 100ms 抽样，最大采样值不是严格瞬时峰值。

表头大文件三个阶段的最终记录如下；每阶段后均完成 100001 行、2000020 单元格独立回读：

| 表头阶段 | x86 操作秒 / Private / Working MiB | x64 操作秒 / Private / Working MiB |
|---|---:|---:|
| rename-and-delete | 146.782 / 15.9 / 24.9 | 119.195 / 26.5 / 27.1 |
| append-after-edit | 108.135 / 16.2 / 25.9 | 76.903 / 26.7 / 28.5 |
| insert-header | 174.090 / 16.2 / 26.2 | 131.975 / 26.9 / 28.7 |
| 阶段独立回读秒 | 18.834、26.675、22.007 | 22.426、22.037、17.166 |

列整理三个阶段的最终记录如下；前两阶段回读 100001 行、2000020 单元格，整行排序回读 100001 行、2100021 单元格：

| 列整理阶段 | x86 操作秒 / Private / Working MiB | x64 操作秒 / Private / Working MiB |
|---|---:|---:|
| fill-two-columns | 249.762 / 17.4 / 27.0 | 190.346 / 28.3 / 31.0 |
| convert-date-column | 286.919 / 17.0 / 26.3 | 189.331 / 28.4 / 30.5 |
| self-duplicate-whole-row-sort | 168.688 / 31.2 / 40.4 | 111.499 / 48.5 / 47.5 |
| 阶段独立回读秒 | 23.973、28.954、31.671 | 20.064、19.121、24.009 |

表头套件总耗时为 x86 532.736 秒、x64 417.720 秒；列整理套件总耗时为 x86 799.654 秒、x64 560.150 秒。每架构的断言、全量回读、备份哈希和源顺序检查均通过。

**规模结果：本轮双架构各一次工程回归，全部通过。** OS 缓存未清空，桌面及系统活动不隔离，x64 规模测试期间另有短暂的正式 EXE 启动检查；这些结果不替代 3 冷 / 3 热重复、固定目标机、磁盘 / 临时空间峰值、完整 CPU 分阶段记录或取消时延分布，因此不宣称原设计 SLA 已通过。旧 2.3 耗时不替代本轮结果。

## 失败、修正和证据追溯

首次联合检查发现 wrapped FileNotFound / DirectoryNotFound 摘要退化为笼统提示，原[首轮界面日志](../records/v2-final-ui-x86.log)保留。修正生产界面：仅在异常链无缓存 / 工作区 / 访问拒绝时显示“找不到文件或文件夹，请重新选择”；原异常和路径另列完整详情。

随后[第二轮界面日志](../records/v2-final-r2-ui-x86.log)中前三套通过，第四套在已有控件之后重复设置 WinForms 异常模式，抛出 InvalidOperationException。修正仅涉及测试入口：在任何套件创建控件前统一设置 ThrowException，移除第四套的重复初始化；保留所有断言、异常输出、退出码 1 和异步异常再抛。最终 r3 全套重新通过，未用局部结果拼接成总通过。两个旧冻结清单保留为诊断历史，不是当前冻结。

其它早期局部构建和独立组件测试只用于诊断；[2.3 报告](v2-3-test-report.md)与旧 v2-data / v2-header 记录仅作历史追溯。

## 包与目标机验收

**包状态：PASS。** [发布验证日志](../records/history-v2.4/final-verification.log)记录 x86 / x64 / source 三包的外层与内层 SHA256、禁止项、完整文件集合及 2.4.0.0 版本全部通过：应用包各 122 项、源码包 522 项。解压 EXE / 配置 / 依赖与最终 r3 受测二进制一致；解压后各架构重跑全部 18 核心与 4 STA。源码包的 58 项应用 / 测试输入及 368 项 scripts / vendor 输入摘要、完整集合通过，随后固定 Framework 离线重建两架构，再跑全部核心与四 STA，均通过。重建配置和依赖 DLL 逐字节相同；旧编译器 EXE 不承诺逐字节重现。压缩包保留打包前报告快照（包状态 PENDING）；本段为验证完成后的工作区补充，不重写已验证归档。最终下载、字节数、摘要及适用范围见[交付说明](../records/history-v2.4/交付说明.md)。

Windows Server 2008 SP2 完整桌面（非 R2、非 Server Core）、真实 .NET 4.6 安装 / 运行、目标机原生 DPI、网络盘及正式性能验收仍为 **NOT_TESTED**。步骤与待执行清单见[安装与目标机验证](install-and-target-verification.md)。
