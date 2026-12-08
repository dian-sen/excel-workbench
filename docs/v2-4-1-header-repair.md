# v2.4.1 尾列删除修复与验证记录

> 封包前验证记录（2026-12-07，UTC+08:00）：r5 冻结快照的双架构 C# 5 / net46 离线编译、每架构 20 组核心与 4 组 STA 工作流、四个实际工作簿两层副本验证、十万行规模测试均已通过，最新生产代码独立静态补审通过。最终压缩包、解压测试及源码重建在封包后独立验证，结论以同发布目录包外的 `final-verification.log` 为准；本随包报告不预先宣称后续验包通过。

## 问题与修复边界

用户的工作簿在“删除后续无表头列”预检阶段遇到 `System.NotSupportedException` / `HResult=0x80131515`，原因是 `mc:AlternateContent` 被一律按未知坐标扩展拒绝。预检发生在临时副本和安全提交之前，原文件没有因此被改写。错误详情因重复拼接又显示了两遍。

修复保留“先预检、用户确认、验证临时副本、原子写回、完整备份”的流程，不允许忽略安全拒绝。新增扩展兼容仅用于实际删除尾列，不把只改列名、插入行或其他写回功能扩大成任意工作簿引用修复。

| 结构 | 允许的精确子集 / 处理方式 |
|---|---|
| 保存路径 AlternateContent | 限已确认的 namespace、Choice / Requires 和保存路径节点结构；原样保留，不解释或执行路径；未知分支和内容拒绝 |
| 计算特性扩展 | 限指定 URI `{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}` 及明确子节点 / 属性；未知扩展不放行 |
| 协作元数据 | 指定上下文的合法 GUID 可保留；仅有失效保存指针而无真实修订关系 / 部件时移除指针并提前警告；存在实际修订仍拒绝 |
| 本地筛选定义名称 | 限合法本地 `_xlnm._FilterDatabase` 简单矩形且绑定与工作表一致；所选表按保留列裁剪，其他合法绑定原样保留；名称可以独立于 autoFilter 存在 |
| 条件格式 | 限没有引用公式的重复 / 唯一值规则；逐矩形取交集，删除区内整块规则移除，保留属性及格式 |
| 数据验证 | 普通常量列表，或固定 URI `{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}` 下明确的 x14 list + quoted `xm:f` + text `xm:sqref`；逐矩形取交集并更新计数，不把域外规则夹成边界列 |
| 普通排序元数据 | 限已确认的行排序，排序键必须保留；排序范围裁剪，不实际执行排序 |
| 公式与计算链 | 限不含引用 / 函数的普通数字四则公式；保留区公式及缓存原样，不重新计算；安全尾部公式可随确认列删除。有 calcChain 时必须与原已存公式坐标精确对应，只移除被删公式条目，必要时补显式 sheetId 以维持继承绑定；所有公式都保留时计算链部件保持不变。空链、删除后将留下空链、待重写的保留表头格含公式、共享 / 数组公式、复杂公式、链失配及带公式插行仍预写拒绝 |
| 批注 / VML 等 | 本轮仍拒绝。不得为消除提示而静默删除批注、图形或未知部件；用户可在能维护这些结构的软件中整理普通副本后重试 |

尾列删除仍从最后一个清洗后非空表头的右侧开始；中间空表头不删除，待删列内的业务值也会删除，必须核对确认框。无实际删除不冒充删除成功。显示字段不能改写内部确认计划，源路径与文件身份在提交前重新核验。

## 错误与注意事项

- 结构不支持时，状态直接说明“当前操作暂不支持”及具体原因，不误报成文件权限问题。
- 权限、缺失文件、缓存目录异常保持原语义；完整异常类型、HResult、Win32 原码及实际路径仍可复制。
- 原始错误块只追加一次；确认框列出移除失效协作指针等注意事项，默认“否”。
- 提交前取消或失败保持原文件；提交之后的取消不能撤销，备份须另行保留。

## 本轮验证方法与当前状态

| 验证 | 方法 | 当前状态 |
|---|---|---|
| 离线构建 | 用固定 net46 引用、C# 5、固定依赖分别构建 x86 / x64；不 restore / 下载 / 安装运行时 | PASS：r5 双架构，31 个生产源码、18 个固定引用 |
| 合成安全回归 | 独立构造 ZIP / XML，覆盖正反扩展、namespace / Choice / Fallback 伪装、CF / DV / 名称裁剪、公式及计算链、确认计划篡改、取消和源 / 备份不变式 | PASS：两架构各 20 组核心；新增扩展套件各 4511 断言、错误展示各 102 断言 |
| 错误展示与 STA 窗口 | 默认纯测试及真实 ShowError / 原始错误页断言；完整四组 STA 工作流回归 | PASS：两架构各 4 组 STA；含不支持原因、权限 / 缓存优先级及原始错误块只出现一次 |
| 四个实际工作簿副本 | 显式指定输入与全新隔离目录。前三个含 3 / 197 / 0 个公式的原样副本已无可删数据尾列，验证预检接受、零删除且文件不变；另外在明确标注的派生副本上仅新增一个固定测试尾格，再验证实际删除一列、完整备份与原保留区不变。第四个批注 / VML 原样副本须预写拒绝；用户原件只读 | PASS：每架构原样预检 4 份、派生副本实际删除 3 份、预写拒绝 1 份；各 42,253,939 断言 |
| 独立保留校验 | 原源 SHA256 / mtime 前后一致；备份 SHA 等于提交前完整副本；所有未修改 part 的展开 bytes 精确一致；保留区 row / cell 原值、类型、样式、公式、缓存和文本 canonical 一致；仅行缓存范围 spans 允许移除或合法裁剪 | PASS：两架构，四原件 SHA / mtime 不变、三份完整备份与提交前派生基线 SHA 一致 |
| 独立范围校验 | 不以生产私有 helper 当 oracle；分别计算 CF / 普通 DV / x14 DV / FilterDatabase 的矩形集合交集，校验规则属性、公式及 counts | PASS：实际副本覆盖 20 个重复规则、14 个普通验证及 1 个 x14 验证；唯一值规则由合成套件覆盖 |
| 十万行规模 | 每架构依次改名并删尾列、编辑后合并导出、插入表头；全部单元格独立 ZIP / XML 回读 | PASS：每架构 18,600,195 断言；详细计时及采样内存见下表 |
| 交付验包 | 3 个 ZIP 内外 SHA、排除本地业务文件、每架构 8 个应用 / 测试 / 配置 / DLL 文件身份与版本、解压后 20 core / 4 STA、62 个源码及 368 个构建输入冻结、源码包离线重建后 20 core / 4 STA | 封包后单独生成包外 final-verification.log；必须出现 FINAL DELIVERY CHECK PASS 才算完成交付 |
| Server 2008 SP2 / 实际 .NET 4.6 / 原生 DPI | 需要目标机器安装、运行及人工显示检查；开发机不能替代 | NOT_TESTED |

实际工作簿只报告匿名源编号、行列数、规则 / 公式数、hash、不变式和耗时；业务值与私有源文件不进入交付包。原样副本与人为加入固定尾格的派生副本分开报告，原件 SHA、派生基线 SHA 和备份 SHA 不混用；不将派生测试称为未改造真实样本。手动测试入口仅在显式环境参数存在时执行，不在默认回归中扫描用户桌面。

实际样本按测试入口的 Ordinal 文件名顺序匿名编号；下表的行数为 XML 已存 row 节点数，包含表头及已存空行，不冒充数据行数。前三份原样均为 15 列；派生副本只在原有非表头行的第 16 列加入一个固定测试文本格，确认计划实际删除 1 列，编辑后回到 15 列。

| 匿名样本 | 已存 row | 公式 / calcChain | 重复 CF / 普通 DV / x14 DV | 两架构结论 |
|---|---:|---:|---:|---|
| source01 | 11708 | 3 / 3 | 5 / 5 / 0 | 原样零删除；派生删 1 列并通过独立保留校验 |
| source02 | 9500 | 197 / 197 | 0 / 4 / 1 | 原样零删除；派生删 1 列并通过独立保留校验 |
| source03 | 11080 | 0 / 0 | 15 / 5 / 0 | 原样零删除；派生删 1 列并通过独立保留校验 |
| source04 | 11801 | 0 / 0 | 1 / 5 / 0 | 含批注 / VML，按预期预写拒绝，零提交 |

实际副本完整套件耗时为 x86 118.796 秒、x64 95.747 秒，包含克隆、独立读取与保留区校验，不等于单次界面删除耗时。日志分别见 `records/v2-header-repair-r5-real-x86.log`、`records/v2-header-repair-r5-real-x64.log`。

## 性能与兼容性结论边界

基线未变：C# 5 / WinForms / .NET Framework 4.6，固定 Open XML SDK 2.20.0、ExcelDataReader 3.6.0、NPOI 2.4.1、SharpZipLib 1.3.3 的 Framework 构件；无 Office、ACE 或 COM 依赖。目标仍为 Windows Server 2008 SP2 完整桌面（非 R2、非 Server Core）。本轮开发机为 Windows 10 Pro 19045 x64，注册表 `Version=4.8.09037`、`Release=533325`；按微软版本表精确对应 .NET Framework **4.8.1**，以前的“4.8”系列简写不作为精确版本标注。开发机通过不等于目标系统通过。映射依据见[微软：确定已安装的 .NET Framework 版本](https://learn.microsoft.com/en-us/dotnet/framework/install/how-to-determine-which-versions-are-installed)，原始主机字段见 `records/v2-header-repair-host.log`。

本轮在上述主机上按 x86 → x64 顺序各运行 1 次，期间未并行执行另一架构测试，未清空 OS 文件缓存、未隔离整机负载。CPU 为 i5-7200U（2 核 4 线程），可见内存 8,253,672 KiB；主机枚举到 TOSHIBA MQ01ABD100 与 LITEON CV3-8D128，未据此声称固定的标准磁盘吞吐。不能把这些结果当作目标旧服务器、多次冷 / 热统计或 SLA。

规模文件按 `Payload(row,col)` 确定性生成，不使用随机数：100000 数据行 × 20 保留列，另有 1 个待删尾列；插行用例原有 99999 数据行加原表头，新增表头后保留原表头为数据，共 100000 数据行。包含 12 位前导零文本、18 位数字文本、小数、等号开头的字面文本，其余数据列为 32 字符文本；工作表展开 XML 大于 64 MiB。每次输出独立回读 100001 行、2000020 个单元格，核对坐标、类型和精确词面值，完整备份 SHA 另行验证。

| 架构 | 阶段 | 秒 | 采样 Private MiB | 采样 Working Set MiB |
|---|---|---:|---:|---:|
| x86 | 改名并删除尾列 | 109.617 | 16.0 | 25.1 |
| x86 | 编辑后合并导出 | 63.761 | 16.4 | 26.3 |
| x86 | 插入新表头 | 175.822 | 16.4 | 26.2 |
| x64 | 改名并删除尾列 | 156.526 | 26.6 | 27.7 |
| x64 | 编辑后合并导出 | 81.250 | 26.9 | 29.0 |
| x64 | 插入新表头 | 146.550 | 27.1 | 29.3 |

计时用 Stopwatch：改名删列含 Preview + Edit 及内部验证 / 提交，不含此前首次 Select / Inspect；合并含 Select + Run；插行含 Select + Preview + Edit。表中均不含合成生成、外部 SHA 检查和独立回读。完整套件包含这些额外步骤及清理，耗时 x86 423.494 秒、x64 493.115 秒。内存为被测进程按 100 毫秒采样及阶段起止采样的最大值，不是绝对瞬时峰值、整个进程生命周期或整机峰值。规则范围大小、文本长度、不同位数、磁盘和系统负载均会影响结果，不能承诺任意十万行文件固定秒数。

最终运行日志为 `records/v2-header-repair-r5-{core,ui,real,scale}-{x86,x64}.log`；r1–r4 保留早期失败或诊断经过，不代表最终状态。交付日志已转 UTF-8 并脱敏私有路径，原始字节日志另存于不随包的私有目录；源码与构建输入冻结清单未改写。

## 可复现命令

在源码包根目录的 Windows PowerShell 运行；输出目录须使用新路径。以下为复现方法；每项是否已完成及其机器范围以上表和对应日志为准。

```powershell
.\scripts\build.ps1 -Platforms x86,x64 -Compiler Framework -OutputRoot artifacts\v2-4-1-header-repair
.\artifacts\v2-4-1-header-repair\x86\ExcelWorkbench.Tests.exe
.\artifacts\v2-4-1-header-repair\x64\ExcelWorkbench.Tests.exe
.\artifacts\v2-4-1-header-repair\x86\ExcelWorkbench.Tests.exe SimpleUIWorkflowTests SimpleHeaderUIWorkflowTests SimpleDataUIWorkflowTests SimpleUsabilityUIWorkflowTests
.\artifacts\v2-4-1-header-repair\x64\ExcelWorkbench.Tests.exe SimpleUIWorkflowTests SimpleHeaderUIWorkflowTests SimpleDataUIWorkflowTests SimpleUsabilityUIWorkflowTests

# 仅手动实际副本验证：两个变量均须由执行者明确填入绝对路径。
$env:EWB_REAL_INPUT_ROOT = '<实际源工作簿目录>'
$env:EWB_REAL_WORK_ROOT = '<全新且不与源目录重合的测试目录>'
.\artifacts\v2-4-1-header-repair\x86\ExcelWorkbench.Tests.exe HeaderRealWorkbookTests
# x64 必须另用一个全新 EWB_REAL_WORK_ROOT，不能重用已写副本。

# 十万行固定规则合成测试：不读取用户工作簿，两个架构依次执行，避免争用资源。
.\artifacts\v2-4-1-header-repair\x86\ExcelWorkbench.Tests.exe SimpleHeaderScaleTests
.\artifacts\v2-4-1-header-repair\x64\ExcelWorkbench.Tests.exe SimpleHeaderScaleTests
```

交付验包脚本默认为版本 `2.4.1.0`、`records/v2-header-repair-source-freeze.log` 和 `records/v2-header-repair-build-inputs.log`；所有冻结记录须在实施 / 测试源完成后生成，最终结论以本轮外部 `final-verification.log` 为准，不能重写旧版已验证的 ZIP 来冒充新交付。

日常操作见[界面说明](<ui-usage.md>)及[新手帮助](<新手帮助.md>)；安装要求见[安装与目标机验证](<install-and-target-verification.md>)。原 2.4 证据见[历史报告](<v2-4-test-report.md>)。
