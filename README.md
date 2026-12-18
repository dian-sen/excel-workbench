# ExcelWorkbench · Excel 查重与合并

ExcelWorkbench 可用于查重、合并表格和多来源匹配回填。网页版和 Windows 桌面版都能离线处理工作簿。

## 资源下载

| 版本 | 下载 | 运行条件 |
|---|---|---|
| 离线网页版 v0.4.1 | **[下载网页版 ZIP（117,550 字节）](https://github.com/dian-sen/excel-workbench/releases/download/v0.4.1/ExcelWorkbench-web-v0.4.1.zip)** · [发布页](https://github.com/dian-sen/excel-workbench/releases/tag/v0.4.1) | Chrome 或 Edge，无需安装，支持未加密的 xlsx |
| Windows 桌面版 v2.5.1 | [选择 x86 或 x64 应用包](#下载-v251) · [发布页](https://github.com/dian-sen/excel-workbench/releases/tag/v2.5.1) | Windows 和完整的 .NET Framework 4.6+ |

### 使用离线网页版

解压下载的 ZIP，用 Chrome 或 Edge 打开其中的 `ExcelWorkbench-Local.html`。工作簿只在本机处理，结果另存为新的 xlsx。压缩包内附使用说明、验证记录和文件校验清单。

[操作指南](browser-local/README.md) · [修复说明与容量限制](browser-local/CHANGELOG-v0.4.1.md) · [验证记录](browser-local/VERIFICATION-v0.4.1.md)

网页版 ZIP 的 SHA256 为 `601b13eaa70b90f57d867adc7bbb57dbca60868feb5253b24712fdc5b913db9e`。

## 下载 v2.5.1

Windows 桌面版的程序文件版本为 2.5.1.0，使用 C# 5、Windows Forms 和 .NET Framework 4.6，不依赖 Microsoft Office、ACE/OLE DB、Excel COM 或浏览器。

从 [v2.5.1 正式发布页](https://github.com/dian-sen/excel-workbench/releases/tag/v2.5.1)下载**已编译的应用 ZIP**。每种架构提供两种包：

| 架构 | 不含 .NET 安装器：已有兼容运行时时选用 | 含 .NET 4.6 离线安装器：供管理员按需安装 |
|---|---|---|
| x86（32 位，或 64 位 Windows 的 WOW64） | [下载精简包，2,924,648 字节](https://github.com/dian-sen/excel-workbench/releases/download/v2.5.1/ExcelWorkbench-x86-no-net46.zip) | [下载含安装器包，68,302,651 字节](https://github.com/dian-sen/excel-workbench/releases/download/v2.5.1/ExcelWorkbench-x86-with-net46.zip) |
| x64（64 位 Windows） | [下载精简包，2,924,572 字节](https://github.com/dian-sen/excel-workbench/releases/download/v2.5.1/ExcelWorkbench-x64-no-net46.zip) | [下载含安装器包，68,302,573 字节](https://github.com/dian-sen/excel-workbench/releases/download/v2.5.1/ExcelWorkbench-x64-with-net46.zip) |

两种包包含相同的已编译程序、配置和四个 DLL。**不含安装器 ≠ 无需 .NET**：所有版本都需要系统已安装兼容的完整 .NET Framework 4.6+。含安装器版也不会自动安装运行时，更不能解除云桌面的 EXE 白名单限制。

开发者可从[仓库源码和资源](https://github.com/dian-sen/excel-workbench/tree/main)浏览，或下载[GitHub 自动生成的 main 源码归档](https://github.com/dian-sen/excel-workbench/archive/refs/heads/main.zip)。归档含完整源码、离线依赖和运行时资源，不是已编译程序；解压后可按根目录 SHA256SUMS 核对文件。

下载应用后核对 [Release SHA256SUMS](https://github.com/dian-sen/excel-workbench/releases/download/v2.5.1/SHA256SUMS)，仓库保留[四个应用 ZIP 的哈希](records/v2-5-1-package-variants-SHA256SUMS)和[包内容核验](records/v2-5-1-package-variants-verification.json)。各应用 ZIP 内也有逐文件清单。GitHub 源码归档不作为 Release 附件；解压后可用仓库根目录的 [SHA256SUMS](https://github.com/dian-sen/excel-workbench/blob/main/SHA256SUMS)核对其每个文件。

应用包还保留说明、示例和第三方许可，**不含测试执行文件**；仅 with-net46 包附带 .NET 安装器。源码和运行资源保留在公开仓库及其 main 源码归档，本次应用包只调整运行时资源和包内说明，程序二进制未变。详见[公开整理说明](docs/github-publication.md)。

## 主要功能

- **查重并标记**：指定目标表 B 与对照表 A 的比较列，保留 B 的原始行序和列，附加查重状态。A 的多次命中不会复制 B 的行；精度或公式缓存等风险会标为“需核对”。可选同一工作簿内重复组优先排序。
- **合并多个表**：按列表顺序追加数据，检查列数、位置和清洗后的表头；保留重复记录及数据区内空白行。
- **多表匹配回填（VLOOKUP）**：每个来源可独立指定匹配列、取值列和筛选。相同键可选同值才回填、首条或末条；默认只填目标空白格。预览后另存 xlsx，保持目标行序并附加状态。
- **表头与列数据工具**：提供表头编辑、插入、受限尾列删除、两列补齐和日期转换。源文件写回先预览、确认并创建完整备份；无法安全处理的复杂工作簿会明确拒绝。

v2.5.1 调整选择框宽度、滚轮行为、文字换行和前五行预览布局；数据规则沿用 v2.5。变更范围见[界面修订记录](docs/v2-5-1-ui-repair.md)。

## 安装与运行

1. 下载与 Windows 位数匹配的 x86 或 x64 ZIP，核对 SHA256 后完整解压到有读写权限的短路径，例如 C:/ExcelWorkbench。保留 EXE、配置、DLL 及随包资源。
2. 目标机需要**完整 .NET Framework 4.6 或更高兼容版本**，且该运行时须支持目标 Windows。已有兼容版本时，无需运行随包安装器，也不要降级现有较新版本。
3. 如果没有兼容运行时，**ExcelWorkbench.exe 无法启动**；程序不会自动安装 .NET。with-net46 包附带 [NDP46 离线安装器](vendor/runtime/NDP46-KB3045557-x86-x64-AllOS-ENU.exe)，no-net46 包不附带它。需要安装时，由管理员核验其哈希、数字签名并按提示处理前置条件和重启。来源与条款见[运行时说明](vendor/licenses/NET-Framework-4.6-RUNTIME-NOTICE.txt)和[微软下载页](https://www.microsoft.com/en-us/download/details.aspx?id=48137)。
4. 双击解压目录中的 ExcelWorkbench.exe。程序在自身目录下创建“结果”和“工作目录”，请预留读写权限及足够磁盘空间。
5. 按 **F1** 或点击“帮助 / F1”打开离线新手帮助。查看导出的 xlsx 需要系统已关联相应的表格软件。

终端使用者无需安装 Office、开发工具或 NuGet，也无需联网。[安装与目标机验证说明](docs/install-and-target-verification.md)包含访问错误、备份恢复和目标机检查步骤。若组织禁止未知 EXE，先阅读[受限 Server 2012 云桌面可用路线](docs/restricted-cloud-desktop.md)：精简包也需要程序准入，不能用扩展直接启动被拦截的桌面程序。

## 快速使用

### 查重并标记

1. 打开“查重并标记”，选择要检查的表 B、对照表 A、工作表、表头行和双方比较列。
2. 查看前五行预览及风险提示，选择新的 xlsx 结果路径。
3. 点击“开始查重并导出”。“结果与详情”显示摘要和结果前 100 行，完整内容写入结果文件。

### 合并多个表

1. 打开“合并多个表”，添加至少两张工作表。
2. 确认表头检查通过，用“上移 / 下移”设定追加顺序。
3. 选择新的 xlsx 路径并开始合并，输出一个“结果”工作表。

### 多表匹配回填

1. 点击主窗口顶栏“匹配回填（VLOOKUP）…”。选择目标表 1/A、目标匹配列和写入列，默认写入 Q 列。
2. 添加多个来源文件及工作表，为每个来源设置匹配列、取值列和筛选规则。
3. 选择同键候选策略和写入方式。默认仅填空白；先预览任务与前 200 行，再另存结果。

详细状态、冲突与风险规则见[回填说明](docs/v2-5-fill.md)；其他操作见[界面说明](docs/ui-usage.md)。[两张示例工作簿及操作步骤](samples/README.md)可用于入门。

## 支持范围与限制

| 项目 | 当前边界 |
|---|---|
| 输入与输出 | 输入 xlsx、xlsm、标准 OLE/BIFF xls；输出 xlsx；不支持加密工作簿、xlsb、CSV |
| 查重与合并 | 查重 A/B 各最多 100,000 个数据区物理行；合并累计最多 100,000 行；每张输入最多 256 列 |
| 匹配回填 | 最多 100,000 行目标、累计 100,000 行来源（筛选前）、128 张来源表；每表最多 256 列；索引约 64 MiB 上限 |
| 长编号 | 保留文本编号及前导零；Excel 数值超过约 15 位有效数字可能已失真，程序不能恢复丢失数字 |
| 公式与宏 | 读取已保存公式缓存，不计算公式；无缓存时阻止不完整导出；不执行宏，普通结果不复制宏、图片或原排版 |
| 源文件 | 查重、合并、回填另存结果；明确的表头/列数据写回功能另行确认并备份，复杂结构可能被拒绝 |
| 平台核验 | 目标基线 Windows Server 2008 SP2 完整桌面、.NET Framework 4.6；该目标系统、真实 4.6 运行及原生 DPI 尚未实机验收 |

v2.5.1 的 x86/x64 应用编译和归档完整性已核对，**本轮未编译或运行自动化测试，也未进行 GUI 回归验收**。[v2.5 测试报告](docs/v2-5-test-report.md)是历史版本证据，不代表 v2.5.1 测试通过。

## 源码与离线构建

仓库保留固定 NuGet 包、net46 参考程序集和运行时资源。编译需要 Windows PowerShell 与已有 C# 编译器；默认脚本使用系统 .NET Framework 编译器及仓库内参考程序集，不联网 restore。依赖版本、来源与哈希见[离线依赖证据](docs/dependency-evidence.md)。

从仓库根目录执行以下命令，构建 x86、x64 应用，跳过测试程序的编译：

~~~powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\build.ps1 -SkipTests -OutputRoot .\artifacts\v2.5.1
~~~

输出位于 artifacts/v2.5.1/x86 和 artifacts/v2.5.1/x64。去掉 -SkipTests 可另行编译测试执行文件；构建本身不会执行测试。维护者入口见[构建与测试说明](docs/install-and-target-verification.md#维护者离线构建与测试入口)。进程级 ExecutionPolicy Bypass 不修改系统持久策略。

## 文件结构与核验

| 目录或文件 | 内容 |
|---|---|
| [src](src/) | 应用代码与 .NET Framework 配置 |
| [scripts](scripts/) | 离线构建、打包和发布核验脚本 |
| [tests](tests/) | 回归测试源码 |
| [docs](docs/) | 用法、安装、兼容性、版本与依赖记录 |
| [browser-local](browser-local/) | 离线浏览器版 v0.4.1 源码、单文件 HTML、验证脚本与合成样例 |
| [samples](samples/) | 两张人工构造的入门工作簿及说明 |
| [vendor](vendor/) | 固定构建包、参考程序集、DLL、许可与微软运行时安装器 |
| [records](records/) | 冻结清单、依赖元数据和核验记录 |
| [SHA256SUMS](SHA256SUMS) | 仓库内容哈希，清单本身与 Git 元数据除外 |

公开前已核对原始发行 ZIP 的内外层清单，以及应用源码、测试源码、脚本和依赖与发行冻结清单的对应关系。具体核验内容见[公开整理说明](docs/github-publication.md)。

## 许可

项目尚未选择项目级开源许可证。公开托管不另行授予通用的代码修改、分发或商用许可；相关权利由权利人保留。[第三方许可目录](vendor/licenses/)及各 NuGet 包内许可证适用于对应组件。微软 .NET Framework 安装器受其微软条款约束，不适用第三方库的 MIT 许可证。原始组件及许可说明均保留。

## 网页版在线地址与自动部署

- 在线使用：https://dian-sen.github.io/excel-workbench/ （GitHub Pages 免费静态托管）
- 项目地址：https://github.com/dian-sen/excel-workbench
- 构建来源：本仓库 main 分支的 browser-local/ 目录
- 自动部署：.github/workflows/pages.yml。browser-local/ 或 .github/pages/ 有改动并推送到 main 后，自动执行 构建 → 校验 → 部署，不需要手动推送 gh-pages。
- 构建脚本：.github/pages/build-site.mjs（把 browser-local/ 的静态文件拷到 _site，并注入项目地址标注与 .nojekyll，功能代码零改动）
- 部署校验：.github/pages/verify-site.mjs（标注齐全、引用资源存在、HTML 标签配平，任一不通过就终止部署）

页面内的项目地址标注共 4 处：顶栏按钮、首屏横幅、页脚链接、帮助折叠区说明。
