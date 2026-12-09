# v2.5.1 公开整理与文件对应说明

本仓库首次公开的程序版本为 **2.5.1.0**，版本标签为 **v2.5.1**。来源是现有项目的 v2.5.1 原始源码发行 ZIP，不包含整个开发工作区、用户业务工作簿或临时处理结果。

## 仓库与发行附件

- 仓库保留应用源码、测试源码、构建脚本、示例、固定依赖、net46 参考程序集和微软原始 .NET 4.6 离线安装器；无需在构建时在线下载 NuGet 资产。
- 当前 Release 只提供 x86/x64 各自的 with-net46 与 no-net46 四个已编译应用包。应用包重新压缩并更新说明；六项程序/配置/DLL 与原冻结构建逐字节相同。源码、测试、脚本、离线依赖及运行时资源在 main 分支；GitHub 自动生成的 main 源码归档可按仓库根 SHA256SUMS 核对。当前四个应用 ZIP 的大小和哈希见[发行包说明](v2-5-1-release-notes.md)与[清单](../records/v2-5-1-package-variants-SHA256SUMS)。原始三包的旧清单保留为历史证据，不能用于本次四个应用包。
- 仓库文档补充 GitHub 下载、安装和使用步骤，修正旧标题及测试执行文件说明；新增本页、发行说明和仓库哈希。原始 ZIP 内的历史文档随原归档保留，**当前安装和测试范围以仓库说明为准**。为保留旧文档可点击的证据，另收录 v2.4 发布日志和交付说明，以及独立 I/O 与性能记录；这些材料不属于 v2.5.1 本轮测试。
- 应用源码、测试源码、既有构建脚本、依赖与样例工作簿未因公开整理而变更。样例的说明文档作了版本证据指引修订。
- .gitignore 排除构建产物及用户编辑器文件；.gitattributes 禁止自动换行转换，以保留冻结文件的精确字节和哈希。

## 本地完整性核对范围

1. 原始交付 ZIP 的大小、外层 SHA256、各 ZIP 内文件清单和逐文件 SHA256；当前 Release 四个应用 ZIP 的核验见本轮包记录。
2. 仓库中的 68 项应用/测试/配置冻结输入，与[源码冻结记录](../records/v2-5-1-source-freeze.log)一致。
3. 368 项构建脚本及第三方输入，与[构建输入冻结记录](../records/v2-5-1-build-inputs.log)一致。
4. 两张样例工作簿、第三方许可和运行时资源保留；单个 Git 文件不超过 GitHub 的 100 MiB 限制。源码不作为 Release 附件，改由 main 分支和 GitHub 自动生成的 main 源码归档提供。
5. 仓库 [SHA256SUMS](../SHA256SUMS)覆盖当前仓库文件，但不包含自身或 .git 元数据；下载后的目录可据此逐项核验。
6. 检查 Markdown 本地链接、版本与附件描述；检查提交范围中没有凭证、用户业务数据、缓存或临时结果。

上述为文件与发布一致性核对，不执行测试用例。v2.5.1 已有应用构建与归档范围见[原始核验日志](../records/v2-5-1-final-verification.log)。Windows Server 2008 SP2、真实 .NET Framework 4.6 和目标机原生 DPI 均未实机验收。

## 第三方和运行时

组件版本与来源见[离线依赖证据](dependency-evidence.md)，原始第三方许可证保留在 [vendor/licenses](../vendor/licenses/) 及组件包内。微软运行时安装器另有[来源、哈希和条款说明](../vendor/licenses/NET-Framework-4.6-RUNTIME-NOTICE.txt)。微软的 [.NET 4.6 下载页](https://www.microsoft.com/en-us/download/details.aspx?id=48137)与 [Visual Studio 2015 可再分发文件清单](https://learn.microsoft.com/en-us/visualstudio/releases/2015/2015-redistribution-vs)说明其来源及有条件的未修改再分发范围；这不是对项目代码授予开源许可证。

已有兼容完整 .NET Framework 时无需运行安装器；安装器没有在整理或上传过程中执行。离线目标机的安装由管理员根据该系统维护流程处理。
