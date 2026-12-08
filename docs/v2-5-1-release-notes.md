# ExcelWorkbench v2.5.1 交付说明

本次交付针对回填窗口与主窗口的选择框、文字和五行预览布局。旧版 v2.5 压缩包未修改。

## 文件

- ExcelWorkbench-x86.zip：32 位 Windows；也可用于启用 WOW64 的 64 位 Windows。大小 68,308,996 字节，SHA256 0d2b57e4891663ab508157103c33ab17473a13b6dfaff381edce570318c21ec2。
- ExcelWorkbench-x64.zip：64 位 Windows。大小 68,308,917 字节，SHA256 5dc85b229b12fc1a9ac8c8d00378be8233aafecd5951c17720dd4655447046af。
- ExcelWorkbench-source.zip：源码和离线构建依赖，包含测试源码，不含构建产物。大小 128,051,221 字节，SHA256 eaf1f8009b79816c802f843ce3fc434ec4cf63086fd0f145fa2c7b9893df923b。
- 三个 ZIP 的 SHA256 清单见[发行附件哈希](../records/v2-5-1-release-assets-SHA256SUMS)；构建与包清单核对范围见[核验日志](../records/v2-5-1-final-verification.log)。GitHub Release 中也提供 SHA256SUMS 和 final-verification.log 附件。
- 这三个 ZIP 保留原交付字节。仓库文档在公开整理时修正了旧版本标题和测试程序说明，并补充下载、许可与文件校验指引；应用源码、构建脚本、第三方依赖和示例与该发行源码快照保持一致。详见[公开整理说明](github-publication.md)。

## .NET Framework 4.6 安装器

包内 NDP46-KB3045557-x86-x64-AllOS-ENU.exe 是微软原始完整离线运行时。目标机已经安装兼容的完整 .NET Framework 4.x 时，不必运行它；如果没有兼容运行时，ExcelWorkbench.exe 无法启动，应用不会自动安装运行时。需要安装时先核对文件签名/哈希，再由管理员按安装器指引处理先决条件和重启。

## 本轮验证边界

x86/x64 应用均编译为产品版本 2.5.1.0。应用 ZIP 内文件清单和 SHA256 已由打包脚本核对。按用户要求没有运行自动化测试套件，应用包也没有测试执行文件。Windows Server 2008 SP2、真实 .NET 4.6 目标运行和原生 DPI 实机验收未完成。