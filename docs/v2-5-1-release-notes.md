# ExcelWorkbench v2.5.1 发行包说明

程序版本仍为 **2.5.1.0**。本次补齐 GitHub 已编译应用附件，按是否附带 .NET 安装器区分，原应用 EXE、配置与四个 DLL 不变。

## 应用下载

| 架构 | 不含安装器 | 含微软 .NET 4.6 离线安装器 |
|---|---|---|
| x86 | [ExcelWorkbench-x86-no-net46.zip](https://github.com/dian-sen/excel-workbench/releases/download/v2.5.1/ExcelWorkbench-x86-no-net46.zip)，2,924,648 字节 | [ExcelWorkbench-x86-with-net46.zip](https://github.com/dian-sen/excel-workbench/releases/download/v2.5.1/ExcelWorkbench-x86-with-net46.zip)，68,302,651 字节 |
| x64 | [ExcelWorkbench-x64-no-net46.zip](https://github.com/dian-sen/excel-workbench/releases/download/v2.5.1/ExcelWorkbench-x64-no-net46.zip)，2,924,572 字节 | [ExcelWorkbench-x64-with-net46.zip](https://github.com/dian-sen/excel-workbench/releases/download/v2.5.1/ExcelWorkbench-x64-with-net46.zip)，68,302,573 字节 |

源码附件 [ExcelWorkbench-source.zip](https://github.com/dian-sen/excel-workbench/releases/download/v2.5.1/ExcelWorkbench-source.zip) 保留原交付字节，128,051,221 字节；GitHub 自动生成的 Source code 快照与它都不是编译程序。当前包的 SHA256 见[五个 ZIP 清单](../records/v2-5-1-package-variants-SHA256SUMS)。旧三包记录保留为历史证据，不代表本次包名和外层哈希。

## .NET 与准入

所有应用包均需要系统已有兼容的完整 .NET Framework 4.6+。with-net46 附带微软原始安装器，供管理员在缺少运行时时按需核对签名、哈希后安装；它不会自动运行。no-net46 只移除安装器及其附属资料，仍保留所需 DLL。未知来源 EXE 被禁时两种包都会受策略约束，需管理员审核放行或采用[受限云桌面的其他路线](restricted-cloud-desktop.md)。

## 核验范围

[本次打包核验](../records/v2-5-1-package-variants-verification.json)包含四个应用 ZIP 的 CRC、内层清单、逐文件 SHA256、PE 架构、六项程序/配置/DLL 与原冻结构建的字节一致性、安装器包含/排除及源码原样复制。历史[应用构建日志](../records/v2-5-1-final-verification.log)保留；未重新编译应用，未运行自动化测试、GUI 回归或真实 Server2012 / Server2008 / .NET4.6 / 原生DPI 验收。

本次重新压缩应用包并修订包内说明，故外层哈希与旧应用 ZIP 不同；原始旧 ZIP 未修改，源码快照未变。程序功能沿用 v2.5.1 界面修订。详细对应关系见[公开整理说明](github-publication.md)。
