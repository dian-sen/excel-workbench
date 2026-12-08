# 离线依赖、授权与构建证据

核验日期：2026-12-05；2.2 新增 XLS 写回库于 2026-12-06 核对。下载、解包、哈希和签名核验在开发机完成；运行时安装器未执行。本记录不代表 Windows Server 2008 SP2 目标机已经通过安装或兼容性验收。

## 固定资产与来源

| 组件 | 固定版本与实际选择 | 原始文件 SHA256 | 来源 |
|---|---|---|---|
| DocumentFormat.OpenXml | NuGet 2.20.0；`lib/net46/DocumentFormat.OpenXml.dll` | `053312e1a2a606dcc5bcfcff6cc9f37235a1f43b3745ac907283d3122ce9f768` | `https://globalcdn.nuget.org/packages/documentformat.openxml.2.20.0.nupkg` |
| ExcelDataReader | NuGet 3.6.0；`lib/net45/ExcelDataReader.dll` | `1db7c885125a4d3f98ca769793335a593e69c2f5598a4fc9dbd541d719603456` | `https://globalcdn.nuget.org/packages/exceldatareader.3.6.0.nupkg` |
| Microsoft.NETFramework.ReferenceAssemblies.net46 | NuGet 1.0.3；完整 `build/.NETFramework/v4.6` 参考程序集树 | `dcbb79bb3868dbfbb64c643116faa63d888ee9eccba0c4e965e9992ed7c4e35d` | `https://globalcdn.nuget.org/packages/microsoft.netframework.referenceassemblies.net46.1.0.3.nupkg` |
| NPOI | NuGet 2.4.1；只使用 `lib/net45/NPOI.dll` 的 HSSF / POIFS，未使用 XSSF 或 netstandard 资产 | `697c0a0c33fb8e91be67be87f72176575181576aa39babf677f6b89a8089aef2` | `https://globalcdn.nuget.org/packages/npoi.2.4.1.nupkg` |
| SharpZipLib | NuGet 1.3.3；`lib/net45/ICSharpCode.SharpZipLib.dll` | `1d61104ca87d2adc20ff3225d3bf5d0221fea1bd92856140a8b806e9780832be` | `https://api.nuget.org/v3-flatcontainer/sharpziplib/1.3.3/sharpziplib.1.3.3.nupkg` |
| Microsoft .NET Framework 4.6 完整离线运行时 | `NDP46-KB3045557-x86-x64-AllOS-ENU.exe`，65,444,688 字节 | `b21d33135e67e3486b154b11f7961d8e1cfd7a603267fb60febb4a6feab5cf87` | 微软下载页 ID 48137，以及下述原始 URL |

运行时原始下载地址：`https://download.microsoft.com/download/c/3/a/c3a5200b-d33c-47e9-9d70-2f7c65daad94/NDP46-KB3045557-x86-x64-AllOS-ENU.exe`。下载页原始 HTML 与 URL/字节数/哈希证据保存在 `vendor/runtime/`。五个原始 `.nupkg` 与其 `.nuspec` 均保留在 `vendor/packages/`，不是占位文件；下载后通过 ZIP CRC 检查，并将 SHA512 与 NuGet CDN 的 `x-ms-meta-SHA512` 比较一致。每项 `.download.json` 记录来源、长度、哈希、下载时间和实际比较结果。

## DLL 身份与引用闭包

| 实际 DLL | Assembly/File 版本 | TargetFrameworkAttribute | DLL SHA256 |
|---|---|---|---|
| `vendor/lib/DocumentFormat.OpenXml.2.20.0/net46/DocumentFormat.OpenXml.dll` | 2.20.0.0 / 2.20.0 | `.NETFramework,Version=v4.6` | `379dfb830452b1b7476f1cd3f21423d9f99cf0c84bbf70b1611ba5e53d320f4b` |
| `vendor/lib/ExcelDataReader.3.6.0/net45/ExcelDataReader.dll` | 3.6.0.0 / 3.6.0.0 | `.NETFramework,Version=v4.5` | `ea1bcc023ec8b3f076d38d14a708906d57562369391585f8a8c2818d9300b047` |
| `vendor/lib/NPOI.2.4.1/net45/NPOI.dll` | 2.4.1.0 / 2.4.1.0 | `.NETFramework,Version=v4.5` | `7e9c740ef5787bd05986e6c388c6ca67c3c8ea4c5cd81c4f72265be133ce07bf` |
| `vendor/lib/SharpZipLib.1.3.3/net45/ICSharpCode.SharpZipLib.dll` | 1.3.3.11 / 1.3.3.11 | `.NETFramework,Version=v4.5` | `c287e9b07a8251828f35914364c89a37db606b0c1d64457f9eb8fa2258f0dee3` |

`vendor/assembly-evidence.json` 保存从实际 DLL 读取的程序集身份、CLR 元数据版本、产品版本、框架标记和全部直接程序集引用。OpenXml net46 资产使用 Framework 的 WindowsBase；ExcelDataReader net45 资产使用 Framework 的压缩程序集。两者所选框架的 NuGet dependency group 均无额外包依赖。未采用 ExcelDataReader net20 资产，因其额外依赖 SharpZipLib 0.86.0；交付包不需要也不包含该旧依赖。NPOI net45 的包依赖为 SharpZipLib >=1.0.0，其实际程序集引用版本为 1.0.0.999；选择带真实 net45 资产的 1.3.3.11，并在主程序与测试 config 中重定向 `0.0.0.0-1.3.3.11` 到 `1.3.3.11`。build 会严格核对该重定向。SharpZipLib net45 无其他 NuGet 依赖。未选择 NPOI net40（锁定旧 SharpZipLib 0.86.0）或 netstandard（需要新的配置 / 绘图库）。这证明框架依赖闭包，不等于旧系统上已经运行通过。

参考程序集是编译输入，不是运行时实现。它们保留在源码包的 `vendor/reference-assemblies/net46/`，包含原包中的 DLL、XML、Facades 与 RedistList。应用包将四个第三方运行库放在主 EXE 旁，不把参考程序集复制为运行时 DLL。

## 授权文本及证据

原始 NuGet 包未内嵌这三项许可证文本，因此保留包内 `.nuspec` 的许可声明，并从其指定上游获得完整文本。前两项按包元数据中的发布提交锁定；参考程序集包链接到 Microsoft/dotnet 的 LICENSE，所获文本按 SHA256 固定。实际传输采用 jsDelivr 的 GitHub 文件镜像：直接访问 raw.githubusercontent.com 多次 TLS EOF，GitHub API 返回速率限制；未关闭 TLS 证书核验。

| 文本 | 上游定位 | SHA256 |
|---|---|---|
| `vendor/licenses/DocumentFormat.OpenXml.2.20.0-LICENSE.txt` | `dotnet/Open-XML-SDK@a873d3fbff9bffe179fea62486da950adf5be65d/LICENSE`，MIT，.NET Foundation and Contributors | `ed03ba352313a4ba7019d5bed4bd3218ac17f3e44442a3bb1aaff54dcca9a2bc` |
| `vendor/licenses/ExcelDataReader.3.6.0-LICENSE.txt` | `ExcelDataReader/ExcelDataReader@e5b7d41b580603c866b9097496139080c0bba105/LICENSE`，MIT，Copyright 2014 ExcelDataReader | `52ba99951f976c3c89ac69d9b3bed7ca264f7aac0253c61c163dc3b658fd0f04` |
| `vendor/licenses/Microsoft.NETFramework.ReferenceAssemblies.net46-LICENSE.txt` | `.nuspec` 的 `https://github.com/Microsoft/dotnet/blob/master/LICENSE`，MIT，Copyright 2019 Microsoft | `d4610d405ef708b4af60529fcbe8e61ece6f8a3b9ed1988b6cd0274abd406f97` |

NPOI 的 Apache-2.0 文本来自原始包内 `LICENSE`，位于 `vendor/licenses/NPOI.2.4.1-LICENSE.txt`，SHA256 `5603ddad0359e9ca43d7c72a32b0e7e130c9deaaf93550d20582ed23486bfe02`。SharpZipLib 的 MIT 文本按发布提交 `1b1ab013ce1df02d8f27cf582197759c614d9126` 取得，位于 `vendor/licenses/SharpZipLib.1.3.3-LICENSE.txt`，SHA256 `d7fbbc16f871bf24fa5624c7eaf945054b778985f32676dcacba41fddca61133`；原包声明 MIT，文本通过 jsDelivr 上游提交镜像获取。各许可证旁的 `.source.json` 保留原包成员或实际镜像 URL、上游定位、字节数和 SHA256；下载记录另保留 UTC 时间。运行时不受上述 MIT 文本授权；它受原始微软安装器随附的微软条款约束。`vendor/licenses/NET-Framework-4.6-RUNTIME-NOTICE.txt` 明确区分此项。未执行安装器，也未另行提取运行时 EULA，不能把本说明当作微软授权条款。

## 原始运行时签名核验

`vendor/runtime/authenticode-evidence.json` 是 2026-12-05T06:05:47Z 在开发机调用 Windows Authenticode 核验后保存的结果：

- 文件/产品版本：`4.6.00081.00`；产品：`Microsoft .NET Framework 4.6`；描述：`Microsoft .NET Framework 4.6 Setup`；公司：`Microsoft Corporation`。
- 状态：`Valid`，消息：`Signature verified.`。
- 签名者：`CN=Microsoft Corporation, OU=MOPR, O=Microsoft Corporation, L=Redmond, S=Washington, C=US`；颁发者：`Microsoft Code Signing PCA`。
- 签名证书指纹：`3BDA323E552DB1FDE5F4FBEE75D6D5B2B187EEDC`；证书有效期：2015-06-04T17:42:45Z 至 2016-09-04T17:42:45Z。
- 时间戳证书主体：`Microsoft Time-Stamp Service`；指纹：`5740FB2B2D092E26E2E9DFFAE9E53412B9F7D21B`。
- `Executed=false`。证书有效期已经结束不等同于带受信任时间戳的文件签名核验失败；此处原样记录 Windows 返回状态，不伪造持续有效的在线保证。

可在另一台核验机运行 `Get-AuthenticodeSignature` 复核，并先核对 SHA256。签名和哈希核验均不需要运行此 EXE。离线目标机的证书根或时间状态不同，可能产生不同核验结果；应保留本机实测和目标机结果。

## 离线构建和封装

使用已有 PowerShell 与 C# 编译器；脚本从不下载、NuGet restore、执行运行时安装器或修改注册表/系统配置。完整依赖已经预置。默认编译器是本机 Framework csc；可用 `-Compiler Roslyn` 选择已有 SDK 的 csc.dll，不会安装 SDK。

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\build.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\build.ps1 -ValidateOnly
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\build.ps1 -Compiler Roslyn -OutputRoot artifacts-roslyn
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\package.ps1 -SkipBuild
```

`-ExecutionPolicy Bypass` 只适用于该新进程，不持久修改主机执行策略。所有脚本使用 PowerShell 2.0 语法，但封装使用已安装 .NET Framework 4.5+ 的 ZipArchive，因此在开发/封装机上运行，目标机运行发布后的 EXE。

构建固定 `/langversion:5`、`/nostdlib+`，并显式引用 vendor 内的 net46 参考程序集与四个固定 DLL（合计 18 个显式引用）。`/noconfig` 放在真实编译器命令行、位于 `@response` 之前，避免 csc.rsp 自动引用主机新版本 System DLL。源码应用入口 `ExcelWorkbench.Program`；测试入口 `ExcelWorkbench.TestRunner`，测试编译包含 src 与 tests 下全部 C# 源码，应用不包含 tests。应用 config 必须为 CLR v4.0、SKU `.NETFramework,Version=v4.6`；嵌入原有 manifest。

`vendor/SHA256SUMS` 固定实际文件（本轮 364 项）；build 校验使用的每个编译引用，package 校验清单内全部 vendor 文件、许可证及固定运行时哈希。package 默认先离线构建，`-SkipBuild` 仅封装现有产物；`-ValidateOnly` 不构建也不输出文件。默认输出 `dist/ExcelWorkbench-x86.zip`、`dist/ExcelWorkbench-x64.zip`、`dist/ExcelWorkbench-source.zip` 和外层 `SHA256SUMS`；每个 ZIP 内还有包含全部载荷文件的 SHA256SUMS，写入后重新打开并逐项校验解压内容哈希。

架构包含 EXE/config、四个库、测试 EXE（未指定 SkipTests 时）、文档、许可证、原始离线运行时，以及 samples 和验收记录。源码包另含完整 src/tests/scripts/vendor、原始 NuGet 包和 net46 参考程序集。`records/ui/` 中的本机 GUI 工作簿与规则文件（含本机绝对路径）、`tests/IOPrivateTemp/` 中的规模测试临时数据及根目录 UI-* 开发探针不进入应用包或源码包；当前包仅收录 `records/v2-*.log` 和 `records/test-host.json`；历史日志留在开发目录。应用与测试 PDB 不入包，避免携带开发机源码路径；维护者可从源码重新生成。其余允许目录按白名单收集。不包含宿主工具、根目录验证 EXE、临时 benchmark-inputs/benchmark-exports、bin/obj、.part 或编译测试探针。已有同名 ZIP 时拒绝覆盖，重复交付请选择新的 `-OutputRoot`。

2026-12-05 已分别完成 Framework 与 Roslyn 3.1.426 的 ValidateOnly 输入验证（16 个固定引用，x86/x64）。该检查只证明离线输入和配置完备，不等同于构建、自动测试或目标旧系统兼容性通过；实际构建、测试和性能结果以交付测试报告为准。
