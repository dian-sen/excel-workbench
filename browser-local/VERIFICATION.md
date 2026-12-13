# 浏览器离线版 v0.2 验证记录

## 结果

本次以合成工作簿实测，六项请求均已实现。宿主：Windows 10 专业版 64 位 10.0.19045；实际浏览器 Microsoft Edge 158.0.4370.61（headless Chromium）。Node v24.21.0 驱动真实单文件 HTML、FileReader、Blob 下载，独立 Python openpyxl/zipfile/ElementTree 回读实际导出文件。未使用业务工作簿或用户账户。

| 检查 | 结果 | 范围 |
|---|---|---|
| 原有核心回归（按新规则更新） | 14 组通过 | 精确数值键、长文本、筛选、风险、空值、首末候选、来源不变、合并、查重 |
| v0.2 独立核心专项 | 6 组通过 | 最大列宽与补空、表头冲突、同表排除自身、组排序/关闭、不同表不展开、格式元数据复制 |
| 真实浏览器任务流程 | 11 组通过 | 就近报错及滚动、批量 Sheet1 缺表/重复提示、不同列数、同表计数与排序、类型/格式、隐藏/筛选、32,768 行完整导出 |
| IO/界面兼容与负例 | 12 组通过 | 8 种损坏/不安全文件拒绝、共享字符串、公式缓存风险、重复导入、隐藏表、重置标签、260 列输出 |
| IO 格式边界 | 1 组通过（多断言） | 1904 月份/时长/小数日期、20 位公式缓存保护、富文本分段、格式换行、导出后再用本工具回读 |
| 独立工作簿回读 | 62 项通过 | XML/ZIP、值/类型/数字格式、来源顺序、完整行数、全部编号和回填值、来源哈希不变 |
| 独立边界回读 | 8 项通过 | 日期实际 datetime/elapsed、格式换行、长数字 Text、富文本、260 列 |
| ES5/离线静态检查 | 通过 | 四段运行脚本及单文件嵌入脚本均按 ES5 解析；无外部代码样式依赖，connect-src 'none' |
| 网络观察 | 通过 | 仅本地 HTML 请求，无 HTTP/HTTPS/WebSocket 业务请求及未捕获浏览器错误 |

证据：[完整浏览器流程](verification/v02-browser-v02-result.json)、[IO/界面回归](verification/v02-io-regressions-v02-result.json)、[IO 边界](verification/v02-io-edges-browser-result.json)、[独立回读](verification/v02-independent-v02-result.json)、[独立边界回读](verification/v02-edge-independent-result.json)。这些是移除宿主绝对目录的证据副本。

## 32,768 行的有限预览与完整下载

目标 32,768 行×20 列，来源 32,768 行×2 列；目标键和来源值均为精确 20 位文本，写入目标 Q。目标含隐藏行、隐藏列和 Excel 自动筛选隐藏行。

| 实际测量 | 字节 / 数量 |
|---|---:|
| 压缩输入目标 xlsx | 2,613,686 字节（约 2.49 MiB） |
| 目标工作表 XML（未压缩） | 59,210,064 字节（约 56.47 MiB） |
| 网页结果 DOM 数据行 | **20**，另有表头 |
| 实际导出数据行 | **32,768**，另有表头 |
| 输出主工作表 XML | 30,314,175 字节（约 28.91 MiB） |
| 输出共享字符串 XML | 6,251,493 字节 |
| 输出全部部件未压缩大小 | 36,569,216 字节（约 34.88 MiB） |
| 最终压缩 xlsx | **2,928,742 字节（约 2.79 MiB）** |
| 独立逐行校验的编号＋回填文本格 | **65,536**，全部字符串、完整 20 位且格式 @ |

下载最后一行：A32769 = 10000000000000032768，Q32769 = 20000000000000032768。来源原文件哈希未改变。输入/输出 XML 均实际越过旧 24 MiB 部件限制，所以此次已验证“压缩文件小但 XML 大”的真实路径，不只是模拟异常。

最后一次工程运行：载入两份工作簿 31.102 秒，生成完整结果并渲染前 20 条 0.666 秒，生成下载并由测试程序取回文件 13.103 秒。缓存未控制、单次工程测量、非性能 SLA；不包含生成样例和独立回读。未测固定内存峰值或固定取消时延。详情见 [测量记录](verification/v02-large-metrics.json)。

样例生成器通过普通 Python 浮点数写部分小数，产生 1,237 个超过 15 位有效位的保存字面量（如 0.07000000000000001）。工具正确标为风险并按精确保存文本和 @ 导出；独立检查以 Decimal 判断风险，逐格核对原保存字面量。其余安全数值保持数值与 0.0000 格式。没有为使测试通过而删除风险数据或放宽精度规则。

## 其他关键样例

- 2/4/3 列表格混合：缺列补空、尾列保留、不同表头有警告、列映射写入单独工作表。来源内部空行仍在正确位置。
- 4 份文件仅 3 份有 Sheet1：报告已加入 3、缺少 1，列出缺失文件；再次批量选择报告重复跳过 3。
- 同表 unique/dupA/dupB：唯一值其他数 0，dupA 两行各 1，dupB 三行各 2；第一次出现也标记，组内顺序稳定。关闭排序恢复全部原行序。
- 两个仅末位不同的 20 位文本保持不同；输出实际 s 类型和 @，以 = 开头的文本没有写成公式。
- 0.0000、000000、0.00%、货币、日期时间、1904 混合系统、格式化空单元格均回读相符。
- 容量错误在下载区附近，非整数表头/未选表错误在生成预览附近；错误原始详情默认折叠。
- 手动隐藏及自动筛选行仍参与，隐藏工作表只有明确选择才加入；输出行全部可见、不携带原筛选。

## 格式及环境边界

本版保持数据类型与数字/文本/日期格式，**不克隆字体、颜色、边框、条件格式、图片、批注、合并布局或可见性**。日期系统转换和格式代码已验证；网页显示值及格式标识，不完全模拟 Excel 的地区化视觉渲染。高精度数值以已保存字面量保护，不能恢复 Excel 之前丢掉的位数。公式只导出保存缓存，不保留/计算公式。

Windows Server 2012/2012 R2、Chrome 49/109、组织云桌面策略、真实 Excel 2010 和用户实际业务输入未实测；当前环境不具备这些运行实例。ES5 静态检查和 Edge 158 流程不能替代旧环境验收。所有已报告结果来自合成数据，不宣称目标机器通过。

## 重复验证（开发者）

网页运行不需要这些依赖。源码复验需 Node、Python（openpyxl、XlsxWriter）和已核实的 Chromium/Edge。默认驱动 Windows 安装的 Edge，可用 EXCELWB_TEST_BROWSER 指定可执行文件。驱动只创建自己的临时配置，使用随机 CDP 端口并通过 Browser.close 退出，不复用或终止用户浏览器。

从 browser-local 目录运行，按实际可执行文件环境配置命令：

~~~text
node verification/build-standalone.js
node verification/static-check.js
node verification/core-tests.js
node verification/core-tests-v02.js
python verification/generate-fixtures.py
python verification/generate-v02.py
python verification/generate-io-edges-v02.py
node verification/browser-io-edges-v02.js
node verification/browser-io-regressions-v02.js
node verification/browser-check-v02.js
python verification/verify-v02.py
python verification/verify-io-edges-v02.py
~~~

生成器只写合成数据和人工损坏负例；大数据/中间输出写到上一级 artifacts/browser-local-v0.2。原 generate-fixtures.py 还生成旧 IO 负例到 artifacts/browser-local-v0.1。不要在需要保留结果的工作区重新生成而不备份。打包不携带真实业务文件或失败中间输出，附少量合成示例可手动复核。

本版最终 HTML 的 SHA256 见交付 SHA256SUMS；运行代码、单文件和证据已核对。原 v0.1 ZIP SHA256 仍为 877ffb536974d81b8e105f362d4a071affa627992e0a1e853636bb48708fdcb6，未被改写。
