# v0.3 日期与列整理验证记录

## 实测结果

宿主 Windows 10 专业版 64 位；实际浏览器 Edge 158.0.4370.61。全部输入为合成工作簿。网页仍以 file:// 离线单文件运行，通过 FileReader 载入并生成实际 Blob 下载；独立 Python openpyxl/zipfile/ElementTree 回读真实输出，未使用业务数据。

| 检查 | 结果 | 主要范围 |
|---|---|---|
| 新增核心独立回归 | 348 项通过，0 失败 | 明确日期语法、年月日范围、七位歧义、两位年基数、原生日期序号、1904、小数、Unicode 空白、公式风险、双向补空、严格/部分、来源不变、完整明细 |
| 新增真实浏览器流程 | 13 组通过，0 失败 | 日期及两列入口、严格禁用下载、部分处理、输入失效、原表头行、标题保留、1904、重置、窄屏、32,768 行完整下载、ISO 精细时间再导入 |
| 新增独立导出回读 | **67 项通过** | 实际值、类型、数字格式、标题/表头位置、问题保留、完整 32,768 行及同数量明细 |
| 原有浏览器功能回归 | 11＋12 组通过，0 失败 | 回填/查重/合并、旧24MiB场景、隐藏/筛选、同表排除自身、宽表、损坏文件拒绝、重复导入、界面重置 |
| 原有纯核心 | 14＋6 组通过 | 精确匹配、合并最大列数、同表分组和不变性 |
| ES5 静态 | 通过 | 五段运行脚本和单文件内嵌脚本，无外部脚本/样式，connect-src 'none' |
| 本地处理/来源保护 | 通过 | 只有本地 HTML 请求，无 HTTP/HTTPS/WebSocket 业务连接、无未捕获浏览器异常；原输入 SHA256 不变 |

[新增浏览器证据](verification/v03-browser-result.json)、[独立文件回读证据](verification/v03-independent-result.json)、[原有流程回归](verification/v03-existing-browser-result.json)、[IO/界面回归](verification/v03-existing-io-result.json)。证据副本已去掉宿主本地绝对目录。旧版验证保留在 [v0.2 记录](VERIFICATION.md)，其结果只代表当时版本，不代替本版新增检查。

## 真实输出核对

- 260120、20260120、26.1.20、1.20 按 2026 缺省年/2000 基数转为 2026-01-20；输出仍为日期类型且格式 yyyy-mm-dd。
- 2026123 自动模式有歧义并阻止严格下载；选 yyyyMdd 得 2026-01-23，选 yyyyMMd 得 2026-12-03。部分模式也没有自动任选。
- 缺省年切换 2024 后月日按 2024 解释；无效闰日、带空格原文、20位编号、Z时区原文未猜测改变。
- 原生 1904 日期与常规系统的 2026-01-20 12:00 均回读相同；日期显示隐藏时间但保留实际时间。
- ISO 2026-01-20T12:34:56.1234567 的完整词法保留在导出的原生 ISO 日期中；浏览器再导入后可继续两列整理。openpyxl 读取时间会取到毫秒，另以浏览器回读检查完整7位秒小数，不能把其毫秒显示当作文件精度丢失。
- 部分模式中公式未参与转换，下载按原有策略写保存缓存而非公式。本样例 1904 簿故意保存数值缓存 46042，该簿中的缓存对应2030-01-21；未替用户重算成公式所表达的2026。此检查按保存缓存和原日期系统核对。
- 两列已有不同值分别保留；20位文本、前导零、0、NULL和“=不是公式”双向补齐正确。全不可见空白可补齐，ZWJ不当空白。公式空缓存未被覆盖，16位风险数字未复制到另一列。
- 普通数字按桌面规则整理为 0.############################；原生日期保持日历格式和时间。等效的 @ / 内置文本格式不产生伪变更明细。
- 标题第1行、表头第2行保留原位；数据条数不把标题算进去。下载仅含选中结果表与完整“明细”，不包含原书其他表。

## 三万多行

32,768 条数据逐行包含20位左列编号、空右列、未选中的日期文本与原行号，带隐藏行和筛选。浏览器仅渲染 **20条** 结果；下载保留 **32,768条**。

独立回读核对每行左右两侧均为准确的20位字符串，类型 s、格式 @；两个未选中列逐行完全相符。下载“明细”含 **32,768条** 补空记录，覆盖最后一行，不受20条DOM预览限制。旧回填大XML导出也在本版重新运行通过。

## 环境与保真限制

Windows Server 2012、Chrome 49/109、真实 Excel 2010 尚未实测，当前宿主没有这些实例。ES5/API设计目标保留，但不据此宣称旧环境已通过。尤其精细ISO时间的旧Excel支持需在实际Excel验收。

数字/文本/日期格式和值已回读；不克隆字体、颜色、边框、条件格式、图片、合并布局、隐藏或筛选状态。原文件只读，不原地编辑、备份或保留整个原簿结构。公式仅读保存缓存，精度风险数字按保存字面量文本保护。见 [操作和范围说明](CHANGELOG-v0.3.md)。

## 复验

网页使用无需 Node/Python。开发复验从项目目录执行：

~~~text
node browser-local/verification/build-standalone.js
node browser-local/verification/static-check.js
node browser-local/verification/data-tools-tests.js
python browser-local/verification/generate-v03.py
node browser-local/verification/browser-check-v03.js
python browser-local/verification/verify-v03.py
node browser-local/verification/browser-check-v02.js
node browser-local/verification/browser-io-regressions-v02.js
~~~

需 Node、Python openpyxl/XlsxWriter 和 Edge 或以 EXCELWB_TEST_BROWSER 指定实际 Chromium可执行文件。驱动只启动自己的唯一临时配置与端口，记录其PID/profile，最后向其自己的 CDP 端点发送 Browser.close，不操作或终止用户浏览器。生成器只重建任务合成样例，不修改业务文件。

原 v0.2 发布 HTML 及 ZIP 的 SHA256 已检查不变；本版交付 SHA256 单独记录。
