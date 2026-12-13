# ExcelWorkbench v0.4 验证记录

最终离线单文件 SHA256：b38c000df86a2cbf96a5fffbc8fb56a52780663e5083b4af4f42a85e87d5f003。391,152字节。实测Windows10专业版64位、Edge158.0.4370.61。所有输入为合成数据，无业务文件。

| 实际检查 | 结果 |
|---|---|
| v0.4核心规则和连续处理 | 63组通过，0失败 |
| 原有精确匹配/回填/查重/合并 | 14＋6组通过，0失败 |
| 原有日期/两列整理回归（按新空白规则更新） | 344项通过，0失败 |
| 新增真实浏览器file://流程 | 15组通过，0失败 |
| 原有浏览器功能及损坏/风险输入回归 | 11＋12组通过，0失败 |
| 独立openpyxl/ZIP/XML回读 | 78项通过 |
| ES5与离线依赖静态检查 | 7段运行脚本全部通过；无外部脚本/样式，connect-src none |

证据：[新浏览器流程](verification/v04-browser-result.json)、[独立回读](verification/v04-independent-result.json)、[原界面回归](verification/v04-previous-ui-result.json)、[原IO回归](verification/v04-previous-io-result.json)。全部测试使用最终工作树运行时；原回归在最后保护状态补丁前运行，该补丁仅影响连续整理问题单元格的传递以及提示，已被新增全流程和独立回读覆盖。

## 验证内容

1. 独立多列日期：单列和双列选取、全选/清空、空选择拒绝、规则摘要、配置变动清除旧Blob、原表头前标题不移动、未选列不变、20位文本@、时间与1904日期系统。日期歧义、无效闰日、普通0、超过15位数值、文本null均按严格/部分及明确布局处理。
2. 合并后的单项：日期、两列补齐、查重分别独立启用，直接读取合并结果。零步骤为纯合并。
3. 连续多项：两列补齐→日期→查重得到两个相同日期，其他匹配数各1；把查重放在最前时该键尚未补齐/转换，其他匹配数为0。真实导出回读确认该差异，证明后一步使用前一步结果而非原始来源重算。核心同时覆盖三种功能的全部六种排列。
4. 严格停止：歧义或风险出现时只保留该步拟处理预览，后续步骤标记跳过，没有下载链接。开启部分处理后依然保留问题，并向后续步骤传递需核对状态，歧义日期不能在下一步伪装成安全文本复制或键匹配；安全项目继续。
5. 统一空白：null/undefined/空串、ASCII/全角/NBSP、零宽/连接符、BOM、控制/格式、变体选择符、主要空白填充符在匹配键、填入目标、候选值、表头、筛选、日期、两列及连续处理中保持相同判定。文本null/NULL/NuLl及边缘空白默认保留、显式启用后判空；非完整null词和含内部零宽字符的正常内容保留。0、false和文本0不判空；公式空缓存、错误和风险不覆盖。未分配U+2065保留。
6. 来源追溯：查重排序后原文件名、表名、来源行号不变。步骤审计的阶段行号和最终结果行号均核对，后续日期/补齐审计仍指向对应原始行。
7. 原功能：同表排除自匹配、重复分组、256列宽表、列数2/4/3合并、同名批量缺失/重复报告、长表名、隐藏表/隐藏行/Excel筛选、精确数字匹配、格式转移、损坏XML/CRC/关系/缺失公式缓存/范围公式拒绝。超过旧24MiB XML的输入仍以20条预览并完整导出。
8. 生命周期：全部新参数input/change、启用/顺序/空值设置变更使旧结果失效。重置取消待处理任务，过期异步回调不生成结果或链接。窄屏无页面横向溢出。
9. 离线与原文件：浏览器网络事件无HTTP/HTTPS/WebSocket业务请求，无未捕获异常；所有合成输入文件SHA256保持不变。仅对任务新建的headless配置执行测试，未操作用户浏览器。

## 大数据实际导出

两本各16,384数据行（共32,768），每行4种日期拼写和1个20位文本编号，包含隐藏行和筛选范围。启用合并→四列日期转换。

- 结果DOM预览20行，明细DOM预览20行；界面显示完整32,768行和131,072条明细。
- 最终一次实测预览约1.87秒，生成新文件约19.86秒；文件6,201,489字节。这是当前机器的样本，旧Chrome或不同数据不能按该速度保证。
- openpyxl逐行核对32,768行的四个原生日期值、yyyy-mm-dd格式、20位文本及@格式、来源文件/原物理行号，全部一致。
- 131,072条明细自动拆到明细100,000条和明细2的31,072条；逐条核对A/B/C/D列、转换后值、步骤物理行、最终行和来源，包含最后一条，未截断。
- 导出同时包含完整“列对应”和“处理步骤”；步骤表记录顺序、执行状态、摘要、参数和统计。

## 兼容性与未验证项目

Chrome49+为ES5/API设计目标，不是实测最低版本。当前没有Server2012、Chrome49/109或真实Excel2010环境，未在这些版本验收，也未以组织云桌面的实际文件选择/下载策略测试。旧浏览器内存限制需先小样本确认。精细ISO时间在旧Excel的显示/计算精度受其自身支持限制。

判空是字符白名单和数据类型规则，不是像素/字体识别。隐藏数字格式、白色文字或自定义字体不应当作空值删除。输出为新的值工作簿，保留数据类型及数字格式，不承诺字体、填充、边框、合并布局、公式表达式或整本原工作簿结构。

单步仍为同步计算，取消在可检查位置和阶段间生效；全量审计有内存代价。单个XML96MiB、总192MiB、压缩32MiB、全部输出200万占用格仍会限制大型多列/多步骤结果，超限明确报错而非截断。详见[操作和空值规则](CHANGELOG-v0.4.md)。

## 开发复验

网页运行不需要Node/Python。开发者可在项目目录使用已配置Node、Python（openpyxl/XlsxWriter）和Edge：

~~~text
node browser-local/verification/v04-core-tests.js
node browser-local/verification/core-tests.js
node browser-local/verification/core-tests-v02.js
node browser-local/verification/data-tools-tests.js
python browser-local/verification/generate-v04.py
node browser-local/verification/build-standalone.js
node browser-local/verification/static-check.js
node browser-local/verification/browser-check-v04.js
python browser-local/verification/verify-v04-exports.py
node browser-local/verification/browser-check-v02.js
node browser-local/verification/browser-io-regressions-v02.js
~~~

原v0.3发布单文件和压缩包保留，未改写。
