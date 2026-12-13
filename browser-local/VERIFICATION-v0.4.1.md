# ExcelWorkbench v0.4.1 验证记录

最终单文件SHA256：ba1ddbc0054a0e07f2a8d8fc4aea5b158389a801e332ab3a1d5956b228381c8a。398,666字节。验证环境：Windows10专业版64位，Edge158.0.4370.61；只用合成工作簿，未读取用户业务数据。

| 检查 | 结果 |
|---|---|
| 新明细策略/全局采样/严格隔离/20万行边界核心回归 | 51/51通过 |
| 历史精确匹配、合并、日期与连续整理计算回归 | 14＋6＋63＋344项通过 |
| 新版真实file://浏览器验收 | 10/10通过 |
| 历史界面及损坏/风险工作簿回归 | 11＋12组通过 |
| 浏览器验收合计 | 33/33组通过（10＋11＋12） |
| 独立openpyxl及ZIP回读 | 36/36通过 |
| 运行代码ES5与离线依赖静态检查 | 8段内嵌脚本通过，无外部脚本/样式，connect-src none |

历史明细断言明确选择full模式检验；新增默认与none模式单独覆盖，旧50000行拒绝断言提升到200000行边界。未放宽原计算精度/冲突/自身排除/原文件不可变等断言。

## 12万行实际输入、连续处理与导出

两本各60,000行、14业务列，分别从本地文件选择器载入，每本都超过旧50,001物理行输入限制。按Sheet1批量加入，执行合并→两列补齐→两列日期转换→表内查重。

- 正文完整120,000数据行＋表头，21列，共2,520,021个占用格，超过旧200万格上限。
- DOM结果预览20行；明细为0数据行（此样本无问题），下载不包含空白明细表。
- 120,000次补齐及240,000次日期转换，合计360,000次成功变更准确计数，不生成360,000条重复审计记录。
- 压缩文件9,584,027字节；合并、补齐、日期与查重在同一页面会话内连续完成，未重新导入中间结果。
- openpyxl逐行核对全部120,000行的日期类型/格式、20位文本编号/@、11个其他业务字段、来源文件/表/物理行、查重排除自身和最终行号，均一致；包含首尾行和隐藏行。
- 输出含完整正文、列对应、步骤参数/统计、小型记录摘要，不含成功操作明细。原始合成输入SHA256不变。

## 明细选择不会改变正文或保护

1,205个七位歧义日期经过日期、两列补齐和查重，真实问题累计3,615次。严格模式在第一问题步骤停止，后续跳过，无下载链接；开启仅处理有效项后仍禁止这些问题值复制或匹配。

- 默认仅问题样例：整链最多1,000条，未附问题记录数量明确显示。
- none：0条；包括第1001条及之后的所有问题仍不复制、不匹配。
- full：保留全部事件。合成混合案例含3个安全行，完整记录3,621条。
- 三种模式的正文、原值、数据类型、来源和最终行号完全相同；明细不同不影响处理结果。
- 另一用例650个问题：三步共1,950次问题，样例分配650＋350＋0，证明每步不重置上限。
- detailLimit超过1000在策略入口及连续处理入口均拒绝。
- 日期独立模式默认无成功明细，开启full保留3条变更，结果一致。模式改变即使旧下载失效；重置回到默认。

## 容量与导出错误

全部核心入口接受200,000数据行，200001数据行明确拒绝。宽表256业务列及附加列共263列仍保留尾列。IO审查及内存边界验证第200001物理行接受、第200002行拒绝；完整明细每100000记录＋表头分表，无丢失/重复。

导出800万个格以上的合成结果在XML生成前拒绝，报正文与各附加表格数；错误无需等到压缩后才出现。检查数与实际writer计数同样跳过null/undefined，空字符串对象仍算占用格。

单XML192MiB、总384MiB、压缩64MiB均保留输入预检及实际生成/解压过程校验。输入非空格500万、输出占用格800万，分别限制，20万行并非承诺任意宽表都可导出。实际完整文件压力样本为12万行；200000行核心边界与8000000格拒绝为合成/内存验证，不混称为真实Excel或旧Chrome环境实测。

## 既有功能与精度

真实浏览器回归包括不同列数2/4/3合并、同名批量缺失/重复提示、同表自匹配排除及分组、长表名/256列、格式/20位文本/混合日期系统、回填格式转移、隐藏行与筛选、分数表头拒绝、超过旧24MiB XML输入和32768行完整下载、损坏XML/关系/CRC/公式缓存/数组公式拒绝。

补充验证1e-1000和1e-308按原文本保留，3e-308仍可用数值，0不改变，避免极小非零值下溢为0。所有新旧浏览器流程无业务网络请求、无未捕获异常。

## 验证范围与未测试环境

Server2012、Chrome49/109、真实Excel2010未测试；Chrome49+仍是ES5/API设计目标，不是实测承诺。旧浏览器内存可能先于文件限额耗尽。字体/填充/图片/完整布局不克隆，公式导出缓存，不恢复已丢数字精度。取消在可检查位置生效，不保证长单步立即停止。

浏览器运行不需要开发工具。复验入口：

~~~text
node browser-local/verification/v041-core-tests.js
node browser-local/verification/core-tests.js
node browser-local/verification/core-tests-v02.js
node browser-local/verification/v04-core-tests.js
node browser-local/verification/data-tools-tests.js
python browser-local/verification/generate-v041.py
node browser-local/verification/build-standalone.js
node browser-local/verification/static-check.js
node browser-local/verification/browser-check-v041.js
python browser-local/verification/verify-v041-exports.py
node browser-local/verification/browser-check-v02.js
node browser-local/verification/browser-io-regressions-v02.js
~~~

项目证据：[新浏览器](verification/v041-browser-result.json)、[独立回读](verification/v041-independent-result.json)、[历史界面](verification/v041-previous-ui-result.json)、[历史IO](verification/v041-previous-io-result.json)。v0.4旧单文件SHA256 b38c000df86a2cbf96a5fffbc8fb56a52780663e5083b4af4f42a85e87d5f003核对未变。
