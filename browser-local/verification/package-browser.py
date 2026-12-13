"""Package the final verified v0.2 only; preserve previous releases."""
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
import hashlib,json,re,shutil
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT.parent/'dist'/'browser-local-v0.2-20261212'
EXPECTED='53d8d0fa21eaf98f9a5378a5b85782914f8662f11e8d16882f26eae264c8c254'
sha=lambda p:hashlib.sha256(p.read_bytes()).hexdigest()
assert sha(ROOT/'ExcelWorkbench-Local.html')==EXPECTED,'Final HTML changed after browser verification'
assert not OUT.exists(),'Release directory already exists; inspect rather than overwrite'
for file,count in [('v02-browser-v02-result.json',11),('v02-io-regressions-v02-result.json',12),('v02-io-edges-browser-result.json',1)]:
    r=json.loads((ROOT/'verification'/file).read_text(encoding='utf8'));assert len(r['passed'])==count and not r['failed'] and not r['errors'],file
assert json.loads((ROOT/'verification'/'v02-independent-v02-result.json').read_text(encoding='utf8'))['checks']==62
assert json.loads((ROOT/'verification'/'v02-edge-independent-result.json').read_text(encoding='utf8'))['checks']==8
allowed={'.js','.css','.html','.md','.txt','.json','.py','.png','.xlsx'}
# Historical test drivers/evidence are kept in working tree and v0.1 package, not presented as current tests.
exclude={'SHA256SUMS','CONTRACT-v0.2.md','verification/browser-check.js','verification/verify-exports.py','verification/browser-result.json','verification/independent-result.json','verification/workbench.png'}
files=sorted(p for p in ROOT.rglob('*') if p.is_file() and p.relative_to(ROOT).as_posix() not in exclude)
assert all(p.suffix in allowed and '__pycache__' not in p.parts for p in files),'Unexpected payload'
links=0
for p in files:
    if p.suffix!='.md':continue
    for raw in re.findall(r'\]\(([^)]+)\)',p.read_text(encoding='utf8')):
        raw=raw.strip().strip('<>')
        if re.match(r'^(?:[a-z]+:|#)',raw):continue
        target=raw.split('#')[0]
        destination=(p.parent/target).resolve()
        assert destination.is_relative_to(ROOT.resolve()) and destination.is_file(),(p,raw)
        assert destination in [x.resolve() for x in files],('Link omitted from payload',p,raw)
        links+=1
(ROOT/'SHA256SUMS').write_text(''.join(sha(p)+'  '+p.relative_to(ROOT).as_posix()+'\n' for p in files),encoding='utf8')
files.append(ROOT/'SHA256SUMS')
OUT.mkdir(parents=True)
archive=OUT/'ExcelWorkbench-browser-local-v0.2.zip'
with ZipFile(archive,'x',ZIP_DEFLATED,compresslevel=9) as z:
    for p in files:z.write(p,'ExcelWorkbench-browser-local/'+p.relative_to(ROOT).as_posix())
with ZipFile(archive) as z:
    assert z.testzip() is None
    assert len(z.namelist())==len(files)
    for p in files:assert hashlib.sha256(z.read('ExcelWorkbench-browser-local/'+p.relative_to(ROOT).as_posix())).hexdigest()==sha(p),p
shutil.copyfile(ROOT/'ExcelWorkbench-Local.html',OUT/'ExcelWorkbench-Local.html')
assert sha(OUT/'ExcelWorkbench-Local.html')==EXPECTED
notice='''# ExcelWorkbench 离线版 v0.2 交付说明

直接用 Chrome 或 Edge 打开 [ExcelWorkbench-Local.html](ExcelWorkbench-Local.html)。全部依赖内嵌，单独复制 HTML 也可运行，不需 .NET、Office 或联网。

[完整离线包](ExcelWorkbench-browser-local-v0.2.zip) 包含相同 HTML、源码、说明、合成示例及验证记录。解压后查看 README.md、CHANGELOG-v0.2.md 和 VERIFICATION.md。

- 操作区就近显示错误，给出原因、建议和折叠的原始详情，必要时自动定位。
- 合并以最大实际列数按 A 对 A、B 对 B 补空；不按名称猜测重排。表头冲突有警告和“列对应”表。
- 支持批量添加多个文件中的同名工作表，报告缺少和重复跳过的文件。
- 结果只预览前 20 条，下载包括全部数据。修复旧版未压缩 XML 24 MiB 导出限制，使用共享字符串并保留有界容量保护。
- 20 位数字文本、前导零、文本格式 @、数值/日期的数字格式均在实际导出后回读验证。
- 同表查重排除当前物理行，其他相同值行正常计数；默认重复组置前相邻，可关闭排序。待检查表是输出基准，查找范围只供比对。

隐藏行、隐藏列、Excel 自动筛选隐藏行仍参与三项处理；隐藏工作表需明确选择。仅回填应用网页来源筛选；查重/合并不应用它。输出不复制隐藏/自动筛选状态。

验证：20 组核心、24 组浏览器检查、62+8 项独立文件回读，均通过。32,768 行×20 列只预览 20 条，实际下载全部 32,768 条；逐行验证 65,536 个 20 位编号/回填文本格的内容、类型和 @ 格式。下载 2,928,742 字节，主表 XML 30,314,175 字节，确实超过旧 24 MiB 部件限制。

格式保留范围为数据类型和数字/文本/日期格式，字体/颜色/边框/条件格式/图片/批注/合并布局不克隆。公式仅导出保存缓存，不计算或保留公式。高精度原始数值风险不能恢复之前丢掉的位数。文件压缩 32 MiB、单个 XML 96 MiB、未压缩合计 192 MiB 等容量保护仍在；不是无限制大文件工具。

实测 Windows 10 + Edge 158。Windows Server 2012、Chrome 49/109、真实 Excel 2010 未实测；ES5 静态通过不代表目标云桌面已验收。原 v0.1 包保持不变。校验值见 [SHA256SUMS](SHA256SUMS)。
'''
(OUT/'交付说明.md').write_text(notice,encoding='utf8')
(OUT/'SHA256SUMS').write_text(''.join(sha(OUT/name)+'  '+name+'\n' for name in [archive.name,'ExcelWorkbench-Local.html','交付说明.md']),encoding='utf8')
result={'archive':archive.name,'archiveBytes':archive.stat().st_size,'archiveSha256':sha(archive),'htmlBytes':(OUT/'ExcelWorkbench-Local.html').stat().st_size,'htmlSha256':EXPECTED,'payloadFiles':len(files),'relativeLinks':links,'coreGroups':20,'browserGroups':24,'independentChecks':70,'largeRows':32768,'status':'PASS'}
(OUT/'package-verification.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf8')
print(json.dumps(result,ensure_ascii=False))
