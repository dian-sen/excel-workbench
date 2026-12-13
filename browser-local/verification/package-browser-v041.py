from pathlib import Path
import hashlib,json,shutil,re
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT.parent/'dist'/'browser-local-v0.4.1-20261213'
EXPECTED='ba1ddbc0054a0e07f2a8d8fc4aea5b158389a801e332ab3a1d5956b228381c8a'
def sha(p):return hashlib.sha256(p.read_bytes()).hexdigest()
assert sha(ROOT/'ExcelWorkbench-Local.html')==EXPECTED
assert not OUT.exists(),'Review existing delivery before retrying packaging'
assert sha(ROOT.parent/'dist'/'browser-local-v0.4-20261212'/'ExcelWorkbench-Local.html')=='b38c000df86a2cbf96a5fffbc8fb56a52780663e5083b4af4f42a85e87d5f003'
for file,n in [('v041-browser-result.json',10),('v041-previous-ui-result.json',11),('v041-previous-io-result.json',12)]:
 r=json.loads((ROOT/'verification'/file).read_text(encoding='utf8'));assert len(r['passed'])==n and not r['failed'] and not r['errors']
 if file=='v041-browser-result.json':assert r['htmlSha256']==EXPECTED
assert json.loads((ROOT/'verification'/'v041-independent-result.json').read_text(encoding='utf8'))['checks']==36
for file in ['README.md','CHANGELOG-v0.4.1.md','VERIFICATION-v0.4.1.md']:
 for link in re.findall(r'\]\(([^)]+)\)',(ROOT/file).read_text(encoding='utf8')):
  if not re.match(r'^(?:https?:|#)',link):assert (ROOT/link.split('#')[0]).is_file(),(file,link)
OUT.mkdir(parents=True)
shutil.copyfile(ROOT/'ExcelWorkbench-Local.html',OUT/'ExcelWorkbench-Local.html')
shutil.copyfile(ROOT/'CHANGELOG-v0.4.1.md',OUT/'使用说明与修复记录.md')
text=(ROOT/'VERIFICATION-v0.4.1.md').read_text(encoding='utf8')
text=re.sub(r'\[([^\]]+)\]\(verification/[^)]+\)',r'\1（证据保留在项目verification目录）',text)
(OUT/'验证记录.md').write_text(text,encoding='utf8')
files=['ExcelWorkbench-Local.html','使用说明与修复记录.md','验证记录.md']
(OUT/'SHA256SUMS').write_text(''.join(sha(OUT/f)+'  '+f+'\n' for f in files),encoding='utf8')
print(json.dumps({'path':str(OUT),'bytes':(OUT/'ExcelWorkbench-Local.html').stat().st_size,'sha256':sha(OUT/'ExcelWorkbench-Local.html'),'browserTests':33,'readbackChecks':36,'largeRows':120000,'bodyCells':2520021,'priorV04Unchanged':True},ensure_ascii=False))
