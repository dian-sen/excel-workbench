from pathlib import Path
from zipfile import ZipFile
import hashlib,json,re,shutil,difflib
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT.parent/'dist'/'browser-local-v0.4-20261212'
EXPECTED='b38c000df86a2cbf96a5fffbc8fb56a52780663e5083b4af4f42a85e87d5f003'
sha=lambda p:hashlib.sha256(p.read_bytes()).hexdigest()
assert sha(ROOT/'ExcelWorkbench-Local.html')==EXPECTED
assert not OUT.exists(),'Inspect existing release before overwriting'
for name,count in [('v04-browser-result.json',15),('v04-previous-ui-result.json',11),('v04-previous-io-result.json',12)]:
 r=json.loads((ROOT/'verification'/name).read_text(encoding='utf8'));assert len(r['passed'])==count and not r['failed'] and not r['errors']
r=json.loads((ROOT/'verification'/'v04-browser-result.json').read_text(encoding='utf8'));assert r['htmlSha256']==EXPECTED
assert json.loads((ROOT/'verification'/'v04-independent-result.json').read_text(encoding='utf8'))['checks']==78
prior=ROOT.parent/'dist'/'browser-local-v0.3-20261212'
assert sha(prior/'ExcelWorkbench-Local.html')=='e82c212c64b5301b066d37f16b38e8d2499b3bb3fa250c47213e9e6c6baee39a'
assert sha(prior/'ExcelWorkbench-browser-local-v0.3.zip')=='dc04f99fba0ffc05b1f31600400df8ff6297e5522e67c2b9ae44efcdc403009f'
# Review source deltas against archived v0.3 source; runtime files were tested from this tree.
review={}
with ZipFile(prior/'ExcelWorkbench-browser-local-v0.3.zip') as z:
 for name in ['app.js','core.js','data-tools.js','xlsx-io.js','index.html','styles.css']:
  a=z.read('ExcelWorkbench-browser-local/'+name).decode('utf8').splitlines();b=(ROOT/name).read_text(encoding='utf8').splitlines()
  diff=list(difflib.unified_diff(a,b,fromfile='v0.3/'+name,tofile='v0.4/'+name))
  review[name]={'changedDiffLines':len(diff),'previousLines':len(a),'currentLines':len(b)}
page=(ROOT/'ExcelWorkbench-Local.html').read_text(encoding='utf8')
assert 'id="offlineHelp"' in page and '处理顺序' in page and 'nullTextAsBlank' in page
assert len(re.findall(r'<script>',page))==7 and not re.search(r'<script[^>]+src=|<link[^>]+stylesheet',page)
for n in ['CHANGELOG-v0.4.md','VERIFICATION-v0.4.md','README.md']:
 for raw in re.findall(r'\]\(([^)]+)\)',(ROOT/n).read_text(encoding='utf8')):
  raw=raw.strip().strip('<>')
  if not re.match(r'^(?:[a-z]+:|#)',raw):assert (ROOT/raw.split('#')[0]).exists(),(n,raw)
OUT.mkdir(parents=True)
shutil.copyfile(ROOT/'ExcelWorkbench-Local.html',OUT/'ExcelWorkbench-Local.html')
shutil.copyfile(ROOT/'verification'/'delivery-v04.md',OUT/'使用说明.md')
# A separate report should remain independently useful; remove relative source links from the delivery copy.
report=(ROOT/'VERIFICATION-v0.4.md').read_text(encoding='utf8')
report=re.sub(r'\[([^\]]+)\]\([^)]+\)',r'\1（证据保留在项目验证目录）',report)
(OUT/'验证记录.md').write_text(report,encoding='utf8')
checks={'version':'0.4','status':'PASS','htmlBytes':(OUT/'ExcelWorkbench-Local.html').stat().st_size,'sha256':EXPECTED,'newCoreGroups':63,'existingCoreGroups':20,'dataToolsCases':344,'newBrowserGroups':15,'existingBrowserGroups':23,'independentReadbackChecks':78,'largeRows':32768,'auditRows':131072,'previousReleaseUnchanged':True,'sourceReview':review}
(OUT/'package-verification.json').write_text(json.dumps(checks,indent=2,ensure_ascii=False),encoding='utf8')
files=['ExcelWorkbench-Local.html','使用说明.md','验证记录.md','package-verification.json']
(OUT/'SHA256SUMS').write_text(''.join(sha(OUT/f)+'  '+f+'\n' for f in files),encoding='utf8')
assert sha(OUT/'ExcelWorkbench-Local.html')==EXPECTED
print(json.dumps(checks,ensure_ascii=False))
