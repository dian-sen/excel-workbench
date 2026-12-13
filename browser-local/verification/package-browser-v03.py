"""Build v0.3 from the verified standalone; never change earlier releases."""
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
import hashlib,json,re,shutil
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT.parent/'dist'/'browser-local-v0.3-20261212'
EXPECTED='e82c212c64b5301b066d37f16b38e8d2499b3bb3fa250c47213e9e6c6baee39a'
sha=lambda p:hashlib.sha256(p.read_bytes()).hexdigest()
assert sha(ROOT/'ExcelWorkbench-Local.html')==EXPECTED
assert not OUT.exists(),'Inspect existing release instead of overwriting'
for filename,count in [('v03-browser-result.json',13),('v03-existing-browser-result.json',11),('v03-existing-io-result.json',12)]:
    r=json.loads((ROOT/'verification'/filename).read_text(encoding='utf8'));assert len(r['passed'])==count and not r['failed'] and not r['errors'],filename
r=json.loads((ROOT/'verification'/'v03-browser-result.json').read_text(encoding='utf8'));assert r['htmlSha256']==EXPECTED
assert json.loads((ROOT/'verification'/'v03-independent-result.json').read_text(encoding='utf8'))['checks']==67
allowed={'.js','.css','.html','.md','.txt','.json','.py','.png','.xlsx'}
exclude={'SHA256SUMS','CONTRACT-v0.2.md','CONTRACT-v0.3.md','verification/browser-check.js','verification/verify-exports.py','verification/browser-result.json','verification/independent-result.json','verification/workbench.png','verification/inspect-v03-audit.py','verification/delivery-v03.md'}
files=sorted(p for p in ROOT.rglob('*') if p.is_file() and p.relative_to(ROOT).as_posix() not in exclude and '__pycache__' not in p.parts)
assert all(p.suffix in allowed for p in files)
filepaths={p.resolve() for p in files};links=0
for p in files:
    if p.suffix!='.md':continue
    for raw in re.findall(r'\]\(([^)]+)\)',p.read_text(encoding='utf8')):
        raw=raw.strip().strip('<>')
        if re.match(r'^(?:[a-z]+:|#)',raw):continue
        target=(p.parent/raw.split('#')[0]).resolve()
        assert target.is_relative_to(ROOT.resolve()) and target in filepaths,(p,raw)
        links+=1
manifest=ROOT/'SHA256SUMS'
manifest.write_text(''.join(sha(p)+'  '+p.relative_to(ROOT).as_posix()+'\n' for p in files),encoding='utf8');files.append(manifest)
OUT.mkdir(parents=True)
archive=OUT/'ExcelWorkbench-browser-local-v0.3.zip'
with ZipFile(archive,'x',ZIP_DEFLATED,compresslevel=9) as z:
    for p in files:z.write(p,'ExcelWorkbench-browser-local/'+p.relative_to(ROOT).as_posix())
with ZipFile(archive) as z:
    assert z.testzip() is None and len(z.namelist())==len(files)
    for p in files:assert hashlib.sha256(z.read('ExcelWorkbench-browser-local/'+p.relative_to(ROOT).as_posix())).hexdigest()==sha(p),p
shutil.copyfile(ROOT/'ExcelWorkbench-Local.html',OUT/'ExcelWorkbench-Local.html')
shutil.copyfile(ROOT/'verification'/'delivery-v03.md',OUT/'交付说明.md')
assert sha(OUT/'ExcelWorkbench-Local.html')==EXPECTED
(OUT/'SHA256SUMS').write_text(''.join(sha(OUT/name)+'  '+name+'\n' for name in [archive.name,'ExcelWorkbench-Local.html','交付说明.md']),encoding='utf8')
r={'archive':archive.name,'bytes':archive.stat().st_size,'sha256':sha(archive),'standaloneBytes':(OUT/'ExcelWorkbench-Local.html').stat().st_size,'standaloneSha256':EXPECTED,'payloadFiles':len(files),'relativeLinks':links,'newCoreChecks':348,'newBrowserGroups':13,'existingBrowserGroups':23,'independentChecks':67,'largeRows':32768,'status':'PASS'}
(OUT/'package-verification.json').write_text(json.dumps(r,ensure_ascii=False,indent=2),encoding='utf8');print(json.dumps(r,ensure_ascii=False))
