import hashlib, json, pathlib, time, urllib.request
from concurrent.futures import ThreadPoolExecutor
root = pathlib.Path('vendor/licenses')
root.mkdir(parents=True, exist_ok=True)
items = [
    ('dotnet/Open-XML-SDK', 'a873d3fbff9bffe179fea62486da950adf5be65d', ['LICENSE', 'LICENSE.txt', 'LICENSE.md'], 'DocumentFormat.OpenXml.2.20.0-LICENSE.txt'),
    ('ExcelDataReader/ExcelDataReader', 'e5b7d41b580603c866b9097496139080c0bba105', ['LICENSE', 'LICENSE.txt'], 'ExcelDataReader.3.6.0-LICENSE.txt'),
    ('microsoft/dotnet', 'master', ['LICENSE'], 'Microsoft.NETFramework.ReferenceAssemblies.net46-LICENSE.txt'),
]
def acquire(item):
    repo, ref, names, out = item
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({'https':'http://127.0.0.1:7897'}))
    for name in names:
        urls = ['https://cdn.jsdelivr.net/gh/'+repo+'@'+ref+'/'+name, 'https://github.com/'+repo+'/raw/'+ref+'/'+name]
        for url in urls:
            try:
                req = urllib.request.Request(url, headers={'User-Agent':'ExcelWorkbench-Offline-Dependencies'})
                with opener.open(req, timeout=20) as response:
                    data = response.read()
                    content_type = response.headers.get('Content-Type')
                text = data.decode('utf-8-sig')
                if '<html' in text.lower() or 'license' not in text.lower():
                    raise ValueError('Not a license text')
                (root/out).write_bytes(data)
                evidence = {'sourceUrl':url,'upstreamUrl':'https://github.com/'+repo+'/blob/'+ref+'/'+name,'contentType':content_type,'bytes':len(data),'sha256':hashlib.sha256(data).hexdigest(),'retrievedUtc':time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime())}
                (root/(out+'.source.json')).write_text(json.dumps(evidence, indent=2), encoding='utf-8')
                print(json.dumps(evidence), flush=True)
                return True
            except Exception as error:
                print(url+': '+str(error), flush=True)
    return False
with ThreadPoolExecutor(max_workers=3) as pool:
    result = list(pool.map(acquire, items))
if not all(result):
    raise SystemExit('Some licenses could not be acquired')
