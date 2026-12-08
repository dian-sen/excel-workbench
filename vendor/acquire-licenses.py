import base64, hashlib, json, pathlib, ssl, urllib.request, time
root=pathlib.Path('vendor/licenses'); root.mkdir(parents=True,exist_ok=True)
opener=urllib.request.build_opener(urllib.request.ProxyHandler({'https':'http://127.0.0.1:7897'}))
items=[('dotnet/Open-XML-SDK','a873d3fbff9bffe179fea62486da950adf5be65d','LICENSE.md','DocumentFormat.OpenXml.2.20.0-LICENSE.md'),('ExcelDataReader/ExcelDataReader','e5b7d41b580603c866b9097496139080c0bba105','LICENSE','ExcelDataReader.3.6.0-LICENSE.txt'),('microsoft/dotnet','master','LICENSE','Microsoft.NETFramework.ReferenceAssemblies.net46-LICENSE.txt')]
for repo,ref,name,out in items:
    url='https://api.github.com/repos/'+repo+'/contents/'+name+'?ref='+ref
    for attempt in range(3):
        try:
            req=urllib.request.Request(url,headers={'User-Agent':'ExcelWorkbench-Offline-Dependencies','Accept':'application/vnd.github+json'})
            with opener.open(req,timeout=45) as r: info=json.load(r)
            data=base64.b64decode(info['content']); (root/out).write_bytes(data)
            evidence={'sourceUrl':url,'blobSha':info['sha'],'bytes':len(data),'sha256':hashlib.sha256(data).hexdigest(),'retrievedUtc':time.strftime('%Y-%m-%dT%H:%M:%SZ',time.gmtime())}
            (root/(out+'.source.json')).write_text(json.dumps(evidence,indent=2),encoding='utf-8')
            print(json.dumps(evidence),flush=True); break
        except Exception as e:
            print(repo,attempt+1,str(e),flush=True)
            if attempt==2: raise
            time.sleep(2)
