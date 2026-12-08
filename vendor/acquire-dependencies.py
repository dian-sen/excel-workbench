# Dependency acquisition utility. Not used by offline build/package scripts.
# Downloads only; never executes installers or changes host settings.
import argparse, base64, hashlib, json, pathlib, ssl, time, urllib.request, zipfile

p = argparse.ArgumentParser()
p.add_argument('--proxy')
p.add_argument('--url', required=True)
p.add_argument('--output', required=True)
a = p.parse_args()
handlers = [urllib.request.ProxyHandler({'https': a.proxy, 'http': a.proxy})] if a.proxy else []
client = urllib.request.build_opener(*handlers)
path = pathlib.Path(a.output)
path.parent.mkdir(parents=True, exist_ok=True)
for attempt in range(1, 4):
    try:
        req = urllib.request.Request(a.url, headers={'User-Agent': 'ExcelWorkbench-dependency-acquisition/1.0'})
        with client.open(req, timeout=60) as r:
            headers = dict(r.headers)
            final_url = r.url
            expected_len = int(r.headers.get('Content-Length', 0))
            with path.with_suffix(path.suffix + '.part').open('wb') as f:
                while True:
                    data = r.read(1024 * 1024)
                    if not data: break
                    f.write(data)
        part = path.with_suffix(path.suffix + '.part')
        if expected_len and part.stat().st_size != expected_len: raise RuntimeError('Content-Length mismatch')
        if path.suffix == '.nupkg':
            with zipfile.ZipFile(part) as z:
                corrupt = z.testzip()
                if corrupt: raise RuntimeError('ZIP CRC failed: ' + corrupt)
        part.replace(path)
        data = path.read_bytes()
        digest = base64.b64encode(hashlib.sha512(data).digest()).decode()
        cdn_digest = next((v for k,v in headers.items() if k.lower() == 'x-ms-meta-sha512'), None)
        if cdn_digest and cdn_digest != digest: raise RuntimeError('CDN SHA512 mismatch')
        record = {'sourceUrl': a.url, 'finalUrl': final_url, 'bytes': len(data), 'sha256': hashlib.sha256(data).hexdigest(), 'sha512Base64': digest, 'cdnSha512Base64': cdn_digest, 'cdnSha512Matches': digest == cdn_digest if cdn_digest else None, 'tls': ssl.OPENSSL_VERSION, 'acquiredUtc': time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime())}
        path.with_suffix(path.suffix + '.download.json').write_text(json.dumps(record, indent=2), encoding='utf-8')
        print(json.dumps(record))
        break
    except Exception as e:
        print('Attempt %d failed: %s' % (attempt, e), flush=True)
        if attempt == 3: raise
        time.sleep(2)
