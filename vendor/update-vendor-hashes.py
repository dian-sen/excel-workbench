# Refresh/verify every vendor file, excluding only the manifest itself. Never downloads.
import argparse, hashlib, pathlib
p = argparse.ArgumentParser()
p.add_argument('--check', action='store_true')
a = p.parse_args()
root = pathlib.Path(__file__).resolve().parent.parent
vendor = root / 'vendor'
manifest = vendor / 'SHA256SUMS'
files = sorted((x for x in vendor.rglob('*') if x.is_file() and x != manifest), key=lambda x: x.relative_to(root).as_posix().lower())
lines = [hashlib.sha256(x.read_bytes()).hexdigest() + '  ' + x.relative_to(root).as_posix() for x in files]
expected = chr(10).join(lines) + chr(10)
if a.check:
    if manifest.read_text(encoding='utf-8-sig') != expected: raise SystemExit('vendor manifest incomplete or mismatched')
    print('PASS: all ' + str(len(files)) + ' vendor files match SHA256SUMS; no unlisted vendor files')
else:
    manifest.write_text(expected, encoding='utf-8')
    print('Pinned all ' + str(len(files)) + ' vendor files')
