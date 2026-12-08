# Reproducible HSSF-only asset selection. No network, restore, installer or host edits.
import base64, hashlib, json, pathlib, time, zipfile
root = pathlib.Path(__file__).resolve().parent.parent
vendor = root / 'vendor'
items = [
    ('npoi.2.4.1.nupkg', '697c0a0c33fb8e91be67be87f72176575181576aa39babf677f6b89a8089aef2', [
        ('lib/net45/NPOI.dll', 'lib/NPOI.2.4.1/net45/NPOI.dll'),
        ('lib/NPOI.xml', 'lib/NPOI.2.4.1/net45/NPOI.xml'),
        ('NPOI.nuspec', 'packages/NPOI.nuspec'),
        ('LICENSE', 'licenses/NPOI.2.4.1-LICENSE.txt')]),
    ('sharpziplib.1.3.3.nupkg', '1d61104ca87d2adc20ff3225d3bf5d0221fea1bd92856140a8b806e9780832be', [
        ('lib/net45/ICSharpCode.SharpZipLib.dll', 'lib/SharpZipLib.1.3.3/net45/ICSharpCode.SharpZipLib.dll'),
        ('lib/net45/ICSharpCode.SharpZipLib.xml', 'lib/SharpZipLib.1.3.3/net45/ICSharpCode.SharpZipLib.xml'),
        ('SharpZipLib.nuspec', 'packages/SharpZipLib.nuspec')])
]
for name, expected, mappings in items:
    package = vendor / 'packages' / name
    data = package.read_bytes()
    record = json.loads(package.with_suffix('.nupkg.download.json').read_text(encoding='utf-8-sig'))
    actual512 = base64.b64encode(hashlib.sha512(data).digest()).decode('ascii')
    if hashlib.sha256(data).hexdigest() != expected:
        raise ValueError('Pinned package SHA256 mismatch: ' + name)
    if record.get('cdnSha512Matches') is not True or actual512 != record.get('cdnSha512Base64') or actual512 != record.get('sha512Base64'):
        raise ValueError('Recorded CDN SHA512 mismatch: ' + name)
    with zipfile.ZipFile(package) as z:
        if z.testzip() is not None: raise ValueError('Bad package ZIP CRC: ' + name)
        for member, relative in mappings:
            dest = vendor / relative
            payload = z.read(member)
            if not dest.exists() or dest.read_bytes() != payload:
                dest.parent.mkdir(parents=True, exist_ok=True)
                dest.write_bytes(payload)
    print(name + ': SHA256, CDN SHA512 and ZIP CRC verified; selected net45 assets only')
license_path = vendor / 'licenses/NPOI.2.4.1-LICENSE.txt'
source = {
    'sourceUrl': 'https://globalcdn.nuget.org/packages/npoi.2.4.1.nupkg',
    'packagePath': 'vendor/packages/npoi.2.4.1.nupkg',
    'packageMember': 'LICENSE',
    'license': 'Apache-2.0',
    'bytes': license_path.stat().st_size,
    'sha256': hashlib.sha256(license_path.read_bytes()).hexdigest()
}
license_path.with_suffix('.txt.source.json').write_text(json.dumps(source, indent=2) + chr(10), encoding='utf-8')
license_path = vendor / 'licenses/SharpZipLib.1.3.3-LICENSE.txt'
text = license_path.read_text(encoding='utf-8-sig')
if 'Permission is hereby granted' not in text or 'SharpZipLib' not in text:
    raise ValueError('Invalid SharpZipLib license text')
source = json.loads(license_path.with_suffix('.txt.download.json').read_text(encoding='utf-8-sig'))
source.update({
    'upstreamUrl': 'https://github.com/icsharpcode/SharpZipLib/blob/1b1ab013ce1df02d8f27cf582197759c614d9126/LICENSE.txt',
    'repositoryCommit': '1b1ab013ce1df02d8f27cf582197759c614d9126',
    'license': 'MIT'
})
license_path.with_suffix('.txt.source.json').write_text(json.dumps(source, indent=2) + chr(10), encoding='utf-8')
print('License source evidence refreshed; runtime set is NPOI.dll + ICSharpCode.SharpZipLib.dll')
