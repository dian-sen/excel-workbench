import pathlib, zipfile, xml.etree.ElementTree as E
for p in pathlib.Path('vendor/packages').glob('*.nupkg'):
    print('PACKAGE',p.name)
    with zipfile.ZipFile(p) as z:
        for n in z.namelist():
            if n.lower().endswith('.nuspec'):
                dest = pathlib.Path('vendor/packages') / pathlib.Path(n).name
                dest.write_bytes(z.read(n))
                root = E.fromstring(z.read(n))
                for e in root.iter():
                    tag = e.tag.split('}')[-1]
                    if tag in ['id','version','license','licenseUrl','repository','dependencies','group','dependency']:
                        print(tag,e.attrib,e.text.strip() if e.text and len(e.text)<200 else '')
            if n.lower().endswith('.dll') and '/v4.6/' not in n: print(n)
            if 'license' in n.lower() or 'notice' in n.lower(): print(n)
        if 'documentformat' in p.name:
            prefix = 'lib/net46/'
            for n in z.namelist():
                if n.startswith(prefix) and n.endswith(('.dll','.xml')):
                    out=pathlib.Path('vendor/lib/DocumentFormat.OpenXml.2.20.0/net46')/n[len(prefix):]
                    out.parent.mkdir(parents=True,exist_ok=True); out.write_bytes(z.read(n))
        elif 'exceldata' in p.name:
            prefix = 'lib/net45/' if any(n.startswith('lib/net45/') for n in z.namelist()) else 'lib/net20/'
            for n in z.namelist():
                if n.startswith(prefix) and n.endswith(('.dll','.xml')):
                    out=pathlib.Path('vendor/lib/ExcelDataReader.3.6.0')/prefix[4:]/n[len(prefix):]
                    out.parent.mkdir(parents=True,exist_ok=True); out.write_bytes(z.read(n))
        else:
            for n in z.namelist():
                prefix='build/.NETFramework/v4.6/'
                if n.startswith(prefix) and not n.endswith('/'):
                    out=pathlib.Path('vendor/reference-assemblies/net46')/n[len(prefix):]
                    out.parent.mkdir(parents=True,exist_ok=True); out.write_bytes(z.read(n))
        for n in z.namelist():
            if ('license' in n.lower() or 'notice' in n.lower()) and not n.endswith('/'):
                out=pathlib.Path('vendor/licenses')/p.stem/pathlib.Path(n).name
                out.parent.mkdir(parents=True,exist_ok=True); out.write_bytes(z.read(n))
