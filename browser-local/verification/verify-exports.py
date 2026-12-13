"""Independent ZIP/XML and openpyxl oracle for exported synthetic workbooks."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as E
import hashlib,json,re
from openpyxl import load_workbook
BASE=Path(__file__).resolve().parent.parent
ART=BASE.parent/'artifacts'/'browser-local-v0.1'
NS={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
checks=[]
def check(name,condition):
    assert condition,name
    checks.append(name);print('PASS '+name)
def worksheet(name):
    p=ART/name
    with ZipFile(p) as z:
        check(name+' ZIP CRC',z.testzip() is None)
        parts={n:z.read(n) for n in z.namelist()}
        for n,d in parts.items():
            if n.endswith('.xml') or n.endswith('.rels'):E.fromstring(d)
        wb=E.fromstring(parts['xl/workbook.xml'])
        check(name+' sheet names <=31',all(len(n.get('name'))<=31 for n in wb.findall('m:sheets/m:sheet',NS)))
        check(name+' no formulas or links',all(not E.fromstring(d).findall('.//m:f',NS) for n,d in parts.items() if '/worksheets/' in n))
        check(name+' no macro or external parts',not any('vba' in n.lower() or 'externalLinks/' in n for n in parts))
        s=E.fromstring(parts['xl/worksheets/sheet1.xml'])
        return {c.get('r'):c for c in s.findall('.//m:c',NS)}
def string(c):
    return ''.join(c.itertext())
c=worksheet('fill-result.xlsx')
check('Q2 preserves leading zeros as inline text',c['Q2'].get('t')=='inlineStr' and string(c['Q2'])=='001200')
check('Q3 preserves 18-digit last digit',c['Q3'].get('t')=='inlineStr' and string(c['Q3'])=='123456789012345679')
check('Q4 formula-looking text remains literal',c['Q4'].get('t')=='inlineStr' and string(c['Q4'])=='=不是公式')
check('R5 conflict is visible', '冲突' in string(c['R5']))
check('Q6 original value retained',string(c['Q6'])=='已有值')
check('filtered and case-sensitive missing rows remain unfilled','Q9' not in c and 'Q10' not in c)
w=load_workbook(ART/'fill-result.xlsx',data_only=False)
check('independent openpyxl fills row partition',w.worksheets[0].max_row==10 and w.worksheets[0].max_column==20)
check('literal value is a string in independent reader',w.worksheets[0]['Q4'].data_type=='s')
c=worksheet('merge-result.xlsx');w=load_workbook(ART/'merge-result.xlsx',data_only=False);s=w.worksheets[0]
check('merge row order and internal empty row preserved',[s.cell(r,1).value for r in range(2,6)]==['001',None,'002','003'])
check('merge original physical blank row traced',s['E3'].value=='3')
c=worksheet('compare-result.xlsx');w=load_workbook(ART/'compare-result.xlsx',data_only=False);s=w.worksheets[0]
check('compare row order and row count',s.max_row==10 and s['A2'].value=='00123' and s['A4'].value=='123456789012345672')
c=worksheet('types-roundtrip.xlsx')
check('numeric precision risk exports exact saved literal text',c['B6'].get('t')=='inlineStr')
check('date output is explicit ISO text',c['B7'].get('t')=='inlineStr' and re.match(r'\d{4}-\d{2}-\d{2}',string(c['B7'])) is not None)
check('OOXML escape-like text is safely escaped',string(c['B12']).startswith('_x005F_x0041_'))
c=worksheet('wide-long-name-result.xlsx');w=load_workbook(ART/'wide-long-name-result.xlsx');s=w.worksheets[0]
check('wide input retains all three generated fields',s.max_column==259 and s.cell(1,257).value=='回填状态' and s.cell(1,259).value=='命中来源')
check('all source sample hashes unchanged',all(hashlib.sha256((BASE/'samples'/n).read_bytes()).hexdigest()==v['sha256'] for n,v in json.loads((ART/'fixture-hashes.json').read_text(encoding='utf8')).items()))
report={'checks':len(checks),'passed':checks,'independentReader':'openpyxl + stdlib zipfile/ElementTree','realExcel2010':'NOT_TESTED'}
(ART/'independent-verification.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf8')
print(str(len(checks))+' independent checks passed')
