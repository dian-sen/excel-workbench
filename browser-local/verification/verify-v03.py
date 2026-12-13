from pathlib import Path
from datetime import datetime,timedelta
from decimal import Decimal
from zipfile import ZipFile
from xml.etree import ElementTree as E
import json,hashlib
from openpyxl import load_workbook
BASE=Path(__file__).resolve().parent.parent.parent
ART=BASE/'artifacts'/'browser-local-v0.3'
passed=[]
def check(name,ok):
    assert ok,name;passed.append(name);print('PASS '+name)
def book(name):
    p=ART/name
    with ZipFile(p) as z:
        check(name+' ZIP CRC',z.testzip() is None)
        for n in z.namelist():
            if n.endswith('.xml'):E.fromstring(z.read(n))
    return load_workbook(p,read_only=True,data_only=False)
for name in ['dates-v03.xlsx','dates-1904-v03.xlsx']:
    w=book(name);s=w.worksheets[0];r=list(s.values)
    check(name+' original title and header positions',r[0][0]=='日期处理标题' and r[1][0]=='原日期')
    check(name+' all16 records retained',len(r)==18)
    for pos,expected in [('A3',datetime(2026,1,20)),('A4',datetime(2026,1,20)),('A5',datetime(2026,1,23)),('A6',datetime(2026,1,20)),('A7',datetime(2026,1,2)),('A8',datetime(2024,2,29)),('A14',datetime(2026,1,20,12))]:
        c=s[pos];check(name+' '+pos+' native date+format',c.value==expected and c.data_type=='d' and c.number_format=='yyyy-mm-dd')
    check(name+' ISO time retained to Excel reader precision',s['A9'].value==datetime(2026,1,20,12,34,56,123000) and s['A9'].number_format=='yyyy-mm-dd')
    check(name+' invalid text left exact',s['A10'].value=='2026-02-29' and s['A11'].value==' 260120' and s['A12'].value=='12345678901234567890' and s['A13'].value=='2026-01-20T00:00:00Z')
    check(name+' ordinary numbers not misread as dates',s['A15'].value==46042 and s['A15'].data_type=='n' and s['A16'].value==1.2)
    check(name+' formula only cached no formula output',s['A17'].data_type=='d' and s['A17'].value==datetime(2026,1,20)+(timedelta(days=1462) if '1904' in name else timedelta(0)))
    check(name+' selected sheet plus complete audit only',len(w.sheetnames)==2 and w.sheetnames[1]=='明细')
    detail=list(w.worksheets[1].values);check(name+' audit physical columns',detail[0][:3]==('结果类别','物理行号','列') and any(row[1]==5 and row[2]=='A' for row in detail[1:]))
    w.close()
w=book('dates-alternate-v03.xlsx');s=w.worksheets[0]
check('alternate seven layout Dec3',s['A5'].value==datetime(2026,12,3))
check('missing year explicit2024',s['A6'].value==datetime(2024,1,20));w.close()
for name in ['columns-v03.xlsx','columns-1904-v03.xlsx']:
    w=book(name);s=w.worksheets[0];r=list(s.values)
    check(name+' title/header and13records',len(r)==15 and r[0][0]=='互补处理标题' and r[1][0]=='左列')
    check(name+' text20 both sides exact Text',all(s[x].value=='12345678901234567890' and s[x].data_type=='s' and s[x].number_format=='@' for x in ['A3','B3']))
    check(name+' leading zero bidirectional',s['A4'].value==s['B4'].value=='00001234')
    check(name+' zero preserved as number',s['A5'].value==s['B5'].value==0 and s['B5'].data_type=='n')
    check(name+' literal NULL and invisibleblank fill',s['A6'].value==s['B6'].value=='NULL' and s['A7'].value==s['B7'].value=='00123')
    check(name+' ZWJ meaningful nooverwrite',s['A8'].value=='\u200d' and s['B8'].value=='保持各自值' and s['A9'].value=='原左' and s['B9'].value=='原右')
    check(name+' ordinary numeric display normalization',s['A10'].value==s['B10'].value==0.125 and s['A10'].number_format=='0.############################')
    check(name+' native date originaltime copied',s['A11'].value==s['B11'].value==datetime(2026,1,20,12) and s['B11'].number_format=='yyyy-mm-dd hh:mm:ss')
    check(name+' formula blank not overwritten',s['A12'].value in [None,''] and s['B12'].value=='不得覆盖空公式')
    check(name+' risky16digit not copied',s['A13'].value=='1234567890123456' and s['A13'].data_type=='s' and s['B13'].value is None)
    check(name+' both blank remain blank',s['A14'].value is None and s['B14'].value is None)
    check(name+' formula-shaped text literal',s['A15'].value==s['B15'].value=='=不是公式' and s['B15'].data_type=='s')
    check(name+' only2output sheets',len(w.sheetnames)==2)
    w.close()
w=book('columns-large-v03.xlsx');s=w.worksheets[0];count=0
for i,row in enumerate(s.iter_rows(min_row=2),1):
    expected=str(10000000000000000000+i)
    assert row[0].value==row[1].value==expected and row[0].data_type==row[1].data_type=='s' and row[0].number_format==row[1].number_format=='@',(i,'Text20')
    assert row[2].value=='20260120' and row[3].value==i,(i,'unselected')
    count+=1
check('all32768 rows exact20digit fill and untouched columns',count==32768)
check('full32768 audit entries exported',sum(1 for _ in w.worksheets[1].iter_rows(min_row=2))==32768)
w.close()
manifest=json.loads((ART/'fixtures.json').read_text(encoding='utf8'))['fixtures'];check('all original fixture hashes unchanged',all(hashlib.sha256((ART/'fixtures'/n).read_bytes()).hexdigest()==d['sha256'] for n,d in manifest.items()))
result={'checks':len(passed),'passed':passed,'rows':count,'independentReader':'openpyxl + XML/ZIP','Excel2010':'NOT_TESTED'}
(ART/'independent-v03-result.json').write_text(json.dumps(result,indent=2),encoding='utf8');print(json.dumps({'checks':len(passed),'rows':count}))
