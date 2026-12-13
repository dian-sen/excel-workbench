"""Independent v0.2 oracle: inspect exported XML, formats, full dataset and sources."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as E
from datetime import datetime
import json,hashlib
from decimal import Decimal
from openpyxl import load_workbook
BASE=Path(__file__).resolve().parent.parent
ART=BASE.parent/'artifacts'/'browser-local-v0.2'
NS={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
passed=[]
def check(name,condition):
    assert condition,name
    passed.append(name);print('PASS '+name)
def workbook(name):
    p=ART/name
    with ZipFile(p) as z:
        check(name+' CRC valid',z.testzip() is None)
        for item in z.infolist():
            if item.filename.endswith('.xml') or item.filename.endswith('.rels'):E.fromstring(z.read(item.filename))
        sheet=E.fromstring(z.read('xl/worksheets/sheet1.xml'))
        check(name+' has no formula cells',not sheet.findall('.//m:f',NS))
        check(name+' exports all rows visibly',not sheet.findall('.//m:row[@hidden="1"]',NS) and sheet.find('m:autoFilter',NS) is None)
        check(name+' has style and format table','xl/styles.xml' in z.namelist())
    return load_workbook(p,read_only=True,data_only=False)
w=workbook('merge-v02.xlsx');s=w.worksheets[0];r=list(s.values)
check('variable merge widths retain 4 data columns +3 source columns',s.max_column==7 or len(r[0])==7)
check('merge order including interior blank row',[a[0] for a in r[1:]]==['A1',None,'A2','B1','C1'])
check('narrow columns padded without shifting source values',r[1][:4]==('A1','甲',None,None) and r[4][:4]==('B1','丙',12.3456,'尾列不丢失') and r[5][:4]==('C1','丁',3.2,None))
check('first nonblank positional header kept with full mapping',r[0][:4]==('编号','名称','数值','备注') and '列对应' in w.sheetnames)
check('merge decimal formats retained',s['C5'].number_format=='0.0000' and s['C6'].number_format=='0.0000')
check('mapping records conflicting headers',any('代码' in str(row) for row in w['列对应'].values))
w.close()
w=workbook('self-v02.xlsx');s=w.worksheets[0];rows=list(s.values);h=rows[0];idx={n:i for i,n in enumerate(h)};m={r[1]:r for r in rows[1:]}
check('self duplicate groups first stable including first occurrence',[r[1] for r in rows[1:6]]==['A首','A末','B首','B中','B末'])
check('self excludes unique own match',m['单次'][idx['其他匹配数']]==0)
check('two-row duplicates count one other for each',[m[k][idx['其他匹配数']] for k in ['A首','A末']]==[1,1])
check('three-row duplicates count two others for all rows',[m[k][idx['其他匹配数']] for k in ['B首','B中','B末']]==[2,2,2])
check('original physical rows make sorting auditable',[m[k][idx['原始行号']] for k in ['A首','A末','B首','B中','B末']]==[3,5,4,6,10])
check('20-digit unique values distinct',m['20位一'][0]=='12345678901234567890' and m['20位二'][0]=='12345678901234567891' and m['20位一'][idx['其他匹配数']]==0)
check('self never appears in listed lookup row numbers',all(str(row[idx['原始行号']]) not in str(row[idx['查找范围行号']] or '').split(', ') for row in rows[1:]))
w.close()
w=workbook('self-original-order-v02.xlsx');check('grouping disabled keeps original order',[r[1] for r in list(w.worksheets[0].values)[1:]]==['单次','A首','B首','A末','B中','20位一','20位二','空键','B末']);w.close()
w=workbook('formats-v02.xlsx');s=w.worksheets[0];r=list(s.values)
check('20-digit Text string and explicit Text format preserved',s['B2'].value=='12345678901234567890' and s['B2'].data_type=='s' and s['B2'].number_format=='@')
check('leading zero Text preserved',s['B3'].value=='00000000000000000123' and s['B3'].number_format=='@')
check('formula-looking text is not a formula',s['B4'].value=='=1+2' and s['B4'].data_type=='s' and s['B4'].number_format=='@')
check('numeric decimal stays number and custom decimal format',s['B5'].data_type=='n' and s['B5'].value==12.3 and s['B5'].number_format=='0.0000')
check('number leading-zero display retained',s['B6'].value==123 and s['B6'].number_format=='000000')
check('1900 date stays datetime and exact format',s['B7'].value==datetime(2026,12,11,13,14,15) and s['B7'].number_format=='yyyy-mm-dd hh:mm:ss')
check('percent stays numeric and exact format',s['B8'].value==0.125 and s['B8'].number_format=='0.00%')
check('currency stays numeric and exact format',s['B9'].value==1234.5 and s['B9'].number_format=='"¥"#,##0.00')
check('formatted blank Text retained',s['B10'].value in [None,''] and s['B10'].number_format=='@')
check('mixed workbook1904 date rebased correctly',s['B11'].value==datetime(2026,12,11,13,14,15) and s['B11'].number_format=='yyyy-mm-dd hh:mm:ss')
w.close()
w=workbook('fill-formats-v02.xlsx');s=w.worksheets[0]
check('filled Text20 retains source string and Text format',s['B2'].value=='12345678901234567890' and s['B2'].number_format=='@' and s['B2'].data_type=='s')
check('filled number retains source decimal format',s['B3'].value==12.3 and s['B3'].number_format=='0.0000')
check('filled date retains date system value and format',s['B4'].value==datetime(2026,12,11,13,14,15) and s['B4'].number_format=='yyyy-mm-dd hh:mm:ss')
check('existing20digit target stays intact',s['B5'].value=='00000000000000000456' and s['B5'].number_format=='@')
w.close()
w=workbook('hidden-sheets-v02.xlsx');check('explicit hidden sheet included',[r[0] for r in list(w.worksheets[0].values)[1:]]==['B1','h']);w.close()
# Stream all 32768 exported records and validate every key + filled value + format.
with ZipFile(ART/'fixtures'/'large-32768.xlsx') as z:
    source_xml=E.fromstring(z.read('xl/worksheets/sheet1.xml'))
raw_decimals={int(c.get('r')[1:])-1:c.find('m:v',NS).text for c in source_xml.findall('.//m:c',NS) if c.get('r','').startswith('D') and c.find('m:v',NS) is not None}
del source_xml
def precision_risk(raw):
    d=Decimal(raw).normalize();digits=d.as_tuple().digits
    return d!=0 and (len(digits)>15 or d.adjusted()+1>15)
w=workbook('large-fill-v02.xlsx');s=w.worksheets[0];count=0;last=None;risk_decimals=0
for row in s.iter_rows(min_row=2):
    count+=1;last=row
    assert row[0].value==str(10000000000000000000+count),(count,'key')
    assert row[16].value==str(20000000000000000000+count),(count,'fill')
    assert row[0].data_type=='s' and row[16].data_type=='s' and row[0].number_format=='@' and row[16].number_format=='@',(count,'textformat')
    raw=raw_decimals[count]
    if precision_risk(raw):
        risk_decimals+=1
        assert row[3].data_type=='s' and row[3].number_format=='@' and row[3].value==raw,(count,'precision-risk literal')
    else:
        assert row[3].data_type=='n' and row[3].number_format=='0.0000' and Decimal(str(row[3].value))==Decimal(raw),(count,'safe decimal')
check('full32768 rows and final tail included',count==32768 and last[0].value=='10000000000000032768' and last[16].value=='20000000000000032768')
check('all65536 key/value cells keep exact20digit text and @ format',True)
check('all32768 numeric fields preserve safe format or exact precision-risk text',True)
w.close()
with ZipFile(ART/'large-fill-v02.xlsx') as z:
    parts={n:z.getinfo(n).file_size for n in z.namelist()};check('shared strings reduce repeated XML','xl/sharedStrings.xml' in parts)
    metrics={'compressedBytes':(ART/'large-fill-v02.xlsx').stat().st_size,'uncompressedParts':parts,'totalXmlBytes':sum(parts.values())}
manifest=json.loads((ART/'fixture-report.json').read_text(encoding='utf8'))['fixtures']
check('all original input hashes unchanged',all(hashlib.sha256((ART/'fixtures'/name).read_bytes()).hexdigest()==meta['sha256'] for name,meta in manifest.items()))
result={'passed':passed,'checks':len(passed),'largeExport':metrics,'largeRows':count,'precisionRiskDecimals':risk_decimals,'independentReader':'openpyxl + XML/ZIP','Excel2010':'NOT_TESTED','targetServer2012':'NOT_TESTED'}
(ART/'independent-v02-result.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf8')
print(json.dumps({'checks':len(passed),'rows':count,'compressed':metrics['compressedBytes'],'xmlTotal':metrics['totalXmlBytes']},ensure_ascii=False))
