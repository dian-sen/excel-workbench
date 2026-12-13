"""Create only synthetic XLSX fixtures; no user workbook is opened."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import json, hashlib
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT/'samples'
ART=ROOT.parent/'artifacts'/'browser-local-v0.1'
OUT.mkdir(exist_ok=True); ART.mkdir(parents=True,exist_ok=True)
def save(name,sheets):
    w=Workbook(); w.remove(w.active)
    for title,rows in sheets:
        s=w.create_sheet(title)
        for row in rows:
            s.append(row)
            for c in s[s.max_row]:
                if c.data_type == "f": c.data_type = "s"
    p=OUT/name;w.save(p);return p
header=['编号','姓名']+['字段'+str(n) for n in range(3,17)]+['回填值']
rows=[header]
for key,label,old in [('00123','张一',None),('123456789012345671','张二',None),('123456789012345672','张三',None),('duplicate','重复键',None),('keep','保留', '已有值'),('missing','未命中',None),(None,'空键',None),('filtered','被筛选',None),('case','大小写',None)]:
    rows.append([key,label]+[None]*14+[old])
save('sample-target.xlsx',[('目标表',rows)])
save('sample-sources.xlsx',[
    ('来源一',[['编号','值','状态'],['00123','001200','有效'],['123456789012345671','123456789012345679','有效'],['duplicate','甲','有效'],['keep','替代值','有效'],['filtered','不写入','停用'],['Case','大小写值','有效']]),
    ('来源二',[['编号','值','状态'],['123456789012345672','=不是公式','有效'],['duplicate','乙','有效']])])
save('sample-merge.xlsx',[('第一张',[['编号','名称'],['001','甲'],[None,None],['002','乙']]),('第二张',[['编号','名称'],['003','丙']])])
base=save('sample-types.xlsx',[('类型',[['类型','值'],['text18','123456789012345679'],['leading','00123'],['literal','=1+2'],['numeric',123],['risk',123456789012345680],['date',46042],['boolean',True],['rich','原始'],['formula',3],['space',' A\u200b B '],['special','_x0041_ & < > 中文\nline'],['scientific-risk',1000000000000000],['integer-zero-risk',1000000000000000]])])
with ZipFile(base) as z: parts={n:z.read(n) for n in z.namelist()}
from xml.etree import ElementTree as E
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
s=E.fromstring(parts['xl/worksheets/sheet1.xml'])
for a in s.findall('.//m:c',ns):
    ref=a.get('r')
    if ref=='B4':
        for ch in list(a): a.remove(ch)
        a.set('t','inlineStr');E.SubElement(E.SubElement(a,'{'+ns['m']+'}is'),'{'+ns['m']+'}t').text='=1+2'
    if ref=='B13': a.find('m:v',ns).text='1e15'
    if ref=='B7': a.set('s','1')
    if ref=='B12': a.find('m:is/m:t',ns).text='_x005F_x0041_ & < > 中文\nline'
    if ref=='B9':
        for ch in list(a):a.remove(ch)
        a.set('t','inlineStr'); it=E.SubElement(a,'{'+ns['m']+'}is')
        for value in ['富','文本']: E.SubElement(E.SubElement(it,'{'+ns['m']+'}r'),'{'+ns['m']+'}t').text=value
        E.SubElement(E.SubElement(it,'{'+ns['m']+'}rPh'),'{'+ns['m']+'}t').text='phonetic-not-data'
    if ref=='B10':
        for ch in list(a):a.remove(ch)
        a.set('t','n');E.SubElement(a,'{'+ns['m']+'}f').text='1+2';E.SubElement(a,'{'+ns['m']+'}v').text='3'
parts['xl/worksheets/sheet1.xml']=E.tostring(s,encoding='utf-8',xml_declaration=True)
styles=E.fromstring(parts['xl/styles.xml']);xfs=styles.find('m:cellXfs',ns)
x=E.SubElement(xfs,'{'+ns['m']+'}xf',{'numFmtId':'14','fontId':'0','fillId':'0','borderId':'0','xfId':'0'});xfs.set('count',str(len(xfs)))
parts['xl/styles.xml']=E.tostring(styles,encoding='utf-8',xml_declaration=True)
def zipout(path,items):
    with ZipFile(path,'w',ZIP_DEFLATED) as z:
        for n,d in items.items():z.writestr(n,d)
zipout(base,parts)
# Negative files are for verifier only, not sample downloads.
zipout(ART/'bad-missing-sheet.xlsx',{n:d for n,d in parts.items() if n!='xl/worksheets/sheet1.xml'})
bad=dict(parts);bad['xl/worksheets/sheet1.xml']=b'<worksheet><broken></worksheet>';zipout(ART/'bad-xml.xlsx',bad)
bad=dict(parts);bad['xl/worksheets/sheet1.xml']=parts['xl/worksheets/sheet1.xml'].replace(b'<ns0:v>3</ns0:v>',b'');zipout(ART/'bad-no-cache.xlsx',bad)
(ART/'not-a-zip.xlsx').write_bytes(b'not xlsx')

# Extra regressions for ranges, old date systems, shared strings, and ZIP checks.
bad=dict(parts); xml=E.fromstring(parts['xl/worksheets/sheet1.xml'])
f=xml.find('.//m:c[@r="B10"]/m:f',ns);f.set('t','array');f.set('ref','B10:B11')
bad['xl/worksheets/sheet1.xml']=E.tostring(xml,encoding='utf-8',xml_declaration=True);zipout(ART/'bad-array.xlsx',bad)
bad=dict(parts);bad['../unsafe.xml']=b'<x/>';zipout(ART/'bad-path.xlsx',bad)
bad=dict(parts);bad['xl/worksheets/sheet1.xml']=b'<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "b">]><worksheet xmlns="'+ns['m'].encode()+b'"><sheetData/></worksheet>';zipout(ART/'bad-dtd.xlsx',bad)
# STORE entry lets the negative CRC test mutate data without making a new valid CRC.
from zipfile import ZIP_STORED
with ZipFile(ART/'bad-crc.xlsx','w',ZIP_STORED) as z:
    for n,d in parts.items():z.writestr(n,d)
payload=bytearray((ART/'bad-crc.xlsx').read_bytes());needle=payload.find(b'>text18<');assert needle>=0;payload[needle+1]=ord('X');(ART/'bad-crc.xlsx').write_bytes(payload)
bad=dict(parts);xml=E.fromstring(parts['xl/workbook.xml']);pr=xml.find('m:workbookPr',ns)
if pr is None:pr=E.SubElement(xml,'{'+ns['m']+'}workbookPr')
pr.set('date1904','1');bad['xl/workbook.xml']=E.tostring(xml,encoding='utf-8',xml_declaration=True)
xml=E.fromstring(parts['xl/worksheets/sheet1.xml']);xml.find('.//m:c[@r="B7"]/m:v',ns).text='0'
bad['xl/worksheets/sheet1.xml']=E.tostring(xml,encoding='utf-8',xml_declaration=True);zipout(ART/'types-1904.xlsx',bad)
widehead=['C'+str(i) for i in range(1,257)];widerow=['K','值']+[None]*254
save('sample-boundaries.xlsx',[('最长工作表名称'+('名'*24),[widehead,widerow]),('来源',[['键','值'],['K','写入']])])


# Independent XlsxWriter produces a genuine shared-string table.
import xlsxwriter
with xlsxwriter.Workbook(ART/'types-shared.xlsx') as w:
    s=w.add_worksheet('共享字符串')
    for r,value in enumerate(['键','123456789012345679','00123','=1+2','_x0041_ & < > 中文']):s.write_string(r,0,value)

manifest={p.name:{'bytes':p.stat().st_size,'sha256':hashlib.sha256(p.read_bytes()).hexdigest()} for p in OUT.glob('*.xlsx')}
(ART/'fixture-hashes.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps({'fixtures':len(manifest),'names':list(manifest)},ensure_ascii=False))
