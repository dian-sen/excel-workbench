from pathlib import Path
from datetime import datetime
from zipfile import ZipFile,ZIP_DEFLATED
from xml.etree import ElementTree as E
import xlsxwriter,json,hashlib
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT.parent/'artifacts'/'browser-local-v0.3';F=OUT/'fixtures';F.mkdir(parents=True,exist_ok=True)
def build(name,epoch=False):
    with xlsxwriter.Workbook(F/name,{'date_1904':epoch,'constant_memory':True,'strings_to_formulas':False}) as w:
        tx=w.add_format({'num_format':'@'});dec=w.add_format({'num_format':'0.00'});dt=w.add_format({'num_format':'yyyy-mm-dd hh:mm:ss'});money=w.add_format({'num_format':'0.00%'});time=w.add_format({'num_format':'[h]:mm'})
        s=w.add_worksheet('日期样例');s.write_string(0,0,'日期处理标题');s.write_row(1,0,['原日期','编号','备注'],tx)
        for i,t in enumerate(['260120','20260120','2026123','1.20','1.2','2024-02-29','2026-01-20T12:34:56.1234567','2026-02-29',' 260120','12345678901234567890','2026-01-20T00:00:00Z'],2):s.write_row(i,0,[t,str(10000000000000000000+i),'保留'],tx)
        s.write_datetime(13,0,datetime(2026,1,20,12),dt);s.write_string(13,1,'10000000000000000013',tx)
        s.write_number(14,0,46042,dec);s.write_string(14,1,'10000000000000000014',tx)
        s.write_number(15,0,1.2,dec);s.write_formula(16,0,'=DATE(2026,1,20)',dt,46042);s.write_number(17,0,1.5,time)
        s.set_row(3,None,None,{'hidden':True});s.autofilter(1,0,17,2);s.filter_column(0,'x == "filtered"')
        t=w.add_worksheet('互补样例');t.write_string(0,0,'互补处理标题');t.write_row(1,0,['左列','右列','备注'],tx)
        t.write_string(2,0,'12345678901234567890');t.write_string(2,2,'左补右',tx)
        t.write_string(3,1,'00001234');t.write_string(3,2,'右补左',tx)
        t.write_row(4,0,[0,None,'零'],dec);t.write_row(5,0,['NULL',None,'字面NULL'])
        t.write_string(6,0,' \t\u00a0\u200b\ufeff');t.write_string(6,1,'00123');t.write_string(6,2,'不可见空白')
        t.write_row(7,0,['\u200d','保持各自值','ZWJ非空'])
        t.write_row(8,0,['原左','原右','不覆盖'])
        t.write_number(9,0,0.125,money);t.write_string(9,2,'百分比整理为普通数')
        t.write_datetime(10,0,datetime(2026,1,20,12),dt);t.write_string(10,2,'原生日期')
        t.write_formula(11,0,'=IF(1=1,"",1)',None,'');t.write_string(11,1,'不得覆盖空公式')
        t.write_number(12,0,1234567890123456);t.write_string(12,2,'精度风险不互补')
        t.write_row(13,0,[None,None,'两边空'])
        t.write_string(14,0,'=不是公式');t.write_string(14,2,'文本公式形状')
        t.set_row(3,None,None,{'hidden':True});t.set_column(1,1,None,None,{'hidden':True});t.autofilter(1,0,14,2)
        w.add_worksheet('其他表不改').write_string(0,0,'独立工作表不被修改或打包')
build('data-tools-v03.xlsx');build('data-tools-1904-v03.xlsx',True)
# Cached string formula with empty cache must be type str and v empty; preserve native values.
N='http://schemas.openxmlformats.org/spreadsheetml/2006/main';ns={'m':N}
for p in [F/'data-tools-v03.xlsx',F/'data-tools-1904-v03.xlsx']:
    with ZipFile(p) as z:parts={n:z.read(n) for n in z.namelist()}
    d=E.fromstring(parts['xl/worksheets/sheet2.xml']);c=d.find('.//m:c[@r="A12"]',ns);c.set('t','str');c.find('m:v',ns).text=''
    parts['xl/worksheets/sheet2.xml']=E.tostring(d,encoding='utf-8',xml_declaration=True)
    with ZipFile(p,'w',ZIP_DEFLATED) as z:
        for n,b in parts.items():z.writestr(n,b)
with xlsxwriter.Workbook(F/'large-data-tools-v03.xlsx',{'constant_memory':True,'strings_to_formulas':False}) as w:
    tx=w.add_format({'num_format':'@'});s=w.add_worksheet('整理');s.write_row(0,0,['左列','右列','日期','原行号'],tx)
    for r in range(1,32769):
        s.write_string(r,0,str(10000000000000000000+r),tx);s.write_string(r,2,'20260120',tx);s.write_number(r,3,r)
        if r%1000==0:s.set_row(r,None,None,{'hidden':True})
    s.autofilter(0,0,32768,3)
r={'fixtures':{p.name:{'sha256':hashlib.sha256(p.read_bytes()).hexdigest(),'bytes':p.stat().st_size} for p in F.glob('*.xlsx')}}
(OUT/'fixtures.json').write_text(json.dumps(r,indent=2),encoding='utf8');print(json.dumps(r))
