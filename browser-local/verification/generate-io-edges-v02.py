"""Make only new small synthetic IO edges; does not touch running large fixtures."""
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
import xlsxwriter,json,hashlib
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT.parent/'artifacts'/'browser-local-v0.2';F=OUT/'fixtures'
base=F/'io-edges-v02-base.xlsx'
with xlsxwriter.Workbook(base,{'date_1904':True,'constant_memory':True}) as w:
    s=w.add_worksheet('边界');text=w.add_format({'num_format':'@'});month=w.add_format({'num_format':'mmm'});elapsed=w.add_format({'num_format':'[h]:mm:ss'});dt=w.add_format({'num_format':'yyyy-mm-dd hh:mm:ss'});lf=w.add_format({'num_format':'0"\nunits"'})
    s.write_row(0,0,['场景','值'],text)
    s.write_string(1,0,'month-only');s.write_number(1,1,91,month)
    s.write_string(2,0,'elapsed');s.write_number(2,1,1.5,elapsed)
    s.write_string(3,0,'leading-dot');s.write_number(3,1,0.5,dt)
    s.write_string(4,0,'rich-split');s.write_string(4,1,'placeholder',text)
    s.write_string(5,0,'formula-20digit');s.write_formula(5,1,'=1+2',None,12345678901234567890)
    s.write_string(6,0,'format-newline');s.write_number(6,1,1,lf)
    s.write_string(7,0,'negative-exponent');s.write_number(7,1,0.05,dt)
with ZipFile(base) as z:parts={n:z.read(n) for n in z.namelist()}
from xml.etree import ElementTree as E
N='http://schemas.openxmlformats.org/spreadsheetml/2006/main';ns={'m':N}
d=E.fromstring(parts['xl/worksheets/sheet1.xml'])
for c in d.findall('.//m:c',ns):
    if c.get('r')=='B4':c.find('m:v',ns).text='.5'
    if c.get('r')=='B8':c.find('m:v',ns).text='5e-2'
    if c.get('r')=='B6':c.find('m:v',ns).text='12345678901234567890'
    if c.get('r')=='B5':
        for child in list(c):c.remove(child)
        c.set('t','inlineStr');i=E.SubElement(c,'{'+N+'}is')
        for run in ['_x00','41_']:
            r=E.SubElement(i,'{'+N+'}r');E.SubElement(r,'{'+N+'}t').text=run
parts['xl/worksheets/sheet1.xml']=E.tostring(d,encoding='utf-8',xml_declaration=True)
with ZipFile(F/'io-edges-v02.xlsx','w',ZIP_DEFLATED) as z:
    for n,v in parts.items():z.writestr(n,v)
print(json.dumps({'file':'io-edges-v02.xlsx','bytes':(F/'io-edges-v02.xlsx').stat().st_size}))
