from pathlib import Path
from datetime import datetime
import xlsxwriter,hashlib,json
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT.parent/'artifacts'/'browser-local-v0.4';F=OUT/'fixtures';F.mkdir(parents=True,exist_ok=True)
def book(name,sheets,epoch=False):
 with xlsxwriter.Workbook(F/name,{'constant_memory':True,'strings_to_formulas':False,'date_1904':epoch}) as w:
  tx=w.add_format({'num_format':'@'});dt=w.add_format({'num_format':'yyyy-mm-dd hh:mm:ss'})
  for title,rows in sheets.items():
   s=w.add_worksheet(title)
   for i,row in enumerate(rows):
    for j,v in enumerate(row):
     if isinstance(v,datetime):s.write_datetime(i,j,v,dt)
     elif isinstance(v,str):s.write_string(i,j,v,tx)
     elif isinstance(v,bool):s.write_boolean(i,j,v)
     elif v is not None:s.write_number(i,j,v)
    if i==3:s.set_row(i,None,None,{'hidden':True})
   s.autofilter(1 if title=='多列日期' else 0,0,len(rows)-1,max(map(len,rows))-1)
blank_values=['',' ','\t\r\n','\u00a0','\u200b','\u200c','\u200d','\ufeff','\u3000','\u2060','\ufe0f','\u2800','\u3164','\u115f','\uffa0','null','NULL',' NuLl ',0,False,'0','n\u200bull','\u2065','x\u200d']
book('tools-v04.xlsx',{
 '多列日期':[['保留标题'],['开始','结束','编号'],['260120','20260121','12345678901234567890'],['2026123','2026-02-29','00000000000000000001'],[' NULL ','\u200d','00000000000000000002'],[0,'20260120','00000000000000000003'],[1234567890123456,'20260120','00000000000000000004'],[datetime(2026,1,20,12),'2026-01-20T00:00:01','00000000000000000005']],
 '安全多列':[['D1','D2','编号'],['260120','20260121','12345678901234567890'],['\u200d','\u00a0','00000000000000000001'],[datetime(2026,1,20,12),'2026-01-20T00:00:01','00000000000000000002']],
 '空值互补':[['左','右','序号']]+[[v,'FILL',i] for i,v in enumerate(blank_values)],
 '查重空值':[['键','序号']]+[[v,i] for i,v in enumerate(blank_values)]+[['NULL',100],['0',101],[0,102]],
 '回填目标':[['键','值']]+[['k'+str(i),v] for i,v in enumerate(blank_values)],
 '回填来源':[['键','值']]+[['k'+str(i),'FILL'] for i in range(len(blank_values))]
})
book('native1904-v04.xlsx',{'安全多列':[['D1','D2','编号'],[datetime(2026,1,20,12),'20260121','12345678901234567890']]},True)
rowsa=[['日期','副本','编号'],[None,'260120','00000000000000000001'],['20260120',None,'00000000000000000002']]
rowsb=[['日期','副本','编号'],['20260121',None,'00000000000000000003']]
book('merge-a-v04.xlsx',{'Sheet1':rowsa});book('merge-b-v04.xlsx',{'Sheet1':rowsb})
book('risk-a-v04.xlsx',{'Sheet1':[['日期','副本','编号'],['2026123',None,'00000000000000000001'],[1234567890123456,None,'00000000000000000002']]})
for part in [0,1]:
 with xlsxwriter.Workbook(F/('large-'+str(part)+'-v04.xlsx'),{'constant_memory':True,'strings_to_formulas':False}) as w:
  t=w.add_format({'num_format':'@'});s=w.add_worksheet('Sheet1');s.write_row(0,0,['日1','日2','日3','日4','20位编号'],t)
  for r in range(1,16385):
   i=part*16384+r;s.write_row(r,0,['20260120','260120','26.1.20','1.20',str(10000000000000000000+i)],t)
   if r%1000==0:s.set_row(r,None,None,{'hidden':True})
  s.autofilter(0,0,16384,4)
m={'fixtures':{p.name:{'sha256':hashlib.sha256(p.read_bytes()).hexdigest(),'bytes':p.stat().st_size} for p in F.glob('*.xlsx')}}
(OUT/'fixtures.json').write_text(json.dumps(m,indent=2),encoding='utf8');print(json.dumps(m))
