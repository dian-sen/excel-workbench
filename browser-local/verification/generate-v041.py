from pathlib import Path
import xlsxwriter,json,hashlib
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT.parent/'artifacts'/'browser-local-v0.4.1';F=OUT/'fixtures';F.mkdir(parents=True,exist_ok=True)
for part in [0,1]:
 with xlsxwriter.Workbook(F/('capacity-'+str(part)+'.xlsx'),{'constant_memory':True,'strings_to_formulas':False}) as w:
  t=w.add_format({'num_format':'@'});s=w.add_worksheet('Sheet1');s.write_row(0,0,['日期','补齐副本','20位编号']+['业务'+str(j) for j in range(3,14)],t)
  for r in range(1,60001):
   i=part*60000+r;s.write_row(r,0,[None,'20260120',str(10000000000000000000+i)]+['V'+str(j)+'-'+str(i%17) for j in range(3,14)],t)
   if r%5000==0:s.set_row(r,None,None,{'hidden':True})
  s.autofilter(0,0,60000,13)
with xlsxwriter.Workbook(F/'issues.xlsx',{'constant_memory':True,'strings_to_formulas':False}) as w:
 t=w.add_format({'num_format':'@'});s=w.add_worksheet('Sheet1');s.write_row(0,0,['日期','副本','编号'],t)
 for r in range(1,1206):s.write_row(r,0,['2026123',None,str(r).zfill(20)],t)
with xlsxwriter.Workbook(F/'small.xlsx',{'strings_to_formulas':False}) as w:
 t=w.add_format({'num_format':'@'});s=w.add_worksheet('Sheet1');s.write_row(0,0,['日期','副本','编号'],t)
 for r in range(1,4):s.write_row(r,0,[None,'20260120',str(r).zfill(20)],t)
manifest={'fixtures':{p.name:{'sha256':hashlib.sha256(p.read_bytes()).hexdigest(),'bytes':p.stat().st_size} for p in F.glob('*.xlsx')}}
(OUT/'fixtures.json').write_text(json.dumps(manifest,indent=2),encoding='utf8');print(json.dumps(manifest))
