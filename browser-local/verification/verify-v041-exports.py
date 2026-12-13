from pathlib import Path
from datetime import datetime
from zipfile import ZipFile
from openpyxl import load_workbook
import json,hashlib
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT.parent/'artifacts'/'browser-local-v0.4.1';checks=[]
def ck(name,value):
 assert value,name
 checks.append(name);print('PASS '+name)
def book(name):
 p=OUT/(name+'.xlsx')
 with ZipFile(p) as z:ck(name+' ZIP CRC',z.testzip() is None)
 return load_workbook(p,read_only=True,data_only=False)
w=book('capacity-120000');s=w.worksheets[0];count=0
ck('capacity no expanded success audit worksheets',not any(n.startswith('明细') for n in w.sheetnames))
ck('capacity has mapping stages and small record summary',all(n in w.sheetnames for n in ['列对应','处理步骤','记录摘要']))
for i,row in enumerate(s.iter_rows(min_row=2),1):
 assert len(row)==21,(i,len(row))
 assert all(row[c].value==datetime(2026,1,20) and row[c].data_type=='d' and row[c].number_format=='yyyy-mm-dd' for c in [0,1]),i
 assert row[2].value==str(10000000000000000000+i) and row[2].data_type=='s' and row[2].number_format=='@',i
 assert all(row[j].value=='V'+str(j)+'-'+str(i%17) for j in range(3,14)),i
 assert row[14].value=='capacity-'+str((i-1)//60000)+'.xlsx' and row[15].value=='Sheet1' and row[16].value==(i-1)%60000+2,i
 assert row[19].value==0 and row[20].value==i+1,i
 count+=1
ck('all120000 rows complete dates20digit IDs business values provenance and selfcheck',count==120000)
ck('body beyond old2000000 cell cap',21*(count+1)==2520021)
st=list(w['处理步骤'].values)
ck('full execution order',['合并','1. 两列补齐','2. 日期转换','3. 表内查重']==[x[0] for x in st[1:]])
ck('stage statistics still complete',json.loads(st[2][3])['stats']['filledCells']==120000 and json.loads(st[3][3])['stats']['changedCells']==240000)
rs=list(w['记录摘要'].values)
ck('audit total complete but successes omitted',rs[1][0]=='仅问题样例' and int(rs[1][1])==360000 and int(rs[1][3])==0)
w.close()
results={}
for suffix in ['samples','none','full']:
 w=book('issues-'+suffix);rows=list(w.worksheets[0].values)[1:];results[suffix]=rows
 ck(suffix+' keeps every1208 business row',len(rows)==1208)
 risk=[x for x in rows if x[0]=='2026123']
 ck(suffix+' all1205 ambiguous cells stay protected including after1000',len(risk)==1205 and all(x[1] is None and '需核对' in x[6] and x[8]==0 for x in risk))
 plan=list(w['处理步骤'].values)
 ck(suffix+' exact1205 problems in each stage',all(json.loads(x[3])['stats'].get('issueCells',json.loads(x[3])['stats'].get('riskyKey'))==1205 for x in plan[2:]))
 summary=list(w['记录摘要'].values)[1];kept=int(summary[3])
 ck(suffix+' recorded correct concise/full policy',kept==({'samples':1000,'none':0,'full':3621}[suffix]))
 if suffix=='none':ck('none does not attach detail sheet','明细' not in w.sheetnames)
 else:
  audits=list(w['明细'].values)[1:];ck(suffix+' detail exact retained count',len(audits)==kept)
  ck(suffix+' audit provenance and final result row correspond',all(d[8]==rows[d[11]-2][3] and d[10]==rows[d[11]-2][5] for d in audits))
 w.close()
ck('all audit choices give identical business output',results['samples']==results['none']==results['full'])
for mode in ['default','full']:
 w=book('dates-'+mode);r=list(w.worksheets[0].iter_rows(min_row=2))
 ck('standalone dates '+mode+' correct values and text IDs',len(r)==3 and all(x[1].value==datetime(2026,1,20) and x[2].data_type=='s' and x[2].number_format=='@' for x in r))
 ck('standalone dates '+mode+' optional audit',('明细' in w.sheetnames)==(mode=='full'))
 w.close()
manifest=json.loads((OUT/'fixtures.json').read_text(encoding='utf8'))['fixtures']
ck('all original fixture files unchanged',all(hashlib.sha256((OUT/'fixtures'/f).read_bytes()).hexdigest()==v['sha256'] for f,v in manifest.items()))
report={'checks':len(checks),'passed':checks,'rows':120000,'bodyCells':2520021,'reader':'openpyxl + zipfile','Excel2010':'NOT_TESTED'}
(OUT/'independent-v041-result.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf8')
print(json.dumps({'checks':len(checks),'rows':120000,'bodyCells':2520021}))
