from pathlib import Path
from datetime import datetime
from collections import Counter
from zipfile import ZipFile
from xml.etree import ElementTree as E
from openpyxl import load_workbook
import hashlib,json
ART=Path(__file__).resolve().parent.parent.parent/'artifacts'/'browser-local-v0.4'
checks=[]
def ck(name,ok):
 assert ok,name
 checks.append(name);print('PASS '+name)
def book(name):
 p=ART/name
 with ZipFile(p) as z:
  ck(name+' ZIP CRC',z.testzip() is None)
  for part in z.namelist():
   if part.endswith('.xml') and z.getinfo(part).file_size<5000000:E.fromstring(z.read(part))
 return load_workbook(p,read_only=True,data_only=False)
D=datetime(2026,1,20);D21=datetime(2026,1,21)
for filename in ['pipeline-full-v04.xlsx','pipeline-reordered-v04.xlsx']:
 w=book(filename);r=list(w.worksheets[0].iter_rows(min_row=2));full='full' in filename
 ck(filename+' all three rows and ten columns',len(r)==3 and all(len(x)==10 for x in r))
 ck(filename+' chained copy and both converted dates',[[x[0].value,x[1].value] for x in r]==[[D,D],[D,D],[D21,D21]])
 ck(filename+' exact20 digit IDs',all(x[2].value==str(i).zfill(20) and x[2].data_type=='s' and x[2].number_format=='@' for i,x in enumerate(r,1)))
 ck(filename+' date format and type',all(x[c].data_type=='d' and x[c].number_format=='yyyy-mm-dd' for x in r for c in [0,1]))
 ck(filename+' original source row identity',[(x[3].value,x[4].value,x[5].value) for x in r]==[('merge-a-v04.xlsx','Sheet1',2),('merge-a-v04.xlsx','Sheet1',3),('merge-b-v04.xlsx','Sheet1',2)])
 ck(filename+' compare uses stage data and excludes self',[x[8].value for x in r]==([1,1,0] if full else [0,0,0]))
 stages=list(w['处理步骤'].values)
 expect=['合并','1. 两列补齐','2. 日期转换','3. 表内查重'] if full else ['合并','1. 表内查重','2. 两列补齐','3. 日期转换']
 ck(filename+' exact ordered stages',len(stages)==5 and [x[0] for x in stages[1:]]==expect)
 ck(filename+' all stages passed',[x[1] for x in stages[1:]]==['已完成']*4)
 params=[json.loads(x[3])['parameters'] for x in stages[2:]]
 ck(filename+' actual null and partial settings in exported plan',all(x['nullTextAsBlank'] is False and x['allowPartial'] is False for x in params))
 audits=list(w['明细'].values)[1:]
 ck(filename+' complete audits',len(audits)==(11 if full else 9))
 ck(filename+' every audit links original and final physical row',all(x[8]==r[x[11]-2][3].value and x[9]=='Sheet1' and x[10]==r[x[11]-2][5].value for x in audits))
 w.close()
for kind in ['dates','columns','compare']:
 w=book('merge-'+kind+'-v04.xlsx');r=list(w.worksheets[0].values)[1:]
 ck('single '+kind+' has3rows and one postprocess',len(r)==3 and len(list(w['处理步骤'].values))==3)
 if kind=='dates':ck('single dates leaves both empty sides untouched',r[0][0] is None and r[0][1]==D and r[1][0]==D and r[1][1] is None)
 if kind=='columns':ck('single columns preserves source text and fills directly',r[0][0]==r[0][1]=='260120' and r[1][0]==r[1][1]=='20260120')
 if kind=='compare':ck('single compare keeps3unmatched distinct original keys',[x[8] for x in r]==[0,0,0])
 w.close()
w=book('multidates-v04.xlsx');s=w.worksheets[0]
ck('multidates two selected calendar columns',s['A2'].value==D and s['B2'].value==D21)
ck('multidates existing midday and precise seconds',s['A4'].value==datetime(2026,1,20,12) and s['B4'].value==datetime(2026,1,20,0,0,1))
ck('multidates20text untouched',s['C2'].value=='12345678901234567890' and s['C2'].data_type=='s' and s['C2'].number_format=='@')
ck('multidates invisible originals preserved',s['A3'].value=='\u200d' and s['B3'].value=='\u00a0');w.close()
w=book('dates1904-v04.xlsx');s=w.worksheets[0];ck('1904 original midday and new date correct',s['A2'].value==datetime(2026,1,20,12) and s['B2'].value==D21);w.close()
w=book('multidates-partial-v04.xlsx');s=w.worksheets[0]
ck('partial preserves physical title and header',s['A1'].value=='保留标题' and s['A2'].value=='开始' and sum(1 for _ in s.iter_rows())==8)
ck('explicit seven layout and invalid leap kept',s['A4'].value==datetime(2026,1,23) and s['B4'].value=='2026-02-29')
ck('partial null option retains original literal at empty',s['A5'].value==' NULL ' and s['B5'].value=='\u200d')
ck('zero is protected number not emptydate',s['A6'].value==0 and s['A6'].data_type=='n')
ck('unsafe16digit stored text not date',s['A7'].value=='1234567890123456' and s['A7'].data_type=='s');w.close()
w=book('pipeline-partial-v04.xlsx');r=list(w.worksheets[0].values)[1:]
ck('pipeline partial preserves ambiguity and precision',[x[0] for x in r[:2]]==['2026123','1234567890123456'])
ck('pipeline partial never copies ambiguity or precision risk to blank',r[0][1] is None and r[1][1] is None and '需核对' in r[0][6])
ck('pipeline partial carries all3stages',len(list(w['处理步骤'].values))==5)
ck('pipeline partial audit records problem',any(x[0]=='需核对' for x in list(w['明细'].values)[1:]));w.close()
original=['',' ','\t\r\n','\u00a0','\u200b','\u200c','\u200d','\ufeff','\u3000','\u2060','\ufe0f','\u2800','\u3164','\u115f','\uffa0','null','NULL',' NuLl ',0,False,'0','n\u200bull','\u2065','x\u200d']
for name,enabled,isfill in [('blanks-default-v04.xlsx',False,False),('blanks-null-v04.xlsx',True,False),('fill-blanks-v04.xlsx',False,True),('fill-null-v04.xlsx',True,True)]:
 w=book(name);rows=list(w.worksheets[0].iter_rows(min_row=2));ck(name+' all24records',len(rows)==24)
 c=1 if isfill else 0
 for i,row in enumerate(rows):
  expected='FILL' if i<15 or (enabled and 15<=i<=17) else original[i]
  assert row[c].value==expected,(name,i,row[c].value,expected)
  if i==18:assert row[c].data_type=='n'
  if i==19:assert row[c].data_type=='b'
  if i==20:assert row[c].data_type=='s'
 ck(name+' all blanks/null/0/false/mixed characters follow one policy',True);w.close()
for name,enabled in [('compare-default-v04.xlsx',False),('compare-null-v04.xlsx',True)]:
 w=book(name);rows={x[1]:x for x in list(w.worksheets[0].values)[1:]};ck(name+' keeps27rows',len(rows)==27)
 ck(name+' all visualblank keys excluded',all(rows[i][4]==0 and '空键' in rows[i][2] for i in range(15)))
 ck(name+' textNULL matches only when preserved',rows[16][4]==(0 if enabled else 1) and rows[100][4]==(0 if enabled else 1))
 ck(name+' numeric0 and text0 distinct duplicategroups',all(rows[i][4]==1 for i in [18,20,101,102]) and rows[19][4]==0);w.close()
w=book('pipeline-large-v04.xlsx');s=w.worksheets[0];count=0
for i,r in enumerate(s.iter_rows(min_row=2),1):
 assert all(r[c].value==D and r[c].data_type=='d' and r[c].number_format=='yyyy-mm-dd' for c in range(4)),i
 assert r[4].value==str(10000000000000000000+i) and r[4].data_type=='s' and r[4].number_format=='@',i
 assert r[5].value=='large-'+str((i-1)//16384)+'-v04.xlsx' and r[6].value=='Sheet1' and r[7].value==(i-1)%16384+2,i
 count+=1
ck('all32768 rows all4dates and20digit IDs andsource lines',count==32768)
counts=[];total=0
for name in ['明细','明细2']:
 local=0
 for row in w[name].iter_rows(min_row=2,values_only=True):
  total+=1;local+=1;physical=(total-1)//4+2;column=chr(65+(total-1)%4)
  assert row[2]==row[11]==physical and row[3]==column and row[5]=='2026-01-20',(total,row)
  assert row[8]=='large-'+str((physical-2)//16384)+'-v04.xlsx' and row[10]==(physical-2)%16384+2,(total,row)
 counts.append(local)
ck('all131072 audit records split100000and31072 without lostrows',total==131072 and counts==[100000,31072])
ck('large final sheet includes plan and full columnmapping',len(list(w['处理步骤'].values))==3 and len(list(w['列对应'].values))==6);w.close()
manifest=json.loads((ART/'fixtures.json').read_text(encoding='utf8'))['fixtures']
ck('all original files unchanged',all(hashlib.sha256((ART/'fixtures'/n).read_bytes()).hexdigest()==v['sha256'] for n,v in manifest.items()))
result={'passed':checks,'checks':len(checks),'largeRows':32768,'auditRows':131072,'reader':'openpyxl + zipfile + XML','Excel2010':'NOT_TESTED'}
(ART/'independent-v04-result.json').write_text(json.dumps(result,indent=2),encoding='utf8');print(json.dumps({'checks':len(checks),'rows':32768,'audits':131072}))
