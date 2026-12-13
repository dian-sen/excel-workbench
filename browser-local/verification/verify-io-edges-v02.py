from pathlib import Path
import json
from datetime import datetime,timedelta
from openpyxl import load_workbook
p=Path(__file__).resolve().parent.parent.parent/'artifacts'/'browser-local-v0.2'
w=load_workbook(p/'io-edges-v02-result.xlsx',read_only=True)
s=w.worksheets[0]
assert s['B2'].value==datetime(1904,4,1)
assert s['B3'].value==timedelta(hours=36)
assert s['B4'].value==datetime(1904,1,1,12)
assert s['B5'].value=='_x0041_'
assert s['B6'].value=='12345678901234567890' and s['B6'].number_format=='@'
assert s['B7'].number_format=='0"\nunits"'
assert s['B8'].value==datetime(1904,1,1,1,12)
w.close()
w=load_workbook(p/'wide-compare-v02.xlsx',read_only=True)
s=w.worksheets[0];rows=list(s.values)
assert len(rows[0])==260 and rows[0][-1]=='原始行号' and rows[1][-2]==0 and rows[1][-1]==2
w.close()
r={'checks':8,'passed':['1904month-only','1904elapsed36hours','leadingdotdate','literalrichrunboundary','cached20digittext','customformatnewline','exponentdate','all260columns']}
(p/'edge-independent-v02-result.json').write_text(json.dumps(r,indent=2),encoding='utf8')
print(json.dumps(r))
