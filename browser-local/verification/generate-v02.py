"""v0.2 regressions: all workbooks and values here are synthetic."""
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
from datetime import datetime,timedelta
import json,hashlib,random,xml.etree.ElementTree as E
import xlsxwriter
ROOT=Path(__file__).resolve().parent.parent
OUT=ROOT.parent/'artifacts'/'browser-local-v0.2'
FIX=OUT/'fixtures';FIX.mkdir(parents=True,exist_ok=True)
N=32768

def book(name,sheets,date1904=False):
    with xlsxwriter.Workbook(FIX/name,{'constant_memory':True,'date_1904':date1904,'strings_to_formulas':False,'strings_to_urls':False}) as w:
        text=w.add_format({'num_format':'@'});dec=w.add_format({'num_format':'0.0000'});dt=w.add_format({'num_format':'yyyy-mm-dd hh:mm:ss'});zero=w.add_format({'num_format':'000000'});percent=w.add_format({'num_format':'0.00%'});cur=w.add_format({'num_format':'"¥"#,##0.00'})
        for spec in sheets:
            name,rows=spec[:2];s=w.add_worksheet(name)
            for ri,row in enumerate(rows):
                for ci,value in enumerate(row):
                    if value is None:s.write_blank(ri,ci,None,text)
                    elif isinstance(value,tuple):
                        val,fmt=value;s.write(ri,ci,val,{'text':text,'dec':dec,'date':dt,'zero':zero,'pct':percent,'cur':cur}[fmt])
                    elif isinstance(value,str):s.write_string(ri,ci,value,text)
                    else:s.write(ri,ci,value)
            if len(spec)>2 and spec[2]:
                s.set_row(2,None,None,{'hidden':True});s.set_row(4,None,None,{'hidden':True})
                s.set_column(1,1,None,None,{'hidden':True});s.autofilter(0,0,max(1,len(rows)-1),max(0,len(rows[0])-1));s.filter_column(0,'x == "visible"')
            if len(spec)>3 and spec[3]:s.hide()
    return FIX/(name+'.xlsx') if not name.endswith('.xlsx') else FIX/name

book('merge-a.xlsx',[('Sheet1',[['编号','名称'],['A1','甲'],[None,None],['A2','乙']],True)])
book('merge-b.xlsx',[('Sheet1',[['代码','姓名','数值','备注'],['B1','丙',(12.3456,'dec'),'尾列不丢失']],True),('hiddenData',[['键','值'],['h','隐藏工作表值']],False,True)])
book('merge-c.xlsx',[('Sheet1',[['编号','名称','数值'],['C1','丁',(3.2,'dec')]])])
book('merge-missing.xlsx',[('其他表',[['编号'],['缺少Sheet1']])])
selfrows=[['编号','标识','备注'],['unique','单次','不应自匹配'],['dupA','A首',''],['dupB','B首',''],['dupA','A末',''],['dupB','B中',''],['12345678901234567890','20位一',''],['12345678901234567891','20位二',''],[None,'空键',''],['dupB','B末','']]
book('self-hidden.xlsx',[('同表',selfrows,True),('隐藏表',[['编号','标识'],['hidden','隐藏值']],False,True)])
book('formats-1900.xlsx',[('格式保真',[['类别','值'],['20位文本',('12345678901234567890','text')],['前导零文本',('00000000000000000123','text')],['公式样式文本',('=1+2','text')],['四位小数',(12.3,'dec')],['前导零数值',(123,'zero')],['日期时间',(datetime(2026,12,11,13,14,15),'date')],['百分比',(0.125,'pct')],['货币',(1234.5,'cur')],['空文本格式',None]])])
book('formats-1904.xlsx',[('格式保真',[['类别','值'],['1904日期',(datetime(2026,12,11,13,14,15),'date')],['1904文本',('12345678901234567891','text')]])],date1904=True)
book('fill-format-target.xlsx',[('目标',[['键','填入'],['long',None],['num',None],['date',None],['keep',('00000000000000000456','text')]])])
book('fill-format-source.xlsx',[('来源',[['键','值','筛选'],['long',('12345678901234567890','text'),'有效'],['num',(12.3,'dec'),'有效'],['date',(datetime(2026,12,11,13,14,15),'date'),'有效'],['keep','替代值','有效']],True)])
# Large dataset exceeds old 24MiB XML envelope, with 20 physical columns.
large=FIX/'large-32768.xlsx'
with xlsxwriter.Workbook(large,{'constant_memory':True,'strings_to_formulas':False,'strings_to_urls':False}) as w:
    text=w.add_format({'num_format':'@'});dec=w.add_format({'num_format':'0.0000'});date=w.add_format({'num_format':'yyyy-mm-dd'})
    s=w.add_worksheet('大表');s.write_row(0,0,['编号']+['字段'+str(c) for c in range(2,21)],text)
    for r in range(1,N+1):
        s.write_string(r,0,str(10000000000000000000+r),text)
        for c in range(1,20):
            if c==16:s.write_blank(r,c,None,text)
            elif c==3:s.write_number(r,c,r/100,dec)
            elif c==4:s.write_datetime(r,c,datetime(2026,1,1)+timedelta(days=r%365),date)
            else:s.write_string(r,c,'离线数据编号-'+str(c)+'-abcdefghijklmnopqrstuvwxyz',text)
        if r in [2,5]:s.set_row(r,None,None,{'hidden':True})
    s.set_column(1,1,None,None,{'hidden':True});s.autofilter(0,0,N,19);s.filter_column(0,'x == "only-visible-in-Excel"')
with xlsxwriter.Workbook(FIX/'large-source.xlsx',{'constant_memory':True,'strings_to_formulas':False}) as w:
    fmt=w.add_format({'num_format':'@'});s=w.add_worksheet('来源');s.write_row(0,0,['编号','回填文本'],fmt)
    for r in range(1,N+1):s.write_row(r,0,[str(10000000000000000000+r),str(20000000000000000000+r)],fmt)
with ZipFile(large) as z:
    input_xml=z.getinfo('xl/worksheets/sheet1.xml').file_size
    assert input_xml>24*1024*1024
    # Old inline writer expansion lower bound on equivalent rows plus result columns.
manifest={p.name:{'sha256':hashlib.sha256(p.read_bytes()).hexdigest(),'bytes':p.stat().st_size} for p in FIX.glob('*.xlsx')}
report={'rows':N,'largeInputXmlBytes':input_xml,'largeCompressedBytes':large.stat().st_size,'fixtures':manifest}
(OUT/'fixture-report.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf8')
print(json.dumps({'fixtures':len(manifest),'rows':N,'largeInputXmlBytes':input_xml,'compressed':large.stat().st_size},ensure_ascii=False))
