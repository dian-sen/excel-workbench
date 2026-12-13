(function (window, document) {
  'use strict';
  var Policy = window.ExcelWorkbenchPolicy;
  var IO = window.ExcelWorkbenchIO;
  var Core = window.ExcelWorkbenchCore;
  var DataTools = window.ExcelWorkbenchDataTools;
  var Blank = window.ExcelWorkbenchBlank;
  var Pipeline = window.ExcelWorkbenchPipeline;
  var JSZipGlobal = window.JSZip;
  var PromiseImpl = window.Promise || (JSZipGlobal && JSZipGlobal.external && JSZipGlobal.external.Promise);
  var state = { mode:'fill', books:[], target:null, sources:[], nextBookId:0, nextSourceId:0, result:null, view:'rows', job:null, url:null, dirty:true, ready:false, revision:0, widths:{}, pipelineOrder:['dates','columns','compare'], pipeDateColumns:[0], pipeColumnA:0, pipeColumnB:1, pipeCompareColumn:0 };
  var pipeIds={dates:'Dates',columns:'Columns',compare:'Compare'};
  var pipeLabels={merge:'合并',dates:'日期转换',columns:'两列补齐',compare:'表内查重'};
  function $(id) { return document.getElementById(id); }
  function el(tag, cls, value) { var n=document.createElement(tag); if(cls){n.className=cls;} if(value!==undefined&&value!==null){n.textContent=String(value);} return n; }
  function clear(n) { while(n&&n.firstChild){n.removeChild(n.firstChild);} }
  function own(o,k) { return Object.prototype.hasOwnProperty.call(o,k); }
  function txt(v) { return v===null||v===undefined?'':String(v); }
  function val(id) { return $(id)?$(id).value:''; }
  function checked(id) { return !!($(id)&&$(id).checked); }
  function isDataMode() { return state.mode==='dates'||state.mode==='columns'; }
  function isDataSetting(id) { return /^(dataColumnA|dataColumnB|dataDefaultYear|dataYearBase|dataSevenLayout|dataAllowPartial)$/.test(id); }
  function resetDataSettings() { var year=new Date().getFullYear();$('dataDefaultYear').value=String(year);$('dataYearBase').value='2000';$('dataSevenLayout').value='auto';$('dataAllowPartial').checked=false;setText('dataYearRange','允许的日期年份：1900 至 '+Math.min(9999,year+5)+'（当前年份 + 5）。'); }
  function resetPipelineSettings() { var i;state.pipelineOrder=['dates','columns','compare'];state.pipeDateColumns=[0];state.pipeColumnA=0;state.pipeColumnB=1;state.pipeCompareColumn=0;for(i=0;i<state.pipelineOrder.length;i+=1){$('pipe'+pipeIds[state.pipelineOrder[i]]+'Enabled').checked=false;}$('pipeDefaultYear').value=String(new Date().getFullYear());$('pipeYearBase').value='2000';$('pipeSevenLayout').value='auto';$('pipeGroupDuplicates').checked=true;$('pipeAllowPartial').checked=false; }
  function intVal(id, fallback) { var n=parseInt(val(id),10); return isNaN(n)?fallback:n; }
  function setText(id, value) { if($(id)){ $(id).textContent=txt(value); } }
  function visible(id, yes) { if($(id)){ $(id).classList.toggle('is-hidden',!yes); } }
  function colName(i) { var n=i+1,r,s=''; while(n>0){r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=Math.floor((n-1)/26);}return s; }
  function bytes(n) { n=Number(n)||0; return n<1024?n+' B':(n<1048576?(n/1024).toFixed(1)+' KiB':(n/1048576).toFixed(1)+' MiB'); }
  function promise(value) { return PromiseImpl.resolve(value); }
  function status(message, warning) { var n=$('statusMessage'); if(!n){return;} n.textContent=message||''; n.className=message?('status-message'+(warning?' is-warning':'')):'status-message is-hidden'; }
  function findBook(id) { var i; for(i=0;i<state.books.length;i+=1){if(state.books[i].id===id){return state.books[i];}} return null; }
  function item(bookId, sheetIndex) { var b=findBook(bookId), s=b&&b.sheets[sheetIndex]; return s?{fileId:b.id,fileName:b.name,sheetName:s.name,rows:s.rows,headerIndex:0,bookIndex:bookId,sheetIndex:sheetIndex,state:s.state||'visible'}:null; }
  function keyFor(bookId,sheetIndex) { return String(bookId)+':'+String(sheetIndex); }
  function splitKey(key) { var a=String(key||'').split(':'); return {bookId:parseInt(a[0],10),sheetIndex:parseInt(a[1],10)}; }
  function keyItem(key) { var p=splitKey(key); return item(p.bookId,p.sheetIndex); }
  function width(it) { var w=1,i,key;if(it&&typeof it.businessWidth==='number'){return it.businessWidth;}if(!it||!it.rows){return w;}key=it.fileId!==undefined&&it.sheetIndex!==undefined?keyFor(it.fileId,it.sheetIndex):'';if(key&&own(state.widths,key)){return state.widths[key];}for(i=0;i<it.rows.length;i+=1){if(it.rows[i]&&it.rows[i].length>w){w=it.rows[i].length;}}w=Math.min(256,w);if(key){state.widths[key]=w;}return w; }
  function rawCell(cell) { if(cell===null||cell===undefined){return '';} return typeof cell==='object'&&own(cell,'value')?txt(cell.value):txt(cell); }
  function displayCell(cell) { var value=rawCell(cell); if(cell&&typeof cell==='object'&&IO&&typeof IO.display==='function'){try{return txt(IO.display(cell));}catch(ignore){}} return value; }
  function typeCell(cell) { return cell&&typeof cell==='object'?txt(cell.type):(cell===null||cell===undefined||cell===''?'':'s'); }
  function riskCell(cell) { return cell&&typeof cell==='object'?txt(cell.risk):''; }
  function formatCaption(cell) { var f=cell&&cell.format, code=f&&f.code, id=f&&f.numFmtId; if(!f||typeCell(cell)==='s'){return '';} if(code){return '格式：'+code;} if(id!==undefined&&id!==null){return '数字格式 ID '+id;} return ''; }
  function headerText(it,h,c) { var row=it&&it.rows&&it.rows[h], text=row&&row[c]!==null&&row[c]!==undefined?displayCell(row[c]):''; return text||colName(c); }
  function columnLabel(it,h,c) { var name=headerText(it,h,c), short=name.length>18?name.substr(0,18)+'…':name; return colName(c)+' 列 · '+short; }
  function addOption(select,value,label,title) { var opt=document.createElement('option');opt.value=String(value);opt.textContent=label;if(title){opt.title=title;}select.appendChild(opt); }
  function errorAction(message) {
    var m=txt(message), low=m.toLowerCase();
    if(/导出预检查|占用单元格/.test(m)){return '查看正文和各附加表格数；优先选择“仅问题样例”或“不附明细”。若正文自身超限，请拆分原数据；全部正文不会截断。';}
    if(/XML|解压|MiB|压缩/.test(m)){return '这是文件或XML容量上限；先精简明细，若正文仍超限请拆分原数据。';}
    if(/表头行|物理行|行号/.test(m)){return '检查表头行是否为工作表实际存在的整数行号，再重新生成预览。';}
    if(/列|宽度|表头/.test(m)&&state.mode==='merge'){return '核对每张表的物理列位置和表头；合并按位置对齐，不会自动猜测重命名。';}
    if(/200,000|200000|上限|超出.*限制/.test(m)){return '减少已选数据行或拆分处理范围后重试。';}
    if(/风险|精度|公式|缓存|核对/.test(m)){return '查看结果统计和核对明细；风险值不会被静默改写。';}
    if(/同一工作表|匹配列/.test(m)){return '确认查找范围、待检查表和匹配列，再重新生成预览。';}
    if(/xlsx|zip|xml|加密|损坏|文件/.test(low)||/工作簿/.test(m)){return '确认文件是可读取的普通 .xlsx，且文件完整、未加密；必要时从 Excel 另存为新 .xlsx。';}
    return '按提示检查工作簿和所选范围后重试；可展开查看原始错误。';
  }
  function scrollErrorTo(node) {
    var r,h,outside; if(!node){return;} r=node.getBoundingClientRect(); h=window.innerHeight||document.documentElement.clientHeight||0; outside=r.top<0||r.bottom>h;
    if(outside&&node.scrollIntoView){try{node.scrollIntoView({block:'nearest',inline:'nearest'});}catch(ignore){node.scrollIntoView(true);}}
  }
  function setNearError(id,title,cause,detail) {
    var box=$(id), raw, toggle;
    if(!box){return;} box.querySelector('.near-error-title').textContent=title||'操作未完成';
    box.querySelector('.near-error-cause').textContent=cause||'未能完成所请求的操作。';
    box.querySelector('.near-error-action').textContent=errorAction(cause);
    raw=box.querySelector('.near-error-details');toggle=box.querySelector('.near-error-toggle');
    raw.textContent=detail||'';raw.classList.add('is-hidden');toggle.classList.toggle('is-hidden',!detail);toggle.setAttribute('aria-expanded','false');toggle.textContent='查看原始错误';
    visible(id,true);scrollErrorTo(box);
  }
  function showError(title,cause,detail,area) {
    var top=$('errorPanel'),chosen=area|| (title&&/下载/.test(title)?'errorDownload':(title&&/文件|载入/.test(title)?'errorImport':'errorPreview'));
    top.classList.remove('is-hidden');setText('errorTitle',title||'操作未完成');setText('errorSummary',cause||'未能完成所请求的操作。');
    $('errorDetails').textContent=detail||'';$('errorDetails').classList.add('is-hidden');$('errorDetailsButton').classList.toggle('is-hidden',!detail);$('errorDetailsButton').setAttribute('aria-expanded','false');
    setNearError(chosen,title,cause,detail);
  }
  function clearErrors() { var ids=['errorPreview','errorDownload','errorImport'],i; visible('errorPanel',false); for(i=0;i<ids.length;i+=1){visible(ids[i],false);} setText('errorSummary',''); }
  function revokeDownload() { var link=$('downloadLink'); if(state.url&&window.URL&&window.URL.revokeObjectURL){window.URL.revokeObjectURL(state.url);} state.url=null; if(link){link.removeAttribute('href');link.classList.add('is-hidden');link.setAttribute('aria-disabled','true');} if($('prepareDownload')){$('prepareDownload').classList.remove('is-hidden');$('prepareDownload').disabled=false;} }
  function invalidate(message) { state.revision+=1;state.result=null;state.dirty=true;revokeDownload();clear($('resultTable'));clear($('statsGrid'));clear($('resultWarnings'));clear($('resultStages'));visible('resultStages',false);visible('resultWarnings',false);visible('resultContent',false);visible('resultEmpty',true);setText('resultState','等待预览');$('resultState').classList.remove('is-blocked');setText('resultSubtitle',message||'尚未生成结果。先选择工作表并配置处理规则。');clearErrors(); }
  function beginJob(title,message,pct) {
    var controls=document.querySelectorAll('button,input,select'),i,n;
    for(i=0;i<controls.length;i+=1){n=controls[i];if(n.id==='resetButton'||n.id==='cancelJob'){continue;}if(!n.hasAttribute('data-job-disabled')){n.setAttribute('data-job-disabled',n.disabled?'1':'0');}n.disabled=true;}
    $('taskPanel').setAttribute('aria-busy','true');visible('busyPanel',true);setText('busyTitle',title);setText('busyText',message);$('jobProgress').value=pct||0;
  }
  function progress(message,pct) { setText('busyText',message||'');if(pct!==undefined){$('jobProgress').value=Math.max(0,Math.min(100,pct));} }
  function endJob(job) { var controls,i;if(job&&state.job!==job){return;}controls=document.querySelectorAll('[data-job-disabled]');for(i=0;i<controls.length;i+=1){controls[i].disabled=controls[i].getAttribute('data-job-disabled')==='1';controls[i].removeAttribute('data-job-disabled');}$('taskPanel').setAttribute('aria-busy','false');visible('busyPanel',false);state.job=null; }
  function makeJob(){state.job={cancelled:false,revision:state.revision};return state.job;}
  function isCancelled(job){return !job||job.cancelled||state.job!==job||job.revision!==state.revision;}
  function commonOptions(job){return{trim:checked('trimKeys'),ignoreCase:checked('ignoreCase'),nullTextAsBlank:checked('nullTextAsBlank'),detailMode:val('detailMode')||'issues',cancelled:function(){return isCancelled(job);}};}
  function sheetOptions(select,selected,exclude) {
    var i,j,b,s,key,label;clear(select);addOption(select,'',state.books.length?'请选择工作表':'请先载入工作簿');
    for(i=0;i<state.books.length;i+=1){b=state.books[i];for(j=0;j<b.sheets.length;j+=1){key=keyFor(b.id,j);if(exclude&&exclude(key)){continue;}s=b.sheets[j];label=b.name+' / '+s.name+(s.state&&s.state!=='visible'?'（隐藏）':'');addOption(select,key,label,label);}}
    select.value=selected||'';
  }
  function allWarnings(w) {
    var out=[],labels={precision:'超过 15 位有效数字',formulas:'公式缓存（可能过期）',errors:'错误单元格',dates:'日期/时间'},k;
    if(!w){return out;}if(Object.prototype.toString.call(w)==='[object Array]'){return w.slice(0);}
    for(k in w){if(own(w,k)&&Number(w[k])){out.push((labels[k]||k)+'：'+w[k]+' 个');}}return out;
  }
  function renderFiles() {
    var box=$('fileList'),i,j,b,card,top,info,actions,details,button,notes;
    clear(box);setText('bookCount',state.books.length?state.books.length+' 份工作簿':'尚未载入');
    for(i=0;i<state.books.length;i+=1){b=state.books[i];card=el('div','file-card');top=el('div','file-card-top');top.appendChild(el('span','file-icon','XLSX'));info=el('div','file-info');info.appendChild(el('span','file-name',b.name));info.appendChild(el('small','',bytes(b.size)+' · '+b.sheets.length+' 张工作表'));actions=el('div','file-actions');button=el('button','text-button file-remove','移除');button.type='button';button.setAttribute('data-remove-book',b.id);actions.appendChild(button);top.appendChild(info);top.appendChild(actions);card.appendChild(top);details=el('div','file-details');
      for(j=0;j<b.sheets.length;j+=1){var label=el('span','sheet-label',b.sheets[j].name+(b.sheets[j].state&&b.sheets[j].state!=='visible'?' · 隐藏':''));label.title=b.sheets[j].name;details.appendChild(label);notes=allWarnings(b.sheets[j].warnings);if(notes.length){details.appendChild(el('small','sheet-warning',' · '+notes.join('；')));}}
      notes=allWarnings(b.warnings);if(notes.length){var ul=el('ul','warning-list');for(j=0;j<notes.length;j+=1){ul.appendChild(el('li','',notes[j]));}details.appendChild(ul);}card.appendChild(details);box.appendChild(card);
    }
  }
  function columns(select,it,headerIndex,selected,filter) {
    var w=width(it),i;clear(select);if(filter){addOption(select,-1,'不筛选');}for(i=0;i<w;i+=1){addOption(select,i,columnLabel(it,headerIndex,i),colName(i)+' 列 · '+headerText(it,headerIndex,i));}
    if(selected!==undefined&&selected!==null&&(filter?selected>=-1:selected>=0)&&selected<w){select.value=String(selected);}else{select.value=filter?'-1':'0';}
  }
  function syncTarget() {
    var key=val('targetSheet'),p,t,headerRow,keyColumn,writeColumn;
    if(!key){state.target=null;return;}p=splitKey(key);t=item(p.bookId,p.sheetIndex);if(!t){state.target=null;return;}
    if(!state.target||state.target.key!==key){state.target={key:key,bookId:p.bookId,sheetIndex:p.sheetIndex,headerRow:1,keyColumn:0,writeColumn:16,outputHeader:'回填结果',dataColumnA:0,dataColumnB:1,dateColumns:[0]};return;}
    headerRow=Number(val('targetHeader'));keyColumn=parseInt(val('targetKey'),10);writeColumn=parseInt(val('writeColumn'),10);
    state.target.headerRow=isNaN(headerRow)?0:headerRow;state.target.keyColumn=isNaN(keyColumn)?0:keyColumn;state.target.writeColumn=isNaN(writeColumn)?16:writeColumn;state.target.outputHeader=val('outputHeader')||'回填结果';
    if(isDataMode()){state.target.dataColumnA=val('dataColumnA')===''?-1:Number(val('dataColumnA'));state.target.dataColumnB=val('dataColumnB')===''?-1:Number(val('dataColumnB'));}
  }
  function renderDataColumns(it,h) {
    var a=$('dataColumnA'),b=$('dataColumnB'),t=state.target,w=width(it),i;clear(a);clear(b);
    if(!it||!t){addOption(a,'','请先选择工作表');addOption(b,'','请先选择工作表');renderDateColumns('data',null,0);return;}
    for(i=0;i<w;i+=1){addOption(a,i,columnLabel(it,h,i),colName(i)+' 列 · '+headerText(it,h,i));addOption(b,i,columnLabel(it,h,i),colName(i)+' 列 · '+headerText(it,h,i));}
    t.dataColumnA=typeof t.dataColumnA==='number'&&Math.floor(t.dataColumnA)===t.dataColumnA&&t.dataColumnA>=0&&t.dataColumnA<w?t.dataColumnA:0;a.value=String(t.dataColumnA);
    if(typeof t.dataColumnB!=='number'||Math.floor(t.dataColumnB)!==t.dataColumnB||t.dataColumnB<0||t.dataColumnB>=w){t.dataColumnB=w>1?1:-1;}
    if(t.dataColumnB<0){addOption(b,'','此表需至少两列');b.value='';}else{b.value=String(t.dataColumnB);}t.dateColumns=clampColumns(t.dateColumns,w);renderDateColumns('data',it,h);
  }
  function clampColumns(list,w) {
    var a=Object.prototype.toString.call(list)==='[object Array]'?list:[0],out=[],i,n;
    for(i=0;i<a.length;i+=1){n=a[i];if(typeof n==='number'&&isFinite(n)&&Math.floor(n)===n&&n>=0&&n<w&&out.indexOf(n)<0){out.push(n);}}
    if(a.length&&!out.length&&w>0){out.push(0);}return out;
  }
  function dateSelection(scope) { return scope==='pipe'?state.pipeDateColumns:(state.target?state.target.dateColumns:[]); }
  function mergedBusinessItem() {
    var w=0,header=[],i,j,s,it,row,options={nullTextAsBlank:checked('nullTextAsBlank')};
    for(i=0;i<state.sources.length;i+=1){s=state.sources[i];it=item(s.bookId,s.sheetIndex);if(!it){continue;}w=Math.max(w,width(it));row=it.rows&&it.rows[s.headerRow-1];if(!row){continue;}for(j=0;j<width(it);j+=1){if(header[j]===undefined&&!(Blank&&Blank.isBlank?Blank.isBlank(row[j],options):Core.isBlank(row[j],options))){header[j]=row[j];}}}
    return w?{rows:[header],businessWidth:w}:null;
  }
  function dateContext(scope) {
    var t=state.target;return scope==='pipe'?{it:mergedBusinessItem(),h:0}:{it:t?item(t.bookId,t.sheetIndex):null,h:t?Math.max(0,t.headerRow-1):0};
  }
  function dateRuleSummary(scope) {
    var prefix=scope==='pipe'?'pipe':'data',layout=val(prefix+'SevenLayout'),count=(dateSelection(scope)||[]).length,max=Math.min(9999,new Date().getFullYear()+5);
    return '所选 '+count+' 列共用规则：缺年用 '+(val(prefix+'DefaultYear')||'（未填写）')+'；两位年基数 '+(val(prefix+'YearBase')||'（未填写）')+'；七位布局 '+(layout==='auto'?'自动（歧义需核对）':layout)+'；允许 1900–'+max+' 年；显示 yyyy-mm-dd，安全时间值保留。';
  }
  function updateDateSummary(scope,context) {
    var c=context||dateContext(scope),selected=dateSelection(scope)||[],prefix=scope==='pipe'?'pipeDate':'dataDate',labels=[],i,text;
    for(i=0;i<selected.length;i+=1){labels.push(columnLabel(c.it,c.h,selected[i]));}
    setText(prefix+'Count','已选 '+selected.length+' 列'+(c.it?' / '+width(c.it)+' 列':''));
    text=!c.it?(scope==='pipe'?'请先加入合并来源。':'请先选择工作表。'):(selected.length?'已选：'+labels.slice(0,6).join('；')+(labels.length>6?'；另有 '+(labels.length-6)+' 列。':''):'尚未选择日期列；至少勾选一列才能运行。');
    setText(prefix+'Selection',text);$(prefix+'Selection').title=labels.join('；');$(prefix+'Selection').classList.toggle('is-empty-selection',!!c.it&&!selected.length);setText(prefix+'RuleSummary',dateRuleSummary(scope));
  }
  function renderDateColumns(scope,it,h) {
    var pipe=scope==='pipe',prefix=pipe?'pipeDate':'dataDate',box=$(prefix+'Columns'),selected=dateSelection(scope)||[],w=it?width(it):0,i,label,input,span;
    clear(box);if(!it){box.appendChild(el('p','selection-placeholder',pipe?'加入来源后显示业务列。':'选择工作表后显示可处理的列。'));}else{selected=clampColumns(selected,w);if(pipe){state.pipeDateColumns=selected;}else{state.target.dateColumns=selected;}
      for(i=0;i<w;i+=1){label=el('label','column-check');label.title=colName(i)+' 列 · '+headerText(it,h,i);input=document.createElement('input');input.type='checkbox';input.id=(pipe?'pipe-date-column-':'data-date-column-')+i;input.setAttribute(pipe?'data-pipe-date-column':'data-date-column',i);input.checked=selected.indexOf(i)>=0;label.appendChild(input);span=el('span','',columnLabel(it,h,i));label.appendChild(span);box.appendChild(label);}
    }
    $(prefix+'All').disabled=!it;$(prefix+'Clear').disabled=!it;updateDateSummary(scope,{it:it,h:h});
  }
  function syncDateColumns(scope) {
    var pipe=scope==='pipe',nodes=$(pipe?'pipeDateColumns':'dataDateColumns').querySelectorAll('input[type="checkbox"]'),out=[],i,n;
    for(i=0;i<nodes.length;i+=1){n=Number(nodes[i].getAttribute(pipe?'data-pipe-date-column':'data-date-column'));if(nodes[i].checked){out.push(n);}}
    if(pipe){state.pipeDateColumns=out;}else if(state.target){state.target.dateColumns=out;if(out.length){state.target.dataColumnA=out[0];$('dataColumnA').value=String(out[0]);}}updateDateSummary(scope);
  }
  function chooseDateColumns(scope,all) {
    var c=dateContext(scope),out=[],i;if(!c.it){return;}if(all){for(i=0;i<width(c.it);i+=1){out.push(i);}}
    if(scope==='pipe'){state.pipeDateColumns=out;}else if(state.target){state.target.dateColumns=out;}renderDateColumns(scope,c.it,c.h);invalidate('日期列选择已变化，请重新生成预览。');
  }
  function syncPipeline() {
    var v;v=val('pipeColumnA');state.pipeColumnA=v===''?-1:Number(v);v=val('pipeColumnB');state.pipeColumnB=v===''?-1:Number(v);v=val('pipeCompareColumn');state.pipeCompareColumn=v===''?-1:Number(v);
  }
  function renderPipelineOrder() {
    var box=$('pipelineSteps'),i,kind,card,buttons,j,on,names=['合并'],enabled=0;
    for(i=0;i<state.pipelineOrder.length;i+=1){kind=state.pipelineOrder[i];card=$('pipe'+pipeIds[kind]+'Card');box.appendChild(card);on=checked('pipe'+pipeIds[kind]+'Enabled');card.classList.toggle('is-enabled',on);card.querySelector('[data-pipe-position]').textContent=String(i+1);visible('pipe'+pipeIds[kind]+'Body',on);$('pipe'+pipeIds[kind]+'Enabled').setAttribute('aria-expanded',on?'true':'false');$('pipe'+pipeIds[kind]+'Enabled').setAttribute('aria-controls','pipe'+pipeIds[kind]+'Body');buttons=card.querySelectorAll('[data-pipe-move]');for(j=0;j<buttons.length;j+=1){buttons[j].disabled=buttons[j].getAttribute('data-pipe-move')==='up'?i===0:i===state.pipelineOrder.length-1;}if(on){enabled+=1;names.push(pipeLabels[kind]);}}
    setText('pipelineCount','已启用 '+enabled+' 步');setText('pipelineOrderSummary','执行顺序：'+names.join(' → ')+(enabled?'。每步使用上一步最新数据。':'（未启用后续步骤，纯合并）。'));updateDateSummary('pipe');
  }
  function renderPipeline() {
    var it=mergedBusinessItem(),w=it?width(it):0,ids=['pipeColumnA','pipeColumnB','pipeCompareColumn'],props=['pipeColumnA','pipeColumnB','pipeCompareColumn'],i,sel,n;
    for(i=0;i<ids.length;i+=1){sel=$(ids[i]);if(!it){clear(sel);addOption(sel,'','请先加入来源');continue;}n=state[props[i]];if(typeof n!=='number'||n<0||n>=w||Math.floor(n)!==n){n=i===1?(w>1?1:-1):0;}columns(sel,it,0,n,false);if(n<0){addOption(sel,'','此结果需至少两列');sel.value='';}state[props[i]]=n;}
    setText('pipelineBusinessNote',it?'原始业务列 A–'+colName(w-1)+'，共 '+w+' 列。按位置对齐，表头取来源顺序中的第一个非空白值；来源追踪列及查重新增列不能作为参数。':'加入来源后，可选择原始业务列。来源文件、工作表、原始行号由工具保护。');
    if(it){state.pipeDateColumns=clampColumns(state.pipeDateColumns,w);}renderDateColumns('pipe',it,0);renderPipelineOrder();
  }
  function movePipeline(kind,delta) {
    var i=state.pipelineOrder.indexOf(kind),j=i+delta,tmp;if(i<0||j<0||j>=state.pipelineOrder.length){return;}syncPipeline();tmp=state.pipelineOrder[i];state.pipelineOrder[i]=state.pipelineOrder[j];state.pipelineOrder[j]=tmp;renderPipelineOrder();invalidate('连续整理顺序已变化，请重新生成预览。');
  }
  function pipelineSteps() {
    var out=[],i,kind,options;for(i=0;i<state.pipelineOrder.length;i+=1){kind=state.pipelineOrder[i];if(!checked('pipe'+pipeIds[kind]+'Enabled')){continue;}if(kind==='dates'){if(!state.pipeDateColumns.length){throw new Error('连续整理的日期转换至少要选择一列。');}options={columns:state.pipeDateColumns.slice(0),defaultYear:Number(val('pipeDefaultYear')),twoDigitYearBase:Number(val('pipeYearBase')),sevenDigitLayout:val('pipeSevenLayout')};}else if(kind==='columns'){if(state.pipeColumnA<0||state.pipeColumnB<0||state.pipeColumnA===state.pipeColumnB){throw new Error('连续整理的两列补齐必须选择两个不同业务列。');}options={columnA:state.pipeColumnA,columnB:state.pipeColumnB};}else{options={column:state.pipeCompareColumn,groupDuplicatesFirst:checked('pipeGroupDuplicates'),trim:checked('trimKeys'),ignoreCase:checked('ignoreCase')};}out.push({kind:kind,options:options});}return out;
  }
  function pipelineProgress(job,message,pct) {
    var m=message,n=pct;if(isCancelled(job)){return;}if(message&&typeof message==='object'){m=message.message||message.summary||message.name||message.stage||'正在连续整理…';if(message.percent!==undefined){n=message.percent;}else if(message.pct!==undefined){n=message.pct;}else if(message.total){n=10+80*Number(message.index!==undefined?message.index:message.completed||0)/Number(message.total);}}if(n===undefined&&job.pipelinePlanned&&job.pipelineMessage!==txt(m)){job.pipelineMessage=txt(m);job.pipelineReported+=1;n=10+80*Math.min(job.pipelineReported,job.pipelinePlanned)/job.pipelinePlanned;}progress(txt(m)||'正在连续整理…',typeof n==='number'&&isFinite(n)?Math.max(8,Math.min(95,n)):undefined);
  }
  function targetPreview(it,h) { var box=$('targetPreview'),wrap;clear(box);if(!it||!it.rows||!it.rows.length){box.appendChild(el('div','preview-placeholder','这张工作表没有可显示的物理行。'));return;}wrap=el('div','table-scroll');wrap.appendChild(renderTable(it.rows.slice(h,Math.min(it.rows.length,h+6)),h));box.appendChild(wrap); }
  function renderTarget() {
    var t=state.target,it,h,w,i,select=$('targetKey'),write=$('writeColumn'),label;
    sheetOptions($('targetSheet'),t&&t.key);
    if(!t){clear(select);addOption(select,0,'A 列');clear(write);addOption(write,16,'Q 列 · 新增');$('targetHeader').value='1';$('outputHeader').value='回填结果';renderDataColumns(null,0);targetPreview(null,0);overwriteNotice();return;}
    it=item(t.bookId,t.sheetIndex);h=Math.max(0,t.headerRow-1);columns(select,it,h,t.keyColumn,false);t.keyColumn=parseInt(select.value,10)||0;$('targetHeader').value=String(t.headerRow);clear(write);w=width(it);
    for(i=0;i<256;i+=1){label=i<w?columnLabel(it,h,i):colName(i)+' 列 · 新增';addOption(write,i,label,i<w?colName(i)+' 列 · '+headerText(it,h,i):label);}
    write.value=String(t.writeColumn);$('outputHeader').value=t.outputHeader;renderDataColumns(it,h);targetPreview(it,h);overwriteNotice();
  }
  function overwriteNotice(){var same=state.mode==='fill'&&state.target&&state.target.keyColumn===state.target.writeColumn;visible('keyOverwriteWarning',!!same);if(!same){$('confirmKeyOverwrite').checked=false;}}
  function source(id){var i;for(i=0;i<state.sources.length;i+=1){if(String(state.sources[i].id)===String(id)){return state.sources[i];}}return null;}
  function syncSource(id){var s=source(id),nodes,i,n,prop,v;if(!s){return;}nodes=$('sourceList').querySelectorAll('[data-source-id="'+id+'"]');for(i=0;i<nodes.length;i+=1){n=nodes[i];prop=n.getAttribute('data-source-prop');if(!prop){continue;}v=n.value;if(prop==='headerRow'){v=Number(v);if(isNaN(v)){v=0;}}else if(prop==='keyColumn'||prop==='valueColumn'||prop==='filterColumn'){v=parseInt(v,10);if(isNaN(v)){v=prop==='filterColumn'?-1:0;}}s[prop]=v;}}
  function syncSources(){var i;for(i=0;i<state.sources.length;i+=1){syncSource(state.sources[i].id);}}
  function renderSourcePicker(){var selected=val('sourcePicker');sheetOptions($('sourcePicker'),selected,function(key){var i;for(i=0;i<state.sources.length;i+=1){if(state.sources[i].key===key){return true;}}return false;});$('addSource').disabled=!state.books.length;}
  function distinctSheetNames(){var names=[],i,j,name,found,k;for(i=0;i<state.books.length;i+=1){for(j=0;j<state.books[i].sheets.length;j+=1){name=state.books[i].sheets[j].name;found=false;for(k=0;k<names.length;k+=1){if(names[k]===name){found=true;break;}}if(!found){names.push(name);}}}return names;}
  function renderMergeNames(){var sel=$('mergeSheetName'),names=distinctSheetNames(),i,old=val('mergeSheetName');clear(sel);addOption(sel,'',names.length?'请选择工作表名':'请先载入工作簿');for(i=0;i<names.length;i+=1){addOption(sel,names[i],names[i]);}sel.value=old;}
  function renderPicker(){renderSourcePicker();renderMergeNames();visible('sourceAddBar',true);visible('mergeBatchBar',state.mode==='merge');$('mergeBatchButton').disabled=!state.books.length;}
  function bindControl(node,s,prop,label){node.setAttribute('data-source-id',s.id);node.setAttribute('data-source-prop',prop);node.setAttribute('aria-label','来源 '+(state.sources.indexOf(s)+1)+'：'+label);node.id='source-'+s.id+'-'+prop;}
  function sourceBody(body,s,it){
    var grid=el('div','control-grid'),h=Math.max(0,s.headerRow-1),f,input,select,button,wrap,notes;
    function field(label,short){var x=el('div',short?'field field-short':'field');var l=el('label','',label);grid.appendChild(x);x.appendChild(l);return x;}
    f=field('表头所在行',true);input=document.createElement('input');bindControl(input,s,'headerRow','表头行');input.type='number';input.min='1';input.max='200001';input.step='1';input.value=s.headerRow;f.firstChild.htmlFor=input.id;f.appendChild(input);f.appendChild(el('small','','Excel 物理行号，从 1 开始'));
    if(state.mode!=='merge'){f=field(state.mode==='compare'?'查找范围匹配键列':'来源匹配键列');select=document.createElement('select');bindControl(select,s,'keyColumn','匹配键列');columns(select,it,h,s.keyColumn,false);f.firstChild.htmlFor=select.id;f.appendChild(select);}
    if(state.mode==='fill'){
      f=field('取值列');select=document.createElement('select');bindControl(select,s,'valueColumn','取值列');columns(select,it,h,s.valueColumn,false);f.firstChild.htmlFor=select.id;f.appendChild(select);
      f=field('来源筛选列（可选）');select=document.createElement('select');bindControl(select,s,'filterColumn','筛选列');columns(select,it,h,s.filterColumn,true);f.firstChild.htmlFor=select.id;f.appendChild(select);
      f=field('筛选方式',true);select=document.createElement('select');bindControl(select,s,'filterMode','筛选方式');addOption(select,'contains','包含');addOption(select,'equals','等于');addOption(select,'starts','开始于');addOption(select,'notcontains','不包含');select.value=s.filterMode||'contains';f.firstChild.htmlFor=select.id;f.appendChild(select);
      f=field('筛选文字');input=document.createElement('input');bindControl(input,s,'filterText','筛选文字');input.type='text';input.maxLength=500;input.value=s.filterText||'';input.placeholder='留空表示不筛选';f.firstChild.htmlFor=input.id;f.appendChild(input);
    }
    body.appendChild(grid);notes=allWarnings(it.warnings);if(notes.length){body.appendChild(el('p','quiet-note','此工作表的读取提示：'+notes.join('；')));}
    var previewBar=el('div','source-preview-bar');previewBar.appendChild(el('span','','表头后的前 5 行 · 单元格显示类型与格式'));button=el('button','text-button','收起预览');button.type='button';button.setAttribute('data-source-preview',s.id);button.setAttribute('aria-expanded','true');previewBar.appendChild(button);body.appendChild(previewBar);
    var preview=el('div','source-preview');preview.setAttribute('data-source-preview-box',s.id);wrap=el('div','table-scroll');wrap.appendChild(renderTable(it.rows.slice(h,Math.min(it.rows.length,h+6)),h));preview.appendChild(wrap);body.appendChild(preview);
  }
  function renderSources(){
    var box=$('sourceList'),i,s,it,card,top,name,actions,button,body;
    clear(box);setText('sourceCount',state.sources.length+' 张来源表');
    if(!state.sources.length){box.appendChild(el('div','source-empty',state.mode==='merge'?'选择工作表名批量加入，或逐张选择工作表加入。':(state.mode==='compare'?'请选择查找范围工作表。':'还没有来源表。先选择一张工作表，再点击添加。')));return;}
    for(i=0;i<state.sources.length;i+=1){s=state.sources[i];it=item(s.bookId,s.sheetIndex);if(!it){continue;}card=el('article','source-card');card.setAttribute('data-source-card',s.id);top=el('div','source-card-top');top.appendChild(el('span','source-order',i+1));name=el('div','source-card-name');name.appendChild(el('strong','',it.fileName+' / '+it.sheetName+(it.state!=='visible'?'（隐藏）':'')));name.appendChild(el('small','','按物理行顺序读取 · '+it.rows.length+' 行'));actions=el('div','source-actions');
      button=el('button','source-action','↑');button.type='button';button.title='上移来源';button.setAttribute('data-source-action','up');button.setAttribute('data-source-id',s.id);actions.appendChild(button);
      button=el('button','source-action','↓');button.type='button';button.title='下移来源';button.setAttribute('data-source-action','down');button.setAttribute('data-source-id',s.id);actions.appendChild(button);
      button=el('button','source-action source-remove','移除');button.type='button';button.setAttribute('data-source-action','remove');button.setAttribute('data-source-id',s.id);actions.appendChild(button);top.appendChild(name);top.appendChild(actions);card.appendChild(top);body=el('div','source-card-body');sourceBody(body,s,it);card.appendChild(body);box.appendChild(card);
    }
  }
  function renderTable(rows,firstPhysical){
    var table=el('table','data-table'),head=el('thead'),tr=el('tr'),body=el('tbody'),w=1,i,r,th,td,cell,display,type,risk,format,badge;
    if(!rows||!rows.length){return el('div','preview-placeholder','没有可显示的行。');}
    for(i=0;i<rows.length;i+=1){if(rows[i]&&rows[i].length>w){w=rows[i].length;}}w=Math.min(263,w);tr.appendChild(el('th','row-number','#'));
    for(i=0;i<w;i+=1){th=el('th');th.scope='col';th.title=headerText({rows:rows},0,i);th.appendChild(el('span','column-letter',colName(i)));th.appendChild(el('span','header-name',th.title));tr.appendChild(th);}head.appendChild(tr);table.appendChild(head);
    for(r=1;r<rows.length;r+=1){tr=el('tr');tr.appendChild(el('td','row-number',firstPhysical+r+1));for(i=0;i<w;i+=1){cell=rows[r]?rows[r][i]:null;td=el('td','cell-body');type=typeCell(cell);display=displayCell(cell);risk=riskCell(cell);format=formatCaption(cell);
        if(type){badge=el('span','type-badge type-'+type,type==='s'?'文':(type==='n'?'数':(type==='d'?'日':(type==='b'?'布':'错'))));badge.title=type==='s'?'文本':(type==='n'?'数值':(type==='d'?'日期/时间':(type==='b'?'布尔':'错误')));td.appendChild(badge);}
        td.appendChild(el('span',display===''?'cell-empty':'cell-value',display===''?'—':display));
        if(format){td.appendChild(el('small','cell-format',format));}
        if(risk){td.appendChild(el('span','cell-risk','需核对：'+risk));}
        tr.appendChild(td);}body.appendChild(tr);}table.appendChild(body);return table;
  }
  function addSource(){var key=val('sourcePicker'),p,it,i;if(!key){status('请先选择一张工作表。',true);return;}for(i=0;i<state.sources.length;i+=1){if(state.sources[i].key===key){status('这张工作表已加入来源。',true);return;}}p=splitKey(key);it=item(p.bookId,p.sheetIndex);if(!it){return;}state.sources.push({id:++state.nextSourceId,key:key,bookId:p.bookId,sheetIndex:p.sheetIndex,headerRow:1,keyColumn:0,valueColumn:Math.min(1,width(it)-1),filterColumn:-1,filterMode:'contains',filterText:''});renderAll();invalidate('来源表已变化，请重新生成结果预览。');}
  function addMergeBatch(){
    var name=val('mergeSheetName'),added=[],missing=[],skipped=[],i,j,b,found,idx,key,s;
    if(!name){status('先选择一个工作表名。',true);return;}
    for(i=0;i<state.books.length;i+=1){b=state.books[i];found=-1;for(j=0;j<b.sheets.length;j+=1){if(b.sheets[j].name===name){found=j;break;}}
      if(found<0){missing.push(b.name);continue;}key=keyFor(b.id,found);var exists=false;for(j=0;j<state.sources.length;j+=1){if(state.sources[j].key===key){exists=true;break;}}
      if(exists){skipped.push(b.name+' / '+name);continue;}
      s={id:++state.nextSourceId,key:key,bookId:b.id,sheetIndex:found,headerRow:1,keyColumn:0,valueColumn:0,filterColumn:-1,filterMode:'contains',filterText:''};state.sources.push(s);added.push(b.name+' / '+name);
    }
    renderAll();
    var report=el('div','merge-report-lines');report.appendChild(el('strong','', '批量加入“'+name+'”：已加入 '+added.length+' 张；缺少 '+missing.length+' 份；已跳过重复 '+skipped.length+' 张。'));
    if(missing.length){report.appendChild(el('p','', '缺少同名工作表：'+missing.join('、')));}
    if(skipped.length){report.appendChild(el('p','', '本次已跳过：'+skipped.join('、')));}
    if(added.length){report.appendChild(el('p','', '加入顺序：'+added.join(' → ')));}
    clear($('mergeBatchReport'));$('mergeBatchReport').appendChild(report);visible('mergeBatchReport',true);
    if(added.length){invalidate('合并来源已变化，请重新生成预览。');status('已按工作簿顺序加入 '+added.length+' 张同名工作表。',missing.length>0||skipped.length>0);}else{status('没有新工作表加入。查看批量报告中的缺失和重复项。',true);}
  }
  function moveSource(id,delta){var i,j,tmp;for(i=0;i<state.sources.length;i+=1){if(String(state.sources[i].id)===String(id)){j=i+delta;if(j>=0&&j<state.sources.length){tmp=state.sources[i];state.sources[i]=state.sources[j];state.sources[j]=tmp;renderAll();invalidate('来源顺序已变化，请重新生成预览。');}return;}}}
  function removeSource(id){var i;for(i=0;i<state.sources.length;i+=1){if(String(state.sources[i].id)===String(id)){state.sources.splice(i,1);renderAll();invalidate('来源表已移除，请重新生成预览。');return;}}}
  function removeBook(id){var i,j;for(i=0;i<state.books.length;i+=1){if(state.books[i].id===id){state.books.splice(i,1);break;}}if(state.target&&state.target.bookId===id){state.target=null;}for(j=state.sources.length-1;j>=0;j-=1){if(state.sources[j].bookId===id){state.sources.splice(j,1);}}renderAll();invalidate('工作簿已移除，请重新检查目标和来源。');}
  function updateTabs(){var tabs=document.querySelectorAll('.task-tab'),i,active;for(i=0;i<tabs.length;i+=1){active=tabs[i].getAttribute('data-mode')===state.mode;tabs[i].classList.toggle('is-active',active);tabs[i].setAttribute('aria-selected',active?'true':'false');}$('taskPanel').setAttribute('aria-labelledby','tab-'+state.mode);}
  function modeText(){
    var compare=state.mode==='compare',merge=state.mode==='merge',data=isDataMode(),dates=state.mode==='dates';
    setText('modeDescription',data?(dates?'一次转换所选的多列日期；先查看拟处理结果与问题明细，再下载新副本。':'同一物理行的两列互相补空；已有值保留，安全单元格统一显示格式。'):(merge?'按位置合并来源，可按业务顺序接续日期转换、两列补齐和表内查重。':(compare?'比较查找范围与待检查表；同一工作表可自查，并排除当前物理行。':'逐张添加来源，按匹配键回填。先看结果，再下载完整新工作簿。')));
    visible('targetPanel',!merge);visible('targetKeyField',!data);visible('destinationField',state.mode==='fill');visible('outputHeaderField',state.mode==='fill');visible('fillPolicies',state.mode==='fill');visible('compareGroupField',compare);visible('sourcesPanel',!data);visible('matchRulesPanel',!data);visible('dataToolsPanel',data);visible('dataColumnBField',state.mode==='columns');visible('dataDateOptions',dates);visible('dataColumnsNote',state.mode==='columns');visible('dataColumnAField',state.mode==='columns');visible('dataDateSelectionField',dates);visible('mergePipelinePanel',merge);
    setText('targetTitle',data?'选择待处理工作表':(compare?'设置待检查表（输出基准）':'设置目标表'));setText('targetSheetLabel',data?'待处理工作表（仅此表会输出）':(compare?'待检查表（输出基准）':'目标工作表'));setText('targetKeyLabel',compare?'待检查匹配键列':'目标匹配键列');
    setText('targetDescription',data?'仅处理所选工作表中表头后的全部物理数据行；标题 / 说明与表头保持原位，不改动导入数据。':(compare?'保留此表的输出行；与查找范围为同一物理表时只排除当前行。':(merge?'':'以目标表为准保留行序，将安全候选值写入指定列。')));
    setText('targetBadge',data?'选中表副本':(compare?'待检查表':(merge?'来源即输出':'接收数据')));
    setText('dataToolsTitle',dates?'日期转换设置':'两列补齐设置');setText('dataColumnALabel',dates?'日期所在列':'第一列');setText('dataToolsDescription',dates?'勾选一列或多列，共用下方日期规则；有歧义或风险的值逐列记入核对明细。':'两列按物理行对应；只复制安全值到空白格，所有变更均记录明细。');
    setText('sourceTitle',merge?'批量添加同名工作表':(compare?'设置查找范围':'逐张添加来源表'));
    setText('sourceDescription',merge?'从每份已载入工作簿按同一名称加入一张表；缺失和重复跳过都会报告。':(compare?'此表只用于查找；匹配行号与其他匹配数写入待检查表。':'每张来源表独立配置；按列表顺序与实际物理行顺序查找。'));
    setText('sourcePickerLabel',compare?'查找范围（只作比对）':(merge?'逐张选择工作表':'选择一个工作表加入来源'));
    setText('sourceOrderNote',merge?'批量顺序按工作簿载入顺序。':'调整来源顺序即可改变首条/末条的选择顺序。');
    setText('sourceStep',merge?'02':'03');setText('runSummary',data?'确认所选表、表头和处理列后生成拟处理预览':(merge?'确认来源和步骤顺序后生成最终预览':(compare?'确认两张表和键列后生成对照预览':'配置完成后，先生成结果预览')));
    visible('sourceAddBar',true);visible('mergeBatchBar',merge);
    setText('targetPreviewCaption',compare?'待检查表 · 表头后的前 5 行':'原始数据 · 表头后的前 5 行');
  }
  function renderAll(){modeText();renderFiles();renderTarget();renderPicker();renderSources();renderPipeline();}
  function validateItems(){
    var i,s,it,t;
    if(state.mode!=='merge'){
      if(!state.target){throw new Error(state.mode==='compare'?'请选择待检查表。':'请选择目标工作表。');}
      t=item(state.target.bookId,state.target.sheetIndex);
      if(!t||!t.rows||!isFinite(state.target.headerRow)||Math.floor(state.target.headerRow)!==state.target.headerRow||state.target.headerRow<1||state.target.headerRow>t.rows.length){throw new Error('目标表头行必须是实际物理行范围内的整数。');}
    }
    if(isDataMode()){if(state.mode==='dates'&&(!state.target.dateColumns||!state.target.dateColumns.length)){throw new Error('日期转换至少要选择一列。');}return;}
    for(i=0;i<state.sources.length;i+=1){s=state.sources[i];it=item(s.bookId,s.sheetIndex);if(!it||!it.rows||!isFinite(s.headerRow)||Math.floor(s.headerRow)!==s.headerRow||s.headerRow<1||s.headerRow>it.rows.length){throw new Error('来源表“'+(it?it.sheetName:'未知')+'”的表头行必须是实际物理行范围内的整数。');}}
    if(state.mode==='fill'&&!state.sources.length){throw new Error('请至少加入一张来源表。');}
    if(state.mode==='compare'&&state.sources.length!==1){throw new Error('对照任务需要且只能选择一张查找范围表。');}
    if(state.mode==='merge'&&state.sources.length<2){throw new Error('按同名工作表批量加入至少要有两张表。');}
    if(state.mode==='fill'&&state.target.keyColumn===state.target.writeColumn&&!checked('confirmKeyOverwrite')){throw new Error('匹配键列与写入列相同。请勾选确认后再预览。');}
  }
  function fillRun(job){
    var t=item(state.target.bookId,state.target.sheetIndex),sources=[],i,s,it,options,result;
    t.headerIndex=state.target.headerRow-1;
    for(i=0;i<state.sources.length;i+=1){s=state.sources[i];it=item(s.bookId,s.sheetIndex);sources.push({fileId:it.fileId,fileName:it.fileName,sheetName:it.sheetName,rows:it.rows,headerIndex:s.headerRow-1,keyColumn:s.keyColumn,valueColumn:s.valueColumn,filterColumn:s.filterColumn,filterMode:s.filterMode,filterText:s.filterText});}
    options=commonOptions(job);options.targetKeyColumn=state.target.keyColumn;options.writeColumn=state.target.writeColumn;options.outputHeader=state.target.outputHeader;options.onlyEmpty=checked('onlyEmpty');options.conflictPolicy=val('conflictPolicy')||'same';
    result=Core.fill(t,sources,options);result.sheetName=resultName(t.sheetName,' · 回填');return result;
  }
  function compareRun(job){
    var s=state.sources[0],reference=item(s.bookId,s.sheetIndex),target=item(state.target.bookId,state.target.sheetIndex),options=commonOptions(job),result;
    reference.headerIndex=s.headerRow-1;target.headerIndex=state.target.headerRow-1;
    options.referenceColumn=s.keyColumn;options.targetColumn=state.target.keyColumn;options.groupDuplicatesFirst=checked('compareGroup');
    result=Core.compare(reference,target,options);result.sheetName=resultName(target.sheetName,' · 对照');return result;
  }
  function mergeRun(job){var sources=[],i,s,it,options=commonOptions(job),steps=pipelineSteps();if(!Pipeline||typeof Pipeline.runAsync!=='function'){throw new Error('连续整理组件未载入，请检查本地脚本。');}for(i=0;i<state.sources.length;i+=1){s=state.sources[i];it=item(s.bookId,s.sheetIndex);sources.push({fileId:it.fileId,fileName:it.fileName,sheetName:it.sheetName,rows:it.rows,headerIndex:s.headerRow-1});}options.allowPartial=checked('pipeAllowPartial');job.pipelinePlanned=steps.length+1;job.pipelineReported=0;options.progress=function(message,pct){pipelineProgress(job,message,pct);};return Pipeline.runAsync(sources,steps,options,PromiseImpl);}
  function dataToolsRun(job){
    var target=item(state.target.bookId,state.target.sheetIndex),year=new Date().getFullYear(),result,options={mode:state.mode,columnA:state.target.dataColumnA,columnB:state.target.dataColumnB,columns:state.mode==='dates'?state.target.dateColumns.slice(0):undefined,nullTextAsBlank:checked('nullTextAsBlank'),detailMode:val('detailMode')||'issues',allowPartial:checked('dataAllowPartial'),defaultYear:Number(val('dataDefaultYear')),twoDigitYearBase:Number(val('dataYearBase')),sevenDigitLayout:val('dataSevenLayout'),minimumYear:1900,maximumYear:Math.min(9999,year+5),cancelled:function(){return isCancelled(job);}};
    if(!DataTools||typeof DataTools.run!=='function'){throw new Error('日期与两列处理组件未载入，请检查本地脚本。');}
    target.headerIndex=state.target.headerRow-1;result=DataTools.run(target,options);result.sheetName=resultName(target.sheetName,state.mode==='dates'?' · 日期转换':' · 两列补齐');return result;
  }
  function resultName(name,suffix){var prefix=txt(name).slice(0,31-suffix.length),last=prefix.charCodeAt(prefix.length-1);if(last>=55296&&last<=56319){prefix=prefix.slice(0,-1);}return prefix+suffix;}
  function detailHeaders(){return[{type:'s',value:'核对状态',risk:''},{type:'s',value:'目标文件',risk:''},{type:'s',value:'目标工作表',risk:''},{type:'s',value:'物理行号',risk:''},{type:'s',value:'匹配键',risk:''},{type:'s',value:'候选来源',risk:''}];}
  function prepareDetails(result){var d=result.details,i,first;if(!d||!d.length){result.details=[];return;}first=rawCell(d[0]&&d[0][0]);if(first==='核对状态'||first==='结果类别'){return;}result.details=[detailHeaders()].concat(d);}
  function preview(){
    var job;if(state.job||!state.ready){return;}
    syncTarget();syncSources();syncPipeline();clearErrors();invalidate('正在根据当前配置重新生成预览…');job=makeJob();beginJob('正在生成结果预览','检查表头、物理范围和处理规则…',8);
    function failed(e){if(state.job!==job){return;}var cancelled=isCancelled(job);endJob(job);if(cancelled||txt(e&&e.message)==='操作已取消'){status('操作已取消或配置已失效，未生成新结果。',true);}else{showError('预览未生成',txt(e&&e.message)||txt(e),e&&e.stack?e.stack:'','errorPreview');}}
    function completed(result){if(state.job!==job){return;}if(isCancelled(job)){failed(new Error('操作已取消'));return;}if(!result||!result.rows){failed(new Error('处理组件未返回有效结果。'));return;}prepareDetails(result);state.result=result;state.dirty=false;state.view='rows';endJob(job);renderResult();if(result.canExport===false){showBlockedPreview();status(result.mode==='pipeline'?'连续整理已在问题步骤停止，后续步骤跳过；拟处理结果和保留的问题样例和统计已保留，下载禁用。':'拟处理预览已生成；严格模式发现问题，下载已禁用。请查看核对明细。',true);}else{status('最终预览仅显示前 20 条；下载包含全部结果、按设置保留的明细与处理步骤。');}}
    window.setTimeout(function(){var result;if(state.job!==job){return;}if(isCancelled(job)){failed(new Error('操作已取消'));return;}try{validateItems();progress(state.mode==='merge'?'正在合并并按所选顺序连续整理…':'正在按物理行顺序处理完整数据…',20);result=isDataMode()?dataToolsRun(job):(state.mode==='fill'?fillRun(job):(state.mode==='compare'?compareRun(job):mergeRun(job)));promise(result).then(completed)['catch'](failed);}catch(e){failed(e);}},30);
  }
  function statList(stats){var labels={targetRows:'待检查数据行',sourceRows:'来源数据行',filled:'已写入',keptExisting:'保留原值',notFound:'未找到',conflicts:'候选冲突',uncertain:'需核对',emptyKey:'空匹配键',emptyValue:'来源值为空',firstChosen:'取首条',lastChosen:'取末条',indexedCandidates:'已索引键',riskySourceKeys:'来源风险键',riskyFilters:'风险筛选值',matched:'单条命中',multiple:'多条匹配',riskyKey:'风险键',referenceRiskRows:'查找范围风险键',sources:'来源表',mergedRows:'合并数据行',widestColumns:'合并列数',headerConflicts:'表头冲突',paddedCells:'补空单元格',duplicateGroups:'重复组',duplicateRows:'重复数据行',selfComparison:'同表自查',outputRows:'输出行',dataRows:'处理数据行',changedCells:'变更单元格',filledCells:'补齐单元格',formattedCells:'格式调整',blankRows:'空白行',unchangedRows:'未变更行',issueCells:'问题单元格',allowPartial:'处理模式',selectedColumns:'选中列数',processedCells:'检查单元格',blankCells:'空白单元格',stepsCompleted:'已完成步骤',stepsPlanned:'计划步骤',blockedStep:'停止步骤'},a=[],k,v;stats=stats||{};for(k in stats){if(own(stats,k)&&typeof stats[k]!=='object'&&typeof stats[k]!=='function'){v=k==='allowPartial'?(stats[k]?'仅处理有效项':'严格模式'):(k==='selfComparison'?(stats[k]?'是':'否'):(k==='blockedStep'?(pipeLabels[stats[k]]||stats[k]||'无'):stats[k]));a.push({label:labels[k]||k,value:v,risk:/uncertain|risk|conflict|notFound|empty|issue/i.test(k)});}}return a;}
  function renderStats(){var box=$('statsGrid'),items=statList(state.result.stats),i,card,value;if(!items.length){items.push({label:'结果数据行',value:resultRowCount(state.result),risk:false});}clear(box);for(i=0;i<items.length;i+=1){card=el('div','stat-card'+(items[i].risk?' is-risk':''));card.appendChild(el('span','stat-label',items[i].label));value=txt(items[i].value);card.appendChild(el('strong','stat-value'+(value.length>10?' is-text':''),value));box.appendChild(card);}}
  function renderWarnings(){var box=$('resultWarnings'),warnings=state.result.warnings||[],i;clear(box);if(Object.prototype.toString.call(warnings)!=='[object Array]'){warnings=[];}if(!warnings.length){visible('resultWarnings',false);return;}for(i=0;i<warnings.length;i+=1){box.appendChild(el('p','',txt(warnings[i])));}visible('resultWarnings',true);}
  function resultHeaderIndex(result) { var h=result&&result.previewHeaderIndex,rows=result&&result.rows;return typeof h==='number'&&isFinite(h)&&Math.floor(h)===h&&h>=0&&rows&&h<rows.length?h:0; }
  function resultRowCount(result) { return Math.max(0,((result&&result.rows)||[]).length-resultHeaderIndex(result)-1); }
  function blockedStageName(result) { var a=result&&result.stages||[],i,blocked=result&&result.stats&&result.stats.blockedStep;for(i=0;i<a.length;i+=1){if(a[i].status==='blocked'){return pipeLabels[a[i].name]||a[i].name||'问题步骤';}}return pipeLabels[blocked]||blocked||'问题步骤'; }
  function showBlockedPreview() { var r=state.result,count=Number(r&&r.stats&&r.stats.issueCells)||0,pipeline=r&&r.mode==='pipeline',reason='严格模式发现 '+count+' 个问题单元格。'+(pipeline?'已停止于“'+blockedStageName(r)+'”，后续步骤已跳过。':'')+'该步有效项的拟处理结果、统计与按设置保留的明细仍已保留。';showError('拟处理预览含问题，下载已禁用',reason,'','errorPreview');$('errorPreview').querySelector('.near-error-action').textContent='查看“核对明细”，修正原工作簿并重新载入，或明确勾选'+(pipeline?'连续整理中的':'')+'“仅处理有效项，保留问题单元格”后重新生成预览。'; }
  function renderStages() {
    var box=$('resultStages'),a=state.result.stages||[],table,head,body,tr,i,j,st,stats,parts,statuses={completed:'已完成',blocked:'已停止 · 下载禁用',skipped:'已跳过'},values;
    clear(box);visible('resultStages',!!a.length);if(!a.length){return;}box.appendChild(el('h3','','处理步骤'));table=el('table','stage-table');head=el('thead');tr=el('tr');values=['步骤','状态','处理摘要'];for(j=0;j<values.length;j+=1){tr.appendChild(el('th','',values[j]));}head.appendChild(tr);table.appendChild(head);body=el('tbody');for(i=0;i<a.length;i+=1){st=a[i];tr=el('tr','stage-'+st.status);tr.appendChild(el('th','',String(i+1)+' · '+(pipeLabels[st.name]||st.name||'整理')));tr.appendChild(el('td','',statuses[st.status]||st.status||''));parts=[];stats=statList(st.stats);for(j=0;j<Math.min(6,stats.length);j+=1){parts.push(stats[j].label+' '+stats[j].value);}tr.appendChild(el('td','',txt(st.summary)||parts.join('；')||(st.status==='skipped'?'前一步停止，本步未执行。':'')));body.appendChild(tr);}table.appendChild(body);box.appendChild(table);
  }
  function rowsForView(){if(state.view==='details'){return state.result.details||[];}if(state.view==='mapping'){return state.result.columnMapping||[];}return state.result.rows||[];}
  function renderResultTable(){var rows=rowsForView(),previewRows,start,end,note,h=state.view==='rows'?resultHeaderIndex(state.result):0,box=$('resultTable'),data=state.result.mode==='dates'||state.result.mode==='columns';clear(box);if(!rows.length){box.appendChild(el('div','preview-placeholder',state.view==='details'?'没有需要人工核对的明细。':(state.view==='mapping'?'没有列映射信息。':'没有结果数据。')));setText('resultPreviewNote','');return;}
    previewRows=Math.max(0,rows.length-h-1);start=h+1;end=Math.min(rows.length,start+20);box.appendChild(renderTable([rows[h]].concat(rows.slice(start,end)),h));
    note='当前显示前 '+Math.min(20,previewRows)+' 条'+(previewRows>20?'；':'，')+'共 '+previewRows+' 条数据。'+(state.result.canExport===false?'当前为拟处理预览，问题未处理前禁止下载。':'下载文件包含完整结果。');if(data&&state.view==='rows'){note+=' 表头为物理第 '+(h+1)+' 行，数据从第 '+(h+2)+' 行开始；表头前 '+h+' 行标题 / 说明保持原位写入下载文件。';}if(state.view==='mapping'){note='列映射预览最多显示 20 行；完整列映射会写入下载文件。';}setText('resultPreviewNote',note);
    $('viewRows').classList.toggle('is-active',state.view==='rows');$('viewDetails').classList.toggle('is-active',state.view==='details');$('viewRows').setAttribute('aria-pressed',state.view==='rows'?'true':'false');$('viewDetails').setAttribute('aria-pressed',state.view==='details'?'true':'false');
    visible('viewMapping',!!(state.result.columnMapping&&state.result.columnMapping.length));if($('viewMapping')){$('viewMapping').classList.toggle('is-active',state.view==='mapping');$('viewMapping').setAttribute('aria-pressed',state.view==='mapping'?'true':'false');}
  }
  function detailCaption() { var d=state.result&&state.result.detailSummary;if(!d){return '本次没有明细记录。';}if(d.mode==='none'){return '未附明细；所有问题仍完整检查，统计不会减少。问题记录 '+d.eligibleRecords+' 条。';}if(d.mode==='full'){return '完整记录模式：保留 '+d.retainedRecords+' 条明细。';}return '仅问题样例：共 '+d.eligibleRecords+' 条需核对记录，保留前 '+d.retainedRecords+' 条（最多 '+d.limit+'）；成功操作只计统计。'+(d.omittedEligible?' 其余 '+d.omittedEligible+' 条未附明细。':''); }
  function renderResult(){
    var rowCount=resultRowCount(state.result),detailsCount=Math.max(0,(state.result.details||[]).length-1),blocked=state.result.canExport===false,data=state.result.mode==='dates'||state.result.mode==='columns',pipeline=state.result.mode==='pipeline';
    visible('resultEmpty',false);visible('resultContent',true);setText('resultSubtitle',(state.result.sheetName||'结果')+' · '+rowCount+' 条完整数据'+(data?' · 标题 / 表头共 '+(resultHeaderIndex(state.result)+1)+' 行保留':'')+(blocked&&pipeline?' · 停止于 '+blockedStageName(state.result):''));setText('resultState',blocked?'拟处理 · 下载禁用':(pipeline?'最终预览有效':'预览有效'));$('resultState').classList.toggle('is-blocked',blocked);setText('viewRows','结果数据（前 20 条）');setText('viewDetails','核对记录（前 20 条）'+(detailsCount?' · '+detailsCount:''));setText('resultScopeNote',blocked?'已保留拟处理结果、完整统计和 '+detailsCount+' 条记录；当前禁止下载。':'完整 '+rowCount+' 条结果均写入下载文件；核对明细 '+detailsCount+' 条。');$('prepareDownload').disabled=blocked;
    setText('downloadNote',blocked?(pipeline?'严格模式停在“'+blockedStageName(state.result)+'”，后续步骤跳过，禁止下载。':'严格模式发现问题，禁止下载。')+'查看核对明细，修正原值或明确启用仅处理有效项后重新预览。':(data?'下载仅包含选中工作表（含全部标题、表头与 '+rowCount+' 条数据）和按设置保留的明细；不会覆盖原文件。':(pipeline?'下载包含最终全量结果、各步骤按设置保留的明细、列映射及处理步骤摘要；不会覆盖原文件。':'预览最多显示 20 条；下载保留全部结果行，明细按所选方式记录，不会覆盖原工作簿。')));setText('resultDetailNote',detailCaption());renderStats();renderWarnings();renderStages();renderResultTable();
  }
  function download(){var job,result,name;if(state.job){return;}if(!state.result||state.dirty){status('先生成当前设置的最新结果预览。',true);return;}if(state.result.canExport===false){showBlockedPreview();status('当前拟处理结果含问题，严格模式禁止下载。',true);return;}job=makeJob();result=state.result;name=safeName(result.sheetName||'ExcelWorkbench-结果')+'.xlsx';clearErrors();beginJob('正在生成全量工作簿','将全部 '+resultRowCount(result)+' 条结果写入新文件…',10);
    window.setTimeout(function(){if(state.job!==job){return;}function failed(e){if(state.job!==job){return;}var cancelled=isCancelled(job);endJob(job);if(cancelled){status('下载已取消或设置已变化，未生成下载链接。',true);}else{showError('下载文件未生成',txt(e&&e.message)||txt(e),e&&e.stack?e.stack:'','errorDownload');}}
      try{var payload={rows:result.rows,details:result.details,detailSummary:result.detailSummary,sheetName:result.sheetName||'结果',stages:result.stages,canExport:result.canExport};if(result.mode!=='dates'&&result.mode!=='columns'){payload.columnMapping=result.columnMapping;payload.warnings=result.warnings;}var exporting=IO.export(payload,name,{cancelled:function(){return isCancelled(job);},progress:function(message){if(state.job===job){progress(message,65);}}});
        promise(exporting).then(function(blob){var link;if(state.job!==job){return;}if(isCancelled(job)){throw new Error('操作已取消');}if(!blob||!(blob instanceof window.Blob)){throw new Error('导出器没有返回可下载的 Blob。');}revokeDownload();state.url=window.URL.createObjectURL(blob);link=$('downloadLink');link.href=state.url;link.download=name;link.classList.remove('is-hidden');link.setAttribute('aria-disabled','false');$('prepareDownload').classList.add('is-hidden');endJob(job);setText('downloadNote','全量文件已生成（'+bytes(blob.size)+'）。手动点击右侧链接保存。'+((result.mode==='dates'||result.mode==='columns')?' 包含选中表的全部标题、表头、数据及按设置保留的记录；继续处理请重新导入此下载文件。':''));status('全量下载文件已准备好；未自动保存或覆盖原文件。');
        })['catch'](failed);
      }catch(e){failed(e);}
    },30);
  }
  function safeName(name){return txt(name).replace(/[\\/:*?"<>|]+/g,'_').replace(/[ \t\r\n]+/g,' ').substr(0,80)||'ExcelWorkbench-结果';}
  function loadFiles(files){var list=[],i,job,loaded=0,failures=[],skipped=[];if(state.job||!state.ready){return;}for(i=0;i<files.length;i+=1){list.push(files[i]);}if(!list.length){status('没有选择文件。');return;}clearErrors();invalidate('工作簿正在载入…');job=makeJob();beginJob('正在读取工作簿','准备读取本地文件…',2);
    function finish(wasCancelled){if(state.job!==job){return;}endJob(job);renderAll();if(state.mode!=='merge'&&!state.target&&state.books.length){var entries=allSheetEntries(),first=null,e;for(e=0;e<entries.length;e+=1){var chosen=item(entries[e].bookId,entries[e].sheetIndex);if(chosen&&chosen.state==='visible'){first=entries[e];break;}}if(first){$('targetSheet').value=first.key;syncTarget();renderTarget();}}setText('fileLoadSummary','本次载入 '+loaded+' 份；当前共 '+state.books.length+' 份工作簿、'+allSheetEntries().length+' 张工作表。');if(failures.length){showError('有 '+failures.length+' 份文件未载入',failures.join('；'),failures.join('\n'),'errorImport');}else if(wasCancelled){status('已取消后续读取；已完成的工作簿仍可用。',true);}else{status('工作簿载入完成。隐藏工作表仅在你显式选择时使用。'+(skipped.length?' 相同名称、大小及修改时间的文件已跳过 '+skipped.length+' 份：'+skipped.join('、')+'。如确为不同文件，请重命名后再加入。':''));}}
    function next(k){var f;if(state.job!==job){return;}if(isCancelled(job)){finish(true);return;}if(k>=list.length){finish(false);return;}f=list[k];var fingerprint=txt(f.name)+'|'+f.size+'|'+(f.lastModified||0),existing,j;for(j=0;j<state.books.length;j+=1){existing=state.books[j];if(existing.fingerprint===fingerprint){skipped.push(f.name);next(k+1);return;}}if(!/\.xlsx$/i.test(f.name)){failures.push(f.name+'：只支持普通 .xlsx，不支持 .xls/.xlsm/.xlsb。');next(k+1);return;}if(f.size>Policy.limits.inputMiB*1024*1024){failures.push(f.name+'：超过当前输入限制 64 MiB。');next(k+1);return;}progress('正在读取 '+f.name+'（'+(k+1)+' / '+list.length+'）',Math.round(5+80*k/list.length));
      try{var pending=IO.load(f,{cancelled:function(){return isCancelled(job);},progress:function(message){if(state.job===job){progress(message,Math.round(5+80*k/list.length));}}});promise(pending).then(function(book){if(state.job!==job){return;}if(isCancelled(job)){finish(true);return;}if(!book||!book.sheets||!book.sheets.length){failures.push(f.name+'：没有可用的工作表。');}else{state.books.push({id:++state.nextBookId,name:f.name,size:f.size,fingerprint:fingerprint,sheets:book.sheets,warnings:book.warnings||{}});loaded+=1;}next(k+1);})['catch'](function(e){if(state.job!==job){return;}if(isCancelled(job)){finish(true);return;}failures.push(f.name+'：'+(e&&e.message?e.message:txt(e)));next(k+1);});}catch(e){failures.push(f.name+'：'+txt(e));next(k+1);}
    }
    window.setTimeout(function(){next(0);},30);
  }
  function allSheetEntries(){var a=[],i,j,b;for(i=0;i<state.books.length;i+=1){b=state.books[i];for(j=0;j<b.sheets.length;j+=1){a.push({key:keyFor(b.id,j),bookId:b.id,sheetIndex:j,book:b.name,sheet:b.sheets[j].name});}}return a;}
  function reset(){var old=state.job;if(old){old.cancelled=true;}endJob(old);revokeDownload();state.books=[];state.target=null;state.sources=[];state.widths={};state.nextBookId=0;state.nextSourceId=0;state.result=null;state.mode='fill';state.view='rows';$('workbookInput').value='';$('targetHeader').value='1';$('outputHeader').value='回填结果';$('onlyEmpty').checked=true;$('trimKeys').checked=true;$('ignoreCase').checked=false;$('confirmKeyOverwrite').checked=false;$('compareGroup').checked=true;$('conflictPolicy').value='same';resetDataSettings();resetPipelineSettings();$('nullTextAsBlank').checked=false;$('detailMode').value='issues';clearErrors();clear($('mergeBatchReport'));visible('mergeBatchReport',false);updateTabs();renderAll();invalidate('尚未生成结果。先选择工作表并配置处理规则。');status('工作台已重置；页面内存和下载链接已清除。');}
  function setMode(mode){if(state.job||state.mode===mode){return;}state.mode=mode;state.target=null;state.sources=[];state.view='rows';if(isDataMode()){resetDataSettings();}if(mode==='merge'){resetPipelineSettings();}clear($('mergeBatchReport'));visible('mergeBatchReport',false);updateTabs();renderAll();invalidate('已切换处理任务，请重新选择工作表并预览。');}
  function compatibility(){var failures=[],link=document.createElement('a');if(!window.FileReader){failures.push('FileReader');}if(!window.Blob||!window.URL||!window.URL.createObjectURL||!window.URL.revokeObjectURL||!('download'in link)){failures.push('Blob 手动下载');}if(!IO||typeof IO.load!=='function'||typeof IO.export!=='function'){failures.push('ExcelWorkbenchIO');}if(!Core||typeof Core.fill!=='function'||typeof Core.compare!=='function'||typeof Core.merge!=='function'){failures.push('ExcelWorkbenchCore');}if(!DataTools||typeof DataTools.run!=='function'){failures.push('ExcelWorkbenchDataTools');}if(!Blank||typeof Blank.isBlank!=='function'){failures.push('ExcelWorkbenchBlank');}if(!Pipeline||typeof Pipeline.runAsync!=='function'){failures.push('ExcelWorkbenchPipeline');}if(!PromiseImpl||!JSZipGlobal){failures.push('Promise / JSZip');}state.ready=!failures.length;if(failures.length){$('compatibilityNotice').className='compatibility-note is-error';$('compatibilityNotice').textContent='本地能力缺失：'+failures.join('、')+'。请检查随页面提供的本地脚本。';$('chooseFiles').disabled=true;$('workbookInput').disabled=true;$('previewButton').disabled=true;}else{$('compatibilityNotice').textContent='本地读取和手动下载能力已就绪。Chrome 49+ 是设计目标，当前浏览器尚未完成实测。';}}
  function updateTabs(){var tabs=document.querySelectorAll('.task-tab'),i,on;for(i=0;i<tabs.length;i+=1){on=tabs[i].getAttribute('data-mode')===state.mode;tabs[i].classList.toggle('is-active',on);tabs[i].setAttribute('aria-selected',on?'true':'false');}if($('taskPanel')){$('taskPanel').setAttribute('aria-labelledby','tab-'+state.mode);}}
  function togglePreview(id){var box=document.querySelector('[data-source-preview-box="'+id+'"]'),button=document.querySelector('[data-source-preview="'+id+'"]'),hide;if(box&&button){hide=box.classList.toggle('is-hidden');button.textContent=hide?'展开预览':'收起预览';button.setAttribute('aria-expanded',hide?'false':'true');}}
  function handleSetting(n,change) {
    var id=n.getAttribute('data-source-id'),prop=n.getAttribute('data-source-prop'),scope=null;
    if(state.job){return;}
    if(n.hasAttribute('data-date-column')){scope='data';}else if(n.hasAttribute('data-pipe-date-column')){scope='pipe';}
    if(scope){syncDateColumns(scope);invalidate('日期列选择已变化，请重新生成预览。');return;}
    if(n.id==='detailMode'){invalidate('明细记录设置已变化，请重新生成预览。');return;}
    if(n.id==='nullTextAsBlank'){renderPipeline();updateDateSummary('data');invalidate('全局空白规则已变化，请重新生成预览。');return;}
    if(/^pipe(DatesEnabled|ColumnsEnabled|CompareEnabled|DefaultYear|YearBase|SevenLayout|ColumnA|ColumnB|CompareColumn|GroupDuplicates|AllowPartial)$/.test(n.id)){syncPipeline();if(/Enabled$/.test(n.id)){renderPipelineOrder();}updateDateSummary('pipe');invalidate('连续整理设置已变化，请重新生成预览。');return;}
    if(isDataSetting(n.id)){syncTarget();if(n.id==='dataColumnA'&&state.mode==='dates'&&state.target){state.target.dateColumns=state.target.dataColumnA>=0?[state.target.dataColumnA]:[];renderDateColumns('data',item(state.target.bookId,state.target.sheetIndex),Math.max(0,state.target.headerRow-1));}updateDateSummary('data');invalidate('数据处理设置已变化，请重新生成预览。');return;}
    if(id!==null&&prop){syncSource(id);if(prop==='headerRow'){if(change){renderSources();}renderPipeline();}invalidate('来源设置已变化，请重新生成预览。');return;}
    if(/^(targetHeader|targetKey|writeColumn|outputHeader|onlyEmpty|conflictPolicy|trimKeys|ignoreCase|confirmKeyOverwrite|compareGroup)$/.test(n.id)){syncTarget();if(n.id==='targetHeader'&&change){renderTarget();}if(n.id==='targetKey'||n.id==='writeColumn'){$('confirmKeyOverwrite').checked=false;overwriteNotice();}invalidate('处理设置已变化，请重新生成预览。');}
  }
  function eventBindings(){var tabs=document.querySelectorAll('.task-tab'),i;
    $('offlineHelpLink').onclick=function(){$('offlineHelp').open=true;$('offlineHelp').setAttribute('open','open');};
    $('chooseFiles').onclick=function(){if(state.ready&&!state.job){$('workbookInput').click();}};$('workbookInput').onchange=function(){if(this.files&&this.files.length){loadFiles(this.files);}else{status('没有选择文件。');}this.value='';};
    $('dropZone').ondragover=function(e){e.preventDefault();if(!state.job){this.classList.add('is-dragging');}};$('dropZone').ondragleave=function(){this.classList.remove('is-dragging');};$('dropZone').ondrop=function(e){e.preventDefault();this.classList.remove('is-dragging');if(e.dataTransfer&&e.dataTransfer.files){loadFiles(e.dataTransfer.files);}};
    $('resetButton').onclick=reset;$('addSource').onclick=function(){if(!state.job){addSource();}};$('mergeBatchButton').onclick=function(){if(!state.job){addMergeBatch();}};
    $('targetSheet').onchange=function(){if(state.job){return;}syncTarget();$('confirmKeyOverwrite').checked=false;renderTarget();invalidate('目标工作表已变化，请重新生成预览。');};$('toggleTargetPreview').onclick=function(){var box=$('targetPreview'),hide=box.classList.toggle('is-hidden');this.textContent=hide?'展开预览':'收起预览';this.setAttribute('aria-expanded',hide?'false':'true');};$('previewButton').onclick=preview;$('prepareDownload').onclick=download;
    $('downloadLink').onclick=function(e){if(!state.result||state.dirty||state.result.canExport===false||!state.url||state.job){e.preventDefault();status('下载链接已失效或当前结果禁止导出，请重新检查并生成预览。',true);}};
    $('cancelJob').onclick=function(){if(state.job){state.job.cancelled=true;progress('正在取消；请等待当前步骤返回…',$('jobProgress').value);}};
    $('errorDetailsButton').onclick=function(){var details=$('errorDetails'),expanded=details.classList.contains('is-hidden');details.classList.toggle('is-hidden',!expanded);this.setAttribute('aria-expanded',expanded?'true':'false');this.textContent=expanded?'收起详细信息':'展开详细信息';};
    $('workbench').addEventListener('click',function(e){var n=e.target,id,action,bookId,detailsId,scope,kind;if(state.job){return;}action=n.getAttribute('data-date-action');scope=n.getAttribute('data-date-scope');if(action&&scope){chooseDateColumns(scope,action==='all');return;}action=n.getAttribute('data-pipe-move');kind=n.getAttribute('data-pipe-kind');if(action&&kind){movePipeline(kind,action==='up'?-1:1);return;}bookId=n.getAttribute('data-remove-book');if(bookId!==null){removeBook(parseInt(bookId,10));return;}id=n.getAttribute('data-source-id');action=n.getAttribute('data-source-action');if(id!==null&&action){if(action==='up'){moveSource(id,-1);}else if(action==='down'){moveSource(id,1);}else{removeSource(id);}return;}id=n.getAttribute('data-source-preview');if(id!==null){togglePreview(id);return;}detailsId=n.getAttribute('data-error-details');if(detailsId){var panel=$(detailsId),raw=panel.querySelector('.near-error-details'),expanded=raw.classList.contains('is-hidden');raw.classList.toggle('is-hidden',!expanded);n.setAttribute('aria-expanded',expanded?'true':'false');n.textContent=expanded?'收起原始错误':'查看原始错误';}});
    $('taskPanel').addEventListener('change',function(e){handleSetting(e.target,true);});
    $('taskPanel').addEventListener('input',function(e){handleSetting(e.target,false);});
    $('viewRows').onclick=function(){state.view='rows';renderResultTable();};$('viewDetails').onclick=function(){state.view='details';renderResultTable();};if($('viewMapping')){$('viewMapping').onclick=function(){state.view='mapping';renderResultTable();};}
    for(i=0;i<tabs.length;i+=1){tabs[i].onclick=function(){setMode(this.getAttribute('data-mode'));};}
    document.addEventListener('wheel',function(e){if(e.target&&e.target.tagName==='SELECT'&&document.activeElement===e.target){e.target.blur();}},true);
    window.addEventListener('beforeunload',function(){if(state.job){state.job.cancelled=true;}revokeDownload();});
  }
  function clearStatus(){status('');}
  function resultNameFor(mode){return mode==='merge'?'合并结果':(mode==='compare'?'对照结果':'回填结果');}
  function safeScrollTop(){var n=$('workbench');if(n&&n.scrollIntoView){n.scrollIntoView(true);}}
  function renderResultOld(){return false;}
  function init(){resetDataSettings();resetPipelineSettings();compatibility();updateTabs();eventBindings();renderAll();}
  init();
}(window,document));
