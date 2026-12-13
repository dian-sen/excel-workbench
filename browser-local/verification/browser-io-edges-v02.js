"use strict";
/* Synthetic integration only. Starts its own disposable Edge profile and closes it through CDP. */
const fs=require('fs'), path=require('path'), os=require('os'), cp=require('child_process'), assert=require('assert');
const {pathToFileURL}=require('url');
const root=path.resolve(__dirname,'..'), output=path.resolve(root,'../artifacts/browser-local-v0.2');
const exe=process.env.EXCELWB_TEST_BROWSER || 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe';
const profile=fs.mkdtempSync(path.join(os.tmpdir(),'excelwb-owned-'));
fs.mkdirSync(output,{recursive:true});
let browser, browserExit, ws, serial=0, pending=new Map(), session, events=[], errors=[], passed=[], failed=[], closed=false;
const wait=ms=>new Promise(r=>setTimeout(r,ms));
function cmd(method,params={},sid){return new Promise((resolve,reject)=>{const id=++serial;const timeout=setTimeout(()=>{pending.delete(id);reject(new Error('CDP timeout '+method));},180000);pending.set(id,{resolve,reject,timeout});ws.send(JSON.stringify({id,method,params,...(sid?{sessionId:sid}:{})}));});}
async function evaluate(expression){const r=await cmd('Runtime.evaluate',{expression,awaitPromise:true,returnByValue:true},session);if(r.exceptionDetails)throw Error(r.exceptionDetails.exception?.description||r.exceptionDetails.text);return r.result.value;}
async function until(expression,label,ms=180000){const start=Date.now();while(Date.now()-start<ms){if(await evaluate(expression))return;await wait(100);}throw Error('Timed out: '+label+'; '+await evaluate("document.getElementById('errorSummary').textContent"));}
async function test(name,fn){try{await evaluate('document.getElementById("resetButton").click()');await fn();passed.push(name);console.log('PASS '+name);}catch(e){failed.push({name,error:e.stack});console.error('FAIL '+name+' '+e.message);}}
function decodeCall(file){const buf=fs.readFileSync(file).toString('base64');return 'ExcelWorkbenchIO.decode(Uint8Array.from(atob('+JSON.stringify(buf)+'),function(c){return c.charCodeAt(0);}),'+JSON.stringify(path.basename(file))+',{})';}
async function select(id,label){await evaluate('(function(){var n=document.getElementById('+JSON.stringify(id)+'),o=Array.prototype.filter.call(n.options,function(x){return x.textContent.indexOf('+JSON.stringify(label)+')>=0;})[0];if(!o)throw Error("option missing: "+'+JSON.stringify(label)+');n.value=o.value;n.dispatchEvent(new Event("change",{bubbles:true}));}())');}
async function click(id){await evaluate('document.getElementById('+JSON.stringify(id)+').click()');}
async function upload(names){const d=await cmd('DOM.getDocument',{},session),q=await cmd('DOM.querySelector',{nodeId:d.root.nodeId,selector:'#workbookInput'},session);await cmd('DOM.setFileInputFiles',{nodeId:q.nodeId,files:names.map(n=>path.join(output,'fixtures',n))},session);await until("document.getElementById('busyPanel').classList.contains('is-hidden') && document.getElementById('fileLoadSummary').textContent.indexOf('本次载入')>=0",'file load');const err=await evaluate("document.getElementById('errorPanel').classList.contains('is-hidden')?'':document.getElementById('errorSummary').textContent");assert.equal(err,'');}
async function preview(){await click('previewButton');await until("document.getElementById('busyPanel').classList.contains('is-hidden')",'preview');assert.equal(await evaluate("document.getElementById('errorPanel').classList.contains('is-hidden')?'':document.getElementById('errorSummary').textContent"),'');assert.equal(await evaluate("document.getElementById('resultState').textContent"),'预览有效');}
async function download(label){await click('prepareDownload');await until("document.getElementById('busyPanel').classList.contains('is-hidden')",'export');const href=await evaluate("document.getElementById('downloadLink').getAttribute('href')");assert.ok(href&&href.indexOf('blob:')===0,await evaluate("document.getElementById('errorSummary').textContent"));const b64=await evaluate('(async function(){var b=window.excelwbLastBlob; if(!b)throw Error("No generated Blob captured");return await new Promise((resolve,reject)=>{var r=new FileReader();r.onload=()=>resolve(r.result.split(",")[1]);r.onerror=reject;r.readAsDataURL(b);});}())');fs.writeFileSync(path.join(output,label+'.xlsx'),Buffer.from(b64,'base64'));await click('downloadLink');}
(async()=>{
try{
  browser=cp.spawn(exe,['--headless=new','--disable-gpu','--no-first-run','--no-default-browser-check','--remote-debugging-port=0','--user-data-dir='+profile,'about:blank'],{stdio:'ignore'});
  browserExit=new Promise(r=>browser.once('exit',(code,signal)=>r({code,signal})));
  console.log('Owned verification browser pid='+browser.pid+' profile='+profile);
  browser.on('error',e=>{errors.push(e.message);});
  const portfile=path.join(profile,'DevToolsActivePort');
  for(let i=0;i<150&&!fs.existsSync(portfile);i++){if(browser.exitCode!==null)throw Error('Owned test browser exited '+browser.exitCode);await wait(100);}
  if(!fs.existsSync(portfile))throw Error('Owned browser did not expose debugging endpoint');
  let lines;for(let attempt=0;attempt<150;attempt++){try{const candidate=fs.readFileSync(portfile,'utf8').trim().split(/\r?\n/);if(candidate.length>=2&&candidate[1]){lines=candidate;break;}}catch(e){if(!['EBUSY','EPERM','ENOENT'].includes(e.code))throw e;}await wait(100);}if(!lines)throw Error('Owned browser endpoint not readable after startup');
  ws=new WebSocket('ws://127.0.0.1:'+lines[0]+lines[1]);await new Promise((r,j)=>{ws.onopen=r;ws.onerror=j;});
  ws.onmessage=e=>{const m=JSON.parse(e.data);if(m.id){const p=pending.get(m.id);if(p){clearTimeout(p.timeout);pending.delete(m.id);m.error?p.reject(Error(m.error.message)):p.resolve(m.result);}}else{events.push(m);if(m.method==='Runtime.exceptionThrown')errors.push(m.params.exceptionDetails.exception?.description||m.params.exceptionDetails.text);}};
  const version=await cmd('Browser.getVersion');
  const t=await cmd('Target.createTarget',{url:'about:blank'}),a=await cmd('Target.attachToTarget',{targetId:t.targetId,flatten:true});session=a.sessionId;
  await cmd('Runtime.enable',{},session);await cmd('Page.enable',{},session);await cmd('Network.enable',{},session);
  await cmd('Browser.setDownloadBehavior',{behavior:'allow',downloadPath:output,eventsEnabled:true});
  await cmd('Emulation.setDeviceMetricsOverride',{width:1240,height:900,deviceScaleFactor:1,mobile:false},session);
  await cmd('Page.navigate',{url:pathToFileURL(path.join(root,'ExcelWorkbench-Local.html')).href},session);
  await until('document.readyState==="complete" && !!window.ExcelWorkbenchIO','page initialization');
  await evaluate('(function(){var original=URL.createObjectURL;URL.createObjectURL=function(blob){window.excelwbLastBlob=blob;return original.call(URL,blob);};}())');


  await test('1904 calendar month and leading-dot dates retain days; elapsed is not rebased',async()=>{
    const b=await evaluate(decodeCall(path.join(output,'fixtures/io-edges-v02.xlsx')));const rows=b.sheets[0].rows;assert.equal(rows[5][1].value,'12345678901234567890');assert.match(rows[5][1].risk,/公式/);assert.equal(rows[4][1].value,'_x0041_');assert.equal(rows[6][1].format.code,'0"\nunits"');
    await evaluate('('+decodeCall(path.join(output,'fixtures/io-edges-v02.xlsx'))+').then(function(b){return ExcelWorkbenchIO.export({rows:b.sheets[0].rows,sheetName:"边界"},"edge.xlsx",{metrics:function(m){window.edgeMetrics=m;}}).then(function(blob){window.excelwbLastBlob=blob;return true;});})');
    const data=await evaluate('new Promise(function(resolve,reject){var r=new FileReader();r.onload=function(){resolve(r.result.split(",")[1]);};r.onerror=reject;r.readAsDataURL(excelwbLastBlob);})');fs.writeFileSync(path.join(output,'io-edges-v02-result.xlsx'),Buffer.from(data,'base64'));
    const reread=await evaluate('new Promise(function(resolve,reject){var r=new FileReader();r.onload=function(){ExcelWorkbenchIO.decode(r.result,"edge.xlsx",{}).then(function(b){resolve(b.sheets[0].rows);},reject);};r.onerror=reject;r.readAsArrayBuffer(excelwbLastBlob);})');assert.equal(reread[1][1].rawValue,'1553');assert.equal(reread[2][1].rawValue,'1.5');assert.equal(reread[3][1].rawValue,'1462.5');assert.equal(reread[7][1].rawValue,'1462.05');assert.equal(reread[4][1].value,'_x0041_');assert.equal(reread[5][1].type,'s');assert.equal(reread[5][1].value,'12345678901234567890');assert.equal(reread[5][1].format.numFmtId,49);assert.equal(reread[6][1].format.code,'0"\nunits"');
  });
  const requests=events.filter(e=>e.method==='Network.requestWillBeSent').map(e=>e.params.request.url);
  fs.writeFileSync(path.join(output,'io-edges-browser-result.json'),JSON.stringify({browser:version,passed,failed,errors,requests},null,2));console.log(JSON.stringify({passed:passed.length,failed:failed.length}));
}catch(e){failed.push({name:'harness',error:e.stack});console.error(e.stack);}
finally{if(ws&&ws.readyState===1){try{await cmd('Browser.close');closed=true;}catch(e){console.error(e.message);}ws.close();}if(browser)await Promise.race([browserExit,wait(5000)]);for(const p of pending.values())clearTimeout(p.timeout);process.exitCode=failed.length?1:0;}
})();
