// 通过“AI 助手”的接口在真的 Mac 版 WPS 里逐个执行工具；确认框由这里点 OK（全是编的文件）。用法：node drive.mjs <wps|et|wpp> <文件> <zh|ja|en>
import {execFile} from 'node:child_process';import {randomUUID} from 'node:crypto';
let [,,HOST,FILE,LANG]=process.argv;const BASE='http://127.0.0.1:39127',sessionId=randomUUID();
const run=(c,a,ms=20000)=>new Promise(r=>execFile(c,a,{timeout:ms,maxBuffer:9e6},(e,o,x)=>r(String(o||'')+(e?' !'+String(x||e.message).slice(0,160):''))));
const sleep=ms=>new Promise(r=>setTimeout(r,ms));let token='';
async function api(action,body={}){if(!token)token=(await (await fetch(BASE+'/api/session')).json()).token;const r=await fetch(BASE+'/api/mcp/'+action,{method:'POST',headers:{'Content-Type':'application/json','X-Coach-Token':token},body:JSON.stringify({...body,sessionId})});const d=await r.json();if(!r.ok)throw Error(d.error||r.status);return d;}
// WPS 弹着自己的确认框时不理辅助功能，只能看屏幕找 OK 再点。
let stop=false,said=[],now='',busy=false;
const clicker=(async()=>{while(!stop){await run('screencapture',['-x','-t','png','/tmp/d.png']);const t=(await run('/tmp/ui',['dialog','/tmp/d.png'],25000)).trim(),m=/^(\d+) (\d+) ?(.*)$/s.exec(t),p=/^PANEL ?(\d+)? ?(\d+)?/.exec(t),f=/^FILE (\d+) (\d+)/.exec(t);
 if(f){said.push('[选文件]');const ext={wps:'docx',et:'xlsx',wpp:'pptx'}[HOST];await run('/tmp/ui',['click',f[1],f[2]]);await sleep(400);await run('osascript',['-e','tell application "System Events"','-e','keystroke "/tmp/lab/pick.'+ext+'"','-e','delay 0.6','-e','key code 36','-e','end tell']);await sleep(1500);}
 else
 if(p){said.push('[窗口]'+t);if(false){await run('osascript',['-e','tell application "System Events"','-e','keystroke "g" using {command down, shift down}','-e','delay 1.5','-e','keystroke "/tmp/lab/plain.pptx"','-e','delay 1','-e','key code 36','-e','delay 1.5','-e','key code 36','-e','end tell']);}else if(p[1])await run('/tmp/ui',['click',p[1],p[2]]);else await run('/tmp/ui',['key','36']);await sleep(1500);}
 else if(/^RETURN.*[?？]/s.test(t)&&busy){said.push('[回车] '+t.slice(7));await run('/tmp/ui',['key','36']);await sleep(900);}
 else if(m){said.push(m[3]);await run('/tmp/ui',['click',m[1],m[2]]);await sleep(700);}else await sleep(300);}})();
const fmt={zh:'cn',ja:'ja',en:'iso'}[LANG];
const PLAN={
 wps:[['probeFonts'],['proofCheck',{mode:'fix'}],['unifyDates',{format:fmt},'A'],['removeBlankParas',,'A'],...(LANG==='zh'?[['addCjkSpace'],['superSubscript'],['rmbUpper'],['officialFormatCn']]:LANG==='ja'?[['jaStyle',{to:'plain',plain:'dearu'}],['businessFormatJa']]:[]),['tableBeautify'],['fixListNumbering',{scheme:'arabic',strip:'yes'}],['captionNumbers',{what:'both'}],['pictureFix',,'A'],['toc'],['insertToday',{format:fmt}],['workdayCalc',{start:'2026/12/21',end:'2027/1/8',region:LANG==='ja'?'jp':'cn'}],['approvalBox',{}],['printPreflight'],['sendCheck'],['deleteBlankPages'],['removeWatermark'],['proofCheck',{mode:'clear'}],['exportComments'],['backupFile'],['exportPdf'],['wordToPpt']],
 et:[['trimCells',,'A'],['textToNumber',,'A'],['unifyDates',{format:fmt},'A'],['removeDuplicates',,'A'],['deleteBlankRows',,'A'],['formatHeader',,'A'],['bandRows',,'A'],['fitColumns',,'A'],['sheetCheck',,'A'],['phoneCheck',,'A'],['printTitles',,'A'],['printPreflight'],['quickChart',,'A'],['dateSummary',{period:'month'},'A'],['splitByColumn',,'A'],['sheetIndex'],['payrollSlips',,'A'],['maskData',,'A'],['backupFile'],['exportPdf']],
 wpp:[['unifyDeckFont',{}],['unifyTitles',{}],['bodySpacing',{}],['probeSpacing',{}],['slideNumbers',{}],['formatSlide'],['duplicateSlide'],['printPreflight'],['removeAnimations'],['slimDeck'],['removeNotes'],['applyDesign'],['backupFile'],['exportPdf'],['slidesToImages',{mode:'each'}],['handoutPdf',{per:'2'}]]}[HOST];
const client=async()=>(await api('status')).clients.filter(c=>c.host===HOST).sort((a,b)=>b.at-a.at)[0];
const front=async()=>{await run('open',['-a','/Applications/wpsoffice.app',FILE]);await sleep(1800);};
const read=async()=>{try{return String((await api('execute',{clientId:(await client()).clientId,action:'readDocument'})).text);}catch(e){return '(read) '+e.message;}};
function diff(a,b){if(a===b)return '';const x=a.split(/[\r\n]+/),y=b.split(/[\r\n]+/),gone=x.filter(l=>!y.includes(l)),came=y.filter(l=>!x.includes(l));return '\n     - '+gone.slice(0,8).join('\n     - ')+'\n     + '+came.slice(0,8).join('\n     + ')+(came.length>8?'\n     … '+came.length:'');}
for(let i=0;i<20&&!(await client());i++)await sleep(1500);
const c=await client();console.log('client',HOST,c?c.tools.length+' tools':'NONE');if(!c){stop=true;process.exit(0);}
await front();let before=await read();console.log('text at start:\n     '+before.split(/[\r\n]+/).slice(0,40).join('\n     '));
const PASS=new Set();
for(const [id,options,sel] of PLAN){await front();if(sel){await run('osascript',['-e','tell application "System Events" to key code 53','-e','delay 0.3','-e','tell application "System Events" to keystroke "a" using command down']);await sleep(500);}
 said=[];now=id;busy=true;const t0=Date.now();let out;try{const cl=await client();const d=await Promise.race([api('execute',{clientId:cl.clientId,action:'runTool',args:{id,options:options||{}}}),sleep(33000).then(()=>{throw Error('TIMEOUT');})]);out='OK  '+(d.result||d.message||JSON.stringify(d).slice(0,300));PASS.add(id);}catch(e){out='ERR '+e.message;}
 busy=false;const ms=Date.now()-t0;await sleep(700);if(/ERR .*(TIMEOUT|30 )/.test(out)){await run('screencapture',['-x','-t','png','/tmp/to.png']);await run('sips',['-Z','1400','-s','format','jpeg','-s','formatOptions','45','/tmp/to.png','--out','/tmp/to.jpg']);console.log('@@SHOT-BEGIN timeout-'+HOST+'-'+id+'.jpg@@\n'+(await run('base64',['-b','120','-i','/tmp/to.jpg'])).trim()+'\n@@SHOT-END@@');await run('osascript',['-e','tell application "System Events" to key code 53']);await sleep(4000);}
 await front();const after=await read();console.log(`>> ${HOST} ${id} ${ms}ms | ${String(out).replace(/\s*\n\s*/g,' / ').slice(0,500)}${said.length?'\n   asked: '+said.join(' ¦ ').slice(0,700):''}${diff(before,after)}`);before=after;}
// 其余的工具也各跑一遍：填上编的内容，每 10 个换一份干净的文件。
const O={format:fmt,region:LANG==='ja'?'jp':'cn',find:{zh:'线',ja:'ライン',en:'Line'}[LANG],replace:'TEST',text:'TEST',prefix:'A-',suffix:'-Z',perRow:'3',period:'month',to:'polite',plain:'dearu',what:'both',scheme:'arabic',strip:'yes',unit:'wan',type:'auto',kind:'qr',dir:'auto',fmt:'full',per:'2',phrase:'TEST phrase'},M={batchRename:'prefix',mergeWorkbooks:'stack',slidesToImages:'each',proofCheck:'comment'};
const {copyFileSync}=await import('node:fs'),ext=FILE.split('.').pop(),CLEAN='/tmp/lab/clean.'+ext,rest=c.tools.filter(t=>!PLAN.some(p=>p[0]===t.id)&&t.id!=='wordToPpt'),T0=Date.now(),bad=[];let good=0,shots=0;
for(let i=0;i<rest.length&&Date.now()-T0<900000;i++){const t=rest[i];if(i%10===0){FILE='/tmp/lab/sweep-'+HOST+'-'+i+'.'+ext;copyFileSync(CLEAN,FILE);await front();await sleep(2500);before=await read();}else await front();
 const options={};for(const f of t.fields)if(f.required||['text','find'].includes(f.key))options[f.key]=f.key==='mode'?M[t.id]:O[f.key]||'TEST';
 await run('osascript',['-e','tell application "System Events" to key code 53','-e','delay 0.3','-e','tell application "System Events" to keystroke "a" using command down']);await sleep(400);
 said=[];now=t.id;busy=true;const t0=Date.now();let out;try{const cl=await client();const d=await Promise.race([api('execute',{clientId:cl.clientId,action:'runTool',args:{id:t.id,options}}),sleep(33000).then(()=>{throw Error('TIMEOUT');})]);out='OK  '+(typeof d==='string'?d:d.result||d.message||JSON.stringify(d).slice(0,300));good++;}catch(e){out='ERR '+e.message;bad.push(t.id);}busy=false;
 if(/ERR .*(TIMEOUT|30 )/.test(out)){if(shots++<8){await run('screencapture',['-x','-t','png','/tmp/to.png']);await run('sips',['-Z','1400','-s','format','jpeg','-s','formatOptions','40','/tmp/to.png','--out','/tmp/to.jpg']);console.log('@@SHOT-BEGIN sweep-'+HOST+'-'+t.id+'.jpg@@\n'+(await run('base64',['-b','120','-i','/tmp/to.jpg'])).trim()+'\n@@SHOT-END@@');}await run('osascript',['-e','tell application "System Events" to key code 53']);await sleep(4000);}
 await sleep(400);const after=await read();console.log(`~~ ${HOST} ${t.id} ${Date.now()-t0}ms | ${String(out).replace(/\s*\n\s*/g,' / ').slice(0,300)}${said.length?'\n   asked: '+said.join(' ¦ ').slice(0,300):''}${diff(before,after).split('\n').slice(0,9).join('\n').slice(0,700)}`);before=after;}
console.log('SWEEP '+HOST+' '+good+' ok; not: '+bad.join(','));
FILE=process.argv[3];await front();
// 信任演示加载项之类的提示，等它出来点掉，免得挡住下一个程序
await sleep(HOST==='wps'?15000:4000);await front();
console.log('PASSED '+HOST+' '+PASS.size+'/'+new Set(PLAN.map(p=>p[0])).size);
stop=true;await clicker;process.exit(0);
