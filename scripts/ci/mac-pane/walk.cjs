// 侧栏在 WebKit（Mac 版 Office 侧栏用的内核）里走一遍：三种语言 × 三个程序，每个工具都执行一次。
const pw=require('playwright'),fs=require('fs'),path=require('path');
const engine=process.argv[2]||'webkit',out=process.argv[3]||'/tmp/shots',sim=fs.readFileSync(path.join(__dirname,'office-sim.js'),'utf8'),driver=fs.readFileSync(path.join(__dirname,'pane-driver.js'),'utf8');fs.mkdirSync(out,{recursive:true});
const LOC={zh:'zh-CN',ja:'ja-JP',en:'en-US'},CJK=/[぀-ヿ一-鿿]/;
(async()=>{const b=await pw[engine].launch();let total=0,bad=0;const win=[];console.log(engine,b.version());
 await Promise.all(Object.keys(LOC).map(async lang=>{for(const host of ['Word','Excel','PowerPoint']){
  const c=await b.newContext({locale:LOC[lang],viewport:{width:350,height:900},ignoreHTTPSErrors:true}),p=await c.newPage(),errs=[];let id='open';
  p.on('pageerror',e=>errs.push(id+': '+e.message));p.on('dialog',d=>{errs.push(id+': dialog '+d.message());d.dismiss();});
  await p.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',body:''}));await p.addInitScript(sim);
  await p.goto('http://127.0.0.1:39127/office/taskpane.html?lang='+lang+'&simhost='+host);await p.waitForTimeout(2500);
  for(const s of ['跳过引导','ガイドをスキップ','Skip the guide']){const k=p.locator('button',{hasText:s});if(await k.count())await k.first().click().catch(()=>{});}
  await p.evaluate(driver);const look=await p.evaluate(()=>JSON.stringify(__lab.look()));
  await p.screenshot({path:path.join(out,engine+'-'+lang+'-'+host+'.jpg'),type:'jpeg',quality:60});
  const ids=await p.evaluate(h=>OfficeAddinTools.list(h).filter(x=>x.id!=='openPane').map(x=>x.id),host.toLowerCase());const rows=[];
  for(id of ids){total++;const raw=await Promise.race([p.evaluate(i=>__lab.go(i,{find:'设备',replace:'机床',text:'一、概要\n内容\n二、做法\n内容'}),id).catch(e=>JSON.stringify({error:true,said:'THROW '+e.message.slice(0,200)})),new Promise(r=>setTimeout(()=>r('{"error":true,"said":"TIMEOUT"}'),25000))]);const v=JSON.parse(raw);
   const words=[...(v.asked||[]),v.said].join(' ¦ ');const js=/THROW|TIMEOUT|undefined is not|対応していません|is not a function|Can.t find|Cannot read|null is not|不支持这个功能|does not support/.test(words);const pc=/Ctrl|Microsoft Print to PDF|XPS|Start\.cmd|Windows/.test(words);if(js||v.busy)bad++;if(pc)win.push(lang+' '+host+' '+id+': '+words.replace(/\s+/g,' ').slice(0,200));
   rows.push([js||v.busy?'✗':'·',lang,host,id,words.replace(/\s+/g,' ').slice(0,260)].join('\t'));}
  bad+=errs.length;console.log([`== ${lang} ${host} ${look.slice(0,300)}`,...rows,...errs.map(e=>'✗ page error '+e.slice(0,300))].join('\n'));
  await p.screenshot({path:path.join(out,engine+'-'+lang+'-'+host+'-end.jpg'),type:'jpeg',quality:60});const pcText=await p.evaluate(()=>{const o=[],w=document.createTreeWalker(document.body,4);let n;while(n=w.nextNode())if(!/SCRIPT|STYLE/.test(n.parentNode.tagName)&&/Ctrl|Windows|Start\.cmd|XPS/.test(n.nodeValue))o.push(n.nodeValue.trim().slice(0,160));return [...new Set(o)];});pcText.forEach(x=>win.push(lang+' '+host+' text: '+x));await c.close();}}));
 await b.close();console.log('== Windows words on a Mac: '+win.length+'\n'+win.join('\n'));console.log(`tools run: ${total}, problems: ${bad}`);})();
