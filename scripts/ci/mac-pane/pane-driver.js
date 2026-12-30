// 在侧栏网页里替人点按钮、填文字（试验用）。每一步都等东西出现，点的是真的页面元素。
(function(){
  var txt=function(e){return (e.textContent||'').replace(/\s+/g,' ').trim();};
  var vis=function(e){if(!e||!e.isConnected)return false;var r=e.getBoundingClientRect();return r.width>0&&r.height>0&&getComputedStyle(e).visibility!=='hidden';};
  var sleep=function(ms){return new Promise(function(r){setTimeout(r,ms);});};
  async function until(fn,ms){var end=Date.now()+ms;for(;;){var v=fn();if(v)return v;if(Date.now()>end)return null;await sleep(150);}}
  function hit(b){b.scrollIntoView({block:'center'});b.click();return true;}
  function button(names,scope){names=[].concat(names);return [].slice.call((scope||document).querySelectorAll('button')).find(function(b){return !b.disabled&&vis(b)&&names.indexOf(txt(b))>=0;});}
  var L={};
  L.press=async function(names,ms){var b=await until(function(){return button(names);},ms||6000);return b?hit(b):false;};
  // Word、PowerPoint：工具列表里每行左边是名字、右边是“执行”。
  L.tool=async function(label,run){var b=await until(function(){var name=[].slice.call(document.querySelectorAll('#tools li b')).find(function(x){return vis(x)&&txt(x)===label;});return name&&button(run,name.closest('li'));},10000);return b?hit(b):false;};
  // Excel：先在工具列表里点名字，再点“执行这个工具”。
  L.open=async function(label){var back=document.getElementById('qhBack');if(vis(back))hit(back);var b=await until(function(){var s=[].slice.call(document.querySelectorAll('#qhList .qh-open strong')).find(function(x){var t=txt(x);return vis(x)&&(t===label||t.indexOf(label+' ·')===0);});return s&&s.closest('button');},10000);if(!b)return false;hit(b);var go=await until(function(){var e=document.getElementById('qhExisting');return vis(e)&&!e.disabled&&e;},5000);return go?hit(go):false;};
  L.fill=function(id,value){var e=document.getElementById(id);if(!vis(e))return false;e.focus();e.value=value;e.dispatchEvent(new Event('input',{bubbles:true}));e.dispatchEvent(new Event('change',{bubbles:true}));return true;};
  L.confirm=async function(ms){var b=await until(function(){var e=document.getElementById('confirmYes');return vis(e)&&!e.disabled&&e;},ms||5000);if(!b)return '';var q=txt(document.getElementById('confirmText'));hit(b);return q||'(no text)';};
  L.idle=async function(ms){await sleep(400);await until(function(){return ![].slice.call(document.querySelectorAll('main button')).filter(vis).every(function(b){return b.disabled;});},ms||20000);return L.status();};
  L.status=function(){return ['status','qhStatus','confirmText'].map(function(id){var e=document.getElementById(id);return vis(e)&&txt(e)?id+': '+txt(e):'';}).filter(Boolean).join(' / ');};
  L.look=function(){var set=function(n,v){try{return Office.context.requirements.isSetSupported(n,v);}catch(e){return String(e.message);}};return {excel120:set('ExcelApi','1.20'),word13:set('WordApiDesktop','1.3'),url:location.pathname+location.search,lang:document.documentElement.lang,title:txt(document.querySelector('h1')),host:txt(document.getElementById('hostLine')),buttons:[].slice.call(document.querySelectorAll('button')).filter(vis).length,first:[].slice.call(document.querySelectorAll('#tools li b, #qhList .qh-open strong')).filter(vis).slice(0,8).map(txt)};};
  // 把一个工具从头做到尾：执行，凡是问“是否继续”都点确认，最后读出提示。
  L.go=async function(id,opts){var asked=[],box=function(){var e=document.getElementById('confirmBox');return e&&!e.hidden&&vis(document.getElementById('confirmYes'));};
    var free=function(){return [].slice.call(document.querySelectorAll('main button')).some(function(b){return !b.disabled;});};await until(free,20000);
    window.OfficeToolboxPane.go(id,opts||{});await sleep(250);
    for(var k=0;k<5;k++){await until(free,45000);if(!box())break;asked.push(txt(document.getElementById('confirmText')));document.getElementById('confirmYes').click();await sleep(300);}
    await until(free,45000);var s=document.getElementById('status');return JSON.stringify({asked:asked,busy:!free(),error:/error/.test(s.className),said:s.hidden?'':(s.textContent||'')});};
  // 快捷面板里“读取选区 → 填条件 → 预览 → 应用”的工具。
  L.quick=async function(id,o){o=o||{};var g=function(x){return document.getElementById('qh'+x);},busy=function(){return g('Capture').disabled;},idle=async function(){await sleep(250);await until(function(){return !busy();},30000);},said=[];
    window.QuickPanel.open(id);await sleep(200);if(!vis(g('Capture')))return JSON.stringify({error:true,said:'no capture button: '+(g('Status').textContent||'')});
    g('Capture').click();await idle();said.push(g('Range').textContent+' '+g('Status').textContent);
    if(o.column){g('Column').value=o.column;g('Column').dispatchEvent(new Event('change',{bubbles:true}));}
    if(o.value){g('Value').value=o.value;g('Value').dispatchEvent(new Event('change',{bubbles:true}));}
    if(o.options){g('Options').value=o.options;g('Options').dispatchEvent(new Event('input',{bubbles:true}));}
    if(o.pick){g('ValueSearch').value=o.pick;g('ValueSearch').dispatchEvent(new Event('input',{bubbles:true}));g('SelectMatches').click();}
    if(vis(g('Stats'))){said.push([].slice.call(g('Stats').querySelectorAll('button')).map(txt).join(' / '));return JSON.stringify({error:g('Status').className==='error',said:said.join(' | ')});}
    g('Preview').click();await idle();said.push(vis(g('Plan'))?g('Plan').textContent:g('Status').textContent);if(!vis(g('Apply')))return JSON.stringify({error:true,said:said.join(' | ')});
    g('Apply').click();await idle();said.push(g('Status').textContent);return JSON.stringify({error:g('Status').className==='error',said:said.join(' | ')});};
  // 工具在真的 Word 里报 InvalidArgument / GeneralException 时，一步一步试，看是哪一步、换哪种写法能行。每一步单独一个 Word.run。
  function why(e){var d=e.debugInfo||{};return e.message+(d.errorLocation?' @'+d.errorLocation:'')+(d.statement?' ['+String(d.statement).slice(0,160)+']':'');}
  async function steps(list){var out=[];for(var k=0;k<list.length;k++){try{var v=await Word.run(list[k][1]);out.push(list[k][0]+': ok'+(v===undefined?'':' '+v));}catch(e){out.push(list[k][0]+': '+why(e));}}return JSON.stringify({asked:[],error:out.some(function(x){return !/: ok/.test(x);}),said:out.join('\n')});}
  var table=function(c){return c.document.getSelection().parentTable;};
  L.probeTable=async function(){var set=function(where,what,v){return [where+' '+what+'='+v,async function(c){table(c).getBorder(where)[what]=v;await c.sync();}];};
    return steps([['read',async function(c){var t=table(c),b=t.getBorder('Top');t.load('rowCount,headerRowCount,styleBuiltIn,verticalAlignment');b.load('type,width,color');await c.sync();return t.rowCount+' rows, header '+t.headerRowCount+', '+t.styleBuiltIn+', '+t.verticalAlignment+', border '+b.type+' '+b.width+' '+b.color;}],
      set('Top','width',0.5),set('Top','color','#000000'),set('Top','type','Single'),set('Top','width',0.5),set('Top','width',1),set('Top','color','#000000'),set('InsideHorizontal','type','Single'),set('InsideHorizontal','width',0.5),set('InsideHorizontal','color','#000000'),set('InsideVertical','type','Single'),
      ['one batch type+width+color',async function(c){var b=table(c).getBorder('Left');b.type='Single';b.width=0.5;b.color='#000000';await c.sync();}],
      ['one batch type+color',async function(c){var b=table(c).getBorder('Right');b.type='Single';b.color='#000000';await c.sync();}],
      ['headerRowCount',async function(c){table(c).headerRowCount=1;await c.sync();}],['row shading',async function(c){table(c).rows.getFirst().shadingColor='#DDEBF7';await c.sync();}],['row bold',async function(c){table(c).rows.getFirst().font.bold=true;await c.sync();}],
      ['verticalAlignment',async function(c){table(c).verticalAlignment='Center';await c.sync();}],['autoFitWindow',async function(c){table(c).autoFitWindow();await c.sync();}],
      ['read again',async function(c){var t=table(c),b=['Top','Left','Right','InsideHorizontal','InsideVertical'].map(function(k){var x=t.getBorder(k);x.load('type,width,color');return x;});t.load('headerRowCount,verticalAlignment');await c.sync();return 'header '+t.headerRowCount+' '+t.verticalAlignment+' '+b.map(function(x){return x.type+' '+x.width+' '+x.color;}).join(' / ');}]]);};
  L.probeBreak=async function(kind){var kinds={
      'paragraph after':function(c,t){t.getParagraphBefore().insertBreak('SectionNext','After');},
      'content after':function(c,t){t.getParagraphBefore().getRange('Content').insertBreak('SectionNext','After');},
      'end after':function(c,t){t.getParagraphBefore().getRange('End').insertBreak('SectionNext','After');},
      'new paragraph before':function(c,t){t.insertParagraphBefore('').insertBreak('SectionNext','Before');},
      'table range before':function(c,t){t.getRange().insertBreak('SectionNext','Before');},
      'first cell before':function(c,t){t.getCell(0,0).body.paragraphs.getFirst().insertBreak('SectionNext','Before');},
      'paragraph below before':function(c,t){t.getParagraphAfter().insertBreak('SectionNext','Before');}};
    return steps([[kind,async function(c){kinds[kind](c,table(c));await c.sync();}],['around',async function(c){var t=c.document.body.tables.getFirst(),a=t.getParagraphBeforeOrNullObject(),b=t.getParagraphAfterOrNullObject();c.document.sections.load('items');c.document.body.tables.load('items');a.load('text');b.load('text');await c.sync();return c.document.sections.items.length+' sections, '+c.document.body.tables.items.length+' tables, before "'+(a.isNullObject?'(none)':a.text)+'", after "'+(b.isNullObject?'(none)':b.text)+'"';}]]);};
  // 表格中间的线：getBorder('InsideHorizontal') 设线型在真 Word 里报 InvalidArgument，逐个试别的写法；做完用 Word 自己的对象模型看六条线。
  L.probeLines=async function(kind){var put=function(b){b.type='Single';b.width=0.5;b.color='#000000';},each=async function(c,what,where){var t=table(c);t.rows.load('items/cellCount');await c.sync();t.rows.items.forEach(function(r,i){if(what==='row')where.forEach(function(k){put(r.getBorder(k));});else for(var j=0;j<r.cellCount;j++)where.forEach(function(k){put(t.getCell(i,j).getBorder(k));});});await c.sync();};
    var kinds={
      'table Inside':async function(c){put(table(c).getBorder('Inside'));await c.sync();},
      'table All':async function(c){put(table(c).getBorder('All'));await c.sync();},
      'width then type':async function(c){var b=table(c).getBorder('InsideHorizontal');b.width=0.5;await c.sync();b.type='Single';await c.sync();},
      'type after outside lines':async function(c){var t=table(c);['Top','Bottom','Left','Right'].forEach(function(k){put(t.getBorder(k));});await c.sync();put(t.getBorder('InsideHorizontal'));put(t.getBorder('InsideVertical'));await c.sync();},
      'row Bottom + InsideVertical':function(c){return each(c,'row',['Bottom','InsideVertical']);},
      'row All':function(c){return each(c,'row',['All']);},
      'cell four sides':function(c){return each(c,'cell',['Top','Left','Bottom','Right']);},
      'range borders':async function(c){var b=table(c).getRange().borders;b.load('items');await c.sync();b.items.forEach(function(x){x.lineStyle='Single';});await c.sync();return b.items.length+' borders';},
      'applyStyleDirectFormatting':async function(c){table(c).applyStyleDirectFormatting('Table Grid');await c.sync();}};
    return steps([[kind,kinds[kind]],['read',async function(c){var t=table(c),b=['Top','Left','Bottom','Right','InsideHorizontal','InsideVertical'].map(function(k){var x=t.getBorder(k);x.load('type,width');return x;}),x=t.getRange().getOoxml();await c.sync();var g=/<w:tblBorders>[\s\S]*?<\/w:tblBorders>/.exec(x.value.slice(x.value.indexOf('<w:body>')));return b.map(function(v){return v.type+' '+v.width;}).join(' / ')+' | '+(x.value.match(/<w:tcBorders>/g)||[]).length+' tcBorders | '+(g?g[0].replace(/<\/?w:/g,'<').slice(0,300):'no tblBorders');}]]);};
  window.__lab=L;return 'ready';
})()
