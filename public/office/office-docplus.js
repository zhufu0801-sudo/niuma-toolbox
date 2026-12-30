// 办公工具箱 · Microsoft Word 版“文档整理”（Office.js）。和 WPS 版同名同规则。
// Office.js 读不到页码、浮动图片和制表位，相关部分改用段落 OOXML 处理，或在结果里说明需要手动完成的步骤。
// 需要确认的工具先返回 {confirm:'提示'}，用户确认后带 options.confirmed=true 再执行。2026-12-28 在 Windows 版 Microsoft 365 里逐个点过（见 docs/验收记录-0.17.0.md），Mac 版和旧版 Office 没试。
(function(root){
  'use strict';
  var CJK='\\u3040-\\u30ff\\u3400-\\u9fff\\uf900-\\ufaff',MM=2.83465;
  function need(c,m){if(!c)throw Error(m);}
  function bare(t){return String(t||'').replace(/[\r\n\x07\x0b\x0c\s　 ​]/g,'');}
  function paras(context,all){var ps=(all?context.document.body:context.document.getSelection()).paragraphs;ps.load('items/text,items/tableNestingLevel,items/style');return ps;}
  async function scope(context,o,what){var sel=context.document.getSelection();sel.load('text');await context.sync();if(bare(sel.text))return {all:false};if(!o.confirmed)return {confirm:'没有选中文字。要对整篇文档执行“'+what+'”吗？'};return {all:true};}
  function heading(p){return /^(Heading|标题|見出し)/i.test(String(p.style||''));}
  // OOXML 段落属性修改：只替换确实需要改的段落。取出来的 OOXML 还带着整套样式表，只看、只改正文那一部分，
  // 不然每一段都会因为样式表里的同名设置被当成“改过”。fn(正文, 样式表)。
  var BODY=/<w:body>[\s\S]*<\/w:body>/;
  function inBody(x,fn){return String(x).replace(BODY,function(b){return fn(b,String(x).replace(BODY,''));});}
  async function editPpr(context,list,fn){var ox=list.map(function(p){return p.getOoxml();});await context.sync();var n=0;
    ox.forEach(function(x,i){var out=inBody(x.value,fn);if(out!==x.value){list[i].insertOoxml(out,'Replace');n++;}});if(n)await context.sync();return n;}
  // Word 的搜索不分全角半角（找“,”会连“，”一起找到），所以只留下字面完全一样的。
  function exact(found,text){return found.items.filter(function(r){return r.text===undefined||r.text===text;});}

  // ---------- 删除空白页：Word 版看不到页码，只处理确定会造成空白页的三种情况 ----------
  async function deleteBlankPages(api,o){return api.Word.run(async function(context){
    var ps=context.document.body.paragraphs;ps.load('items/text,items/tableNestingLevel');await context.sync();var items=ps.items,n=items.length;need(n,'文档是空的。');
    var ox=items.map(function(p){return p.getOoxml();});await context.sync();
    function kind(i){var t=items[i].text,x=ox[i].value;if(items[i].tableNestingLevel>0||bare(t))return 'content';if(/<w:(drawing|pict|object)\b/.test(x))return 'content';if(/<w:pPr>(?:(?!<\/w:pPr>)[\s\S])*<w:sectPr\b/.test(x))return 'section';if(/<w:br\b[^>]*w:type="page"/.test(x))return 'break';return 'empty';}
    var k=items.map(function(_,i){return kind(i);}),del=[],shrink=false,lastContent=-1;for(var i=0;i<n;i++)if(k[i]==='content')lastContent=i;
    for(i=lastContent+1;i<n-1;i++)if(k[i]!=='section')del.push(i);                                   // 文末多余的空段落、分页符
    for(i=0;i<=lastContent;i++)if(k[i]==='break'){var j=i+1;while(j<=lastContent&&k[j]==='empty')j++;if(j<=lastContent&&k[j]==='break')for(var x=i;x<j;x++)if(del.indexOf(x)<0)del.push(x);} // 连续两个分页符之间
    if(n>1&&k[n-1]!=='content'&&items[n-2].tableNestingLevel>0)shrink=true;                        // 表格后面那一页
    if(!del.length&&!shrink)return '没有找到可以自动删除的空白页原因（文末空段落、连续分页符、表格后的空段落）。Word 版读不到页码，其他空白页请打开“显示编辑标记”手动检查。';
    if(!o.confirmed)return {confirm:'将删除 '+del.length+' 个造成空白页的空段落或分页符'+(shrink?'，并把表格后面的空段落缩到最小':'')+'。可以按 Ctrl+Z 撤销。是否执行？'};
    del.sort(function(a,b){return b-a;}).forEach(function(i){items[i].delete();});
    if(shrink){var last=items[n-1];last.font.size=1;last.lineSpacing=1;last.spaceAfter=0;last.spaceBefore=0;}
    await context.sync();return '已删除 '+del.length+' 处空段落或分页符'+(shrink?'，并缩小了表格后面的空段落':'')+'。Word 版读不到页码，请翻一遍确认。';});}

  // ---------- 公文格式 / 日文商务文书格式 ----------
  async function margins(context,m){try{var secs=context.document.sections;secs.load('items');await context.sync();secs.items.forEach(function(s){var ps=s.pageSetup;ps.topMargin=m[0]*MM;ps.bottomMargin=m[1]*MM;ps.leftMargin=m[2]*MM;ps.rightMargin=m[3]*MM;});await context.sync();return true;}catch(e){return false;}}
  function titleIndex(items){for(var i=0;i<Math.min(items.length,6);i++){var t=items[i].text.trim();if(!bare(t))continue;return t.length<=40&&!/[。．.；;，,]$/.test(t)?i:-1;}return -1;}
  function setP(p,font,size,bold,align,indent,line){p.font.name=font;p.font.size=size;p.font.bold=!!bold;p.alignment=align;p.firstLineIndent=indent;p.lineSpacing=line;p.spaceBefore=0;p.spaceAfter=0;}
  function format(cn){return function(api,o){return api.Word.run(async function(context){
    if(!o.confirmed)return {confirm:cn?'将按国家标准 GB/T 9704-2012 排版整篇文档：页边距上 37 / 下 35 / 左 28 / 右 26 毫米，正文三号仿宋、每页 22 行，标题和各级小标题换成规定字体。Word 版不会自动加页码。可以按 Ctrl+Z 撤销。是否执行？':'将按日文商务文书的常用格式排版整篇文档：页边距上 35 / 下 30 / 左右 30 毫米，正文明朝体 10.5 磅，标题居中，“記”居中、“以上”靠右。Word 版不会自动加页码。可以按 Ctrl+Z 撤销。是否执行？'};
    var ps=paras(context,true);await context.sync();var items=ps.items,ti=titleIndex(items),n={title:0,head:0,body:0};
    items.forEach(function(p,i){var t=p.text.trim();if(p.tableNestingLevel>0||!bare(t))return;
      if(cn){if(i===ti){setP(p,'方正小标宋简体',22,false,'Centered',0,28.95);n.title++;}else if(/^[一二三四五六七八九十]+、/.test(t)){setP(p,'黑体',16,false,'Justified',32,28.95);n.head++;}else if(/^[（(][一二三四五六七八九十]+[）)]/.test(t)){setP(p,'楷体',16,false,'Justified',32,28.95);n.head++;}else if(/^\d{1,2}[\.．]/.test(t)){setP(p,'仿宋',16,true,'Justified',32,28.95);n.head++;}else{setP(p,'仿宋',16,false,'Justified',32,28.95);n.body++;}}
      else{if(i===ti){setP(p,'游ゴシック',14,true,'Centered',0,18);n.title++;}else if(t==='記'||t==='记'){setP(p,'游明朝',10.5,false,'Centered',0,18);n.body++;}else if(t==='以上'||(i<6&&/^(令和|平成|昭和|\d{4}|[０-９]{4})[^。]{0,14}年[^。]{0,6}月[^。]{0,6}日$/.test(t))){setP(p,'游明朝',10.5,false,'Right',0,18);n.body++;}else if(/^(第[0-9０-９一二三四五六七八九十]+[章条節]|[0-9０-９]{1,2}[\.．、]|[（(][0-9０-９]{1,2}[）)])/.test(t)&&t.length<=40){setP(p,'游ゴシック',10.5,true,'Left',0,18);n.head++;}else{setP(p,'游明朝',10.5,false,'Justified',10.5,18);n.body++;}}});
    await context.sync();var m=await margins(context,cn?[37,35,28,26]:[35,30,30,30]);
    return '已排版：标题 '+n.title+' 个、小标题 '+n.head+' 个、正文 '+n.body+' 段。'+(m?'页边距已设置。':'这个 Word 版本不能用加载项改页边距，请在“布局 → 页边距 → 自定义页边距”里设为 '+(cn?'上 3.7、下 3.5、左 2.8、右 2.6 厘米':'上 3.5、下 3、左右 3 厘米')+'。')+(cn?'没有安装“方正小标宋简体”时，标题会用替代字体显示。':'')+'页码请用“插入 → 页码”添加。';});};}

  // ---------- 段落乱跳页、数字英文不断行、图片只显示一条（段落属性） ----------
  async function pprTool(api,o,what,test,fix,ok,none){return api.Word.run(async function(context){var sc=await scope(context,o,what);if(sc.confirm)return sc;
    var ps=paras(context,sc.all);await context.sync();need(ps.items.length<=2000,'一次最多处理 2000 段，请分段选择。');var list=ps.items.filter(function(p){return test(p);});
    var n=await editPpr(context,list,fix);return n?ok(n):none;});}
  function fixPageJump(api,o){return pprTool(api,o,'修复段落乱跳页',function(p){return !heading(p);},function(x){return x.replace(/<w:(pageBreakBefore|keepNext|keepLines)\b(?![^>]*w:val="(0|false)")[^>]*\/>/g,'');},function(n){return '已清除 '+n+' 个正文段落里的“段前分页 / 与下段同页 / 段中不分页”设置。标题的设置保留。';},'没有发现会造成跳页的段落设置。如果还跳页，请打开“显示编辑标记”看看是不是有分页符。');}
  // wordWrap 的 val="0" 是“允许西文在单词中间换行”（ECMA-376 17.3.1.45），去掉它才是不断行。样式里也开着的话，要在段落上明确写成不允许。
  var WRAP_ON=/<w:wordWrap w:val="(?:0|false|off)"\s*\/>/g,WRAP_PREV=/^(?:<w:(?:pStyle|keepNext|keepLines|pageBreakBefore|framePr|widowControl|suppressLineNumbers|shd|suppressAutoHyphens|kinsoku)\b[^>]*\/>|<w:(numPr|pBdr|tabs)\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/w:\1>))*/;
  function wholeWords(b,styles){if(b.search(WRAP_ON)>=0)return b.replace(WRAP_ON,'<w:wordWrap w:val="1"/>');if(styles.search(WRAP_ON)<0||/<w:wordWrap\b/.test(b))return b;
    return b.replace(/<w:p((?:\s[^>]*[^\/>])?)>(?:<w:pPr>([\s\S]*?)<\/w:pPr>)?/g,function(m,a,pr){pr=pr||'';var head=WRAP_PREV.exec(pr)[0];return '<w:p'+a+'><w:pPr>'+head+'<w:wordWrap w:val="1"/>'+pr.slice(head.length)+'</w:pPr>';});}
  function noBreakLatin(api,o){return pprTool(api,o,'数字、英文不断行',function(){return true;},wholeWords,function(n){return '已关闭 '+n+' 个段落的“允许西文在单词中间换行”。';},'所选段落已经不会在单词中间换行，没有修改。');}
  function pictureFix(api,o){return pprTool(api,o,'修复图片显示',function(){return true;},function(x){if(!/<w:drawing\b/.test(x))return x;return x.replace(/(<w:spacing\b[^>]*?)w:lineRule="(exact|atLeast)"([^>]*?)\/>/g,function(m,a,b,c){return (a+'w:lineRule="auto"'+c).replace(/w:line="\d+"/,'w:line="240"')+'/>';});},function(n){return '已把 '+n+' 个图片段落的固定行距改成单倍行距（不再只显示一条）。浮动图片请右键 →“环绕方式 → 嵌入型”，Word 版加载项不能直接修改。';},'没有需要修复的图片段落。浮动图片请右键 →“环绕方式 → 嵌入型”。');}

  // ---------- 选中内容改横向（Word 加载项不能插入分节并改方向） ----------
  // 前后各插一个“下一页”分节符，再把中间那一节改横向（要 Word 的桌面接口 1.3；没有就给手动步骤）。选区在表格里时，以整张表为单位。
  var BY_HAND='Word 版加载项不能自动改页面方向。请在所选内容前后各插入“布局 → 分隔符 → 下一页”，再把中间这一节设为“布局 → 纸张方向 → 横向”。';
  function canPageSetup(api){try{return api.Office.context.requirements.isSetSupported('WordApiDesktop','1.3');}catch(e){return false;}}
  function landscapePages(api,o){if(!canPageSetup(api))return Promise.reject(Error(BY_HAND));return api.Word.run(async function(context){
    var doc=context.document,sel=doc.getSelection(),own=sel.parentTableOrNullObject,ps=sel.paragraphs;sel.load('text');own.load('isNullObject,nestingLevel');ps.load('items/tableNestingLevel');doc.sections.load('items');await context.sync();
    need(bare(sel.text)||!own.isNullObject,'请先选中要横向显示的内容（例如一张宽表格）。');
    var first=ps.items[0],last=ps.items[ps.items.length-1],ta=null,tb=null;if(!own.isNullObject){need(own.nestingLevel<=1,BY_HAND);ta=tb=own;}else{if(first.tableNestingLevel)ta=first.parentTable;if(last.tableNestingLevel)tb=last.parentTable;}
    var from=ta?ta.getRange():first.getRange(),to=tb?tb.getRange():last.getRange(),all=from.expandTo(to),before=ta?ta.getParagraphBeforeOrNullObject():first.getPreviousOrNullObject(),after=tb?tb.getParagraphAfterOrNullObject():last.getNextOrNullObject();
    before.load('isNullObject,text');after.load('isNullObject,text');var secs=doc.sections.items,where=secs.map(function(s){return s.body.getRange().compareLocationWith(all);});await context.sync();
    var at=where.findIndex(function(w){return /^(Contains|ContainsStart|ContainsEnd|Equal)$/.test(w.value);});need(at>=0,'所选内容跨了两节以上，请只选一节里的内容。');
    var whole=where[at].value==='Equal',setup=secs[at].pageSetup;setup.load('orientation');await context.sync();
    if(whole){var land=setup.orientation==='Landscape';setup.orientation=land?'Portrait':'Landscape';await context.sync();return land?'这一节原来是横向，已改回纵向。':'所选内容已单独成节，已改为横向。';}
    need(setup.orientation!=='Landscape','这一节已经是横向，没有修改。');
    if(!o.confirmed)return {confirm:'将在所选内容前后各插入一个“下一页”分节符，并把这部分改成横向，前后页面保持纵向。是否执行？'};
    var n=0;if(!after.isNullObject){if(tb)after.insertBreak('SectionNext','Before');else last.insertBreak('SectionNext','After');n++;}
    // 真的 Word 里，紧贴表格上面的那一段后面不能插分节符（GeneralException），要插在表格前面。
    if(!before.isNullObject){if(ta)from.insertBreak('SectionNext','Before');else first.insertBreak('SectionNext','Before');n++;}
    await context.sync();doc.sections.load('items');await context.sync();doc.sections.items[at+(before.isNullObject?0:1)].pageSetup.orientation='Landscape';await context.sync();
    return '已把所选内容放进单独的一节并改为横向（插入了 '+n+' 个分节符）。页眉页脚沿用前一节；需要不同的页眉时，在页眉里取消“同前节”。';});}

  // ---------- 表格一键美化 ----------
  function tableBeautify(api,o){return api.Word.run(async function(context){var sel=context.document.getSelection(),t=sel.tables,own=sel.parentTableOrNullObject;t.load('items');if(own)own.load('isNullObject,rowCount,values');await context.sync();
    // 真的 Word 里，光标或选区在单元格里时 tables 是空的（它只列出整张被选中的表），所在的表要另外问。
    var list=t.items.length?t.items:own&&!own.isNullObject?[own]:[];
    if(!list.length){var all=context.document.body.tables;all.load('items');await context.sync();need(all.items.length,'没有表格。请把光标放进表格里再执行。');if(!o.confirmed)return {confirm:'光标不在表格里。要美化整篇文档的 '+all.items.length+' 张表格吗？'};list=all.items;}
    var W=root.WorkbenchSettings,saved=W&&W.snapshot(),conf=saved&&saved.settings&&saved.settings.table||{},bg=/^#[0-9a-f]{6}$/i.test(conf.headerBackground||'')?conf.headerBackground:'#DDEBF7'; // 侧栏自己的设置里没有表格配色，不能直接读下一层
    // 真的 Word 里，原来没有线的边框要先写粗细、再写线型；先写线型就报 InvalidArgument，后面的步骤也都不做了。
    var SIDES=['Top','Bottom','Left','Right','InsideHorizontal','InsideVertical'],partly=0;
    async function lines(tb,sides){var bs=sides.map(function(s){return tb.getBorder(s);});bs.forEach(function(b){b.width=0.5;});await context.sync();bs.forEach(function(b){b.type='Single';b.color='#000000';});await context.sync();}
    for(var i=0;i<list.length;i++){var tb=list[i],rows=tb.values||[],sides=SIDES.filter(function(s){return !(s==='InsideHorizontal'&&tb.rowCount===1)&&!(s==='InsideVertical'&&rows.length&&rows.every(function(r){return r.length===1;}));}),left=0; // 只有一行或一列的表没有中间的线
      try{await lines(tb,sides);}catch(e){for(var k=0;k<sides.length;k++){try{await lines(tb,[sides[k]]);}catch(e2){left++;}}} // 一起画不上就一条一条来
      if(left)partly++;}
    list.forEach(function(tb){tb.headerRowCount=1;var head=tb.rows.getFirst();head.shadingColor=bg;head.font.bold=true;try{tb.verticalAlignment='Center';}catch(e){}try{tb.autoFitWindow();}catch(e){}});
    await context.sync();return '已美化 '+list.length+' 张表格：全框线、表头加粗加底色并在每页重复、内容上下居中、宽度适应页面。'+(partly?'其中 '+partly+' 张有些框线没画上，请选中表格再点“边框 → 所有框线”。':'')+'之后插图不撑宽请在“表格属性 → 选项”里取消“自动重调尺寸以适应内容”。';});}

  // ---------- 加粗行内标题 ----------
  var HEAD=/^(\s*(?:\d{1,2}[、．.]|[一二三四五六七八九十]{1,3}[、．.]|[（(][一二三四五六七八九十\d]{1,3}[）)]|[①-⑳]|第[一二三四五六七八九十\d]{1,3}[条章节点项][、\s]?)\s*[^：:。\r\n]{1,30}?[：:])/;
  function boldInlineHeads(api,o){return api.Word.run(async function(context){var sc=await scope(context,o,'加粗行内标题');if(sc.confirm)return sc;var ps=paras(context,sc.all);await context.sync();
    var hits=[];ps.items.forEach(function(p){var m=HEAD.exec(p.text);if(m&&m[1].length<bare(p.text).length)hits.push({p:p,s:m[1].trim()});});if(!hits.length)return '没有找到“1、标题：”这类开头带冒号的行内标题。';
    var rs=hits.map(function(h){var r=h.p.search(h.s,{matchCase:true});r.load('items/text');return r;});await context.sync();var n=0;rs.forEach(function(r,i){var hit=exact(r,hits[i].s)[0];if(hit){hit.font.bold=true;n++;}});await context.sync();return '已加粗 '+n+' 处行内标题（到冒号为止，后面的正文不变）。';});}

  // ---------- 选项 ABCD 对齐（用 OOXML 写制表位） ----------
  var OPT=/^\s*A\s*[\.．、:：]\s*(.+?)\s*B\s*[\.．、:：]\s*(.+?)\s*C\s*[\.．、:：]\s*(.+?)\s*(?:D\s*[\.．、:：]\s*(.+?)\s*)?$/;
  function esc(s){return String(s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
  function width(s){var n=0;for(var i=0;i<s.length;i++)n+=/[\u0000-ÿ]/.test(s[i])?0.5:1;return n;}
  // 拿这一段自己的 OOXML 来改：段落设置和第一个字的字体、字号都留着，只换制表位和文字。
  var TABS_PREV=/^(?:<w:(?:pStyle|keepNext|keepLines|pageBreakBefore|framePr|widowControl|suppressLineNumbers|shd)\b[^>]*\/>|<w:(numPr|pBdr)\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/w:\1>))*/;
  function optionXml(x,opts,tw){var max=Math.max.apply(null,opts.map(width)),cols=max<=6?opts.length:2,tabs='',runs='';for(var k=1;k<cols;k++)tabs+='<w:tab w:val="left" w:pos="'+Math.round(tw*k/cols)+'"/>';
    return inBody(x,function(b){return b.replace(/<w:p((?:\s[^>]*[^\/>])?)>([\s\S]*?)<\/w:p>/,function(m,a,inner){var pm=/^<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(inner),pr=(pm?pm[1]:'').replace(/<w:tabs>[\s\S]*?<\/w:tabs>/,''),head=TABS_PREV.exec(pr)[0],look=/<w:r(?:\s[^>]*)?>(<w:rPr>[\s\S]*?<\/w:rPr>)/.exec(inner.slice(pm?pm[0].length:0)),r=look?look[1]:'';
      opts.forEach(function(x,i){if(i)runs+='<w:r>'+r+(i%cols===0?'<w:br/>':'<w:tab/>')+'</w:r>';runs+='<w:r>'+r+'<w:t xml:space="preserve">'+esc('ABCD'[i]+'. '+x.trim())+'</w:t></w:r>';});
      return '<w:p'+a+'><w:pPr>'+head+'<w:tabs>'+tabs+'</w:tabs>'+pr.slice(head.length)+'</w:pPr>'+runs+'</w:p>';});});}
  function alignOptions(api,o){return api.Word.run(async function(context){var sc=await scope(context,o,'对齐选择题选项');if(sc.confirm)return sc;var ps=paras(context,sc.all);await context.sync();
    var found=[];ps.items.forEach(function(p){var t=p.text,m=OPT.exec(t);if(m&&t.indexOf('\t')<0)found.push({p:p,opts:[m[1],m[2],m[3]].concat(m[4]?[m[4]]:[])});});if(!found.length)return '没有找到“A.… B.… C.… D.…”写在同一行的选项。';
    if(!sc.all&&!o.confirmed)return {confirm:'找到 '+found.length+' 组选项，将用制表位对齐（短选项一行四个，长选项一行两个）。选项里的局部格式会被去掉。是否执行？'};
    found.forEach(function(f){f.x=f.p.getOoxml();});await context.sync();found.forEach(function(f){f.p.insertOoxml(optionXml(f.x.value,f.opts,9000),'Replace');});await context.sync();return '已对齐 '+found.length+' 组选项。';});}

  // ---------- 去水印（页眉 OOXML） ----------
  function removeWatermark(api){return api.Word.run(async function(context){var secs=context.document.sections;secs.load('items');await context.sync();var hs=[];
    secs.items.forEach(function(s){['Primary','FirstPage','EvenPages'].forEach(function(k){var h=s.getHeader(k);hs.push({h:h,x:h.getOoxml()});});});await context.sync();var n=0;
    hs.forEach(function(e){var x=e.x.value,c=0,out=x.replace(/<w:r\b(?:(?!<\/w:r>)[\s\S])*?(?:PowerPlusWaterMarkObject|WordPictureWatermark|[Ww]ater[Mm]ark|水印)(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g,function(){c++;return '';});if(c){e.h.insertOoxml(out,'Replace');n+=c;}});
    if(!n)return '没有找到水印。请用“设计 → 水印 → 删除水印”，或双击页眉后点选水印删除。';await context.sync();return '已删除 '+n+' 个水印。';});}

  // ---------- 中英文之间加 / 去空格 ----------
  function cjkSpace(add){return function(api){return api.Word.run(async function(context){var sel=context.document.getSelection();sel.load('text');await context.sync();need(bare(sel.text),'请先选中要处理的文字（全文可按 Ctrl+A）。');
    var pats=add?['[一-龥ぁ-ヿ][A-Za-z0-9]','[A-Za-z0-9%][一-龥ぁ-ヿ]']:['[一-龥ぁ-ヿ][ 　][A-Za-z0-9]','[A-Za-z0-9%][ 　][一-龥ぁ-ヿ]'];
    var rs=pats.map(function(p){var r=sel.search(p,{matchWildcards:true});r.load('items/text');return r;});await context.sync();var hits=[];rs.forEach(function(r){hits=hits.concat(r.items);});
    if(!hits.length)return add?'所选文字里中文和英文、数字之间已经有空格（或没有中英文相邻的地方）。':'所选文字里中文和英文、数字之间没有空格。';need(hits.length<=2000,'要改的地方超过 2000 处，请分段选择。');
    // 只在两个字中间插入或删掉空格，不重写文字：“其中3台”的“中3”和“3台”是两处重叠的结果，重写会把 3 写成两个；也不会丢掉原来的字体、加粗。
    var spots=hits.map(function(r){var x=r.search(add?r.text[0]:r.text[1],{matchCase:true});x.load('items');return x;});await context.sync();
    spots.forEach(function(x){if(!x.items[0])return;if(add)x.items[0].insertText(' ','End');else x.items[0].delete();});await context.sync();
    return add?'已在 '+hits.length+' 处中文和英文、数字之间加了空格。':'已去掉 '+hits.length+' 处中文和英文、数字之间的空格。';});};}

  // Word 转 PPT：按标题层级整理大纲，交给本机“PPT 版式工作室”生成并打开（装了 WPS 用 WPS 演示，否则用默认程序）。
  function styleLevel(style){var m=String(style||'').match(/^(?:Heading|标题|見出し)\s*([1-9])$/i);return m?Number(m[1]):10;}
  function wordToPpt(api,o){o=o||{};return api.Word.run(async function(context){var ps=context.document.body.paragraphs;ps.load('items/text,items/outlineLevel,items/style,items/tableNestingLevel');await context.sync();
    need(ps.items.length<=3000,'文档超过 3000 段：请先把要做成 PPT 的部分复制到新文档再执行。');
    var list=ps.items.filter(function(p){return !p.tableNestingLevel;}).map(function(p){var lv=Number(p.outlineLevel);if(!(lv>=1&&lv<=9))lv=styleLevel(p.style);return {text:p.text,level:lv,style:p.style};});
    var name='';try{var props=context.document.properties;props.load('title');await context.sync();name=String(props.title||'');}catch(ignore){}
    var D=root.OfficeDocOutline,out=D.build(list,{name:name});
    if(!o.confirmed)return {confirm:D.summary(out)+'\n\n将生成新的 PPT 并打开（标题：'+root.OfficeDocOutline.mine(out.title)+'），原文档不变。是否继续？'};
    var theme=root.OfficeI18n&&root.OfficeI18n.lang&&root.OfficeI18n.lang()==='ja'?'wa':'midnight';
    try{root.localStorage.setItem('officeToolbox.studio.draft',JSON.stringify({title:out.title,subtitle:out.subtitle,outline:out.outline,theme:theme,at:Date.now()}));}catch(ignore){}
    var session=await (await root.fetch('/api/session')).json();
    var r=await root.fetch('/api/studio/open',{method:'POST',headers:{'Content-Type':'application/json','X-Coach-Token':session.token},body:JSON.stringify({title:out.title,subtitle:out.subtitle,outline:out.outline,theme:theme})}),data=await r.json().catch(function(){return {};});
    if(!r.ok)throw Error(data.error||'生成失败，请重试。');
    return '已生成 '+data.pages+' 页 PPT 并打开。\n想换样式或改内容：打开“PPT 版式工作室”，大纲已经填好。';});}
  var tools={wordToPpt:wordToPpt,deleteBlankPages:deleteBlankPages,officialFormatCn:format(true),businessFormatJa:format(false),fixPageJump:fixPageJump,landscapePages:landscapePages,tableBeautify:tableBeautify,pictureFix:pictureFix,boldInlineHeads:boldInlineHeads,alignOptions:alignOptions,noBreakLatin:noBreakLatin,removeWatermark:removeWatermark,addCjkSpace:cjkSpace(true),removeCjkSpace:cjkSpace(false)};
  var list=[['deleteBlankPages','删除空白页','只删整页没有内容的页，先确认'],['officialFormatCn','公文格式（国标）','GB/T 9704 页边距、字体、行数、页码'],['businessFormatJa','日文商务文书格式','按日本公文的样子排：A4、明朝体、标题居中、日期靠右'],['fixPageJump','段落乱跳页修复','清除段前分页等导致跳页的设置'],['landscapePages','选中内容改横向','自动加分节符，前后页仍是纵向'],['tableBeautify','表格一键美化','框线、表头、居中、插图不撑宽'],['pictureFix','图片不乱跑','浮动图片改嵌入，修复只显示一条'],['boldInlineHeads','加粗行内标题','“1、标题：”冒号前的部分加粗'],['alignOptions','选项 ABCD 对齐','用制表位对齐选择题选项'],['noBreakLatin','数字英文不断行','长数字、网址、英文单词不拆两行'],['removeWatermark','一键去水印','删除页眉里的水印和页面背景'],['wordToPpt','Word 转 PPT','按标题层级一键生成演示文稿，原文档不变'],['addCjkSpace','中英文间加空格','中文和英文、数字之间加半角空格'],['removeCjkSpace','去掉中英文空格','删除中文和英文、数字之间的空格']];
  root.OfficeDocPlus={tools:tools,list:list,HEAD:HEAD,OPT:OPT};
})(typeof window!=='undefined'?window:globalThis);
