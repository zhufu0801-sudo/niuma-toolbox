// 办公工具箱 · 界面语言（中文 / 日文 / 英文）。
// 代码里的文字仍写中文；日文模式下按词典把界面文字、提示和对话框翻译成日文。
// 英文的词典和句式在 i18n-en.js（整句换，不逐词拼）。日文的词典在 i18n-ja.js：键是代码里的中文原文（整句或拼接用的片段），值是日文。
(function(root){
  'use strict';
  var JA=root.OfficeI18nJa||{},RULES=root.OfficeI18nJaRules||[],KEY='officeTools.lang',MARK='⁣',listeners=[];
  var has=Object.prototype.hasOwnProperty,pref='auto',lang='zh',pattern=null;
  function esc(s){return s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');}
  // 和 lib/settings.mjs 里的同名设置一样：中文安装包打包时改成 'zh'。
  var ENGLISH_SYSTEM='en';
  function system(){var list=[];try{list=root.navigator.languages&&root.navigator.languages.length?root.navigator.languages:[root.navigator.language];}catch(ignore){}for(var i=0;i<list.length;i++){var l=String(list[i]||'').toLowerCase();if(l.indexOf('ja')===0)return 'ja';if(l.indexOf('zh')===0)return 'zh';if(l.indexOf('en')===0)return ENGLISH_SYSTEM;}return 'zh';}
  // 英文词典没加载的页面（旧缓存）退回中文，不会半中半英。
  function EN(){return root.OfficeI18nEn;}
  function known(p){return p==='ja'||p==='zh'||p==='en';}
  var hinted=null,pageLanguage=null;
  // 独立窗口的语言由入口明确传入；设置同步不能把半个窗口切回另一种语言。
  try{var requested=new URLSearchParams(root.location.search).get('lang');if(known(requested))pageLanguage=requested;}catch(ignore){}
  function resolve(p){return pageLanguage||(known(p)?p:(hinted||system()));}
  try{pref=root.localStorage.getItem(KEY)||'auto';}catch(ignore){}
  if(['auto','zh','ja','en'].indexOf(pref)<0)pref='auto';lang=resolve(pref);
  function fragments(){if(pattern===null){var keys=Object.keys(JA).filter(function(k){return k&&JA[k]!==undefined;}).sort(function(a,b){return b.length-a.length;});pattern=keys.length?new RegExp(keys.map(esc).join('|'),'g'):false;}return pattern;}
  // 用户自己的内容（卡片标题、文件名等）用 MARK 包起来，翻译时原样保留。
  // ---- Mac 上的说法 ----
  // 同一套页面在 Mac 上也用：按键名字、桌面图标名字、打开 Office 版的办法和 Windows 不一样，显示之前在这里统一换掉。
  var MAC=false;try{MAC=/mac/i.test(root.navigator.platform||'');}catch(ignore){}
  var MAC_TEXT={
    // Mac 版 Office 没有的菜单，换成 Mac 上的做法（2026-12-30 在 Mac 上逐个执行时发现）。
    'Excel 的插件接口不能直接导出 PDF。请用「文件 → 导出 → 创建 PDF/XPS」，文件名里加上日期，不会覆盖原文件。':'Excel 的插件接口不能直接导出 PDF。请用「文件 → 另存为」，文件格式选 PDF，文件名里加上日期，不会覆盖原文件。',
    'Office 版请按 Ctrl+P，把“整页幻灯片”改成“讲义”里的每页 2～9 张，打印机选“Microsoft Print to PDF”可存成 PDF。':'Office 版请按 Command+P，在“布局”里选“讲义”（每页 2～9 张），再点左下角的 PDF 按钮可存成 PDF。',
    'Ctrl+P を押し、「フルページサイズのスライド」を「配布資料」（1 ページ 2～9 枚）に変えてください。プリンターで「Microsoft Print to PDF」を選ぶと PDF にできます。':'Command+P を押し、「レイアウト」で「配布資料」（1 ページ 2～9 枚）を選んでください。左下の PDF ボタンで PDF にできます。',
    '已清理。保存后再发送。（Office 版不检查隐藏文字和高亮，需要时请在“文件 → 信息 → 检查问题”里检查。）':'已清理。保存后再发送。（Office 版不检查隐藏文字和高亮，发送前请自己看一遍。）',
    '片付けました。保存してから送ってください。（隠し文字などは「ファイル → 情報 → 問題のチェック」で確認できます。）':'片付けました。保存してから送ってください。（隠し文字と蛍光ペンは確認していないので、送る前にご自分で確認してください。）',
    'PowerPoint 插件不能删除备注。手动做法：“文件 → 信息 → 检查问题 → 检查文档”，勾选“演示文稿备注”，检查后点“全部删除”（建议先另存一份）。':'PowerPoint 插件不能删除备注。手动做法：先另存一份，再在“视图 → 备注页”里逐页删掉备注。',
    'Office 版请用 Excel 自带的：「数据 → 获取数据 → 来自文件 → 从文件夹」，选文件夹后点“合并”。WPS 版能直接选文件合并。':'Office 版请打开各个文件，右键工作表标签 → “移动或复制”，都复制到同一个工作簿，再用“多表合并”。WPS 版能直接选文件合并。',
    'Excel の「データ → データの取得 → ファイルから → フォルダーから」でフォルダーを選び、「結合」を押してください。':'各ファイルを開き、シート見出しを右クリック →「移動またはコピー」で 1 つのブックに集めてから、「複数シートを結合」を使ってください。',
    'Excel 插件不能直接存图片。手动做法：选中区域 → “开始 → 复制 → 复制为图片”，再粘贴到画图或聊天窗口里保存。':'Excel 插件不能直接存图片。手动做法：选中区域 → “开始 → 复制 → 复制为图片”，再粘贴到聊天窗口，或在“预览”里用“文件 → 从剪贴板新建”保存。',
    'Excel 插件读不到电脑上的图片文件夹。手动做法：“插入 → 图片 → 此设备”，选中图片后在“图片格式 → 大小”里统一尺寸；Microsoft 365 可以用 IMAGE 函数按网址插图。':'Excel 插件读不到电脑上的图片文件夹。手动做法：“插入 → 图片 → 来自文件的图片”，选中图片后在“图片格式”里统一尺寸；Microsoft 365 可以用 IMAGE 函数按网址插图。',
    '在 WPS 顶部找到“办公工具箱”标签。Office 打开文件几秒后，顶部也会出现这个标签。':'在 WPS 顶部找到“办公工具箱”标签。在 Word、Excel、PowerPoint 里，点“开始 → 加载项 → 办公工具箱”打开。',
    'Office 版：打开 Word、Excel、PowerPoint 的文件后，顶部会自动出现“办公工具箱”。':'Office 版：在 Word、Excel、PowerPoint 里点“开始 → 加载项 → 办公工具箱”打开侧栏。',
    '需要时可重新运行 Start.cmd 选择安装到 Office。':'需要时可重新运行 install.command 选择安装到 Office。',
    'Office 版为试用版：打开 Word / Excel / PowerPoint 的文件后过几秒，顶部会自动出现“办公工具箱”标签，点里面的“打开工具箱”。没有这个标签时，点“开始”→“加载项”→“办公工具箱”；加载项里也没有，再重新运行 Start.cmd 并勾选 Microsoft Office。':'Office 版为试用版：打开 Word / Excel / PowerPoint 的文件，点“开始”→“加载项”→“办公工具箱”。加载项里没有时，再重新运行 install.command 并选择 Microsoft Office。',
    'PDF 工具可以从右键菜单、桌面图标或 WPS 的“PDF 与流程”打开。Windows 11 的右键菜单要先点“显示更多选项”。':'PDF 工具可以从“应用程序”文件夹里的“PDF 工具”、访达右键的“快速操作”，或 WPS 的“PDF 与流程”打开。',
    '可在 PDF 文件上点右键（Windows 11：显示更多选项），双击桌面 PDF 工具，或从 WPS 的 PDF 与流程组打开。':'可在访达里的 PDF 文件上点右键 → 快速操作，打开“应用程序”文件夹里的 PDF 工具，或从 WPS 的 PDF 与流程组打开。'
  };
  // 提示里举的文件位置，例如 C:\资料\合同.pdf，换成 /Users/…/文稿/合同.pdf。只换提示句里“例如 / 例：”后面的，用户自己的位置不动。
  function macPath(s){return s.replace(/((?:例如 ?|例：|（|e\.g\. ?|For example: ?))C:\\((?:[^\\\s（）。]+\\)*)([^\\\s（）。]+)/g,function(m,lead,dirs,name){return lead+'/Users/'+(lang==='ja'?'ユーザー名':lang==='en'?'you':'你的用户名')+'/Documents/'+name;});}
  function macSentence(s){var m=s.match(/^(\s*)([\s\S]*?)(\s*)$/);return has.call(MAC_TEXT,m[2])?m[1]+MAC_TEXT[m[2]]+m[3]:s;}
  // 复制、粘贴、撤销、保存这些在 Mac 上是 Command；Excel 的 Ctrl+E（快速填充）、Ctrl+G（定位）等在 Mac 上仍是 Control，不换。
  function macKeys(s){s=s.replace(/Ctrl\+([CVXZSAP])(?![A-Za-z+])/g,'Command+$1').replace(/Ctrl\+Alt\+/g,'Control+Option+').replace(/Alt\+Tab/g,'Command+Tab').replace(/Alt\+(F11|Enter)/g,'Option+$1').replace(/Ctrl(?![A-Za-z+])/g,'Command');
    // 桌面图标的名字跟着语言；英文的本来就叫 Office Toolbox，不能换成中文。
    return lang==='en'?s:s.replace(/“Office Toolbox”/g,'“办公工具箱”').replace(/「Office Toolbox」/g,'「オフィスツールボックス」');}
  function own(k){return lang==='ja'?(has.call(JA,k)?JA[k]:null):lang==='en'&&EN()&&has.call(EN().words,k)?EN().words[k]:null;}
  function mark(text){return MARK+String(text==null?'':text)+MARK;}
  function piece(s){var re=fragments();if(re)s=s.replace(re,function(m){return JA[m];});return s.replace(/“/g,'「').replace(/”/g,'」').replace(/，/g,'、');}
  function translate(text){
    if(text===null||text===undefined)return text;
    if(MAC)text=macSentence(String(text));
    // 词典里整句就有的（例如带示例路径的提示），直接用，不先把路径抽走。
    if(lang!=='zh'){var whole=String(text),tm=whole.match(/^(\s*)([\s\S]*?)(\s*)$/),done=tm[2]?own(tm[2]):null;if(done!==null)return tm[1]+(MAC?macPath(macKeys(done)):done)+tm[3];}
    if(MAC)text=macPath(String(text));
    // 标了“用户内容”的部分先整段抽走，逐行、按句式再翻译时都碰不到它。
    var paths=[],s=String(text).replace(new RegExp(MARK+'([^'+MARK+']*)'+MARK,'g'),function(m,mine){if(lang==='zh'&&!MAC)return mine;paths.push(mine);return '\uE100'+(paths.length-1)+'\uE101';}).replace(/(?:[A-Za-z]:[\\/]|\\\\|\/(?:Users|home|Volumes|private|tmp|var)\/)[^\r\n<>|"⁣。]*/g,function(p){paths.push(p);return '\uE100'+(paths.length-1)+'\uE101';});
    // 只还原本次替换的占位符；多行消息逐行再翻译时，外层的占位符要留给外层还原。
    var out=translateCore(s);if(MAC)out=macKeys(out);
    return out.replace(/\uE100(\d+)\uE101/g,function(m,i){return Number(i)<paths.length?paths[Number(i)]:m;});
  }
  var FILE_NAME=/^[^\r\n：，。；！？“”「」]{1,120}\.(?:pdf|docx?|docm|wps|xlsx?|xlsm|et|csv|pptx?|dps|txt|md|png|jpe?g|gif|webp|zip|json)$/i,SENTENCE=/^(?:已|正在|请|没|找不到|未|无法|不|打开|保存|生成|导出|导入|选择|例|如|把|将|从|用)/;
  function translateCore(text){
    if(text===null||text===undefined)return text;var s=String(text);
    if(lang==='en'&&EN())return EN().translate(s.split(MARK).join(''));
    if(lang!=='ja')return s.split(MARK).join('');
    var m=s.match(/^(\s*)([\s\S]*?)(\s*)$/),lead=m[1],body=m[2],tail=m[3];
    if(!body)return s;var plain=body.split(MARK).join('');
    if(has.call(JA,plain))return lead+JA[plain]+tail;
    for(var i=0;i<RULES.length;i++){var r=RULES[i];if(r[0].test(plain)){r[0].lastIndex=0;return lead+plain.replace(r[0],r[1])+tail;}}
    if(!/[一-鿿]/.test(plain))return lead+plain+tail;
    // “● 有循环引用……”：前面的点是列表符号，后面的句子单独认。
    var dot=body.match(/^([●·•] ?)([\s\S]+)$/);if(dot)return lead+dot[1]+translateCore(dot[2])+tail;
    // 整段就是一个文件名时原样显示：用户的“会议纪要.pdf”不能变成“議事録（中国語）.pdf”。
    if(FILE_NAME.test(plain)&&!SENTENCE.test(plain))return lead+plain+tail;
    var parts=body.split(MARK);for(var k=0;k<parts.length;k+=2)parts[k]=piece(parts[k]);
    return lead+parts.join('')+tail;
  }
  function extend(entries){Object.keys(entries).forEach(function(k){if(!has.call(JA,k))JA[k]=entries[k];});pattern=null;rev=null;}
  // 有的脚本把已经翻成日文的提示直接写进页面（t(...) 之后再赋值）。记原文时反查回中文，切回中文界面才能跟着变。
  // 2026-11-20 测试：设置页切到中文后「バージョン情報の URL が未設定です。」仍是日文。
  var rev=null,revEn=null;function source(v){if(typeof v!=='string')return v;
    if(lang==='en'&&EN()&&/[A-Za-z] [A-Za-z]/.test(v)&&!/[一-鿿]/.test(v)){if(!revEn){revEn={};var W=EN().words;Object.keys(W).forEach(function(k){if(!has.call(revEn,W[k]))revEn[W[k]]=k;});}var e=v.match(/^(\s*)([\s\S]*?)(\s*)$/);return has.call(revEn,e[2])?e[1]+revEn[e[2]]+e[3]:v;}
    var m=v.match(/^(\s*)([\s\S]*?)(\s*)$/);if(!m[2]||!/[぀-ヿ]/.test(m[2]))return v;if(!rev){rev={};Object.keys(JA).forEach(function(k){var j=JA[k];if(typeof j==='string'&&j&&!has.call(rev,j))rev[j]=k;});}return has.call(rev,m[2])?m[1]+rev[m[2]]+m[3]:v;}
  // ---- 页面文字：保存中文原文，切换语言时从原文重新翻译 ----
  var originals=typeof WeakMap==='function'?new WeakMap():null,written=typeof WeakMap==='function'?new WeakMap():null,ATTRS=['placeholder','title','aria-label','alt','label'];
  // 只认 body 里面元素上的 translate="no"：有的宿主会在 <html>/<body> 上加 translate="no"（防止浏览器自动翻译），不能因此整页不翻。
  function skip(node){var doc=root.document,top=doc&&doc.body;for(var el=node.nodeType===1?node:node.parentNode;el&&el.nodeType===1&&el!==top&&el!==(doc&&doc.documentElement);el=el.parentNode){var tag=el.tagName;if(tag==='SCRIPT'||tag==='STYLE'||tag==='NOSCRIPT'||tag==='TEXTAREA')return true;if(el.getAttribute&&el.getAttribute('translate')==='no')return true;}return false;}
  function textNode(node){if(!originals||skip(node))return;var value=node.nodeValue;if(written.get(node)!==value)originals.set(node,source(value));var next=gap(node,translate(originals.get(node)));if(next!==value){written.set(node,next);node.nodeValue=next;}else written.set(node,value);}
  // 英文里，一句话中间有加粗或链接时，两边要空一格（中文不用）。
  var INLINE=/^(?:A|B|STRONG|EM|I|CODE|SMALL|SPAN|KBD)$/;
  function gap(node,text){if(lang!=='en'||!/[A-Za-z]/.test(text))return text;var p=node.previousSibling,n=node.nextSibling;
    if(p&&INLINE.test(p.tagName||'')&&p.textContent&&/^[A-Za-z0-9“(]/.test(text))text=' '+text;
    if(n&&INLINE.test(n.tagName||'')&&n.textContent&&/[A-Za-z0-9.,;:!?”)]$/.test(text))text+=' ';return text;}
  // 输入框里的文字是用户写的，不翻译；但输入框自己的 placeholder、title 要翻。
  function element(el){if(!originals||(el.tagName==='TEXTAREA'?(el.parentNode&&el.parentNode.nodeType===1&&skip(el.parentNode)):skip(el)))return;var saved=originals.get(el)||{};ATTRS.forEach(function(name){if(!el.hasAttribute||!el.hasAttribute(name))return;var value=el.getAttribute(name),last=written.get(el)||{};if(last[name]!==value)saved[name]=source(value);var next=translate(saved[name]);last[name]=next;written.set(el,last);if(next!==value)el.setAttribute(name,next);});originals.set(el,saved);}
  function walk(rootNode){if(!rootNode)return;if(rootNode.nodeType===3){textNode(rootNode);return;}if(rootNode.nodeType!==1&&rootNode.nodeType!==9&&rootNode.nodeType!==11)return;if(rootNode.nodeType===1)element(rootNode);var doc=rootNode.ownerDocument||rootNode;if(!doc.createTreeWalker)return;var w=doc.createTreeWalker(rootNode,5,null),n;while((n=w.nextNode())){if(n.nodeType===3)textNode(n);else element(n);}}
  var observer=null,titleSource=null;
  function applyDocument(){var doc=root.document;if(!doc||!doc.documentElement)return;doc.documentElement.lang=lang==='zh'?'zh-CN':lang;if(titleSource===null)titleSource=doc.title;doc.title=translate(titleSource);if(doc.body)walk(doc.body);}
  function watch(){var doc=root.document;if(observer||!doc||!doc.body||typeof MutationObserver!=='function')return;observer=new MutationObserver(function(list){list.forEach(function(m){if(m.type==='characterData')textNode(m.target);else if(m.type==='attributes')element(m.target);else m.addedNodes.forEach(walk);});});observer.observe(doc.body,{subtree:true,childList:true,characterData:true,attributes:true,attributeFilter:ATTRS});}
  function start(){applyDocument();watch();}
  // ---- 语言选择：本机缓存一份，正式保存在设置里 ----
  // 各窗口（功能区主页面、侧栏、设置对话框）是分开的网页：选好的语言另存一份到 WPS 的 PluginStorage 和本机缓存，各窗口每 2 秒对一次。
  // 只接受本页打开之后别的窗口发来的切换：打开前留下的旧值不算数，以设置里保存的为准（实测旧值会把“跟随系统”又改回日文）。
  var SHARED='officeTools.lang.shared',applied=Date.now();
  function plugin(){try{var a=root.OfficeTools&&root.OfficeTools.app?root.OfficeTools.app():root.Application||(root.wps&&root.wps.Application);return a&&a.PluginStorage&&typeof a.PluginStorage.getItem==='function'?a.PluginStorage:null;}catch(ignore){return null;}}
  function share(p){var item=JSON.stringify({p:p,at:Date.now()}),ps=plugin();applied=Date.now();try{if(ps)ps.setItem(SHARED,item);}catch(ignore){}try{root.localStorage.setItem(SHARED,item);}catch(ignore){}}
  function shared(){var best=null;[function(){return plugin().getItem(SHARED);},function(){return root.localStorage.getItem(SHARED);}].forEach(function(get){try{var v=JSON.parse(get());if(v&&typeof v.p==='string'&&(!best||v.at>best.at))best=v;}catch(ignore){}});return best;}
  // mode：save 保存到设置并通知其他窗口；sync 来自设置或其他窗口；preview 只改当前页面（设置页里试看）。
  function setPreference(p,mode){if(['auto','zh','ja','en'].indexOf(p)<0)p='auto';var before=lang,oldPref=pref;pref=p;lang=resolve(p);if(mode!=='preview')try{root.localStorage.setItem(KEY,p);}catch(ignore){}if(mode==='save'){share(p);if(root.WorkbenchSettings)root.WorkbenchSettings.update({ui:{language:p}}).catch(function(){});}var prefChanged=before!==lang||mode==='save'||oldPref!==pref;applyDocument();if(prefChanged)listeners.forEach(function(fn){try{fn(lang,pref);}catch(ignore){}});return lang;}
  function pollShared(){if(root.RibbonQuiet&&root.RibbonQuiet.active())return;var v=shared();if(v&&v.at>applied){applied=v.at;if(v.p!==pref)setPreference(v.p,'sync');}}
  if(typeof setInterval==='function')setInterval(function(){try{pollShared();}catch(ignore){}},2000);
  // 没有 WPS 时，用本机服务报的系统语言；
  // WPS 自己的界面语言比浏览器语言更准：日文版 WPS 在“跟随系统”时显示日文。
  function hint(l){if(l==='en')l=ENGLISH_SYSTEM;if(!known(l)||hinted===l)return;hinted=l;if(pref==='auto'){var before=lang;lang=resolve(pref);applyDocument();if(before!==lang)listeners.forEach(function(fn){try{fn(lang,pref);}catch(ignore){}});}}
  function bindSettings(){var s=root.WorkbenchSettings;if(!s||bindSettings.done)return;bindSettings.done=true;function sync(data){if(hinted===null&&data&&known(data.systemLanguage))hint(data.systemLanguage);var p=data&&data.settings&&data.settings.ui&&data.settings.ui.language;if(p&&p!==pref)setPreference(p,'sync');}s.subscribe(sync);sync(s.snapshot());}
  // 英文提示是从哪句中文来的：代码里要按“没有……”“已取消”判断时，用 original() 找回中文再判断。
  var made=Object.create(null),madeCount=0;
  root.OfficeI18n={debug:function(){var nav='';try{nav=(root.navigator.languages||[root.navigator.language]).join(',');}catch(ignore){}var snap='',ls='';try{var d=root.WorkbenchSettings&&root.WorkbenchSettings.snapshot();snap=d?String(d.settings&&d.settings.ui&&d.settings.ui.language)+'@'+d.revision:'none';}catch(e){snap='err';}try{ls=root.localStorage.getItem(KEY);}catch(e){ls='err';}return 'wrap='+wrapNote.join(',')+';hint='+hinted+';sys='+system()+';nav='+nav+';bound='+!!bindSettings.done+';snap='+snap+';ls='+ls+';applied='+applied;},t:translate,zh:function(s){if(lang!=='en')return s;var out=translate(s);if(out!==s){if(++madeCount>3000){made=Object.create(null);madeCount=0;}made[out]=s;}return out;},original:function(s){s=String(s==null?'':s);return made[s]||s;},mark:mark,keys:function(s){return MAC?macKeys(String(s)):s;},lang:function(){return lang;},preference:function(){return pref;},system:system,set:function(p){return setPreference(p,'save');},use:function(p){return setPreference(p,'preview');},share:share,hint:hint,onChange:function(fn){listeners.push(fn);},apply:walk,start:start,bindSettings:bindSettings};
  root.OfficeI18n.extend=extend;
  // 卡片里装的是表格还是文字。中文、日文和 WPS 表格、WPS 文字同一个词，英文要分开：Table / Text，不是 Spreadsheets / Writer。
  root.OfficeI18n.block=function(type){return lang==='en'?(type==='table'?'Table':'Text'):type==='table'?'表格':'文字';};
  // 浏览器里的提示框也跟随语言。
  // 实测 WPS 的功能区主页面：改写 window.alert 会报错，报错会让后面的初始化全部跳过，所以每一步都单独兜住。
  var wrapNote=[],natives={};['alert','confirm'].forEach(function(name){try{var original=root[name];if(typeof original!=='function'){wrapNote.push(name+':none');return;}natives[name]=original;var fn=function(message){return original.call(root,translate(message));};try{root[name]=fn;}catch(e){wrapNote.push(name+':set:'+e.message);}if(root[name]!==fn)try{Object.defineProperty(root,name,{value:fn,configurable:true,writable:true});}catch(e){wrapNote.push(name+':def:'+e.message);}if(root[name]!==fn)wrapNote.push(name+':kept');}catch(e){wrapNote.push(name+':'+e.message);}});
  // 改写不了时（WPS 功能区主页面就是这样），代码里统一调用 OfficeI18n.alert / OfficeI18n.confirm，也能显示翻译后的提示。
  ['alert','confirm'].forEach(function(name){root.OfficeI18n[name]=function(message){var f=natives[name]||root[name];return f.call(root,translate(message));};});
  // WPS 的 alert 一律显示黄色警告图标，换不了；成功的提示在前面加“✓”，和“未完成：”区分开（2026-11-20 测试 P3）。
  root.OfficeI18n.done=function(message){var f=natives.alert||root.alert;return f.call(root,'✓ '+translate(message));};
  // 实测 WPS 侧栏：页面脚本跑完时文档还处于 loading，DOMContentLoaded 之后的翻译没有生效过；
  // 所以 DOMContentLoaded、load 和稍后的计时器都各翻一次（翻译可以重复执行，不会叠加）。
  function kick(){try{start();}catch(ignore){}bindSettings();}
  if(root.document){if(root.document.readyState==='loading')root.document.addEventListener('DOMContentLoaded',kick);else{kick();}if(root.addEventListener)root.addEventListener('load',kick);setTimeout(kick,0);setTimeout(kick,1500);}
  setTimeout(bindSettings,0);
})(window);
