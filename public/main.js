(function(){
  'use strict';var pane,busy=false,SWITCH_WAIT=1500,currentView='quick';
  var RIBBON=window.OfficeRibbonText||{};
  var statusOwner='',statusLanguage='';
  function documentKey(){try{var a=OfficeTools.app(),h=OfficeTools.host(),d=h==='et'?a.ActiveWorkbook:h==='wpp'?a.ActivePresentation:a.ActiveDocument;return h+'|'+String(d.FullName||d.Name);}catch(ignore){return '';}}
  function quiet(){return !!(window.RibbonQuiet&&RibbonQuiet.active());}
  function clearStaleStatus(){if(quiet())return;if(statusOwner&&(statusOwner!==documentKey()||statusLanguage!==lang())){try{OfficeTools.app().StatusBar=false;}catch(ignore){}statusOwner='';}}
  if(typeof setInterval==='function')setInterval(clearStaleStatus,500);
  if(window.OfficeI18n&&OfficeI18n.onChange)OfficeI18n.onChange(clearStaleStatus);
  // WPS 功能区主页面里 window.alert 是只读的，翻译不能靠改写它，提示统一走 say()。
  function say(message){var i=window.OfficeI18n;return i&&typeof i.alert==='function'?i.alert(message):alert(message);}
  // 小窗口宽 460，正文一行约 416 像素：先按显示出来的那种语言算会折成几行，再定高度，不用滚动才看得完。
  function noticeHeight(shown){var lines=0;String(shown).split('\n').forEach(function(s){var w=0;for(var i=0;i<s.length;i++)w+=s.charCodeAt(i)>255?14:7.6;lines+=Math.max(1,Math.ceil(w/400));});return Math.min(460,Math.round(172+lines*22.4));}
  // 成功提示：WPS 的 alert 只有黄色警告图标（2026-11-20 客户体验 P3），改用带绿色对勾的小窗口；打不开时再用 alert。
  function done(message){if(OfficeTools.workflowActive&&OfficeTools.workflowActive())return;var text=String(message||'');if(/^已取消/.test(source(text)))return;try{var a=OfficeTools.app();if(a&&typeof a.ShowDialog==='function'&&text.length<=3000){var h=noticeHeight(t(text));a.ShowDialog(location.origin+'/notice.html?msg='+encodeURIComponent(text),t('办公工具箱'),460,h,true,true,0,'',10000,true,false,true);return;}}catch(ignore){}var i=window.OfficeI18n;return i&&typeof i.done==='function'?i.done(text):say(text);}
  // 英文提示要找回中文原句，下面按“没有……”“请……”判断才认得。
  function source(text){return window.OfficeI18n&&OfficeI18n.original?OfficeI18n.original(text):String(text);}
  function t(text){return window.OfficeI18n?OfficeI18n.t(text):text;}
  // TaskPane has no writable title API. Recreate only on an actual language change.
  if(window.OfficeI18n&&OfficeI18n.onChange)OfficeI18n.onChange(function(){if(pane)afterRibbon(function(){if(!pane)return;try{var visible=pane.Visible;pane.Delete();pane=null;if(visible)create(currentView);}catch(ignore){pane=null;}});});
  // 「常用工具」组里按程序放的常用按钮：id 前面加 cw_（文字）/ ce_（表格）/ cp_（演示），文字、图标、动作都用原来那个按钮的（2026-11-25）。
  var COMMON_HOST={cw:'wps',ce:'et',cp:'wpp'};
  // 文字的功能区太宽，日文界面要点右箭头才看到“数据脱敏”（录视频时发现，2026-11-26）。「常用工具」里已经有的按钮，后面各组不再重复显示；
  // 公文格式 / 日文商务文书在常用组里只显示当前语言那个，后面的组只显示另一个。
  var WPS_COMMON_DUP={deleteBlankPages:1,proofCheck:1,jaStyle:1,bodyFormat:1};
  function baseId(id){return String(id||'').replace(/^c[wep]_/,'');}
  function lang(){try{return window.OfficeI18n?OfficeI18n.lang():'zh';}catch(ignore){return 'zh';}}
  function fav(id){return /^fav[1-6]$/.test(String(id||''))&&window.QuickFavorites?QuickFavorites.slot(id):null;}
  window.GetLabel=function(control){asked();if(/^flow[1-6]$/.test(control&&control.Id)){var w=window.WorkflowRibbon&&WorkflowRibbon.slot(control.Id);return w?w.name:'';}var f=fav(control&&control.Id);if(f)return t(f.label);var e=RIBBON[baseId(control&&control.Id)];return e&&e.label?t(e.label):'';};
  window.GetScreentip=function(control){asked();var f=fav(control&&control.Id);if(f)return t(f.desc)+(f.action?'':t('（打开操作指引）'));var e=RIBBON[baseId(control&&control.Id)];var d=OfficeTools.describe&&OfficeTools.describe(baseId(control&&control.Id),OfficeTools.host());return t(e&&e.tip||d&&d.desc||e&&e.label||'');};
  // 侧栏里开关功能后，功能区按钮跟着显示或隐藏：定时比较开关的修改时间，有变化就刷新功能区。
  var ribbon=null,prefsAt=0,redraw=null;
  function stamp(){return OfficeTools.ribbonStamp?OfficeTools.ribbonStamp():OfficeTools.prefsStamp?OfficeTools.prefsStamp():0;}
  // 整个功能区重画一次要 2.5 秒，这段时间点什么都要等。所以只在按钮真的会变时才画，几个原因凑在一起也只画一次。
  function invalidate(){function go(){redraw=null;if(window.RibbonQuiet)RibbonQuiet.hold(3000);try{ribbon.Invalidate();}catch(ignore){}}if(!ribbon||typeof ribbon.Invalidate!=='function'||redraw)return;if(typeof setTimeout==='function')redraw=setTimeout(go,300);else go();}
  window.RedrawRibbon=invalidate;
  // 等功能区画完再做（最多等 12 秒）。
  function afterRibbon(fn){if(typeof setTimeout!=='function'||!window.RibbonQuiet)return fn();var left=24;setTimeout(function wait(){if(left-->0&&(redraw||quiet()))setTimeout(wait,500);else fn();},500);}
  // 功能区来问文字、图标的时候，让别的窗口的定时读取先停一停。
  function asked(){if(window.RibbonQuiet)RibbonQuiet.touch();}
  // 功能区图标只能返回不带参数的相对路径（icons/*.svg），WPS 才会到本机服务取图。
  // 实测（2026-11-08，WPS 12.1.0.29690，诊断里的 recentFiles 记录为证）：加 ?r= 参数、完整网址、本地路径、file 地址、data 地址，WPS 都不取图，按钮显示“?”。
  // getImage 只在第一次显示选项卡时调用；WPS 先于本机服务启动时图标也会是“?”，重启 WPS 即可。
  window.OnAddinLoad=function(ui){ribbon=ui||null;if(OfficeTools.startLinkWatch)OfficeTools.startLinkWatch();try{prefsAt=stamp();}catch(ignore){}if(window.OfficeI18n&&ribbon&&typeof ribbon.Invalidate==='function')OfficeI18n.onChange(invalidate);if(ribbon&&typeof ribbon.Invalidate==='function'&&typeof setInterval==='function')setInterval(function(){try{if(window.WorkflowRibbon&&!window.__workflowRibbonLoaded){window.__workflowRibbonLoaded=true;WorkflowRibbon.refresh().then(function(){if(WorkflowRibbon.slot('flow1'))invalidate();});}var at=stamp();if(at!==prefsAt){prefsAt=at;invalidate();}}catch(ignore){}},2000);try{OfficeTools.reportHost();}catch(ignore){}return true;};window.OnAddInLoad=window.OnAddinLoad;
  window.GetImage=function(control){asked();var id=control&&control.Id;if(/^fav[1-6]$/.test(String(id||''))){var f=fav(id);return f&&f.action?ToolIcons.forAction(f.action):f?'icons/cards.svg':'icons/star.svg';}return ToolIcons.forAction(baseId(id));};
  window.GetVisible=function(control){asked();var h=OfficeTools.host(),id=control.Id;if(id==='workflowsMenu')return true;if(/^flow[1-6]$/.test(id))return !!(window.WorkflowRibbon&&WorkflowRibbon.slot(id));if(['sheetCompactGroup','sheetDataGroup'].indexOf(id)>=0)return h==='et';var cm=/^(c[wep])_(.+)$/.exec(id);if(cm){if(COMMON_HOST[cm[1]]!==h)return false;if(cm[2]==='officialFormatCn')return lang()!=='ja';if(cm[2]==='businessFormatJa')return lang()==='ja';try{return !(OfficeTools.isHidden&&OfficeTools.isHidden(cm[2]));}catch(ignore){return true;}}if(id==='studioOpen')return h==='wpp'&&!(OfficeTools.isHidden&&OfficeTools.isHidden(id));if(id==='printKeepRows')return h==='wps';if(id==='printSheetSetup')return h==='et';if(id==='wordGroup'||id==='docGroup')return h==='wps';if(h==='wps'&&id==='officialFormatCn')return lang()!=='ja'&&!(OfficeTools.isHidden&&OfficeTools.isHidden(id));if(h==='wps'&&id==='businessFormatJa')return lang()==='ja'&&!(OfficeTools.isHidden&&OfficeTools.isHidden(id));if(/^fav[1-6]$/.test(id))return !!fav(id);if(id==='favHint'){try{return !(window.QuickFavorites&&QuickFavorites.favorites(h).length);}catch(ignore){return true;}}if(id==='sheetGroup'||id==='sheetPlusGroup')return h==='et';if(id==='batchReplace'||id==='batchWatermark'||id==='splitByHeading')return h==='wps';if(id==='slideGroup'||id==='slideOutGroup')return h==='wpp';if(id==='proofGroup')return h==='wps';if(id==='sheetDataGroup')return h==='et';if(id==='mailMergeOpen')return h==='wps'&&!(OfficeTools.isHidden&&OfficeTools.isHidden(id));var only={dateSummary:['et'],unifyDates:['et','wps'],approvalBox:['et','wps']}[id];if(only&&only.indexOf(h)<0)return false;try{return !(OfficeTools.isHidden&&OfficeTools.isHidden(id));}catch(ignore){return true;}};
  function paneKey(){return 'officeTools.paneId.'+OfficeTools.host();}
  function paneUrl(view){return location.origin+'/tools.html?host='+OfficeTools.host()+'&view='+PaneBridge.view(view);}
  function remember(p){try{OfficeTools.app().PluginStorage.setItem(paneKey(),String(p.ID));}catch(ignore){}}
  function recall(){try{var a=OfficeTools.app(),id=a.PluginStorage.getItem(paneKey());return id?a.GetTaskPane(Number(id)||id):null;}catch(ignore){return null;}}
  function create(view){var p=OfficeTools.app().CreateTaskPane(paneUrl(view),t('办公工具箱'));if(!p)throw Error('当前 WPS 未能创建工具侧栏。');try{p.Width=380;}catch(ignore){}p.Visible=true;pane=p;remember(p);}
  // 侧栏已存在则只显示出来；已被关闭或失效则返回 false，由调用方重新创建。
  function show(){if(!pane)pane=recall();if(!pane)return false;try{pane.Visible=true;return true;}catch(ignore){pane=null;return false;}}
  function open(view){
    view=PaneBridge.view(view);currentView=view;
    if(!show()){create(view);return Promise.resolve();}
    return PaneBridge.request(view,SWITCH_WAIT).then(function(switched){if(!switched)throw Error('工具侧栏已显示，但页面切换暂未响应。已保留填写内容，请点击侧栏顶部的“常用 / 制作 / 文件”标签。');});
  }
  function openStudio(){
    var result=StudioLaunch.open({app:OfficeTools.app(),origin:location.origin,open:window.open.bind(window)});
    if(!result.ok)say(result.message+'\n手动地址：'+result.url);
  }
  // WPS 启动后会一直保留这里加载的脚本。更新文件后若没重启 WPS，按钮会悄悄跑旧代码，所以先核对版本。
  var checkedAt=0,lastOk=true;
  function fresh(){
    if(!OfficeTools.version||typeof fetch!=='function')return Promise.resolve(true);
    // 只缓存“版本一致”的结果；不一致时每次点击都提示，不能静默失败。
    if(lastOk&&Date.now()-checkedAt<60000)return Promise.resolve(true);
    return fetch('version.json',{cache:'no-store'}).then(function(r){return r.ok?r.json():null;}).then(function(info){
      checkedAt=Date.now();lastOk=!info||!info.version||info.version===OfficeTools.version;
      if(!lastOk){var key='toolbox.reload.'+info.version;try{if(!sessionStorage.getItem(key)){sessionStorage.setItem(key,'1');location.reload();return false;}}catch(ignore){}say('工具箱已更新，请保存文档后从启动页重新打开 WPS');}
      return lastOk;
    },function(){return true;});
  }
  window.OpenQuickNavigator=function(id){try{OfficeTools.app().PluginStorage.setItem('officeTools.quickRequest.'+OfficeTools.host(),JSON.stringify({id:id,at:Date.now()}));open('quick').catch(function(e){say(e.message);});}catch(e){say(e.message);}};
  // “文档整理”的结果里有处理了多少处、哪些需要手动检查，弹出来而不只是写在状态栏。
  // WPS 演示没有状态栏可写，做完要弹出来说一声（2026-12-29 真机：加页码做完了，但什么提示都没有）。
  function docfix(id){try{var h=OfficeTools.host();return OfficeTools.list(h).some(function(x){return x.id===id&&(x.group==='docfix'||x.group==='sheetplus'||x.group==='print'||h==='wpp'&&(x.group==='slide'||x.group==='slideout'));});}catch(ignore){return false;}}
  // 需要填写内容的工具（前后缀、改名、分隔符）：打开侧栏技巧导航里的这一项，填好后在侧栏执行。
  // 第二批新功能里先要选一下怎么做的（检查方式、编号样式、导出方式等），点功能区按钮时先打开侧栏里的这一项。
  var FORM_FIRST={postalFill:1,jaStyle:1,proofCheck:1,captionNumbers:1,fixListNumbering:1,wanUnit:1,idCheck:1,mergeWorkbooks:1,codesBatch:1,slidesToImages:1,handoutPdf:1};
  function needsForm(id){try{var x=OfficeTools.list(OfficeTools.host()).find(function(t){return t.id===id;});return !!(x&&x.fields&&x.fields.some(function(f){return f.required!==false;}));}catch(ignore){return false;}}
  window.OnAction=function(control){
    var id=baseId(control.Id);
    if(/^fav[1-6]$/.test(id)){var f=fav(id);if(!f)return true;if(!f.action){window.OpenQuickNavigator(f.id);return true;}id=f.action;}
    if(id==='formulaOpen'){window.OpenQuickNavigator('formulaAssistant');return true;}
    if(id.indexOf('workflow:')===0){LocalApi.open('workflow','run:'+id.slice(9));return true;}if(/^flow[1-6]$/.test(id)){var w=window.WorkflowRibbon&&WorkflowRibbon.slot(id);if(w)LocalApi.open('workflow','run:'+w.id);return true;}if(id==='workflowsOpen'){open('workflow').catch(function(e){say(e.message);});return true;}if(id==='findTools'){open('search').catch(function(e){say(e.message);});return true;}if(id==='pdfMergeOpen'||id==='pdfToolsOpen'){LocalApi.open('pdf',id==='pdfMergeOpen'?'merge':'');return true;}var aiPanel={postalOpen:'jumpPostal',macroCheck:'jumpMacroCheck',dataMask:'jumpMask',ocrOpen:'ocrImage',pdfToWordOpen:'pdfToWord',imagesExtractOpen:'extractImages',imagesCompressOpen:'compressImages',historyOpen:'docHistory',formsOpen:'jumpForms',mailMergeOpen:'jumpMailMerge',pdfToolsOpen:'jumpPdfTools',workdayCalc:'workdayCalc',aiChatOpen:'aiChat',aiSummary:'aiSummary',aiContinue:'aiContinue',aiExpand:'aiExpand',aiShorten:'aiShorten',aiBullets:'aiBullets',aiFormal:'aiFormal',aiTranslate:'aiTranslate'}[id];if(aiPanel){window.OpenQuickNavigator(aiPanel);return true;}
    if(needsForm(id)||FORM_FIRST[id]){window.OpenQuickNavigator(id);return true;}
    if(id==='favHint'){try{open('quick').then(null,function(e){say(e.message);});}catch(e){say(e.message);}return true;}
    if(id==='printFilesOpen'){open('files').catch(function(e){say(e.message);});return true;}
    if(id==='pasteBarOpen'){open('files').catch(function(e){say(e.message);});return true;}
    if(id==='settingsOpen'){try{OfficeTools.app().ShowDialog(location.origin+'/settings.html',t('办公工具箱设置'),760,760,false);}catch(e){window.open(location.origin+'/settings.html','_blank');}return true;}
    if(id==='studioOpen'){openStudio();return true;}
    if(id==='toolsOpen'||id==='insertTable'||id==='makeSlides'||id==='openCards'){
      try{open(id==='openCards'?'cards':id==='makeSlides'||id==='insertTable'?'create':'quick').then(null,function(e){say(e.message);});}catch(e){say(e.message);}
      return true;
    }
    if(busy)return true;busy=true;var actionOwner=documentKey();
    fresh().then(function(ok){if(!ok){busy=false;return;}
    OfficeTools.runFromUi(id).then(function(message){try{if(actionOwner===documentKey()){OfficeTools.app().StatusBar=t(message);statusOwner=actionOwner;statusLanguage=lang();}}catch(ignore){}if(id==='capture'||id==='pasteBarCollect'||id==='saveCard'||id==='exportPdf'||id==='insertTransfer'||id==='insertLatest'||id==='backupFile'||id==='saveLinkedModule'||id==='updateLinkedModules'||docfix(id)||/^(没有|当前选区没有|选区内没有)/.test(source(message)))(/^(没有|当前选区没有|选区内没有)/.test(source(message))?say:done)(message);},function(e){var pre=/^(请|选区|当前|没有|两边|表头|这个|已有一个|按 Ctrl|“)/.test(source(e.message));say('未完成：'+e.message+(pre?'':OfficeTools.host()==='et'?'\n如表格已有部分更改，请检查内容；表格中由工具写入的内容可能无法用撤销恢复。':'\n如文档已有部分更改，可使用 WPS 自带的撤销按钮。'));}).then(function(){busy=false;});
    });
    return true;
  };
})();
