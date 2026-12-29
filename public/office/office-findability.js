(function(){
 var input=document.getElementById('officeFeatureSearch'),box=document.getElementById('officeFeatureResults');
 if(!input)return;
 var bar=input.closest?input.closest('.global-search'):null;
 function t(s){return window.OfficeI18n?OfficeI18n.t(s):s;}
 // 搜索框贴在顶上：滚动到某处时，留出它的高度，不然目标会藏在它下面。
 function room(){if(bar)document.documentElement.style.scrollPaddingTop=(bar.offsetHeight+8)+'px';}
 function close(){box.textContent='';room();}
 function note(text){box.textContent='';var p=document.createElement('p');p.textContent=text;box.append(p);room();}
 function flash(row){row.classList.add('found');setTimeout(function(){row.classList.remove('found');},2500);}
 function pick(x){
  if(x.id==='jumpPdfTools'){LocalApi.open('pdf');return;}if(x.id==='jumpWorkflows'){LocalApi.open('workflow');return;}
  if(x.kind==='guide'&&!x.run){note(t(x.steps||x.desc));return;}
  if(window.QuickPanel){close();QuickPanel.open(x.id);return;}
  var label=t(x.runLabel||x.label),row=Array.from(document.querySelectorAll('#tools li')).find(function(n){var b=n.querySelector('b');return b&&b.textContent===label;})||Array.from(document.querySelectorAll('#tools li')).find(function(n){return n.textContent.indexOf(label)>=0;});
  if(!row){note(t(x.steps||x.desc||x.label));return;}
  close();row.scrollIntoView({block:'start'});flash(row);
 }
 input.oninput=function(){
  box.textContent='';var q=input.value.trim();if(!q){room();return;}
  var list=Findability.search(QuickCatalog.list(OfficeTools.host()),q,8);
  if(!list.length){note(t('没有找到对应的功能，换个说法试试。'));return;}
  list.forEach(function(x){var b=document.createElement('button');b.type='button';b.className='search-hit';b.textContent=t(x.label);b.onclick=function(){pick(x);};box.append(b);});room();
 };
 window.OfficeSearch={close:close};room();if(window.addEventListener)window.addEventListener('resize',room);
 const view=new URLSearchParams(location.search).get('view');if(view==='search')input.focus();if(view==='pdf'){const b=document.querySelector('[data-office-view=pdf]');if(b)setTimeout(function(){b.click();},0);}
 document.querySelectorAll('[data-office-view]').forEach(function(b){b.onclick=function(){var view=b.dataset.officeView;document.getElementById('officePdfPane').hidden=view!=='pdf';document.getElementById('officeWorkflowPane').hidden=view!=='workflow';};});
})();
