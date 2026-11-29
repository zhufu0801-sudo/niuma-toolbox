(function(){
 var input=document.getElementById('officeFeatureSearch'),box=document.getElementById('officeFeatureResults');
 if(!input)return;
 function t(s){return window.OfficeI18n?OfficeI18n.t(s):s;}
 input.oninput=function(){box.textContent='';var items=QuickCatalog.list(OfficeTools.host());var list=Findability.search(items,input.value,8);if(!list.length&&input.value){var p=document.createElement('p');p.textContent=t('看全部功能');box.append(p);list=items.slice(0,3);}list.forEach(function(x){var b=document.createElement('button');b.textContent=t(x.label);b.onclick=function(){if(x.id==='jumpPdfTools'){LocalApi.open('pdf');return;}if(x.id==='jumpWorkflows'){LocalApi.open('workflow');return;}if(x.kind==='guide'){box.textContent=t(x.steps||x.desc);return;}if(window.QuickPanel){QuickPanel.open(x.id);return;}var links=Array.from(document.querySelectorAll('#tools li'));var row=links.find(function(n){return n.textContent.indexOf(t(x.label))>=0;});if(row)row.scrollIntoView({block:'start'});};box.append(b);});};
 const view=new URLSearchParams(location.search).get('view');if(view==='search')input.focus();if(view==='pdf'){const b=document.querySelector('[data-office-view=pdf]');if(b)setTimeout(function(){b.click();},0);}
 document.querySelectorAll('[data-office-view]').forEach(function(b){b.onclick=function(){var view=b.dataset.officeView;document.getElementById('officePdfPane').hidden=view!=='pdf';document.getElementById('officeWorkflowPane').hidden=view!=='workflow';};});
})();
