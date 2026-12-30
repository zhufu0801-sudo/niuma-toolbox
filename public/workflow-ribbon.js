(function(root){
 let items=[];function forHost(){const host=root.OfficeTools?.host()||'pdf';return items.filter(w=>w.host==='pdf'||w.host===host);}
 root.WorkflowRibbon={slot:id=>forHost()[Number(String(id).replace('flow',''))-1],list:forHost,refresh:async()=>{const before=JSON.stringify(forHost());items=(await LocalApi.post('/api/workflows',{action:'list'})).workflows;root.WorkflowCatalog=items;if(JSON.stringify(forHost())!==before&&root.RedrawRibbon)root.RedrawRibbon();}};
 root.addEventListener('load',()=>root.WorkflowRibbon.refresh().catch(()=>{}));
 // 只认“流程改过了”这一项。别的窗口随便存点什么都会触发 storage，以前每次都重画整个功能区，WPS 会越来越卡（2026-12-30）。
 root.addEventListener('storage',e=>{if(e.key===null||e.key==='officeTools.workflowChanged')root.WorkflowRibbon.refresh().catch(()=>{});});
})(window);
