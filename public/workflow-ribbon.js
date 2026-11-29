(function(root){
 let items=[];function forHost(){const host=root.OfficeTools?.host()||'pdf';return items.filter(w=>w.host==='pdf'||w.host===host);}
 root.WorkflowRibbon={slot:id=>forHost()[Number(String(id).replace('flow',''))-1],list:forHost,refresh:async()=>{items=(await LocalApi.post('/api/workflows',{action:'list'})).workflows;root.WorkflowCatalog=items;try{root.OfficeTools.app()?.RibbonUI?.Invalidate();}catch{}}};
 root.addEventListener('load',()=>root.WorkflowRibbon.refresh().catch(()=>{}));root.addEventListener('storage',()=>root.WorkflowRibbon.refresh().catch(()=>{}));
})(window);
