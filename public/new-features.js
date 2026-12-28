(function(root){
 const version='0.17.0',key='officeTools.new.'+version;let state;try{state=JSON.parse(localStorage.getItem(key)||'null')||{first:Date.now(),seen:[],dismissed:false};}catch{state={first:Date.now(),seen:[],dismissed:false};}
 function save(){try{localStorage.setItem(key,JSON.stringify(state));}catch{}}
 function unseen(id){return Date.now()-state.first<30*86400000&&!state.seen.includes(id);}
 function open(id){if(!state.seen.includes(id))state.seen.push(id);save();LocalApi.open(id==='workflow'?'workflow':'pdf',id==='merge'?'merge':'');}
 root.NewFeatures={unseen,open,mark:function(id){if(!state.seen.includes(id))state.seen.push(id);save();}};save();
 if(state.dismissed)return;const host=document.querySelector('main');if(!host)return;const card=document.createElement('section');card.className='tool-card';card.id='newFeatures017';const h=document.createElement('h2');h.textContent='0.17.0 这次新增';card.append(h);const hint=document.createElement("p");hint.textContent="PDF 工具可以从右键菜单、桌面图标或 WPS 的“PDF 与流程”打开。Windows 11 的右键菜单要先点“显示更多选项”。";card.append(hint);const row=document.createElement('div');row.className='nf-row';for(const [id,label]of [['pdf','打开 PDF 工作台'],['merge','合并 PDF'],['workflow','打开工作流']]){const b=document.createElement('button');b.type='button';b.textContent=label;b.onclick=()=>open(id);row.append(b);}const close=document.createElement('button');close.type='button';close.textContent='不再显示';close.onclick=()=>{state.dismissed=true;save();card.remove();};row.append(close);card.append(row);host.prepend(card);
})(window);
