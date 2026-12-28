(function(root){
 'use strict';
 // Every page shares one recovery layer. Only same-origin, authenticated API
 // requests can be replayed, and only after the server rejects their token.
 var original=root.fetch;if(!original)return;var renewing=null,active=0;
 function session(){if(!renewing)renewing=original.call(root,'/api/session',{cache:'no-store'}).then(function(r){if(!r.ok)throw Error('后台服务暂时无法连接');return r.json();}).finally(function(){renewing=null;});return renewing;}
 function local(url){try{var u=new URL(typeof url==='string'?url:url.url,root.location.href);return u.origin===root.location.origin&&u.pathname.indexOf('/api/')===0&&u.pathname!=='/api/session';}catch(e){return false;}}
 root.fetch=function(url,options){options=options||{};var headers=new Headers(options.headers||(typeof url==='object'&&url.headers)||{}),retry=local(url)&&headers.has('X-Coach-Token');active++;
  return original.call(root,url,options).then(async function(r){if(!retry||r.status!==403)return r;var data;try{data=await r.clone().json();}catch(e){return r;}if(data.code!=='AUTH_EXPIRED'&&!/本机连接.*(失效|过期|校验失败)/.test(data.error||''))return r;
   var s=await session();headers.set('X-Coach-Token',s.token);return original.call(root,url,Object.assign({},options,{headers:headers}));
  }).finally(function(){active--;});
 };
 var dirty=false,baseline='',reloaded=false;
 if(root.document){document.addEventListener('input',function(e){if(e.isTrusted)dirty=true;});document.addEventListener('submit',function(){dirty=false;});}
 // Windows 的“复制文件地址”会带一对引号（"C:\\资料\\报价.pdf"），直接粘贴会被当成找不到的文件：粘到单行格子和标了 data-paths 的格子时去掉引号。
 function cleanPaths(text){var lines=String(text||'').split(/\r?\n/),changed=false;lines=lines.map(function(line){var m=/^\s*"((?:[A-Za-z]:[\\/]|\\\\|\/)[^"]*)"\s*$/.exec(line);if(!m)return line;changed=true;return m[1];});return changed?lines.join('\n'):null;}
 if(root.document)document.addEventListener('paste',function(e){var el=e.target;if(!el||e.defaultPrevented||!e.clipboardData||!(el.tagName==='INPUT'&&/^(text|search|)$/.test(el.type||'')||el.dataset&&el.dataset.paths!==undefined))return;var clean=cleanPaths(e.clipboardData.getData('text/plain'));if(clean===null)return;e.preventDefault();if(!document.execCommand('insertText',false,clean)){el.setRangeText(clean,el.selectionStart,el.selectionEnd,'end');el.dispatchEvent(new Event('input',{bubbles:true}));}});
 async function check(){if(active||dirty||reloaded||!root.document||document.visibilityState==='hidden')return;try{var r=await original.call(root,'/version.json',{cache:'no-store'});if(!r.ok)return;var v=(await r.json()).version;if(!baseline){baseline=v;return;}if(v&&v!==baseline){reloaded=true;root.location.reload();}}catch(e){}}
 root.ServiceClient={cleanPaths:cleanPaths,session:session,check:check,idle:function(){return !active;},saved:function(){dirty=false;}};
 if(typeof setInterval==='function'&&root.document){check();setInterval(check,10000);}
})(window);
