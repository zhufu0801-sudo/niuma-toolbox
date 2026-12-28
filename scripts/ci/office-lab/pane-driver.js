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
  L.look=function(){return {url:location.pathname+location.search,lang:document.documentElement.lang,title:txt(document.querySelector('h1')),host:txt(document.getElementById('hostLine')),buttons:[].slice.call(document.querySelectorAll('button')).filter(vis).length,first:[].slice.call(document.querySelectorAll('#tools li b, #qhList .qh-open strong')).filter(vis).slice(0,8).map(txt)};};
  window.__lab=L;return 'ready';
})()
