// 试验用：记下本机服务收到的每个请求，看 Mac 版 Office 有没有来取侧栏网页。
import http from 'node:http';import https from 'node:https';import fs from 'node:fs';
for(const m of [http,https]){const emit=m.Server.prototype.emit;m.Server.prototype.emit=function(type,req){if(type==='request')fs.appendFileSync('/tmp/requests.log',new Date().toISOString().slice(11,19)+' '+req.method+' '+req.url.slice(0,160)+' | '+String(req.headers['user-agent']||'').slice(0,90)+'\n');return emit.apply(this,arguments);};}
