// 把 Excel 格子写成在 Excel 里看到的样子（内容工作台读表、按名单批量生成都用这一份）。
// ExcelJS 的 .text 对日期给的是一长串英文（Fri Jan 15 2027 00:00:00 GMT+0000…），金额、百分比给的是没有格式的数，所以按格子的数字格式自己写。
import {named} from './result-names.mjs';
const p2=n=>String(n).padStart(2,'0');
const ERAS=[[Date.UTC(2019,4,1),2019,'R','令','令和'],[Date.UTC(1989,0,8),1989,'H','平','平成'],[Date.UTC(1926,11,25),1926,'S','昭','昭和'],[Date.UTC(1912,6,30),1912,'T','大','大正'],[-Infinity,1868,'M','明','明治']];
const EN_WEEK=[['Sun','Mon','Tue','Wed','Thu','Fri','Sat'],['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday']];
const WEEK={ja:['日','月','火','水','木','金','土'],zh:['日','一','二','三','四','五','六']};
// 按分号分段，引号和反斜杠里的分号不算
function sections(fmt){const out=[''];for(let i=0;i<fmt.length;i++){const c=fmt[i];if(c==='"'){const j=fmt.indexOf('"',i+1),end=j<0?fmt.length:j;out[out.length-1]+=fmt.slice(i,end+1);i=end;}else if(c==='\\'){out[out.length-1]+=c+(fmt[i+1]||'');i++;}else if(c===';')out.push('');else out[out.length-1]+=c;}return out;}
// 拆成“照写的字”和“格式记号”；[$¥-411] 这类取出货币符号，[Red]、[>100] 等去掉，_x、*x 只占位置
function tokens(f){const out=[],lit=s=>{if(s)out.push({lit:s});};let code='';const flush=()=>{if(code)out.push({code});code='';};
  for(let i=0;i<f.length;i++){const c=f[i];
    if(c==='"'){const j=f.indexOf('"',i+1),end=j<0?f.length:j;flush();lit(f.slice(i+1,end));i=end;}
    else if(c==='\\'){flush();lit(f[i+1]||'');i++;}else if(c==='_'||c==='*')i++;
    else if(c==='['){const end=f.indexOf(']',i),body=f.slice(i+1,end<0?f.length:end);if(/^h+$|^m+$|^s+$/i.test(body))code+=body;else if(body[0]==='$'){flush();lit(body.slice(1).split('-')[0]);}i=end<0?f.length:end;}
    else code+=c;}
  flush();return out;}
const isDateCode=t=>t.some(x=>x.code&&/[ydegahs]|m/i.test(x.code.replace(/General|G\/通用格式|G\/標準|標準/gi,'')));
function dateText(d,fmt){if(isNaN(d))return '';const Y=d.getUTCFullYear(),M=d.getUTCMonth()+1,D=d.getUTCDate(),h=d.getUTCHours(),mi=d.getUTCMinutes(),s=d.getUTCSeconds(),plain=Y+'/'+M+'/'+D+(h||mi||s?' '+h+':'+p2(mi):'');
  const list=tokens(sections(String(fmt||''))[0]);if(!list.some(x=>x.code&&/[ydm]|e|h/i.test(x.code)))return plain;
  const era=ERAS.find(e=>d.getTime()>=e[0]),ampm=list.some(x=>x.code&&/am\/pm|上午\/下午|午前\/午後/i.test(x.code)),h12=h%12||12;let out='',lastH=false;
  for(let k=0;k<list.length;k++){if(list[k].lit!==undefined){out+=list[k].lit;continue;}let f=list[k].code;
    while(f){const special=f.match(/^(am\/pm|上午\/下午|午前\/午後)/i);if(special){const [a,b]=special[0].split('/');out+=h<12?a:b;f=f.slice(special[0].length);continue;}
      const run=(f.match(/^(y+|m+|d+|h+|s+|g+|e+|a{3,})/i)||[''])[0];if(!run){out+=f[0];f=f.slice(1);continue;}
      const c=run[0].toLowerCase(),n=run.length;f=f.slice(n);
      if(c==='y')out+=n<=2?p2(Y%100):Y;else if(c==='g')out+=era[Math.min(n,3)+1];else if(c==='e')out+=list.some(x=>x.code&&/g/i.test(x.code))?(n>=2?p2(Y-era[1]+1):Y-era[1]+1):Y;
      else if(c==='a')out+=named(n>=4?'星期':'','','')+named(WEEK.zh,WEEK.ja,EN_WEEK[n>=4?1:0])[d.getUTCDay()]+named('',n>=4?'曜日':'','');
      else if(c==='d')out+=n>=4?named('星期'+WEEK.zh[d.getUTCDay()],WEEK.ja[d.getUTCDay()]+'曜日',EN_WEEK[1][d.getUTCDay()]):n===3?['Sun','Mon','Tue','Wed','Thu','Fri','Sat'][d.getUTCDay()]:n===2?p2(D):D;
      else if(c==='h'){out+=n>=2?p2(ampm?h12:h):ampm?h12:h;lastH=true;continue;}else if(c==='s')out+=n>=2?p2(s):s;
      else{const rest=f+list.slice(k+1).map(x=>x.lit!==undefined?x.lit:x.code).join('');out+=lastH||/^[^a-z]*s/i.test(rest)?(n>=2?p2(mi):mi):n===3?['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][M-1]:n>=2?p2(M):M;}
      lastH=false;}}
  return out.trim()||plain;}
const general=v=>String(Number(v.toPrecision(15)));
function numberText(v,fmt){if(!Number.isFinite(v))return String(v);const all=sections(String(fmt||''));let value=v,index=0;
  if(v<0&&all.length>1&&all[1]!==''){index=1;value=-v;}else if(v===0&&all.length>2)index=2;
  const list=tokens(all[index]),pattern=list.filter(x=>x.code).map(x=>x.code).join('');
  if(!pattern&&list.length)return list.map(x=>x.lit).join('').trim();
  if(!pattern||/General|通用|標準|@/i.test(pattern)||/\?\/|#\/|e[+-]/i.test(pattern)||isDateCode(list))return general(v);
  const digits=pattern.match(/[#0?][#0?,]*(?:\.[#0?]*)?/);if(!digits)return general(v);
  const percent=(pattern.match(/%/g)||[]).length;value*=100**percent;const [int,dec='']=digits[0].split('.'),scale=(int.match(/,+$/)||[''])[0].length;value/=1000**scale;
  const minus=value<0;let abs=Math.abs(Number(value.toPrecision(15)));const max=dec.length,min=(dec.match(/0/g)||[]).length;
  let text=/e/i.test(String(abs))?abs.toFixed(max):Number(Math.round(Number(abs+'e'+max))+'e-'+max).toFixed(max);let [a,b='']=text.split('.');while(b.length>min&&b.endsWith('0'))b=b.slice(0,-1);
  const zeros=(int.match(/0/g)||[]).length;a=a==='0'&&!zeros?'':a.padStart(zeros,'0');if(/,/.test(int.replace(/,+$/,'')))a=a.replace(/\B(?=(\d{3})+(?!\d))/g,',');
  const body=(minus&&/[1-9]/.test(a+b)?'-':'')+a+(b?'.'+b:'');let placed=false;
  return list.map(x=>{if(x.lit!==undefined)return x.lit;const at=x.code.search(/[#0?]/);if(placed||at<0)return x.code.replace(/[#0?,.]/g,'');placed=true;const len=x.code.slice(at).match(/^[#0?,.]+/)[0].length;return x.code.slice(0,at)+body+x.code.slice(at+len).replace(/[#0?,.]/g,'');}).join('').trim();}
export function cellText(cell){let v=cell.value;if(v&&typeof v==='object'&&!(v instanceof Date)&&('formula' in v||'sharedFormula' in v))v=v.result;
  if(v===null||v===undefined)return '';if(v instanceof Date)return dateText(v,cell.numFmt);if(typeof v==='number')return numberText(v,cell.numFmt);if(typeof v==='boolean')return v?'TRUE':'FALSE';
  if(typeof v==='string')return v;if(v.error)return String(v.error);return String(cell.text??'');}
export {dateText,numberText};
