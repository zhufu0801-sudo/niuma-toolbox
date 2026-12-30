// 保存出来的文件和文件夹叫什么：跟界面语言走，中文界面用中文名，日文界面用日文名，英文界面用英文名。
// 一台电脑只有一个界面语言，服务每次处理请求前用 useResultLanguage 告诉这里；各工具起名时写 named('中文','日本語','English')。
// 第三个不写时，英文界面用 public/i18n-en.js 里的整句翻译。
import fs from 'node:fs';
import vm from 'node:vm';
let language='zh',dictionary=null;
export function useResultLanguage(value){language=value===true?'ja':['ja','en'].includes(value)?value:'zh';}
export const resultLanguage=()=>language;
export function toEnglish(text){
  if(!dictionary){const box={};box.window=box;vm.createContext(box);vm.runInContext(fs.readFileSync(new URL('../public/i18n-en.js',import.meta.url),'utf8'),box);dictionary=box.OfficeI18nEn;}
  return dictionary.translate(text);
}
export const named=(zh,ja,en)=>language==='ja'?ja:language==='en'?(en!==undefined?en:typeof zh==='string'?toEnglish(zh):zh):zh;
// 函数自己收到语言参数时用这个：pick('en','中文','日本語')。
export const pick=(lang,zh,ja,en)=>lang==='ja'?ja:lang==='en'?(en!==undefined?en:toEnglish(zh)):zh;
export const knownLanguage=lang=>lang==='ja'||lang==='en'?lang:'zh';
// 文件夹、文件名里的时间用电脑当地的时间（toISOString 是格林尼治时间，在日本、中国会差 9、8 小时）。
export function localStamp(date=new Date(),seconds=false){const p=n=>String(n).padStart(2,'0');return ''+date.getFullYear()+p(date.getMonth()+1)+p(date.getDate())+p(date.getHours())+p(date.getMinutes())+(seconds?p(date.getSeconds())+String(date.getMilliseconds()).padStart(3,'0'):'');}
