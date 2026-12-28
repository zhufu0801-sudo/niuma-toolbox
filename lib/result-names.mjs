// 保存出来的文件和文件夹叫什么：中文界面用中文名，日文界面用日文名。
// 一台电脑只有一个界面语言，服务每次处理请求前用 useResultLanguage 告诉这里；各工具起名时写 named('中文','日本語')。
let japanese=false;
export function useResultLanguage(isJapanese){japanese=!!isJapanese;}
export const named=(zh,ja)=>japanese?ja:zh;
// 文件夹、文件名里的时间用电脑当地的时间（toISOString 是格林尼治时间，在日本、中国会差 9、8 小时）。
export function localStamp(date=new Date(),seconds=false){const p=n=>String(n).padStart(2,'0');return ''+date.getFullYear()+p(date.getMonth()+1)+p(date.getDate())+p(date.getHours())+p(date.getMinutes())+(seconds?p(date.getSeconds())+String(date.getMilliseconds()).padStart(3,'0'):'');}
