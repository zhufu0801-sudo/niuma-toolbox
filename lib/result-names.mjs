// 保存出来的文件和文件夹叫什么：中文界面用中文名，日文界面用日文名。
// 一台电脑只有一个界面语言，服务每次处理请求前用 useResultLanguage 告诉这里；各工具起名时写 named('中文','日本語')。
let japanese=false;
export function useResultLanguage(isJapanese){japanese=!!isJapanese;}
export const named=(zh,ja)=>japanese?ja:zh;
