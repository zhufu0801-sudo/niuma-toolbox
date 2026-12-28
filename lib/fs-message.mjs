// 系统给的读写错误是英文（ENOENT: no such file or directory, stat 'C:\…'），直接显示出来用户看不懂。
// 换成一句中文，说清楚是哪个文件、该怎么办；日文界面用 named 里的日文。
import path from 'node:path';
import {named} from './result-names.mjs';
const TEXT={
  ENOENT:n=>named('找不到文件：'+n+'。可能已经移动、改名或删除，请重新选择。','ファイルが見つかりません：'+n+'。移動・名前変更・削除されていないか確認し、選び直してください。'),
  EBUSY:n=>named('文件正在被别的程序使用：'+n+'。请关掉后再试。','ほかのアプリで使用中です：'+n+'。閉じてから再試行してください。'),
  EPERM:n=>named('没有权限读写：'+n+'。文件可能正开着，或放在受保护的文件夹里。','読み書きできません：'+n+'。開いたままになっていないか、保護されたフォルダーにないか確認してください。'),
  EISDIR:n=>named('这是文件夹，不是文件：'+n,'これはフォルダーです。ファイルを選択してください：'+n),
  ENOTDIR:n=>named('位置不正确：'+n,'場所が正しくありません：'+n),
  ENOSPC:()=>named('磁盘空间不够，请清理后再试。','ディスクの空き容量が足りません。空きを作ってから再試行してください。'),
  ENAMETOOLONG:()=>named('文件名太长，请改短后再试。','ファイル名が長すぎます。短くしてから再試行してください。')
};
TEXT.EACCES=TEXT.EPERM;TEXT.EROFS=TEXT.EPERM;
export function plainFsMessage(text){
  const m=/^(E[A-Z]+): [^,]*(?:, (\w+)(?: '([^']*)')?)?/.exec(String(text||''));if(!m||!TEXT[m[1]])return text;
  return TEXT[m[1]](m[3]?path.win32.basename(m[3]):named('（未知位置）','（不明な場所）'));
}
