import fs from 'node:fs';
import path from 'node:path';
import {createRequire} from 'node:module';
const fontkit=createRequire(import.meta.url)('fontkit');
export const MISSING_FONT_EXIT=78;
export function glyphFont(codePoint,fonts){
 const found=fonts.find(spec=>spec.font.hasGlyphForCodePoint(codePoint));
 if(!found)throw Object.assign(Error('Missing glyph '+String.fromCodePoint(codePoint)+' U+'+codePoint.toString(16)),{code:'MANUAL_FONT_MISSING'});
 return found;
}
export function fontCandidates(lang,bold=false,{platform=process.platform,env=process.env}={}){
 const dir=env.WINDIR?path.join(env.WINDIR,'Fonts'):'';
 const chinese=platform==='win32'?[[path.join(dir,bold?'msyhbd.ttc':'msyh.ttc'),bold?'MicrosoftYaHei-Bold':'MicrosoftYaHei','Microsoft YaHei']]:[
  ['/System/Library/Fonts/PingFang.ttc',bold?'PingFangSC-Semibold':'PingFangSC-Regular','PingFang SC'],
  ['/System/Library/Fonts/Hiragino Sans GB.ttc',bold?'HiraginoSansGB-W6':'HiraginoSansGB-W3','Hiragino Sans GB'],
  ['/System/Library/Fonts/STHeiti Medium.ttc','STHeitiSC-Medium','Heiti SC']
 ];
 const candidates=platform==='win32'?(lang==='ja'?[[path.join(dir,bold?'YuGothB.ttc':'YuGothM.ttc'),bold?'YuGothic-Bold':'YuGothic-Medium','Yu Gothic'],...chinese]:chinese):platform==='darwin'?(lang==='ja'?[
  [bold?'/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc':'/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc',bold?'HiraginoSans-W6':'HiraginoSans-W3','Hiragino Sans'],...chinese
 ]:chinese):platform==='linux'?[
  // Linux（GitHub、云端）：fonts-noto-cjk。第三项是写进 Word 的字体名，用 Windows 自带的，打开时不会缺字体。
  [path.posix.join('/usr/share/fonts/opentype/noto',bold?'NotoSansCJK-Bold.ttc':'NotoSansCJK-Regular.ttc'),(lang==='ja'?'NotoSansCJKjp-':'NotoSansCJKsc-')+(bold?'Bold':'Regular'),lang==='ja'?'Yu Gothic':'Microsoft YaHei']
 ]:[];
 if(env.MANUAL_FONT)candidates.unshift([env.MANUAL_FONT,undefined,env.MANUAL_FONT_NAME||'Manual CJK']);
 return candidates;
}
export function fontSpec(lang,bold=false,options={}){
 const exists=options.exists||fs.existsSync,open=options.open||fontkit.openSync;
 for(const [file,face,name]of fontCandidates(lang,bold,options)){
  if(!exists(file))continue;
  try{const loaded=open(file,face),font=loaded.fonts?loaded.fonts[0]:loaded;return {file,face:/\.ttc$/i.test(file)?face||font.postscriptName:undefined,name,font};}catch{}
 }
 throw Object.assign(Error('No suitable local CJK font for '+lang+'. Install Microsoft YaHei/Yu Gothic or PingFang/Hiragino, or set MANUAL_FONT and MANUAL_FONT_NAME.'),{code:'MANUAL_FONT_MISSING'});
}
