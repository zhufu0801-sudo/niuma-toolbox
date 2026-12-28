// 找一个能写中文 / 日文的系统字体，给生成 PDF 用。Windows、macOS、Linux 都有候选；可以用 COACH_PDF_FONT 指定（.ttc 可写成 “文件路径#字体名”）。
import fs from 'node:fs';
import path from 'node:path';
import PDFDocument from 'pdfkit';
import {named} from './result-names.mjs';
// 日文界面先用日文字体：微软雅黑里的“直、骨、角”等字是中国的写法，日本人一眼看得出来。
export function fontCandidates(env=process.env,platform=process.platform,japanese=false){
  const list=[],later=[];
  if(env.COACH_PDF_FONT){const [file,family]=String(env.COACH_PDF_FONT).split('#');list.push({file,family:family||undefined});}
  const win=path.win32.join(env.WINDIR||env.SystemRoot||'C:\\Windows','Fonts');
  const w=(f,family)=>list.push({file:platform==='win32'?path.win32.join(win,f):path.join(win,f),family});
  const zh=()=>{w('msyh.ttc','MicrosoftYaHei');w('simhei.ttf');w('simsun.ttc','SimSun');},jaFonts=()=>{w('YuGothM.ttc','YuGothic-Medium');w('meiryo.ttc','Meiryo');w('msgothic.ttc','MS-Gothic');};
  if(platform==='win32'){if(japanese){jaFonts();zh();}else{zh();jaFonts();}}
  if(platform==='darwin'){for(const [f,family] of [['/System/Library/Fonts/PingFang.ttc','PingFangSC-Regular'],['/System/Library/Fonts/Hiragino Sans GB.ttc','HiraginoSansGB-W3'],['/System/Library/Fonts/STHeiti Light.ttc','STHeitiSC-Light'],['/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc','HiraginoSans-W3'],['/Library/Fonts/Arial Unicode.ttf',undefined],['/System/Library/Fonts/Supplemental/Arial Unicode.ttf',undefined]])(japanese&&family!=='HiraginoSans-W3'?later:list).push({file:f,family});}
  const noto=japanese?'NotoSansCJKjp-Regular':'NotoSansCJKsc-Regular',ipa=['/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf',undefined],wqy=[['/usr/share/fonts/truetype/wqy/wqy-microhei.ttc','WenQuanYiMicroHei'],['/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc','WenQuanYiZenHei']];
  for(const [f,family] of [['/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',noto],['/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc',noto],...(japanese?[ipa,...wqy]:[...wqy,ipa])])list.push({file:f,family});
  return [...list,...later];
}
const broken=new Set();
// 返回 {file,family}；都不能用时返回 null。逐个试着让 pdfkit 打开，字体名不对的 .ttc 会被跳过。
// 给了 text 时，选第一个写得出其中每个字的字体（日文字体没有“办、审”，中文字体有的没有假名）；都写不全就用第一个打得开的。
export function findCjkFont(env=process.env,platform=process.platform,{japanese=named(false,true),text=''}={}){
  const need=[...new Set(String(text))].map(c=>c.codePointAt(0)).filter(c=>c>0x2e7f);let first=null;
  for(const c of fontCandidates(env,platform,japanese)){const key=c.file+'#'+(c.family||'');if(!c.file||broken.has(key)||!fs.existsSync(c.file))continue;
    let font;try{const doc=new PDFDocument();doc.font(c.file,c.family);font=doc._font.font;doc.end();}catch{broken.add(key);continue;}
    if(!need.length||need.every(cp=>font.hasGlyphForCodePoint(cp)))return c;first=first||c;}
  return first;
}
