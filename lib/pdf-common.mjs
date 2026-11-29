import fs from 'node:fs/promises';import path from 'node:path';
import {readInput,loadPdf,pdfLib,LIMITS,parsePages} from './pdf-tools.mjs';
export {pdfLib,LIMITS,parsePages,readInput};
export async function source(p){const {file,buffer}=await readInput(p);return {file,buffer,doc:await loadPdf(file,buffer)};}
export function selected(doc,pages){return pages?parsePages(pages,doc.getPageCount()):doc.getPageIndices().map(n=>n+1);}
export function number(v,min,max,label){const n=Number(v);if(!Number.isFinite(n)||n<min||n>max)throw Error(label+'：请填写 '+min+'～'+max+' 之间的数字。');return n;}
export async function writeNew(dir,name,buffer){if(!path.isAbsolute(String(dir||'')))throw Error('成品文件夹需要完整位置。');await fs.mkdir(dir,{recursive:true});const ext=path.extname(name),base=path.basename(name,ext).replace(/[\\/:*?"<>|\x00-\x1f]/g,' ').slice(0,100)||'PDF';for(let n=1;n<10000;n++){const p=path.join(dir,base+(n===1?'':'-'+n)+ext);try{await fs.writeFile(p,buffer,{flag:'wx'});return p;}catch(e){if(e.code!=='EEXIST')throw e;}}throw Error('同名文件太多，请换一个成品文件夹。');}
export async function output(doc,opts,label){if(!doc.getPageCount())throw Error('删掉这些页以后就没有页面了。');if(doc.getPageCount()>LIMITS.pages)throw Error('结果超过 '+LIMITS.pages+' 页，请分几次处理。');const bytes=Buffer.from(await doc.save({useObjectStreams:true,updateFieldAppearances:false}));const base=path.basename(opts.path||opts.items?.[0]?.path||opts.paths?.[0]||'PDF',path.extname(opts.path||opts.items?.[0]?.path||opts.paths?.[0]||''));return {path:await writeNew(opts.outputDir,base+'-'+label+'.pdf',bytes),pages:doc.getPageCount(),size:bytes.length};}
export async function canvasModule(){try{const c=await import('@napi-rs/canvas');c.createCanvas(1,1);return c;}catch{return null;}}
export async function requireCanvas(){const c=await canvasModule();if(!c)throw Error('这台电脑没有页面绘图组件；请使用页码列表，盖章请提供透明 PNG 图片。');return c;}
export async function capabilities(){const c=await canvasModule();return {canvas:!!c,render:!!c,blankPages:!!c,stampText:!!c,signatureCleanup:!!c,reason:c?'':'这台电脑没有页面绘图组件；请使用页码列表，盖章请提供透明 PNG 图片。'};}
