import {mergePdfs,pickPages,splitPdf,imagesToPdf,pdfToImages,pdfInfo} from './pdf-tools.mjs';
import {organize,interleave,folderItems} from './pdf-pages.mjs';import {overlay} from './pdf-overlay.mjs';
import {clearInfo,compress,extractText,extractImages,blankPages,renderPages,previewOverlay} from './pdf-content.mjs';import {capabilities,requireCanvas} from './pdf-common.mjs';
import {pdfMessageJa} from './pdf-messages-ja.mjs';
const actions={merge:mergePdfs,pick:pickPages,split:splitPdf,'images-to-pdf':imagesToPdf,'to-images':async o=>{await requireCanvas();return pdfToImages(o);},info:pdfInfo,organize,interleave,watermark:overlay,pageNumbers:overlay,headerFooter:overlay,stamp:overlay,signature:overlay,clearInfo,compress,extractText,extractImages,blankPages,preview:renderPages,previewOverlay,capabilities,folder:async o=>({items:await folderItems(o.folder)})};
export const PDF_ACTIONS=Object.keys(actions);
// 日文界面：出错的话、结果里的提醒都换成日文。
export async function runPdfAction(opts){
  if(!actions[opts.action]){const e=Error(opts.lang==='en'?'This function does not exist.':opts.lang==='ja'?'この機能はありません。':'没有这个功能。');e.status=404;throw e;}
  try{const r=await actions[opts.action](opts);if(opts.lang==='ja'&&r)for(const k of ['message','warning'])if(r[k])r[k]=pdfMessageJa(r[k],r[k]);return r;}
  catch(e){if(opts.lang==='ja')e.message=pdfMessageJa(e.message);throw e;}
}
