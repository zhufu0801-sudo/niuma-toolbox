(function(root){
 'use strict';
 var aliases={
  protectedViewHelp:[['按钮是灰的','点不了','不能编辑'],['ボタンが押せない','ボタンが灰色','編集できない']],
  unsupportedHostHelp:[['在线文档没有工具箱','智能表格工具箱','云文档工具箱'],['オンライン文書で使う','スマート文書','クラウドでツールが出ない']],
  jumpPdfTools:[['打开PDF','PDF里找不到工具箱','合并PDF','拼起来','合成一个','加页码','盖章','骑缝','加水印','pdf太大','太大发不出去','转方向','倒过来了','签名','去空白页'],['PDFでツールが出ない','PDFを開く','PDF結合','ページ番号を付けたい','透かし','押印','割印','圧縮','回転','空白ページ','署名']],
  jumpWorkflows:[['流程','自动按顺序做','一键完成几步'],['ワークフロー','順番に実行','まとめて処理']],
  compareRanges:[['两个表对一下','两表核对','找不一样'],['二つの表を照合','表の違い','データ比較']],
  deleteBlankPages:[['删掉空白的页','删除空白页','最后一页不要'],['空白ページを消す','白紙を削除','最後のページを削除']],
  removeDuplicates:[['重复的删掉','删除重复行','名字重复'],['重複を消す','ダブり削除','同じ行を削除']],
  textToNumber:[['数字不能加','文本转数字','绿三角'],['文字列を数値に','数字が計算できない','緑の三角']],
  trimCells:[['空格太多','清理空格','去掉多余空格'],['余分なスペース','空白を取り除く','スペース削除']],
  fitColumns:[['文字显示不全','列太窄','自动列宽'],['列幅を広げる','文字が見切れる','幅を自動調整']],
  jumpPostal:[['邮编查地址','地址查邮编','日本邮政编码'],['郵便番号から住所','住所から郵便番号','郵便検索']],
  bodyFormat:[['格式乱','弄整齐','统一格式'],['書式がバラバラ','本文を整える','書式を統一']],
  ocrImage:[['图片里的字','截图转文字','照片识字'],['画像の文字','文字起こし','写真から文字']],
  pdfToWord:[['pdf改字','pdf变word','扫描件编辑'],['PDFを編集','PDFからWord','スキャンを文字に']],
  exportPdf:[['存成pdf','转成pdf','导出pdf'],['PDFにする','PDFで保存','PDF出力']],
  mergeSheets:[['多个表合起来','多表合并','工作表拼一起'],['シートを結合','複数シートをまとめる','表を一つに']],
  payrollSlips:[['生成工资条','工资拆给每个人','工资单'],['給与明細を作る','給料明細','一人ずつ明細']],
  sheetCheck:[['表格哪里有错','检查表格','表格体检'],['表をチェック','シートの問題','表の診断']],
  formulaAssistant:[['不会写公式','帮我算合计','用中文写公式'],['数式が分からない','合計を計算','言葉から数式']],
  removeBlankParas:[['删空行','空行太多','删除多余段落'],['空行を消す','余計な改行','空段落を削除']],
  toc:[['生成目录','自动目录','标题做目录'],['目次を作る','自動目次','見出しから目次']],
  rmbUpper:[['金额大写','数字变汉字','人民币大写'],['金額を大字に','漢数字の金額','人民元の大字']],
  unifyDeckFont:[['幻灯片字体统一','PPT字体不一样','全部页统一字体'],['スライドのフォント統一','文字の書体をそろえる','全ページ同じフォント']],
  backupFile:[['怕改坏','保存副本','备份当前文件'],['バックアップ','コピーを保存','変更前に保存']],
  docHistory:[['找以前版本','改坏了恢复','历史版本'],['前のバージョン','履歴を開く','元に戻したい']],
  jumpMask:[['隐藏个人信息','数据脱敏','给AI前打码'],['個人情報を隠す','マスキング','伏せ字にする']],
  wordToPpt:[['word做ppt','文档变幻灯片','文字转演示'],['Wordからスライド','文書をPPTに','文章からプレゼン']]
 };
 // 英文的说法。别的工具用界面上的英文名称和说明来找。
 var english={
  protectedViewHelp:['buttons are gray','cannot click','cannot edit'],
  unsupportedHostHelp:['online document no toolbox','google docs','cloud document'],
  jumpPdfTools:['open pdf','merge pdf','combine pdf','join pdf','page numbers pdf','stamp','seal','watermark pdf','pdf too large','compress pdf','shrink pdf','rotate pdf','sign pdf','signature','blank pages pdf','split pdf','extract pages'],
  jumpWorkflows:['workflow','run steps in order','batch steps','automate'],
  compareRanges:['compare two tables','find differences','reconcile'],
  deleteBlankPages:['delete blank page','remove blank page','empty page','last page'],
  removeDuplicates:['remove duplicates','duplicate rows','dedupe','unique'],
  textToNumber:['text to number','sum is zero','numbers stored as text','convert to number'],
  trimCells:['extra spaces','trim spaces','clean spaces'],
  fitColumns:['column width','####','autofit columns'],
  jumpPostal:['postal code','zip code','japanese address'],
  bodyFormat:['format body text','font and line spacing','document layout'],
  ocrImage:['ocr','text from picture','image to text','screenshot to text','scan to text'],
  pdfToWord:['pdf to word','edit pdf','convert pdf'],
  exportPdf:['save as pdf','convert to pdf','export pdf','word to pdf'],
  mergeSheets:['merge sheets','combine sheets','combine workbooks','merge excel files'],
  payrollSlips:['payslip','pay slip','salary slip'],
  sheetCheck:['check spreadsheet','find errors','sheet problems'],
  formulaAssistant:['write a formula','formula help','sum','total','vlookup'],
  removeBlankParas:['remove empty paragraphs','delete empty lines','blank lines'],
  toc:['table of contents','contents','toc'],
  rmbUpper:['chinese capitals','rmb in words'],
  unifyDeckFont:['same font on all slides','unify fonts','slide fonts'],
  backupFile:['backup','back up','save a copy'],
  docHistory:['previous version','version history','restore','recover'],
  jumpMask:['hide personal information','mask data','redact','anonymize'],
  wordToPpt:['word to powerpoint','word to slides','document to presentation']
 };
 function dict(s){return (root.OfficeI18nJa||{})[s]||s||'';}
 function keywords(x){var id=x.run||x.id,a=aliases[id];if(a)return {zh:a[0],ja:a[1]};var l=x.label||id,d=x.desc||x.steps||l,j=dict(l),jd=dict(d);return {zh:[l,d===l?'我想'+l:d,l+'怎么用'],ja:[j,jd===j?j+'したい':jd,j+'の使い方']};}
 function normal(s){return String(s||'').toLowerCase().replace(/[\s、，。！？!?·↔\/\\_-]+/g,'');}
 // 英文按单词找：“remove duplicates”“duplicates”“merge pdfs”都要找得到，单复数不分。
 var SKIP=/^(?:a|an|the|to|of|in|on|and|or|for|my|i|how|do|can|is|it|this|with|from|into|want|please)$/;
 function stem(w){return w.length>3?w.replace(/ies$/,'y').replace(/([^s])s$/,'$1'):w;}
 function tokens(s){return String(s||'').toLowerCase().split(/[^a-z0-9#]+/).filter(Boolean).map(stem);}
 function toEnglish(s){var E=root.OfficeI18nEn;return s&&E?E.translate(s):'';}
 function scoreEnglish(x,q){var raw=tokens(q),want=raw.filter(w=>!SKIP.test(w));if(!want.length)want=raw;if(!want.length)return 0;
  var id=x.run||x.id,names=[toEnglish(x.label),toEnglish(x.runLabel)].filter(Boolean),also=english[id]||[],phrase=want.join(' ');
  var clean=s=>tokens(s).filter(w=>!SKIP.test(w)).join(' ');if(names.some(s=>clean(s)===phrase))return 300;if(also.some(s=>clean(s)===phrase))return 290;
  var hit=words=>want.filter(w=>words.some(h=>h===w||w.length>1&&h.indexOf(w)===0)).length,label=tokens(names.join(' ')),extra=tokens(also.join(' ')),all=label.concat(extra,tokens([toEnglish(x.desc),toEnglish(x.steps)].join(' ')));
  if(hit(label)===want.length)return 240;if(also.some(s=>hit(tokens(s))===want.length))return 225;if(hit(all)===want.length)return 150;
  var part=hit(all)/want.length;return part>=.5?Math.round(80*part+20*hit(label)/want.length):0;}
 function score(x,q){var main=scoreWords(x,q);return /[a-z]/i.test(q)&&!/[\u3040-\u30ff\u4e00-\u9fff]/.test(q)?Math.max(main,scoreEnglish(x,q)):main;}
 function scoreWords(x,q){var k=keywords(x),n=normal(q);if(!n)return 0;var label=[x.label,dict(x.label)].map(normal);if(label.includes(n))return 300;
  // 方法卡代替了同一个工具时，用工具自己的名字也要搜得到（“表格美化”“去水印”）。
  var own=x.runLabel?[x.runLabel,dict(x.runLabel)]:[],ownText=own.map(normal);if(ownText.includes(n))return 295;if(ownText.some(w=>w.includes(n)))return 235;var words=k.zh.concat(k.ja).map(normal);if(words.includes(n))return 290;if(words.some(w=>w&&w.includes(n)))return 230;
  var short=n.replace(/怎么样|怎么|帮我|一下|我想|我要|请问|能不能|的|了|どうやって|したい|たい|ください|を|に|の/g,'');if(short.length>1&&words.some(w=>w.includes(short)))return 210;
  var hay=normal([x.label,x.desc,x.steps,x.keywords,dict(x.label),dict(x.desc)].concat(own,words).join(' '));var hit=0,count=0;for(var i=0;i<short.length-1;i++){count++;if(hay.includes(short.slice(i,i+2)))hit++;}return count&&hit/count>=.5?Math.round(100*hit/count):0;
 }
 function search(items,q,n){return items.map(x=>({x:x,s:score(x,q)})).filter(o=>o.s>0).sort((a,b)=>b.s-a.s).slice(0,n||items.length).map(o=>o.x);}
 function location(x){var id=x.run||x.id,map=root.ToolLocations||{};if(id==='jumpPdfTools'||id==='jumpWorkflows')return 'PDF 与流程';return map[id]||'找功能';}
 root.Findability={keywords:keywords,score:score,search:search,location:location};
})(window);
