(function(root){
 const f=(key,zh,ja,type,value,options)=>({key,zh,ja,type:type||'text',value,options});
 const pages=f('pages','页码范围（留空为全部）','ページ範囲（空欄はすべて）');
 const pos=f('position','位置','位置','select','bottom-center',[['top-left','左上','左上'],['top-center','上中','上中央'],['top-right','右上','右上'],['bottom-left','左下','左下'],['bottom-center','下中','下中央'],['bottom-right','右下','右下']]);
 const place=[pages,f('image','印章 / 签名 PNG 图片位置','印影 / 署名 PNG の場所','file'),f('sizeMm','尺寸（毫米）','サイズ（mm）','number',18),f('position','位置','位置','select','bottom-right',[['bottom-right','右下','右下'],['top-right','右上','右上'],['center','页面中间','ページ中央']]),f('offsetX','左右偏移（毫米）','左右の移動（mm）','number',0),f('offsetY','上下偏移（毫米）','上下の移動（mm）','number',0)];
 root.PdfOptions=[
 {id:'merge',zh:'合并 PDF',ja:'PDF 結合',multi:true,fields:[f('bookmarks','按文件名加书签','ファイル名のしおり','checkbox',true),f('a4','统一 A4','A4 に統一','checkbox'),f('pageNumbers','合并后加页码','結合後にページ番号','checkbox')]},
 {id:'interleave',zh:'扫描件双面合并',ja:'両面スキャンの結合',multi:true,fields:[f('back','反面 PDF（已经加了正反两个文件时空着）','裏面の PDF（表と裏の 2 つを追加した場合は空欄）','file'),f('reverseBack','反面倒序','裏面を逆順にする','checkbox',true)]},
 {id:'organize',zh:'页面整理',ja:'ページ整理',fields:[]},
 {id:'compress',zh:'压缩',ja:'圧縮',fields:[f('level','压缩程度','圧縮レベル','select','standard',[['high','高清','高画質'],['standard','标准','標準'],['small','最小','最小']])]},
 {id:'watermark',zh:'水印',ja:'透かし',fields:[pages,f('text','水印文字','透かし文字','text','副本'),f('image','图片水印位置（可选）','画像の場所（省略可）','file'),f('opacity','透明度（0.1～0.6）','不透明度（0.1～0.6）','number',.2),f('angle','角度','角度','select',45,[[0,'0°','0°'],[45,'45°','45°']]),f('fontSize','字号','文字サイズ','number',40),f('width','图片宽度（点）','画像の幅（pt）','number',120),f('tile','平铺','繰り返し','checkbox')]},
 {id:'pageNumbers',zh:'页码',ja:'ページ番号',fields:[pages,f('format','页码格式','番号の書式','select','{n}/{N}',[['第 {n} 页 共 {N} 页','第 n 页 共 N 页','n / N（中国語の表記）'],['- {n} -','- n -','- n -'],['{n}/{N}','n/N','n/N'],['{n}','n','n'],['{n} / {N} ページ','n / N（日文“ページ”）','n / N ページ']]),pos,f('start','起始页码','開始番号','number',1),f('skip','跳过前几页','先頭から除外するページ数','number',0)]},
 {id:'headerFooter',zh:'页眉页脚',ja:'ヘッダー / フッター',fields:[pages,f('text','文字（支持 {文件名}、{日期}）','文字（{ファイル名}、{日付} が使えます）'),pos,f('fontSize','字号','文字サイズ','number',10)]},
 {id:'stamp',zh:'盖章 / 骑缝章',ja:'押印 / 割印',fields:[...place,f('text','生成印章文字（可选）','生成する印影の文字（省略可）'),f('shape','印章形状','印影の形','select','round',[['round','圆章','丸印'],['square','方章','角印']]),f('perforation','骑缝章','割印','checkbox'),f('heightMm','骑缝章高度（毫米）','割印の高さ（mm）','number',40)]},
 {id:'signature',zh:'签名',ja:'署名',fields:place},
 {id:'clearInfo',zh:'清除文件信息',ja:'ファイル情報を消去',fields:[]},
 {id:'extractText',zh:'提取文字',ja:'テキスト抽出',fields:[]},
 {id:'extractImages',zh:'提取图片',ja:'画像抽出',fields:[]},
 {id:'blankPages',zh:'去空白页',ja:'空白ページ削除',fields:[],render:true},
 {id:'pick',zh:'提取 / 删除页',ja:'ページ抽出 / 削除',fields:[pages,f('mode','处理方式','処理方法','select','keep',[['keep','提取','抽出'],['remove','删除','削除']])]},
 {id:'split',zh:'拆分',ja:'分割',fields:[f('every','每几页一个文件','何ページずつ','number',1),f('ranges','自定义分段（可选）','範囲を指定（省略可）')]},
 {id:'to-images',zh:'PDF 转图片',ja:'PDF から画像',render:true,fields:[pages,f('dpi','清晰度','解像度','select',150,[[150,'150 dpi','150 dpi'],[200,'200 dpi','200 dpi']])]},
 {id:'images-to-pdf',zh:'图片转 PDF',ja:'画像から PDF',multi:true,fields:[f('size','页面尺寸','ページサイズ','select','A4',[['A4','A4','A4'],['fit','和图片一样大','画像に合わせる']])]}
 ];
 root.PdfOptionForm={build:function(container,fields,lang,values,pick){const tr=(zh,ja)=>lang==='ja'?ja:lang==='en'&&root.OfficeI18nEn?root.OfficeI18nEn.translate(String(zh)):zh;container.textContent='';for(const f of fields){const label=document.createElement('label'),input=document.createElement(f.type==='select'?'select':'input');label.textContent=tr(f.zh,f.ja);input.dataset.key=f.key;input.type=f.type==='file'?'text':f.type;input.step='any';if(f.type==='file')input.dataset.paths='';if(f.type==='checkbox')label.className='check';if(f.options)for(const [v,zh,ja]of f.options){const o=document.createElement('option');o.value=v;o.textContent=tr(zh,ja);input.append(o);}const value=values&&values[f.key]!==undefined?values[f.key]:f.value;if(f.type==='checkbox')input.checked=!!value;else input.value=value??'';f.type==='checkbox'?label.prepend(input):label.append(input);if(f.type==='file'&&pick){const b=document.createElement('button');b.type='button';b.textContent=tr('选择','選択');b.onclick=async()=>{const paths=await pick();if(paths.length)input.value=paths[0];};label.append(b);}container.append(label);}},values:function(container){const out={};container.querySelectorAll('[data-key]').forEach(i=>{out[i.dataset.key]=i.type==='checkbox'?i.checked:i.type==='number'?Number(i.value):i.dataset.paths===undefined?i.value:i.value.trim().replace(/^"(.*)"$/,'$1');});return out;}};
})(window);
