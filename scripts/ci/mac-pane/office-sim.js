// 假的 office.js：任何对象、方法都有，读出来的是像样的样例。只用来看侧栏网页在 Mac 的浏览器内核里会不会出错，不代表真的 Office。
(function(){
  var HOST=(new URLSearchParams(location.search)).get('simhost')||'Word';
  var P=function(t){return '<w:p><w:r><w:t>'+t+'</w:t></w:r></w:p>';};
  var PKG='<pkg:package><w:document><w:body>'+P('1. 设备更新报告')+P('本月购入3台 NC 机床，合计 1,200 元。')+'<w:sectPr/></w:body></w:document><w:styles><w:style w:styleId="1"><w:pPr/></w:style></w:styles></pkg:package>';
  var V={values:[['订单号','品名','数量'],['001','轴承',12],['001','轴承',12],['002','螺栓',30]],text:'本月购入3台 NC 机床，合计 1,200 元。',formulas:[['订单号','品名','数量'],['001','轴承',12],['001','轴承',12],['002','=1+2',30]],numberFormat:[['@','@','0'],['@','@','0'],['@','@','0'],['@','@','0']],
    rowCount:4,columnCount:3,rowIndex:0,columnIndex:0,cellCount:12,address:'Sheet1!A1:C4',name:'Sheet1',id:'1',isNullObject:false,style:'正文',styleBuiltIn:'Normal',value:PKG,type:'Image',visibility:'Visible',width:200,height:100,left:10,top:10,fontSize:12,tableNestingLevel:0,headerRowCount:0,url:'',length:undefined,then:undefined,toJSON:undefined,count:2,isEmpty:false,hidden:false,rowHidden:false,columnHidden:false,size:12,color:'#000000',bold:false,position:0};
  function make(path,depth){
    var store={},f=function(){};
    return new Proxy(f,{
      get:function(_,k){
        if(typeof k==='symbol')return k===Symbol.toPrimitive?function(h){return h==='number'?1:'样例';}:undefined;
        if(k in store)return store[k];
        if(k==='items'){return store.items=depth>8?[]:[make(path+'.items',depth+1),make(path+'.items',depth+1)];}
        if(k==='text'&&/[Rr]ange|Cells|cell/.test(path)&&HOST==='Excel')return V.values.map(function(r){return r.map(String);});
        if(Object.prototype.hasOwnProperty.call(V,k))return V[k];
        if(k==='sync')return function(){return Promise.resolve();};
        if(k==='load'||k==='untrack'||k==='track')return function(){return undefined;};
        return store[k]=make(path+'.'+String(k),depth+1);
      },
      set:function(_,k,v){store[k]=v;return true;},
      apply:function(){return make(path+'()',depth+1);}
    });
  }
  function run(){var a=[].slice.call(arguments),fn=a[a.length-1];return Promise.resolve().then(function(){return fn(make('context',0));});}
  var E=new Proxy({run:run},{get:function(o,k){return k in o?o[k]:typeof k==='symbol'?undefined:new Proxy({},{get:function(_,x){return typeof x==='symbol'?undefined:String(x);}});}});
  window[HOST]=E;
  var ok={status:'succeeded',value:'文字'};
  window.Office={HostType:{Excel:'Excel',Word:'Word',PowerPoint:'PowerPoint'},PlatformType:{Mac:'Mac'},CoercionType:{Text:'text',Ooxml:'ooxml',Image:'image',Html:'html'},AsyncResultStatus:{Succeeded:'succeeded',Failed:'failed'},EventType:{DocumentSelectionChanged:'s'},FileType:{Pdf:'pdf',Compressed:'compressed'},GoToType:{Index:'index'},Index:{},
    context:{displayLanguage:navigator.language,contentLanguage:'zh-CN',platform:'Mac',host:HOST,diagnostics:{platform:'Mac',host:HOST,version:'16.90'},requirements:{isSetSupported:function(n){return n!=='WordApiDesktop';}},
      document:{url:'/Users/runner/Documents/plan.docx',settings:{get:function(){},set:function(){},saveAsync:function(c){c&&c(ok);}},getSelectedDataAsync:function(t,o,c){(c||o)(ok);},setSelectedDataAsync:function(d,o,c){c=c||o;typeof c==='function'&&c(ok);},addHandlerAsync:function(e,h,c){c&&c(ok);},removeHandlerAsync:function(){},getFileAsync:function(t,o,c){(c||o)({status:'failed',error:{message:'sim'}});},goToByIdAsync:function(){}},ui:{},roamingSettings:{}},
    addin:{showAsTaskpane:function(){return Promise.resolve();},setStartupBehavior:function(){return Promise.resolve();}},actions:{associate:function(){},replaceShortcuts:function(){return Promise.resolve();}},ribbon:{},
    onReady:function(f){var i={host:HOST,platform:'Mac'};if(f)setTimeout(function(){f(i);},0);return Promise.resolve(i);}};
})();
