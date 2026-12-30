/* Field ownership and deterministic, row-order independent reconciliation. */
(() => {
'use strict';
const sheets=['库存明细','辅料未提供'];
const status='周同步状态', archived='已移出';
const keys=['外销合同号','工厂订单号','业务产品编码'];
const codes=['库存明细','辅料未提供'];
const owned=('业务员 驻厂 理单员 拆分 供方简称 工厂订单号 采购下单日期 外销合同号 产品大类 工厂编码 业务产品编码 订单数量 业务交期 辅料下发状态 面板送货状态 评审交期 排单周数 排单月份 辅料到厂状态 钣金 喷涂 组装 已组装 预计完货时间 预计完货周数 预计验货时间 验货状态 订单状态 工厂入库时间 订单异常 面板到厂时间 实际验货时间 指令单交期 真实装柜日 真实出货数量 剩余出货数量').split(' ');
const protect=['业务反馈发货时间','业务反馈辅料提供时间','业务辅料下发时间','部门','今日会议','库存时长','订单备注'];
// The export includes these production fields on both tabs from week 52.
// Only the inventory table owns them, even if the supply table has namesakes.
const inventoryOnly=new Set(['辅料到厂状态','钣金','喷涂','组装','已组装']);
const excluded=(sheet,field)=>sheet==='辅料未提供' && inventoryOnly.has(field);
const required=[...keys,'业务员','订单数量','剩余出货数量','订单状态'];
const dates=new Set('采购下单日期 业务交期 评审交期 预计完货时间 预计验货时间 工厂入库时间 面板到厂时间 实际验货时间 指令单交期 真实装柜日'.split(' '));
const numeric=new Set('拆分 订单数量 排单周数 排单月份 预计完货周数 真实出货数量 剩余出货数量'.split(' '));
const known=new Set([...owned,...protect,status]);
const aliases=new Map(Object.entries({
 '业务产品编号':'业务产品编码','预计验货日':'预计验货时间','发货指令单交期':'指令单交期','验货.':'验货状态','验货':'验货状态',
 '订单异常状态':'订单异常'
}));
// Only collapse known group/column pairs. A free-form collaboration column ending
// in e.g. "订单状态" must not be taken for a writable system field.
const groupedHeaders=[
 ['月份','排单月份'],['预计完货日','预计完货时间'],['周数','预计完货周数'],
 ['预计验货日','预计验货时间'],['验货','验货状态'],['状态','订单状态'],['备注','订单备注'],
 ['周数','排单周数'],['产品','产品大类'],['数量','订单数量'],['辅料','辅料下发状态'],
 ['面板','面板送货状态'],['辅料','辅料到厂状态'],['工厂入库日','工厂入库时间'],
 ['异常','订单异常'],['验货时间','实际验货时间'],['指令单日','发货指令单交期'],
 ['已出口','真实出货数量'],['剩余','剩余出货数量']
];
for(const [parent,leaf] of groupedHeaders){
 for(const sep of ['','-','—','–','_','.','。','·',':','/','|']){
   aliases.set(parent+sep+leaf,aliases.get(leaf)||leaf);
 }
}
const text=x=>String(x??'').trim(), norm=x=>text(x).replace(/[\s\u200B\uFEFF]/g,'');
function sheetName(n) {
 const s=norm(n);
 if (s==='库存明细'||s==='可发货库存明细') return codes[0];
 if (/^辅料(?:[未位]提供|未供应)(?:明细)?(?:表)?$/.test(s)) return codes[1];
 return '';
}
// Weekly exports can rename the stock tab. Do not expand Feishu write targets.
function excelSheetName(n){
 return norm(n)==='可发货订单' ? codes[0] : sheetName(n);
}
function fieldName(n){
 const s=norm(n).normalize('NFKC');
 return aliases.get(s)||(known.has(s)?s:'');
}
function canonical(k,v){
 const s=text(v);
 if(!s) return '';
 if (dates.has(k)) {
   if(/^\d{5}(\.\d+)?$/.test(s) && +s>=20000&& +s<90000)
     return new Date((Math.floor(+s)-25569)*86400000).toISOString().slice(0,10);
   const t=s.match(/^(\d{4})[.年/-](\d{1,2})[.月/-](\d{1,2})日?(?:[T\s].*)?$/);
   if(t){
     const z=t[1]+'-'+t[2].padStart(2,'0')+'-'+t[3].padStart(2,'0');
     if(!Number.isNaN(Date.parse(z))&&new Date(z).toISOString().startsWith(z))return z;
   }
   return s;
 }
 if(numeric.has(k)&&/^-?(?:\d+(?:\.\d+)?|\d{1,3}(?:,\d{3})+(?:\.\d+)?)$/.test(s)) return String(Number(s.replaceAll(',','')));
 return s.replace(/\r\n?/g,'\n');
}
function keyOf(v) {return JSON.stringify(keys.map(k=>v[k]));}
function index(data) {
 const groups=new Map();
 for(const row of data.rows){
  const k=keyOf(row.v);
  if(!groups.has(k))groups.set(k,[]);
  groups.get(k).push(row);
 }
 return groups;
}
function workbook(raw){
 const out={};
 for(const [name,table] of Object.entries(raw)){
  const s=excelSheetName(name);
  if(!s)continue;
  if(out[s])throw Error('有两张工作表都对应「'+s+'」，请核对后只保留一张完整明细表。');
  const start=table.slice(0,10).findIndex(row=>keys.every(k=>row.map(fieldName).includes(k)));
  if(start<0)throw Error(s+' 找不到完整的合同号、工厂订单号和业务产品编码表头。');
  const header=table[start].map(fieldName);
  const ignored=owned.filter(k=>excluded(s,k)&&header.includes(k));
  const present=owned.filter(k=>!excluded(s,k)&&header.includes(k));
  for(const k of present)if(header.lastIndexOf(k)!==header.indexOf(k))throw Error(s+' 出现重复字段「'+k+'」。');
  const missing=required.filter(k=>!present.includes(k));
  if(missing.length)throw Error(s+' 缺少 '+missing.join('、')+'，请使用公司系统的完整周报。');
  const rows=[];
  for(let i=start+1;i<table.length;i++){
   const rawrow=table[i]||[];
   if(!rawrow.some(x=>text(x)))continue;
   const v={};
   for(const k of present)v[k]=canonical(k,rawrow[header.indexOf(k)]);
   if(keys.some(k=>!v[k]))throw Error(s+' 第 '+(i+1)+' 行的匹配编号不完整。已暂停整批处理。');
   rows.push({pos:i+1,v});
  }
  if(!rows.length)throw Error(s+' 为空，已暂停整批处理。');
  out[s]={name:s,rows,fields:present,archived:[],ignored,skipped:table[start].filter(x=>text(x)&&!owned.includes(fieldName(x))).map(text)};
 }
 for(const s of sheets)if(!out[s])throw Error('缺少「'+s+'」工作表。'+(s===codes[0]?'也可使用「可发货订单」或「可发货库存明细」。':'')+'请选择包含两张完整明细表的文件。');
 return out;
}
function summary(book){
 return sheets.map(s=>{
  const g=[...index(book[s]).values()].filter(v=>v.length>1);
  return {s,n:book[s].rows.length,dup:g.length,dupN:g.reduce((n,a)=>n+a.length,0)};
 });
}
const describe=rows=>rows.map(r=>r.pos).join('、')||'—';
function plan(old,current,{clear=false}={}){
 const items=[],info=[];
 for(const s of sheets){
  const before=old[s],after=current[s],a=index(before),b=index(after);
  const retired=index({rows:before.archived||[]});
  const shared=after.fields.filter(f=>before.fields.includes(f));
  const addedFields=after.fields.filter(f=>!before.fields.includes(f));
  const absent=before.fields.filter(f=>!after.fields.includes(f));
  if(!required.every(k=>shared.includes(k)))throw Error('请核对「'+s+'」的必要字段。');
  let both=0;
  for(const id of new Set([...b.keys(),...a.keys()])){
    const l=a.get(id)||[],r=b.get(id)||[],v=(r[0]||l[0]).v;
    if(l.length&&r.length)both++;
    function push(type,reason,fields={},diff=[],skipped=[]){
      items.push({type,s,id,reason,v,old:l,next:r,fields,diff,skipped,
        from:describe(l),to:describe(r),count:Math.max(l.length,r.length)});
    }
    if(!l.length){
      if(retired.has(id)){push('review','曾移出后又出现，需确认是否恢复。');continue}
      for(const n of r){
        const fields=Object.fromEntries(shared.filter(k=>n.v[k]!=='').map(k=>[k,n.v[k]]));
        items.push({type:'add',s,id,reason:'新表增加的明细',v:n.v,old:[],next:[n],fields,diff:[],skipped:[],from:'—',to:String(n.pos),count:1});
      }
      continue;
    }
    if(!r.length){
      for(const p of l)items.push({type:'remove',s,id,reason:'本周未列出，保留原行和协同资料',v:p.v,old:[p],next:[],fields:{[status]:archived},diff:[],skipped:[],from:String(p.pos),to:'—',count:1});
      continue;
    }
    if(l.length>1||r.length>1){
      const values=arr=>arr.map(q=>JSON.stringify(shared.map(k=>q.v[k]))).sort();
      if(JSON.stringify(values(l))===JSON.stringify(values(r))){
        push('same','重复组合，两周资料逐项相同，保留全部原行。');
      }else push('review','同一组合有多条明细，无法安全对应同事的反馈。');
      continue;
    }
    const patch={},diff=[],skipped=[];
    for(const k of shared){
      if(keys.includes(k))continue;
      const left=l[0].v[k],right=r[0].v[k];
      if(left===right)continue;
      if(!right&&!clear){skipped.push(k);continue}
      patch[k]=right;
      diff.push([k,left,right]);
    }
    push(diff.length?'update':'same',diff.length?'仅修改列出的字段':'保留原行',patch,diff,skipped);
  }
  const skipped=items.filter(x=>x.s===s).reduce((n,x)=>n+x.skipped.length,0);
  info.push({s,before:before.rows.length,after:after.rows.length,both,addedFields,absent,shared,skipped,ignored:after.ignored||[]});
 }
 return {items,info};
}
// Build an isolated incoming snapshot. Never clone SDK handles or edit source rows.
function trial(source){
 const sample={};
 for(const [i,s] of sheets.entries()){
  const src=source[s], groups=index(src);
  const singles=src.rows.filter(r=>groups.get(keyOf(r.v)).length===1);
  const chosen=singles.find(r=>/^\d+$/.test(r.v['订单数量'])&&/^\d+$/.test(r.v['剩余出货数量'])&&
    Number.isSafeInteger(+r.v['订单数量']+200)&&Number.isSafeInteger(+r.v['剩余出货数量']+200));
  const removed=singles.find(r=>r!==chosen);
  if(!chosen||!removed)throw Error(s+' 需要两条可单独匹配的明细才能模拟。');
  const contract=i?'TEST-W51-AUX':'TEST-W51-STOCK';
  if([...src.rows,...(src.archived||[])].some(r=>r.v['外销合同号']===contract))throw Error(s+' 已有测试合同，请先检查原表。');
  const rows=src.rows.filter(r=>r!==removed).map(r=>{
   const v={...r.v};
   if(r===chosen)for(const field of ['订单数量','剩余出货数量'])v[field]=String(+v[field]+(i?200:20));
   return {pos:r.pos,v};
  });
  const v={...chosen.v,'外销合同号':contract,'工厂订单号':'TEST-ORDER-0'+(i+1),
   '业务产品编码':i?'TEST-AUX-01':'TEST-INV-01','订单数量':i?'22':'11','剩余出货数量':i?'22':'11'};
  if(src.fields.includes('真实出货数量'))v['真实出货数量']='0';
  if(src.fields.includes('工厂编码'))v['工厂编码']='TEST-FACTORY-0'+(i+1);
  rows.push({pos:rows.length+2,v});
  sample[s]={name:s,fields:src.fields.slice(),rows,archived:[]};
 }
 return sample;
}
window.Weekly={sheets,status,archived,keys,owned,protect,excluded,required,dates,numeric,text,norm,sheetName,excelSheetName,fieldName,canonical,workbook,plan,summary,keyOf,index,trial};
})();
