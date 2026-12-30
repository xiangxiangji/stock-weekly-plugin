/* The only module that speaks to Feishu. No network credentials are used. */
(() => {
'use strict';
const C=window.Weekly;
function textOf(v){
 if(v==null)return '';
 if(Array.isArray(v))return v.map(textOf).join('');
 if(typeof v==='object'){
  if(typeof v.text==='string')return v.text;
  if('value' in v)return textOf(v.value);
  throw Error('有字段无法按文本识别，请检查字段类型。');
 }
 return String(v);
}
function readCell(k,field,value) {
 if(field.type===5&&value!=null&&value!==''){
   const t=Number(value);
   if(!Number.isFinite(t))throw Error('飞书日期字段格式异常。');
   return new Date(t+28800000).toISOString().slice(0,10);
 }
 return C.canonical(k,textOf(value));
}
function encode(k,field,v){
 if(!field)throw Error('缺少「'+k+'」。');
 if(!C.owned.includes(k)&&k!==C.status)throw Error('受保护字段拒绝写入');
 if(v==='')return null;
 switch(field.type){
  case 1:return [{type:'text',text:String(v)}];
  case 2:{
   if(!/^-?\d+(\.\d+)?$/.test(v)||!Number.isFinite(+v))throw Error(k+' 无法写为数字。');
   return +v;
  }
  case 3:{
   const op=(field.property?.options||[]).find(x=>C.text(x.name)===v);
   if(!op?.id)throw Error('请先给「'+k+'」添加选项「'+v+'」。');
   return {id:op.id,text:op.name};
  }
  case 5:{
   if(!/^\d{4}-\d{2}-\d{2}$/.test(v)||!Number.isFinite(Date.parse(v))||new Date(v).toISOString().slice(0,10)!==v)throw Error(k+' 不是有效日期。');
   return Date.parse(v+'T00:00:00+08:00');
  }
  default:throw Error('不允许修改「'+k+'」的字段类型。');
 }
}
function ensureBoard(defs){
 const selected={};
 for(const t of defs){
  const s=C.sheetName(t.name);
  if(!s)continue;
  if(selected[s]||t.isSync)throw Error('无法确定唯一可编辑表「'+s+'」。');
  selected[s]=t;
 }
 for(const n of C.sheets)if(!selected[n])throw Error('请在含有「库存明细」及「辅料未提供」的原多维表格内打开插件。');
 return selected;
}
async function load(base,notice=()=>{}){
 const defs=ensureBoard(await base.getTableMetaList()),out={};
 for(const s of C.sheets){
  notice('正在读取「'+s+'」整张表…');
  const table=await base.getTableById(defs[s].id);
  const fields={},rows=[],archived=[],lookup={},unsupported={};
  const meta=await table.getFieldMetaList();
  for(const m of meta){
    const k=C.fieldName(m.name);
    if(C.excluded(s,k))continue;
    if(!C.owned.includes(k)&&k!==C.status)continue;
    if(lookup[k])throw Error(s+' 中有重复列名「'+k+'」。');
    lookup[k]=m;
    if(k===C.status&&m.type!==1)throw Error(s+' 中「'+C.status+'」需要为专用文本列。');
    if(m.type===403)throw Error('没有权限读取「'+k+'」。');
    if([1,2,3,5].includes(m.type))fields[k]=m;
    else unsupported[k]=m.type;
  }
  for(const k of C.required)if(!fields[k])throw Error(s+' 缺少可用的「'+k+'」，请核对列名和权限。');
  const present=C.owned.filter(k=>fields[k]);
  const ids=new Set(),tokens=new Set();
  let token,total;
  for(;;){
    // No viewId: the selected 客服部 filter must never determine the import scope.
    const page=await table.getRecordsByPage({pageSize:150,pageToken:token,stringValue:false});
    if(!Array.isArray(page.records)||typeof page.hasMore!=='boolean')throw Error('飞书分页不完整。');
    if(total==null)total=page.total;
    if(!Number.isInteger(total)||page.total!==total)throw Error(s+' 读取期间行数有变化，请重新读取。');
    for(const r of page.records){
     if(!r.recordId||ids.has(r.recordId))throw Error(s+' 存在无效记录 ID。');
     ids.add(r.recordId);
     const v={};
     for(const k of present)v[k]=readCell(k,fields[k],r.fields[fields[k].id]);
     const tag=fields[C.status]?C.text(textOf(r.fields[fields[C.status].id])):'';
     if(tag&&tag!==C.archived)throw Error('「周同步状态」已有其他用途，停止写入。');
     if(C.keys.some(k=>!v[k]))throw Error(s+' 有未填完整的合同号、订单号或业务产品编码，请核对完整表。');
     (tag?archived:rows).push({recordId:r.recordId,pos:ids.size,v});
    }
    if(!page.hasMore)break;
    if(page.pageToken==null||tokens.has(page.pageToken)||page.records.length===0)throw Error(s+' 分页异常，请重试。');
    token=page.pageToken;tokens.add(token);
  }
  if(ids.size!==total||!rows.length)throw Error(s+' 读取的记录数不完整，操作暂停。');
  out[s]={name:s,table,tableId:defs[s].id,meta:fields,unsupported,rows,archived,fields:present};
 }
 return out;
}
function version(book){
 return JSON.stringify(C.sheets.map(s=>{
  const b=book[s];
  const sig=rows=>rows.map(r=>JSON.stringify([r.recordId,r.v])).sort();
  return [b.tableId,Object.keys(b.meta).sort().map(k=>[k,b.meta[k].id,b.meta[k].type,b.meta[k].property?.options?.map(o=>[o.id,o.name])]),sig(b.rows),sig(b.archived)];
 }));
}
const previewContracts=new Set(['TEST-W51-STOCK','TEST-W51-AUX']);
function prepare(current,plan){
 const errors=[];
 if(plan.items.some(it=>it.next.some(r=>previewContracts.has(r.v['外销合同号'])))){
  errors.push('测试文件，仅供预览，已禁用确认同步。');
 }
 for(const info of plan.info){
  const {s}=info;
  if(!info.both)errors.push(s+' 两周没有共同编号，不能同步。');
  const unavailable=info.addedFields.filter(k=>Object.hasOwn(current[s].unsupported||{},k));
  const missing=info.addedFields.filter(k=>!unavailable.includes(k));
  if(missing.length)errors.push('「'+s+'」未找到对应的飞书列，请核对字段名和可见权限。'+missing.join('、')+'。');
  if(unavailable.length)errors.push('「'+s+'」有同名列，但插件不支持写入其字段类型。'+unavailable.join('、')+'。');
 }
 for(const it of plan.items){
  if(!['update','add'].includes(it.type))continue;
  try{
    if(it.type==='update'&&C.keys.some(k=>Object.hasOwn(it.fields,k)))throw Error('不得改写匹配编号。');
    for(const [k,v] of Object.entries(it.fields))encode(k,current[it.s].meta[k],v);
  }catch(err){
    it.type='review';it.reason=err.message;
  }
 }
 return errors;
}
async function apply(base,old,fresh,opts,notice=()=>{}){
 window.StockHost?.prevent();
 if(opts.confirmed!==true)throw Error('需要确认输入为全量周报。');
 const live=await load(base,notice);
 if(version(old)!==version(live))throw Error('飞书内容或字段已变化，请重新预览。');
 const p=C.plan(live,fresh,opts);
 const errors=prepare(live,p);
 if(errors.length)throw Error(errors.join(' '));
 await window.StockHost?.checkAccess(base,live,p);
 const totals={update:0,add:0,remove:0},created=[];
 const chunks=async(list,action,kind,s)=>{
  for(let z=0;z<list.length;z+=50){
    const one=list.slice(z,z+50);
    notice('正在同步「'+s+'」，本批 '+one.length+' 条…');
    const res=await action(one);
    if(!Array.isArray(res)||res.length!==one.length||res.some(x=>!x))throw Error('飞书未确认完整批次。');
    totals[kind]+=one.length;
  }
 };
 try{
  // Never physically delete records. A dedicated marker can be filtered or cleared.
  for(const s of C.sheets){
   const src=live[s];
   if(p.items.some(x=>x.s===s&&x.type==='remove')&&!src.meta[C.status]){
    const id=await src.table.addField({name:C.status,type:1});
    if(!id)throw Error('未能添加周同步状态。');
    src.meta[C.status]={id,type:1};created.push(s);
   }
  }
  for(const kind of ['update','add','remove'])for(const s of C.sheets){
   const src=live[s];
   const list=p.items.filter(x=>x.s===s&&x.type===kind).map(it=>{
     const fields={};
     for(const [k,v] of Object.entries(it.fields)){
       const f=src.meta[k];
       if(!f||C.excluded(s,k)||(!C.owned.includes(k)&&!(kind==='remove'&&k===C.status)))throw Error('字段映射发生变化。');
       fields[f.id]=encode(k,f,v);
     }
     return kind==='add'?{fields}:{recordId:it.old[0].recordId,fields};
   });
   await chunks(list,rs=>kind==='add'?src.table.addRecords(rs):src.table.setRecords(rs),kind,s);
  }
  notice('正在回读飞书，核对同步结果…');
  const check=await load(base,notice);
  for(const s of C.sheets){
   const before=live[s],after=check[s],ids=new Map(after.rows.map(x=>[x.recordId,x])),gone=new Set(after.archived.map(x=>x.recordId));
   const deltas=p.items.filter(z=>z.s===s);
   const adds=deltas.filter(z=>z.type==='add'),removed=deltas.filter(z=>z.type==='remove');
   if(after.rows.length!==before.rows.length+adds.length-removed.length)throw Error(s+' 同步后条数未对上。');
   for(const it of deltas){
    if(it.type==='remove'&&!gone.has(it.old[0].recordId))throw Error('移出标记尚未生效。');
    if(it.type==='update'&&Object.keys(it.fields).some(k=>ids.get(it.old[0].recordId)?.v[k]!==it.fields[k]))throw Error('更新值尚未全部生效。');
   }
   const prevIDs=new Set(before.rows.map(x=>x.recordId));
   const newRows=after.rows.filter(r=>!prevIDs.has(r.recordId));
   const common=p.info.find(z=>z.s===s).shared;
   const signature=v=>JSON.stringify(common.map(k=>v[k]||''));
   const incoming=adds.map(it=>signature(it.fields)).sort();
   if(JSON.stringify(incoming)!==JSON.stringify(newRows.map(r=>signature(r.v)).sort()))throw Error('新增明细尚未完整回读。');
  }
  return {totals,created,review:p.items.filter(it=>it.type==='review').length};
 }catch(e){
  throw Error('已确认新增 '+totals.add+'、更新 '+totals.update+'、标记移出 '+totals.remove+'。可能已有部分写入，请重新比对后再继续。'+(e?.message||'请检查飞书编辑权限。'));
 }
}
async function connect(){
 if(window.self===window.top)throw Error('请在飞书自定义插件内连接。');
 const {bitable}=await import('./sdk/index.js');
 if(!bitable?.base)throw Error('飞书连接失败。');
 return bitable.base;
}
window.WeeklyFeishu={connect,load,version,prepare,apply};
})();
