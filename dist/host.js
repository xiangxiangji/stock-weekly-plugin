/* No server-side credentials. Data and permissions come from the open Base. */
(() => {
'use strict';
const inside=window.self!==window.top&&/^https?:$/.test(location.protocol);
const $=id=>document.getElementById(id),status=t=>$('setupNotice').textContent=t;
const pending=/^(?:1|true)$/.test(new URLSearchParams(location.hash.split('?')[1]||'').get('isCreate'))||/^(?:1|true)$/.test(new URLSearchParams(location.hash.split('?')[1]||'').get('isConfig'));
const configState=d=>['Create','Config'].includes(d?.state);
let locked=pending;
const prevent=()=>{if(locked)throw Error('当前处于组件配置页，不能执行库存同步。')};
async function checkAccess(base,old,plan){
  prevent();
  if(typeof base.getPermission!=='function')return;
  // The SDK does not support a table-level "editable" check for every advanced role.
  // Probe only the planned operations. Record-specific restrictions still apply on submit.
  const q=[];
  for(const s of window.Weekly.sheets){
    const v=old[s],items=plan.items.filter(t=>t.s===s);
    const add=(entity,type,label,extra={})=>q.push({entity,type,param:{tableId:v.tableId,...extra},label:s+' · '+label});
    if(items.some(t=>t.type==='add'))add('Record','addable','新增记录');
    if(items.some(t=>t.type==='remove')&&!v.meta[window.Weekly.status])add('Field','addable','新增周同步状态字段');
    const hit=items.find(t=>t.type==='update'||t.type==='remove');
    if(hit?.old?.[0]?.recordId)add('Record','editable','更新记录',{recordId:hit.old[0].recordId});
  }
  for(const {label,...args} of q){
    let ok;
    try{ok=await base.getPermission(args)}catch{throw Error('当前入口无法核实「'+label+'」权限。请在库存表的侧边栏插件核对权限并重新比对。')}
    if(ok!==true)throw Error('当前账号或插件入口不支持「'+label+'」。请核对权限或改用表格侧边栏插件。');
  }
}
function setupState(){
  locked=true;
  $('setup').hidden=false;
  $('operator').hidden=true;
  $('mode').textContent='配置组件';
}
async function start(){
 if(!inside)return;
 if(pending)setupState();
 let bitable;
 try{
  ({bitable}=await import('./sdk/index.js'));
  const d=bitable?.dashboard;
  if(!configState(d)&&!pending)return;
  setupState();
  const action=$('installPlugin');
  action.textContent=d.state==='Config'?'保存组件':'添加到仪表盘';
  action.disabled=false;
  action.onclick=async()=>{
   action.disabled=true;
   status('正在核对两张表的名称和字段…');
   try{
    const C=window.Weekly,base=bitable.base;
    const all=await base.getTableMetaList(),ids=[];
    for(const s of C.sheets){
      const chosen=all.filter(t=>C.sheetName(t.name)===s);
      if(chosen.length!==1||chosen[0].isSync)throw Error('请确认当前表内有且只有一张可编辑的「'+s+'」。');
      const id=chosen[0].id;
      const fields=await (await base.getTableById(id)).getFieldMetaList();
      if(!C.required.every(k=>fields.some(f=>C.fieldName(f.name)===k&&[1,2,3,5].includes(f.type))))throw Error('「'+s+'」字段或权限不完整，请先核对。');
      ids.push(id);
    }
    const conditions=ids.map(tableId=>({tableId,dataRange:{type:'ALL'},groups:[],series:'COUNTA'}));
    if(!await d.saveConfig({dataConditions:conditions,customConfig:{kind:'weekly-inventory',version:1}}))throw Error('飞书未确认保存，请核对组件权限。');
    status('配置已保存。请返回库存表打开组件，先读取并模拟核对。');
    action.hidden=true;
   }catch(e){status(e?.message||'无法配置组件，请在库存多维表格中重试。');action.disabled=false}
  };
 }catch(e){
  if(locked)status('飞书组件未加载，请检查项目中 dist/sdk 是否完整。');
 }finally{try{bitable?.dashboard?.setRendered?.()?.catch(()=>{})}catch{}}
}
window.StockHost={start,prevent,checkAccess};
})();