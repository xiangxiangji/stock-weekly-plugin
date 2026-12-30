(() => {
'use strict';
const C=window.Weekly,F=window.WeeklyFeishu;
const $=id=>document.getElementById(id),show=(id,flag)=>$(id).hidden=!flag;
const live=window.self!==window.top&&/^https?:$/.test(location.protocol);
const tags={add:'新增',update:'更新',remove:'移出',review:'待核对',same:'未变化'};
let prev=null,next=null,api=null,run=null,scope='',selected='add',page=0,busy=false,errors=[],testing=false;
function make(tag,t,cls=''){const e=document.createElement(tag);e.className=cls;e.textContent=t;return e}
function msg(t,cls=''){$('msg').textContent=t;$('msg').className=cls}
function say(e){msg(e?.message||'操作未完成，请检查文件及飞书权限。','warn')}
function buttons(){
 for(const id of ['clear','old','next','connect','ok'])$(id).disabled=busy;
 $('trial').disabled=busy||!prev;
 $('trial').textContent=testing?'退出模拟':'模拟变更';
 $('tryhelp').textContent=testing?'仅使用本机副本。退出模拟后可选择正式周报。':(prev?'两张表各新增、更新和移出一条。不会写入飞书。':(live?'先读取原表':'先选上周完整表')+'，再模拟新增、更新和移出。');
 $('clear').disabled=busy||testing;
 $('preview').disabled=busy||testing||!next||!prev;
 $('apply').disabled=busy||testing||!run||!live||!$('ok').checked||!!errors.length;
}
function reset(){testing=false;run=null;errors=[];show('result',false);$('ok').checked=false;buttons()}
function count(rows){return rows.reduce((sum,r)=>sum+r.count,0)}
function rowsFor(s=scope){return run.items.filter(x=>!s||x.s===s)}
function focus(k){selected=k;page=0;$('find').value='';renderRows()}
function scopes(s){
 scope=s;
 const r=rowsFor();
 const opts=['',...C.sheets].map(a=>{
  const b=make('button',a||'全部',a===s?'active':'');
  b.onclick=()=>scopes(a);
  return b;
 });
 $('scope').replaceChildren(...opts);
 $('nums').textContent=run.info.filter(x=>!scope||x.s===scope).map(x=>x.s+'  '+x.before+' → '+x.after+' 条').join('　');
 const first=['review','update','add','remove','same'].find(t=>r.some(x=>x.type===t))||'add';
 focus(first);
}
function renderRows(){
 const rows=rowsFor(),q=$('find').value.trim().toLowerCase();
 $('counters').replaceChildren(...Object.entries(tags).map(([k,title])=>{
  const b=make('button','',k+(k===selected?' active':'')),m=rows.filter(x=>x.type===k);
  b.append(make('span',title+(k==='review'?'组':'')),make('strong',k==='review'?m.length:count(m)));
  b.onclick=()=>focus(k);return b;
 }));
 const hits=rows.filter(x=>x.type===selected&&(!q||[x.id,x.v['业务员'],x.reason,JSON.stringify(x.diff)].join(' ').toLowerCase().includes(q)));
 const n=Math.max(1,Math.ceil(hits.length/12));
 page=Math.min(n-1,Math.max(page,0));
 $('listhead').textContent=tags[selected]+'明细';
 const list=$('list');list.replaceChildren();
 if(!hits.length)list.append(make('div',q?'没有匹配的明细':'本次没有此类明细','dim'));
 for(const it of hits.slice(page*12,page*12+12)){
   const a=make('article','',it.type);
   const top=make('div','','top');
   top.append(make('strong',it.v['业务产品编码']),make('span',it.s),make('span',it.v['业务员']));
   const where=testing?['模拟']: [!live&&it.old.length?'原表 '+it.from+' 行':'',it.next.length?'新表 '+it.to+' 行':''].filter(Boolean);
   top.append(make('span',where.join(' → '),'pos'));
   const code=make('div','','code');
   for(const [k,label] of [['外销合同号','合同 '],['工厂订单号','订单 ']])code.append(make('span',label+it.v[k]));
   a.append(top,code);
   if(it.diff.length)for(const [k,v,w] of it.diff){
    const d=make('div','','diff');d.append(make('span',k),make('span',v||'空白'),make('b','→ '+(w||'清空')));a.append(d);
   }
   if(it.type==='review'||it.count>1)a.append(make('p',it.reason,'reason'));
   if(!it.diff.length){
    const q=it.type==='review'?'原表 '+it.old.length+' 条，新表 '+it.next.length+' 条。新表数量 '+it.next.map(x=>x.v['订单数量']).join('、'):'订单数量 '+(it.v['订单数量']||'—')+'　剩余出货数量 '+(it.v['剩余出货数量']||'—');
    a.append(make('p',q,'reason'));
   }
   if(it.skipped.length)a.append(make('p','保留原值 · '+it.skipped.join('、'),'reason'));
   list.append(a);
 }
 $('page').textContent=(page+1)+' / '+n+' 页';$('prev').disabled=!page;$('more').disabled=page>=n-1;
 show('pager',n>1);
}
function preview(simulate=false){
 if(!prev||(!simulate&&!next)||busy)return;
 reset();
 try{
  testing=simulate===true;
  run=C.plan(prev,testing?C.trial(prev):next,{clear:!testing&&$('clear').checked});
  errors=live&&!testing?F.prepare(prev,run):[];
  $('fields').replaceChildren();
  const notices=[];
  for(const x of run.info){
    $('fields').append(make('p',x.s+' · 参与对比的系统列有 '+x.shared.length+' 个。'+x.shared.join('、')+'。'));
    if(x.ignored.length)$('fields').append(make('p','「'+x.s+'」已按设置跳过 '+x.ignored.length+' 列（'+x.ignored.join('、')+'）。库存明细照常比对。'));
    if(x.addedFields.length)$('fields').append(make('p','「'+x.s+'」中以下字段尚未匹配，插件不会自动建列。'+x.addedFields.join('、')+'。'));
    if(x.absent.length)$('fields').append(make('p','本周未提供，保留旧值。'+x.absent.join('、')+'。'));
    if(x.skipped)notices.push(x.s+' 有 '+x.skipped+' 个空白单元格保留了原值。');
  }
  const checks=run.items.filter(i=>i.type==='review').length;
  const total=k=>count(run.items.filter(i=>i.type===k));
  if(checks)notices.push(checks+' 组待核对，整组暂不写入。');
  if(!testing&&$('clear').checked)notices.push('已启用空白覆盖，本次将清空 '+run.items.filter(i=>i.type==='update').reduce((n,i)=>n+i.diff.filter(d=>d[2]==='').length,0)+' 个系统单元格。');
  if(testing)notices.push('模拟中。请分别点「新增」「更新」「移出」查看明细。正式同步时，移出的记录会标记为「已移出」，原行和业务反馈会保留。');
  else if(live&&total('remove'))notices.push('移出会在对应表新增或使用「周同步状态」文本列，写入「已移出」。工作视图需设置「周同步状态 为空」才能隐藏旧行。');
  if(live&&total('remove')>0.25*run.info.reduce((n,x)=>n+x.before,0)){
    const breakdown=run.info.map(x=>x.s+' '+count(rowsFor(x.s).filter(it=>it.type==='remove'))+' 条');
    notices.unshift('预计移出 '+total('remove')+' 条（'+breakdown.join('，')+'），超过原表的四分之一。请点「移出」核对明细，确认本周文件包含所有部门。');
  }
  $('alert').textContent=[...errors,...notices].join(' ');show('alert',!!$('alert').textContent);
  $('ack').textContent='已确认能看到两张表全部明细，所选文件是最新全量。将新增 '+total('add')+' 条、更新 '+total('update')+' 条、标记移出 '+total('remove')+' 条。';
  show('applyPanel',live&&!testing&&!errors.length&&total('add')+total('remove')+total('update')>0);
  $('head').querySelector('h2').textContent=testing?'模拟结果':'本周变化';
  show('result',true);scopes('');
  msg(testing?'模拟预览 · 两张表各新增、更新、移出 1 条。未写入飞书。':live?'已完成预览，尚未写入。请核对下方变化。':'已完成离线比对，原文件与飞书均未改动。','success');
 }catch(e){reset();say(e)}
 buttons();
}
async function handleFile(id){
 const file=$(id).files[0];if(!file||busy)return;
 const first=id==='old';
 if(first)prev=null;else next=null;
 busy=true;reset();
 const label=$(id).parentElement,name=$(id+'file');
 name.textContent=file.name;label.classList.remove('ready');msg('正在本机解析明细…');
 try{
   if(file.size>24*1024*1024)throw Error('文件超过 24 MB，请只保留明细表。');
   const b=C.workbook(await window.readWeeklyBook(await file.arrayBuffer()));
   if(first)prev=b;else next=b;
   label.classList.add('ready');
   msg(C.summary(b).map(x=>x.s+' '+x.n+' 条，其中 '+x.dup+' 组编号重复').join('。')+'。');
 }catch(e){say(e);$(id).value='';name.textContent='请重新选择文件'}
 finally{busy=false;buttons()}
 if(prev&&next)preview();
}
async function read(){
 if(!live||busy)return;
 prev=null;busy=true;reset();$('connect').classList.remove('ready');$('oldremote').textContent='正在连接…';
 try{
   api=await F.connect();
   const board=await Promise.race([F.load(api,msg),new Promise((_,reject)=>setTimeout(()=>reject(Error('读取超时，请在飞书插件内检查权限后重试。')),45000))]);
   $('oldremote').textContent=C.summary(board).map(x=>x.s+' '+x.n).join('，');
   prev=board;$('connect').classList.add('ready');msg('已读取原表。请确认记录数与完整表一致，再选择最新 Excel。');
 }catch(e){$('oldremote').textContent='点击重试';say(e)}
 finally{busy=false;buttons()}
 if(prev&&next)preview();
}
$('apply').onclick=async()=>{
 if(testing||!live||!run||busy||$('apply').disabled||!api||!$('ok').checked)return;
 busy=true;buttons();msg('正在核对最新飞书数据…');
 try{
   const r=await F.apply(api,prev,next,{clear:$('clear').checked,confirmed:true},msg);
   const t=r.totals;
   msg('已回读核对。新增 '+t.add+' 条，更新 '+t.update+' 条，标记移出 '+t.remove+' 条。'+(r.review?'待核对 '+r.review+' 组，未处理。':'')+(t.remove?'请在各工作视图筛选「周同步状态 为空」。':''),'success');
 }catch(e){say(e)}
 finally{
  prev=null;busy=false;$('connect').classList.remove('ready');$('oldremote').textContent='请重新读取原表';$('ok').checked=false;show('applyPanel',false);buttons();$('msg').scrollIntoView({block:'center'});
 }
};
$('prev').onclick=()=>{page--;renderRows();$('listhead').scrollIntoView()};
$('more').onclick=()=>{page++;renderRows();$('listhead').scrollIntoView()};
$('find').oninput=()=>{page=0;renderRows()};
$('old').onchange=()=>handleFile('old');$('next').onchange=()=>handleFile('next');
$('clear').onchange=()=>{if(prev&&next)preview();else reset()};$('ok').onchange=buttons;
$('preview').onclick=()=>preview();$('connect').onclick=read;
$('trial').onclick=()=>{
 if(busy||!prev)return;
 if(testing){reset();msg('已退出模拟。原表未更改，请选择正式周报或重新比对。');return}
 $('clear').checked=false;
 preview(true);
};
if(live){
 $('mode').textContent='飞书同步';$('guide').textContent='先读取两张完整明细，再选本周 Excel。首次可先模拟变更。正式同步请由一人操作，确认前不会写入。';
 show('connect',true);show('before',false);
}
buttons();
window.StockHost.start();
})();
