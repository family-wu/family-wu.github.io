/* ===== 工作進度：會議項目、訂單連動、每週一鍵輸出會議記錄 ===== */
(function(){
const STAT=['進行中','待進行','待客戶回覆','待內部處理','待工廠生產','持續跟進客戶','待觀察','暫停','已完成'];
const CATS=['客戶訂單','客戶報價','業務推進','業務洽談','產品開發','生產規劃','品牌商標','說明書建立','型錄建立','網站建立','行銷 / 客戶簡介','會議 / 拜訪安排','IT / 系統問題','其他'];
let tasks=[],pending=[],meta={},view='open',find='',cur=null,ready=false,pdb=null,armed=null,ask=false,showLine=false;
const el=h=>{const t=document.createElement('template');t.innerHTML=h.trim();return t.content.firstElementChild};
const iso=d=>new Date(d.getTime()-d.getTimezoneOffset()*6e4).toISOString().slice(0,10);
const day=s=>new Date(s+'T00:00');
const plus=(s,n)=>{const d=day(s);d.setDate(d.getDate()+n);return iso(d)};
const md=s=>{const d=day(s);return (d.getMonth()+1)+'/'+d.getDate()};
const done=t=>t.status==='已完成';
const PI=/N[A-Z]{2}\d{2}-(?:SP)?\d{4}/g;

/* ---- 週次：週一送出，之後的更新算下一週 ---- */
function week(){let r=todayStr();while(day(r).getDay()!==1||(meta.lastFor&&r<=meta.lastFor))r=plus(r,1);
  const prev=plus(r,-7);return {rep:r,cut:meta.lastFor===prev&&meta.lastAt?new Date(meta.lastAt):day(plus(prev,1)),from:prev}}
const fresh=(t,w)=>!!t.touchedAt&&new Date(t.touchedAt)>w.cut;
const LINE=/^[\s.]*•\s*(\d{1,2})\/(\d{1,2})\s*(更新|新增)([^:：]*)[:：]\s*(.*)$/;
function entries(t){const out=[];String(t.desc||'').split('\n').forEach(l=>{const m=l.match(LINE);
  if(m){const now=day(todayStr());let y=now.getFullYear(),d=new Date(y,m[1]-1,+m[2]);if(d-now>31*864e5)d=new Date(y-1,m[1]-1,+m[2]);
    out.push({d:iso(d),k:m[3],x:m[4].trim(),text:m[5].trim(),head:`${+m[1]}/${+m[2]}`})}
  else if(out.length&&l.trim()&&!/^\s*•/.test(l))out[out.length-1].text+=(out[out.length-1].text?'\n':'')+l.trim()});return out}
function weekLines(t,w){const adds=(t.adds||[]).filter(a=>new Date(a.at)>w.cut).map(a=>a.head);return entries(t).filter(e=>e.d>iso(w.cut)||adds.includes(e.head))}
function lineText(){const w=week(),L=[];
  tasks.filter(t=>fresh(t,w)&&!t.hidden).forEach(t=>{const e=weekLines(t,w);
    if(e.length)e.forEach(x=>L.push([x.d,t.title,(x.x?x.x+' ':'')+x.text]));
    else L.push([iso(new Date(t.touchedAt)),t.title,`${t.status}${t.next?'，'+t.next:''}`])});
  if(!L.length)return '';L.sort((a,b)=>a[0].localeCompare(b[0]));const a=md(L[0][0]),b=md(L[L.length-1][0]);
  return `NuPro/KARMOX 本週進度（${a===b?a:a+'～'+b}）\n\n`+L.map(x=>`${md(x[0])}　${x[1]}：${x[2]}`).join('\n\n')}

/* ---- 輸出 Excel（沿用原本會議記錄的格式） ---- */
const C=x=>({argb:'FF'+x}),YEL={type:'pattern',pattern:'solid',fgColor:C('FFFF00')};
const units=s=>[...s].reduce((n,c)=>n+(c.charCodeAt(0)>255?2:1),0);
const rows=(s,w)=>String(s||'').split('\n').reduce((n,l)=>n+Math.max(1,Math.ceil(units(l)/w)),0);
async function buildXlsx(rep){
  await loadLib('exceljs');const w=week(),wb=new ExcelJS.Workbook();wb.creator='Annie Wu';
  const ws=wb.addWorksheet('項目列表',{views:[{state:'frozen',ySplit:4,topLeftCell:'A5',activeCell:'A5'}],pageSetup:{orientation:'landscape',paperSize:9,fitToPage:true,fitToWidth:1,fitToHeight:0,printTitlesRow:'4:4'}});
  [7,14,32,50,14,17,35,16.8].forEach((x,i)=>ws.getColumn(i+1).width=x);
  const F=(size,bold,color,name)=>({name:name||'Microsoft JhengHei',size,bold,color:C(color)});
  const T=tasks.slice().sort((a,b)=>a.sort-b.sort),n=T.length+4;
  ws.mergeCells('A1:H1');ws.mergeCells('A2:H2');
  Object.assign(ws.getCell('A1'),{value:'NuPro / KARMOX 會議記錄 - 項目列表',font:F(18,true,'FFFFFF'),fill:{type:'pattern',pattern:'solid',fgColor:C('1A1A1A')},alignment:{horizontal:'center',vertical:'middle'}});
  Object.assign(ws.getCell('A2'),{value:`更新日期: ${rep.replace(/-/g,'/')}   |   製作 / 更新人: Annie Wu   |   項目總數: ${T.length} 筆   |   進行中: ${T.filter(t=>t.status==='進行中').length} 筆   |   本週更新 (以下黃色底為更新項目): `,font:F(16,false,'595959'),fill:YEL,alignment:{horizontal:'center',vertical:'middle'}});
  ws.getRow(1).height=34;ws.getRow(2).height=22;ws.getRow(3).height=6;ws.getRow(4).height=30;
  const e={style:'thin',color:C('D4D2C8')},bd={top:e,left:e,bottom:e,right:e};
  ['編號','類別','項目','最新狀態描述','狀態','負責人','下一步行動','預計完成日'].forEach((h,i)=>Object.assign(ws.getCell(4,i+1),{value:h,font:F(12.5,true,'FFFFFF'),fill:{type:'pattern',pattern:'solid',fgColor:C('1F3864')},border:bd,alignment:{horizontal:'center',vertical:'middle',wrapText:true}}));
  T.forEach((t,i)=>{const r=i+5,hot=fresh(t,w),mid={horizontal:'center',vertical:'middle'},top={horizontal:'left',vertical:'top',wrapText:true};
    const sc=t.sc||(done(t)?'15803D':t.status==='待內部處理'?'C2410C':'1D4ED8');
    [[t.no,F(12,true,'6B7280'),mid],[t.cat,F(12,true,t.cc||'B91C1C'),{...mid,wrapText:true}],[t.title,F(12,true,'1A1A1A'),top],[t.desc,F(11,false,'000000','新細明體'),top],[t.status,F(12,true,sc),mid],[t.owner,F(12,false,'424242'),{...mid,wrapText:true}],[t.next,F(12,false,hot?'FF0000':(t.nc||'424242')),top],[t.due,F(12,false,'424242'),mid]]
      .forEach(([v,font,alignment],c)=>{const x=ws.getCell(r,c+1);x.value=v===''||v==null?null:v;x.font=font;x.alignment=alignment;x.border=bd;if(hot)x.fill=YEL});
    ws.getRow(r).height=t.h||Math.min(409,Math.max(48,rows(t.desc,46)*16+10,rows(t.next,29)*17+10,rows(t.title,27)*17+10));
    if(t.hidden)ws.getRow(r).hidden=true});
  ws.autoFilter=`A4:H${n}`;
  ws.addConditionalFormatting({ref:`A5:D${n} F5:H${n}`,rules:[{type:'expression',priority:1,formulae:['$E5="已完成"'],style:{font:{color:C('9A9A9A')},fill:{type:'pattern',pattern:'solid',bgColor:C('F0F0F0')}}}]});
  const s2=wb.addWorksheet('設定',{state:'hidden'});(meta.setting||[]).forEach(([a,v])=>{s2.getCell(a).value=v;s2.getCell(a).font=F(12,/1$/.test(a)&&a.length===2,'1A1A1A')});
  [18,18,16,4,60].forEach((x,i)=>s2.getColumn(i+1).width=x);
  if((meta.setting||[]).length)[['B','A'],['E','B'],['F','C']].forEach(([c,s])=>{for(let r=5;r<=n;r++)ws.getCell(c+r).dataValidation={type:'list',allowBlank:true,showErrorMessage:false,formulae:[`設定!$${s}$2:$${s}$31`]}});
  return wb.xlsx.writeBuffer()}
async function exportWeek(btn){const rep=$('pRep').value||week().rep;btn.disabled=true;btn.textContent='正在產生…';
  try{const r=await downloads.save({filename:`NuPro_KARMOX_會議記錄_${rep.replace(/-/g,'')}_AnnieWu.xlsx`,data:await buildXlsx(rep)});toast(r&&r.status==='saved'?'會議記錄已輸出':'已送出檔案')}
  catch(e){if(e&&(e.code==='declined'||e.code==='cancelled'))toast('已取消');else{console.error(e);toast(downloads?'產生失敗，請確認網路後再試':'這個檢視無法下載檔案')}}draw()}

/* ---- 訂單有變動 → 自動擬一句進度 ---- */
const KEEP=['cust','fact','pay','ship','received','factDue','etd','shipDate','bl'];
const snap=o=>Object.fromEntries(KEEP.map(k=>[k,o[k]??'']));
function changes(b,o){if(!b)return [`新訂單 ${o.piNo||''}：${o.clientShort||o.buyerName||''}，${itemsSummary(o)}${amountOf(o)?'，'+fmtMoney(o.currency,amountOf(o)):''}`];
  const x=[],ch=k=>String(b[k]??'')!==String(o[k]??''),got=num(o.received)-num(b.received),m=v=>fmtMoney(o.currency,v);
  if(ch('cust')){const t={pi_sent:'已發 PI 給客戶，等客戶回簽與付款',confirmed:'客戶已確認訂單',closed:'本項結案',cancelled:'訂單已取消'}[o.cust];if(t)x.push(t)}
  if(ch('pay')||got>0){if(o.pay==='paid')x.push(`已收到貨款${got>0?' '+m(got):''}，款項收清`);else if(got>0)x.push(`已收到匯款 ${m(got)}，未收 ${m(Math.max(0,amountOf(o)-num(o.received)))}`);else if(o.pay==='invoiced')x.push('已向客戶請款');else if(o.pay==='overdue')x.push('貨款逾期，跟進客戶付款')}
  if(ch('fact')){const d=o.factDue?`，預計 ${md(o.factDue)} 完成`:'';const t={ordered:'已下單給工廠'+d,producing:'工廠生產中'+d,ready:o.orderType==='parts'?'零件已備妥':'工廠已完工',inspected:'已完成驗貨'}[o.fact];if(t)x.push(t)}else if(ch('factDue')&&o.factDue)x.push(`工廠交期為 ${md(o.factDue)}`);
  if(ch('ship')){const t={booked:'已訂艙'+(o.etd?`，預計 ${md(o.etd)} 出貨`:''),shipped:`已出貨${o.shipDate?`（${md(o.shipDate)}）`:''}${o.bl?'，提單／追蹤號 '+o.bl:''}`,delivered:'客戶已收到貨'}[o.ship];if(t)x.push(t)}
  else{if(ch('etd')&&o.etd)x.push(`預計 ${md(o.etd)} 出貨`);if(ch('bl')&&o.bl)x.push('提單／追蹤號 '+o.bl)}
  return x}
window.nupArm=id=>{const o=id&&orders.find(z=>z.id===id);armed={id:id||null,b:o?snap(o):null,ids:new Set(orders.map(z=>z.id)),until:Date.now()+20000}};
function detect(){if(!armed||!pdb)return;if(Date.now()>armed.until){armed=null;return}
  const o=armed.id?orders.find(z=>z.id===armed.id):orders.find(z=>!armed.ids.has(z.id));if(!o||(armed.b&&!changes(armed.b,o).length))return;
  const a=armed;armed=null;if(!pending.some(p=>p.id===o.id))pdb.collection('pending').doc(o.id).set({base:a.b,at:new Date().toISOString()}).catch(()=>{})}
const _q=window.quickSet;window.quickSet=function(id,s,v){nupArm(id);return _q(id,s,v)};
$('sheet').addEventListener('submit',()=>nupArm(editingId),true);
const _r=window.renderList;window.renderList=function(){_r();detect();badge();if(!$('pscrim').hidden&&!cur)draw()};
const taskOf=o=>{const m=t=>(t.orderIds||[]).includes(o.id)||(o.piNo&&(String(t.title).match(PI)||[]).includes(o.piNo));return tasks.find(t=>m(t)&&!done(t))||tasks.find(m)};
const waiting=()=>pending.map(p=>{const o=orders.find(z=>z.id===p.id);return o&&{p,o,x:changes(p.base,o),t:taskOf(o)}}).filter(z=>z&&z.x.length);

/* ---- 存檔 ---- */
const strip=t=>{const d=Object.assign({},t);delete d.id;return d};
async function putTask(t){const id=t.id||'t'+String(t.no).padStart(3,'0');await pdb.collection('tasks').doc(id).set(strip(t));return id}
function addLine(t,date,text,kind){const now=new Date().toISOString();t.desc=`• ${md(date)} ${kind}: ${text}`+(t.desc?'\n'+t.desc:'');t.touchedAt=now;const w=week();t.adds=(t.adds||[]).filter(a=>new Date(a.at)>w.cut).concat({at:now,head:md(date)});delete t.h}
const newTask=()=>({no:Math.max(0,...tasks.map(t=>num(t.no)))+1,sort:Math.max(0,...tasks.map(t=>num(t.sort)))+1,cat:'客戶訂單',title:'',desc:'',status:'進行中',owner:'Annie',next:'',due:'',hidden:false,orderIds:[]});

/* ---- 畫面 ---- */
document.body.append(el('<div class="scrim" id="pscrim" hidden><div class="sheet" id="psheet"></div></div>'));
const hb=el('<button type="button" id="btnProg">工作進度</button>');$('btnStock').before(hb);hb.onclick=()=>open();
const opt=(L,v)=>[...new Set([...L,v].filter(Boolean))].map(x=>`<option ${x===v?'selected':''}>${esc(x)}</option>`).join('');
const stc=s=>done({status:s})?'s-done':/待客戶|待觀察|暫停/.test(s)?'s-idle':s==='待內部處理'||s==='待工廠生產'?'s-work':'s-go';
function draw(){if($('pscrim').hidden)return;if(!ready){$('psheet').innerHTML='<div class="empty"><strong>正在載入…</strong></div>';return}
  if(cur)return drawTask();const w=week(),hot=tasks.filter(t=>fresh(t,w)),W=waiting(),txt=showLine?lineText():'';
  const q=find.trim().toLowerCase(),L=tasks.filter(t=>(view==='all'||(view==='week'?fresh(t,w):!done(t)))&&(!q||[t.no,t.cat,t.title,t.desc,t.next,t.owner].join(' ').toLowerCase().includes(q))).sort((a,b)=>(fresh(b,w)-fresh(a,w))||String(b.touchedAt||'').localeCompare(String(a.touchedAt||''))||b.no-a.no);
  const n={open:tasks.filter(t=>!done(t)).length,week:hot.length,all:tasks.length};
  $('psheet').innerHTML=`<div class="sheet-head"><h2>工作進度</h2><button type="button" class="ghost" data-p="close">關閉</button></div>
  <div class="vcard pweek"><h3>${esc(meta.to?`給 ${meta.to} 的會議進度`:'每週會議進度')}</h3>
   <div class="vline"><span>報告日期</span><input type="date" id="pRep" aria-label="報告日期" value="${w.rep}"></div>
   <div class="vline"><span>本週已更新</span><span class="big">${hot.length} 項</span></div>
   <button type="button" class="primary" data-p="xlsx">輸出會議記錄 Excel</button>
   <button type="button" data-p="line">${showLine?'收起 LINE 摘要':'看 LINE 摘要'}</button>
   ${showLine?(txt?`<textarea id="pLine" rows="9">${esc(txt)}</textarea><button type="button" class="primary" data-p="copy">複製 LINE 摘要</button>`:'<span class="hint">這週還沒有更新。寫了進度之後，摘要會自動出現在這裡。</span>'):''}
   ${ask?`<div class="confirm" style="color:var(--fg)">確定 ${md(w.rep)} 這份已經送出？黃底會清掉，之後的更新算下一週。</div><div class="vbtns"><button type="button" data-p="sentno">取消</button><button type="button" class="primary" data-p="sentyes">確定已送出</button></div>`:`<button type="button" class="plink" data-p="sent">這週已送出，開始新的一週</button>`}</div>
  ${W.length?`<div class="vcard"><h3>訂單有變動，要寫進會議進度嗎？</h3>${W.map(z=>`<div class="ppend" data-pid="${esc(z.o.id)}"><b>${esc(z.o.piNo||'')}　${esc(z.o.clientShort||z.o.buyerName||'')}</b><small>${z.t?`會加到：${z.t.no}. ${esc(z.t.title)}`:'會新增一個項目'}</small><textarea rows="2" aria-label="進度內容">${esc(z.x.join('，')+'。')}</textarea><label>項目狀態<select>${opt(STAT,isDone(z.o)?'已完成':z.t&&!done(z.t)?z.t.status:'進行中')}</select></label><div class="vbtns"><button type="button" data-p="skip">不用寫</button><button type="button" class="primary" data-p="take">加入進度</button></div></div>`).join('')}</div>`:''}
  <div class="bar pbar"><input type="search" id="pFind" placeholder="搜尋項目、客戶、內容…" value="${esc(find)}"><button type="button" class="primary" data-p="new">＋ 新增項目</button></div>
  <div class="chips">${[['open','未完成'],['week','本週更新'],['all','全部']].map(([k,l])=>`<button type="button" class="chip" data-pv="${k}" aria-pressed="${view===k}">${l}<span class="c">${n[k]}</span></button>`).join('')}</div>
  <div class="plist">${L.map(t=>{const e=entries(t)[0];return `<button type="button" class="pitem${fresh(t,w)?' hot':''}" data-pt="${esc(t.id)}"><span class="t"><span>${esc(t.no)}. ${esc(t.cat)}</span><span class="${stc(t.status)} pst">${esc(t.status)}</span></span><b>${esc(t.title)}</b><span class="i">${esc(e?`${e.head} ${e.text}`:String(t.desc||'').split('\n')[0])}</span>${t.next&&!done(t)?`<span class="nx">下一步：${esc(t.next)}</span>`:''}</button>`}).join('')||'<div class="empty"><strong>沒有符合的項目</strong></div>'}</div>`}
function drawTask(){const t=cur,isNew=!t.id;
  $('psheet').innerHTML=`<div class="sheet-head"><h2>${isNew?'新增項目':esc(t.no+'. '+t.title)}</h2><button type="button" class="ghost" data-p="back">‹ 返回</button></div>
  <form id="pForm" class="vcard">${isNew?`<label>項目名稱<input name="title" required placeholder="例：澳洲客戶 - 電錶零件訂單"></label><label>類別<select name="cat">${opt(CATS,t.cat)}</select></label>`:''}
   <label>${isNew?'內容':'寫新進度'}<textarea name="add" rows="4" placeholder="只要寫內容，日期會自動加上"></textarea></label>
   <label>日期<input type="date" name="date" value="${todayStr()}"></label>
   <label>狀態<select name="status">${opt(STAT,t.status)}</select></label>
   <label>下一步行動<textarea name="next" rows="2">${esc(t.next||'')}</textarea></label>
   <button class="primary" type="submit">儲存</button>
   <details><summary>其他欄位與全部紀錄</summary><div class="pmore">
   ${isNew?'':`<label>項目名稱<input name="title" required value="${esc(t.title)}"></label><label>類別<select name="cat">${opt(CATS,t.cat)}</select></label>`}
   <label>負責人<input name="owner" value="${esc(t.owner||'')}"></label><label>預計完成日<input type="date" name="due" value="${esc(t.due||'')}"></label>
   <label>對應訂單<select name="order"><option value="">自動（依項目名稱的單號）</option>${orders.map(o=>`<option value="${esc(o.id)}" ${(t.orderIds||[]).includes(o.id)?'selected':''}>${esc((o.piNo||'')+' '+(o.clientShort||o.buyerName||''))}</option>`).join('')}</select></label>
   ${isNew?'':`<label>全部紀錄（可直接修改）<textarea name="desc" rows="12">${esc(t.desc||'')}</textarea></label>`}
   <label class="g-chk"><input type="checkbox" name="mark" checked> 有修改就標成本週更新（黃底）</label>
   <label class="g-chk"><input type="checkbox" name="hidden" ${t.hidden?'checked':''}> 在 Excel 裡隱藏這一列</label></div></details></form>
  ${isNew||!t.desc?'':`<div class="vcard"><h3>紀錄</h3><div class="vnote">${esc(t.desc)}</div></div>`}`}
async function saveTask(f){const v=n=>f.elements[n]?String(f.elements[n].value).trim():'',t=JSON.parse(JSON.stringify(cur)),was=JSON.stringify([t.title,t.cat,t.desc,t.status,t.next,t.owner,t.due]);
  if(f.elements.desc&&v('desc')!==String(t.desc||'').trim()){t.desc=v('desc');delete t.h}
  t.title=v('title');t.cat=v('cat');t.owner=v('owner');t.due=v('due');t.hidden=f.elements.hidden.checked;if(v('order'))t.orderIds=[v('order')];else if((t.orderIds||[]).length===1)t.orderIds=[];
  if(v('next')!==(t.next||'')){t.next=v('next');delete t.h}if(v('status')!==t.status){t.status=v('status');delete t.sc}
  if(!t.title)return toast('請填項目名稱');if(!t.id&&!v('add'))return toast('請寫內容');
  if(v('add'))addLine(t,v('date')||todayStr(),v('add'),t.id?'更新':'新增');
  else if(f.elements.mark.checked&&was!==JSON.stringify([t.title,t.cat,t.desc,t.status,t.next,t.owner,t.due]))t.touchedAt=new Date().toISOString();
  const b=f.querySelector('[type=submit]');b.disabled=true;try{await putTask(t);toast('已儲存');cur=null;draw();$('psheet').scrollTop=0}catch(e){handleErr(e);b.disabled=false}}
function open(id){$('pscrim').hidden=false;cur=id?JSON.parse(JSON.stringify(tasks.find(t=>t.id===id)||null)):null;ask=false;draw();$('psheet').scrollTop=0}
window.nupProgress=open;
window.nupTaskFor=o=>{const t=ready&&taskOf(o);return t?{id:t.id,no:t.no,title:t.title,status:t.status,last:entries(t)[0]}:null};
$('pscrim').addEventListener('click',async e=>{if(e.target===$('pscrim')&&!cur){$('pscrim').hidden=true;return}
  const v=e.target.closest('[data-pv]'),i=e.target.closest('[data-pt]'),b=e.target.closest('[data-p]');
  if(v){view=v.dataset.pv;return draw()}if(i)return open(i.dataset.pt);if(!b)return;const a=b.dataset.p;
  if(a==='close')$('pscrim').hidden=true;else if(a==='back'){cur=null;draw()}else if(a==='new'){cur=newTask();draw();$('psheet').scrollTop=0}
  else if(a==='xlsx')exportWeek(b);else if(a==='line'){showLine=!showLine;draw()}
  else if(a==='copy'){const x=$('pLine');try{await navigator.clipboard.writeText(x.value)}catch(_){x.select();document.execCommand('copy')}toast('已複製，可以貼到 LINE')}
  else if(a==='sent'){ask=true;draw()}else if(a==='sentno'){ask=false;draw()}
  else if(a==='sentyes'){const w=week();ask=false;try{await pdb.collection('meta').doc('report').set(Object.assign(strip(meta),{lastFor:w.rep,lastAt:new Date().toISOString()}));toast('已開始新的一週')}catch(x){handleErr(x)}}
  else if(a==='take'||a==='skip'){const box=b.closest('[data-pid]'),z=waiting().find(k=>k.o.id===box.dataset.pid);if(!z)return;b.disabled=true;
    try{if(a==='take'){const text=box.querySelector('textarea').value.trim();if(!text){b.disabled=false;return toast('請寫進度內容')}
        const t=z.t?JSON.parse(JSON.stringify(z.t)):Object.assign(newTask(),{title:`${z.o.country||''}客戶 ${z.o.clientShort||z.o.buyerName||''} - ${itemsSummary(z.o)} (${z.o.piNo||''})`,orderIds:[z.o.id]});
        addLine(t,todayStr(),text,z.t?'更新':'新增');const st=box.querySelector('select').value;if(st!==t.status){t.status=st;delete t.sc}await putTask(t)}
      await pdb.collection('pending').doc(z.o.id).delete();toast(a==='take'?'已加入會議進度':'已略過')}catch(x){handleErr(x);b.disabled=false}}});
$('psheet').addEventListener('input',e=>{if(e.target.id==='pFind'){find=e.target.value;const p=e.target.selectionStart;draw();const n=$('pFind');n.focus();try{n.setSelectionRange(p,p)}catch(_){}}});
$('psheet').addEventListener('submit',e=>{e.preventDefault();if(e.target.id==='pForm')saveTask(e.target)});
function badge(){const n=ready?waiting().length:0,b=document.querySelector('#mNav [data-m=prog]');if(b)b.dataset.n=n||'';hb.textContent=n?`工作進度（${n}）`:'工作進度'}
const refresh=()=>{badge();const a=document.activeElement;if(!cur&&!($('psheet').contains(a)&&/TEXTAREA|INPUT/.test(a.tagName)))draw()};
(async()=>{pdb=await claude.use('db');if(!pdb)return;const sub=(c,f)=>pdb.collection(c).onSnapshot(s=>{f(s.docs.map(x=>Object.assign({id:x.id},x.data())));refresh()},()=>{});
  sub('tasks',L=>{tasks=L;ready=true});sub('pending',L=>pending=L);sub('meta',L=>{meta=L.find(x=>x.id==='report')||{}})})();
const map=L=>Object.fromEntries(L.map(x=>[x.id,strip(x)]));window.nupData=()=>({tasks:map(tasks),pending:map(pending),meta:meta.id?{report:strip(meta)}:{}});
window.__nup={buildXlsx,lineText,week};
})();
