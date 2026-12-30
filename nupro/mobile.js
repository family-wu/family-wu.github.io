/* ===== 手機優先介面（疊在原本系統上，資料與文件功能共用） ===== */
(function(){
const phone=()=>matchMedia('(max-width:760px)').matches;
const inClaude=typeof window.gMenu!=='function'; // Claude 版：沒有設定頁，也不能直接開 mailto / tel
const el=(html)=>{const t=document.createElement('template');t.innerHTML=html.trim();return t.content.firstElementChild};
const wrap=document.querySelector('.wrap');
wrap.prepend(el('<div id="mHomeHead"><h1>NuPro 系統</h1><span id="mDate"></span></div>'));
const kp=wrap.querySelector('.kpis');
kp.before(el('<section class="mblock" id="mTodo"><h2>要處理的事</h2><div class="mlistv"></div></section>'));
kp.before(el('<section class="mblock" id="mHome"></section>'));
wrap.append(el('<button type="button" class="primary" id="mNew2">＋ 新增訂單</button>'));wrap.append(el('<div id="mCards"></div>'));$('mNew2').onclick=()=>{back=null;openSheet()};
document.body.append(el(`<nav id="mNav" aria-label="主選單"><button data-m="home">首頁</button><button data-m="orders">訂單</button><button data-m="prog">進度</button><button data-m="stock">庫存</button><button data-m="more">更多</button></nav>`));
document.body.append(el('<div class="scrim" id="vscrim" hidden><div class="sheet" id="vsheet"></div></div>'));
document.body.append(el(`<div class="scrim" id="morescrim" hidden><div class="sheet" id="moresheet"><div class="sheet-head"><h2>更多</h2><button type="button" class="ghost" data-x="close">關閉</button></div>
<button type="button" data-x="customers">客戶資料<small>地址、聯絡人、付款條件</small></button><button type="button" data-x="products">產品與定價<small>售價、工廠價、重量、棧板</small></button><button type="button" data-x="csv">匯出訂單 CSV<small>可用 Excel 開啟</small></button>${inClaude?'<button type="button" data-x="move">匯出到新系統<small>下載完整資料檔，含照片</small></button>':'<button type="button" data-x="settings">設定<small>備份、還原、登出</small></button>'}</div></div>`));

const md=s=>s?String(s).slice(5).replace('-','/'):'';
const days=s=>Math.round((new Date(s+'T00:00')-new Date(todayStr()+'T00:00'))/864e5);
const inDays=n=>n<0?`已過 ${-n} 天`:n===0?'今天':n===1?'明天':`${n} 天後`;
const due=o=>Math.max(0,Math.round((amountOf(o)-num(o.received))*100)/100);
const name=o=>o.buyerName||o.client||'(未填客戶)';
function todos(){
  const out=[];
  orders.filter(o=>bucket(o)==='active').forEach(o=>{const r=[];let s=9;const add=(p,c,t)=>{r.push(`<span class="${c}">${t}</span>`);s=Math.min(s,p)};
    const wait=['pending','booked'].includes(o.ship),made=['ready','inspected'].includes(o.fact);
    if(o.pay==='overdue')add(0,'red','貨款逾期');
    else if(!wait&&due(o)>0&&o.pay!=='paid')add(0,'red','已出貨，還沒收清');
    if(wait&&o.etd){const n=days(o.etd);if(n<0)add(1,'red',`預計出貨 ${md(o.etd)}，${inDays(n)}`);else if(n<=7)add(2,'amb',`預計出貨 ${md(o.etd)}，${inDays(n)}`)}
    if(!made&&o.fact!=='none'&&o.factDue){const n=days(o.factDue);if(n<0)add(1,'red',`工廠交期 ${md(o.factDue)}，${inDays(n)}`);else if(n<=7)add(2,'amb',`工廠交期 ${md(o.factDue)}，${inDays(n)}`)}
    if(o.fact==='none'&&(o.cust==='confirmed'||['deposit','paid'].includes(o.pay)))add(1,'amb','還沒下單給工廠');
    if(made&&o.pay==='paid'&&wait&&!o.etd)add(3,'blu','已完工、已收款，可以安排出貨');
    if(r.length)out.push([s,`<button type="button" class="mtodo" data-view="${esc(o.id)}"><span><b>${esc(name(o))}</b><small>${esc(o.piNo||'')}</small><small>${r.join('<br>')}</small></span><span class="mgo">›</span></button>`])});
  stock.forEach(x=>{if(x.safety!==''&&x.safety!=null&&num(x.qty)<=num(x.safety))out.push([2,`<button type="button" class="mtodo" data-x="stock"><span><b>${esc(x.nameZh||x.models)}</b><small class="red">庫存剩 ${esc(fmtQty(x.qty))}，低於安全庫存 ${esc(fmtQty(x.safety))}</small></span><span class="mgo">›</span></button>`])});
  return out.sort((a,b)=>a[0]-b[0]).map(x=>x[1]);
}
function drawHome(){
  const d=new Date();$('mDate').textContent=`${d.getMonth()+1}/${d.getDate()}（${'日一二三四五六'[d.getDay()]}）`;
  const t=todos();$('mTodo').querySelector('.mlistv').innerHTML=t.join('')||'<div class="mok">目前沒有要處理的訂單</div>';
  const act=orders.filter(o=>bucket(o)==='active'),ar=sumByCur(act.filter(o=>o.cust!=='inquiry'&&o.pay!=='paid'),due),ks=Object.keys(ar);
  $('mHome').innerHTML=`<h2>目前狀況</h2><div class="msum"><button type="button" data-go="active"><small>進行中訂單</small><b>${act.length} 筆</b></button><button type="button" data-go="unpaid"><small>還沒收的錢</small><b class="${ks.length>1?'sm2':''}">${ks.length?ks.map(c=>esc(fmtMoney(c,ar[c]).replace(/\.00$/,''))).join('<br>'):'0'}</b></button></div>
  <h2 style="margin-top:10px">庫存</h2>${stock.length?`<button type="button" class="mstk" data-x="stock">${sortedStock().map(x=>`<span>${esc(x.nameZh||x.models)}<b>${esc(fmtQty(x.qty))} ${esc(x.unit||'台')}</b></span>`).join('')}</button>`:'<div class="mtodo"><small>還沒有庫存資料</small></div>'}`;
}
let unpaid=false;
function drawCards(){
  const q=query.trim().toLowerCase();
  const L=orders.filter(o=>{if(unpaid&&!(bucket(o)==='active'&&o.cust!=='inquiry'&&o.pay!=='paid'&&due(o)>0))return false;if(filter==='attn'&&!flags(o).length)return false;if(['active','done','cancelled'].includes(filter)&&bucket(o)!==filter)return false;
    return !q||[name(o),o.client,o.clientShort,o.piNo,o.poNo,o.country,o.factNo,o.bl,itemsSummary(o),...(o.items||[]).map(i=>[i.nameZh,i.desc,i.partNo].join(' '))].join(' ').toLowerCase().includes(q)})
    .sort((a,b)=>(bucket(a)==='active'?0:1)-(bucket(b)==='active'?0:1)||String(b.orderDate||'').localeCompare(String(a.orderDate||'')));
  $('mCards').innerHTML=(unpaid?'<div class="mblock"><button type="button" data-go="all">只顯示還沒收清的訂單，點此看全部</button></div>':'')+(L.map(o=>{const f=flags(o),amt=amountOf(o);
    return `<button type="button" class="mcard" data-view="${esc(o.id)}"><span class="t"><span>${esc(o.piNo||'未編號')}</span><span class="a">${amt?esc(fmtMoney(o.currency,amt)):''}</span></span><b>${esc(name(o))}</b><span class="i">${esc(itemsSummary(o))}</span>
    <span class="p">${['cust','fact','pay','ship'].map(s=>`<span class="s-${lvl(s,o[s])}">${esc(lab(s,o[s]))}</span>`).join('')}</span>${f.length?`<span class="w">${f.map(esc).join('、')}</span>`:''}</button>`}).join('')||`<div class="empty"><strong>${orders.length?'沒有符合的訂單':'還沒有訂單'}</strong><span>${orders.length?'換一個分類或清除搜尋字。':'按「＋ 新增訂單」建立第一筆。'}</span></div>`);
}
/* 訂單瀏覽頁 */
let vid=null,payOpen=false,noteOpen=false;
function drawView(){
  if(!vid)return;const o=orders.find(x=>x.id===vid);if(!o)return closeView();
  const amt=amountOf(o),left=due(o),dis=canWrite?'':'disabled';
  const dt=(k,l)=>`<div class="vline"><span>${l}</span><input type="date" data-vd="${k}" aria-label="${l}" value="${esc(o[k]||'')}" ${dis}></div>`;
  const st=s=>`<div class="vline"><span>${STAGES[s].label}</span><select data-vs="${s}" class="s-${lvl(s,o[s])}" aria-label="${STAGES[s].label}" ${dis}>${STAGES[s].opts.map(([k,l])=>`<option value="${k}" ${k===o[s]?'selected':''}>${l}</option>`).join('')}</select></div>`;
  const tel=String(o.buyerTel||'').replace(/[^+\d]/g,''),mail=/^[^\s@,;]+@[^\s@,;]+$/.test(String(o.buyerEmail||'').trim())?o.buyerEmail.trim():'';
  const at=(o.attachments||[]).length;
  $('vsheet').innerHTML=`<div class="vtop"><div><div class="vpi">${esc(o.piNo||'未編號')}${o.country?' · '+esc(o.country):''} · ${o.orderType==='parts'?'零件':'整機'}</div><h2>${esc(name(o))}</h2></div><button type="button" data-v="close">關閉</button></div>
  <div class="vcard"><h3>進度</h3>${['cust','fact','pay','ship'].map(st).join('')}</div>
  <div class="vcard"><h3>收款</h3><div class="vline"><span>總金額</span><span class="big">${esc(fmtMoney(o.currency,amt)||'—')}</span></div><div class="vline"><span>已收</span><span>${esc(fmtMoney(o.currency,num(o.received)))}${o.payDate?`（${esc(md(o.payDate))}）`:''}</span></div><div class="vline"><span>未收</span><span style="font-weight:700;color:var(--${left>0?'bad':'done'})">${left>0?esc(fmtMoney(o.currency,left)):amt>0?'已收清':'還沒填售價'}</span></div>
   ${left>0&&canWrite?(payOpen?`<label>這次收到（${esc(o.currency||'USD')}）<input id="vAmt" type="number" inputmode="decimal" step="any" min="0" value="${left}"></label><label>收款日期<input id="vDate" type="date" value="${todayStr()}"></label><div class="vbtns"><button type="button" data-v="paycancel">取消</button><button type="button" class="primary" data-v="paysave">確認收款</button></div>`:'<button type="button" data-v="pay">登記收款</button>'):''}</div>
  <div class="vcard"><h3>日期</h3>${dt('factDue','工廠交期')}${dt('etd','預計出貨')}${dt('shipDate','實際出貨')}</div>
  <div class="vcard"><h3>品項</h3>${(o.items||[]).map(i=>`<div class="vitem"><div class="vline" style="align-items:flex-start"><span style="color:var(--fg);font-size:16px;flex:1 1 auto;min-width:0">${esc([i.model,i.nameZh||i.desc].filter(Boolean).join(' '))}</span><span style="white-space:nowrap">× ${esc(fmtQty(i.qty))} ${esc(i.unit&&i.unit!=='-'?i.unit:'')}</span></div><small>${[i.partNo&&'Part# '+i.partNo,i.price!==''&&i.price!=null&&'售價 '+fmtMoney(o.currency,i.price),i.cost!==''&&i.cost!=null&&'工廠 NT$'+num(i.cost).toLocaleString('en-US')].filter(Boolean).map(esc).join(' · ')}</small></div>`).join('')||'<span style="color:var(--muted)">還沒有品項</span>'}</div>
  ${o.buyerAttn||o.buyerEmail||o.buyerTel?`<div class="vcard"><h3>聯絡人</h3>${[['姓名',o.buyerAttn],['Email',o.buyerEmail],['電話',o.buyerTel]].filter(x=>x[1]).map(x=>`<div class="vline"><span>${x[0]}</span><span style="user-select:text">${esc(x[1])}</span></div>`).join('')}</div>`:''}
  ${(k=>k?`<div class="vcard"><h3>會議進度</h3><div>${esc(k.no+'. '+k.title)}（${esc(k.status)}）</div>${k.last?`<div class="vnote" style="color:var(--muted)">${esc(k.last.head+' '+k.last.text)}</div>`:''}<button type="button" data-v="prog" data-t="${esc(k.id)}">寫進度</button></div>`:'')(window.nupTaskFor&&nupTaskFor(o))}
  <div class="vcard"><h3>備註</h3>${noteOpen?`<textarea id="vNote" rows="6">${esc(o.notes||'')}</textarea><div class="vbtns"><button type="button" data-v="notecancel">取消</button><button type="button" class="primary" data-v="notesave">儲存備註</button></div>`:`${o.notes?`<div class="vnote">${esc(o.notes)}</div>`:''}${canWrite?`<button type="button" data-v="note">${o.notes?'修改備註':'＋ 寫備註'}</button>`:''}`}</div>
  <div class="vbtns"><button type="button" class="primary full" data-v="docs">產生 PI / CI / PL / 工廠訂單</button><button type="button" data-v="files">照片與附件${at?`（${at}）`:''}</button><button type="button" data-v="edit">編輯全部資料</button>${mail&&!inClaude?`<button type="button" data-v="mail" data-h="mailto:${esc(mail)}">寫 Email</button>`:''}${tel.length>5&&!inClaude?`<button type="button" data-v="tel" data-h="tel:${esc(tel)}">打電話</button>`:''}</div>`;
}
function openView(id){vid=id;payOpen=noteOpen=false;$('vscrim').hidden=false;drawView();$('vsheet').scrollTop=0}
function closeView(){vid=null;$('vscrim').hidden=true}
async function patch(p,msg){if(window.nupArm)nupArm(vid);try{await db.collection('orders').doc(vid).update(Object.assign(p,{updatedAt:new Date().toISOString()}));toast(msg);return true}catch(e){handleErr(e);return false}}
$('vsheet').addEventListener('change',e=>{const t=e.target;
  if(t.dataset.vs)quickSet(vid,t.dataset.vs,t.value);
  else if(t.dataset.vd)patch({[t.dataset.vd]:t.value},'日期已儲存')});
$('vsheet').addEventListener('click',async e=>{const b=e.target.closest('[data-v]');if(!b)return;const a=b.dataset.v,id=vid;
  if(a==='close')closeView();
  else if(a==='pay'){payOpen=true;drawView()} else if(a==='paycancel'){payOpen=false;drawView()}
  else if(a==='paysave'){const o=orders.find(x=>x.id===vid),n=num($('vAmt').value);if(!(n>0))return toast('請輸入收款金額');if(n>due(o)+.001)return toast('金額超過未收的 '+fmtMoney(o.currency,due(o)));
    const rec=Math.round((num(o.received)+n)*100)/100,date=$('vDate').value||todayStr();b.disabled=true;
    if(await patch({received:rec,payDate:date,pay:rec>=amountOf(o)-.001?'paid':'deposit'},'已登記收款 '+fmtMoney(o.currency,n)))payOpen=false;drawView()}
  else if(a==='note'){noteOpen=true;drawView();$('vNote').focus()} else if(a==='notecancel'){noteOpen=false;drawView()}
  else if(a==='notesave'){const v=$('vNote').value.trim();b.disabled=true;if(await patch({notes:v},'備註已儲存')){noteOpen=false;drawView()}else b.disabled=false}
  else if(a==='prog'){closeView();nupProgress(b.dataset.t)}
  else if(a==='mail'||a==='tel')location.href=b.dataset.h;
  else if(['docs','files','edit'].includes(a)){closeView();openSheet(id);if(a!=='edit')selectTab(a==='docs'?'t-docs':'t-files');back=id}
});
/* 從完整編輯頁關閉後，回到剛才的瀏覽頁 */
let back=null;
const _close=window.closeSheet;window.closeSheet=function(f){_close(f);if($('scrim').hidden&&back){const id=back;back=null;if(phone()&&orders.some(o=>o.id===id))openView(id)}};
$('vscrim').addEventListener('click',e=>{if(e.target===$('vscrim'))closeView()});

/* 重畫：資料一有變動就更新；正在輸入時不打斷 */
const editing=()=>payOpen||noteOpen||($('vsheet').contains(document.activeElement)&&document.activeElement.matches('input[type=date]'));
function draw(){drawHome();drawCards();if(vid&&!editing())drawView()}
const _rl=window.renderList;window.renderList=function(){_rl();draw()};
const _rk=window.renderStockKpi;window.renderStockKpi=function(){_rk();drawHome()};

/* 客戶／產品：手機先看清單，點了才進編輯 */
const mode=m=>{$('msheet').dataset.mode=m;$('mClose').textContent=m==='form'&&phone()?'‹ 回清單':'關閉';$('msheet').scrollTop=0};
const _om=window.openMaster;window.openMaster=function(k){_om(k);mode('list')};
const _me=window.mEdit;window.mEdit=function(id){_me(id);if(id===null&&$('msheet').dataset.mode==='form'&&!adding)mode('list')};
let adding=false;
$('mNew').addEventListener('click',()=>{adding=true;mode('form');adding=false});
$('mList').addEventListener('click',e=>{if(e.target.closest('[data-mid]'))mode('form')});
$('mClose').addEventListener('click',e=>{if(phone()&&$('msheet').dataset.mode==='form'){e.stopImmediatePropagation();mode('list')}},true);

/* 下方選單 */
function go(m){document.body.dataset.m=m;document.querySelectorAll('#mNav [data-m]').forEach(b=>b.dataset.m===m?b.setAttribute('aria-current','page'):b.removeAttribute('aria-current'));scrollTo(0,0)}
function act(x){$('morescrim').hidden=true;
  if(x==='stock')openStock();else if(x==='customers'||x==='products')openMaster(x);else if(x==='csv')exportCsv();else if(x==='settings')gMenu();else if(x==='move')exportForNew()}
$('mNav').addEventListener('click',e=>{const b=e.target.closest('[data-m]');if(!b)return;const m=b.dataset.m;
  if(m==='prog')nupProgress();else if(m==='stock')openStock();else if(m==='more')$('morescrim').hidden=false;else{if(m==='orders'){unpaid=false;drawCards()}go(m)}});
document.addEventListener('click',e=>{const v=e.target.closest('[data-view]');if(v)return openView(v.dataset.view);
  const x=e.target.closest('[data-x]');if(x)return act(x.dataset.x);
  const g=e.target.closest('[data-go]');if(g){unpaid=g.dataset.go==='unpaid';filter=g.dataset.go==='active'?'active':'all';window.renderList();go('orders')}});
$('morescrim').addEventListener('click',e=>{if(e.target===$('morescrim'))$('morescrim').hidden=true});
$('chips').addEventListener('click',()=>{if(unpaid){unpaid=false;drawCards()}});
document.addEventListener('keydown',e=>{if(e.key==='Escape'){if(!$('vscrim').hidden)closeView();$('morescrim').hidden=true}});
go('home');draw();
})();
