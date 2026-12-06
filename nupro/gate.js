/* ===== NuPro 系統：登入、加密資料庫、附件（取代 Claude 版的雲端資料庫） ===== */
const NP = { GAS_URL: 'https://script.google.com/macros/s/AKfycbySLakF9bJgglywgZbc7Kelc-QvWannkFEqdexZWm995yLK7hoYAcYGeW6Sfz8EZG1V/exec', LS: 'nupro:main', ITER: 310000, IDLE_MIN: 30, REMEMBER_DAYS: 30 };
const G = { appKey: null, salt: null, iter: NP.ITER, key: null, hash: null, vault: null, ready: null, readyRes: null, subs: {}, q: Promise.resolve(), blobs: {}, last: Date.now() };
G.ready = new Promise(r => G.readyRes = r);
const COLLS = ['orders', 'products', 'customers', 'stock', 'stockLog'];
const g$ = id => document.getElementById(id);
const gEsc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
function gLs() { try { return JSON.parse(localStorage.getItem(NP.LS) || '{}'); } catch (e) { return {}; } }
function gLsSet(o) { try { localStorage.setItem(NP.LS, JSON.stringify(Object.assign(gLs(), o))); } catch (e) {} }
function gLsDel(k) { try { const o = gLs(); delete o[k]; localStorage.setItem(NP.LS, JSON.stringify(o)); } catch (e) {} }
function gErr(e) { return e && e.message ? e.message : String(e); }

// ---------- 加密（只在你的裝置上進行） ----------
const gEnc = new TextEncoder(), gDec = new TextDecoder();
function gB64(buf) { const a = buf instanceof Uint8Array ? buf : new Uint8Array(buf); let s = ''; for (let i = 0; i < a.length; i += 0x8000) s += String.fromCharCode.apply(null, a.subarray(i, i + 0x8000)); return btoa(s); }
function gUnb64(s) { const b = atob(s), a = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) a[i] = b.charCodeAt(i); return a; }
async function gDerive(pw, salt, iter) {
  const base = await crypto.subtle.importKey('raw', gEnc.encode(pw), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({ name: 'PBKDF2', salt: gUnb64(salt), iterations: iter || NP.ITER, hash: 'SHA-256' }, base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}
async function gEncBytes(bytes) { const iv = crypto.getRandomValues(new Uint8Array(12)); const ct = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, G.key, bytes); return gB64(iv) + '.' + gB64(ct); }
async function gDecBytes(s) { const p = String(s).split('.'); return new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: gUnb64(p[0]) }, G.key, gUnb64(p[1]))); }
async function gEncJSON(o) { return gEncBytes(gEnc.encode(JSON.stringify(o))); }
async function gDecJSON(s) { return JSON.parse(gDec.decode(await gDecBytes(s))); }

// ---------- 記住這台裝置（金鑰存在瀏覽器的 IndexedDB，無法被讀出原文） ----------
function gIdb(mode, fn) { return new Promise((res, rej) => { let r; try { r = indexedDB.open('nupro', 1); } catch (e) { return rej(e); }
  r.onupgradeneeded = () => r.result.createObjectStore('k'); r.onerror = () => rej(r.error);
  r.onsuccess = () => { const tx = r.result.transaction('k', mode), st = tx.objectStore('k'); const q = fn(st); tx.oncomplete = () => res(q && q.result); tx.onerror = () => rej(tx.error); }; }); }
const gRemember = { get: () => gIdb('readonly', s => s.get('key')).catch(() => null), set: v => gIdb('readwrite', s => s.put(v, 'key')).catch(() => {}), clear: () => gIdb('readwrite', s => s.delete('key')).catch(() => {}) };

// ---------- 連線（經由你的 Google Apps Script） ----------
async function gCloud(action, extra) {
  let r;
  try { r = await fetch(NP.GAS_URL, { method: 'POST', redirect: 'follow', body: JSON.stringify(Object.assign({ key: G.appKey, action }, extra || {})) }); }
  catch (e) { throw new Error('連不上伺服器，請確認網路'); }
  let d; try { d = await r.json(); } catch (e) { throw new Error('伺服器回應錯誤，請稍後再試'); }
  if (d.error === 'BAD_KEY') { gLsDel('appKey'); G.appKey = null; throw new Error('BAD_KEY'); }
  if (d.error) throw new Error(d.error);
  return d;
}
function gEmpty() { const v = { v: 1 }; COLLS.forEach(c => v[c] = {}); return v; }
async function gPack() { return JSON.stringify({ app: 'nupro', v: 1, salt: G.salt, iter: G.iter, data: await gEncJSON(G.vault) }); }
async function gPull() {
  const d = await gCloud('load'); if (!d.exists) throw new Error('找不到資料檔');
  if (d.hash === G.hash) return false;
  const f = JSON.parse(d.content); if (f.salt !== G.salt) throw new Error('KEY_CHANGED');
  G.vault = Object.assign(gEmpty(), await gDecJSON(f.data)); G.hash = d.hash; return true;
}
// 修改資料並存回；別的裝置剛改過時，先抓最新的再重套一次。寫入依序排隊。
function gMutate(fn) {
  const run = async () => {
    const backup = JSON.stringify(G.vault);
    fn(G.vault); gNotify(); gSaving('儲存中…');
    try {
      let r = await gCloud('save', { content: await gPack(), expectHash: G.hash });
      if (r.conflict) { await gPull(); fn(G.vault); r = await gCloud('save', { content: await gPack(), expectHash: G.hash }); if (r.conflict) throw new Error('資料正在別的裝置上修改，請稍後再試'); gNotify(); }
      G.hash = r.hash; gSaving('');
    } catch (e) { gSaving(''); G.vault = JSON.parse(backup); gNotify(); if (gErr(e) === 'KEY_CHANGED') gLock('主密碼已在其他裝置更換，請重新解鎖。'); throw e; }
  };
  const p = G.q.then(run, run); G.q = p.catch(() => {}); return p;
}
function gSaving(t) { const el = g$('gSaving'); if (el) { el.textContent = t || ''; el.hidden = !t; } }

// ---------- 給原本程式用的「資料庫」介面 ----------
function gSnap(c) { return { docs: Object.entries(G.vault[c] || {}).map(([id, d]) => ({ id, data: () => JSON.parse(JSON.stringify(d)) })) }; }
function gNotify(only) { (only || COLLS).forEach(c => (G.subs[c] || []).forEach(cb => { try { cb(gSnap(c)); } catch (e) { console.error(e); } })); }
function gId() { return Array.from(crypto.getRandomValues(new Uint8Array(10)), b => b.toString(16).padStart(2, '0')).join(''); }
const gDb = {
  collection(c) {
    return {
      onSnapshot(cb) { (G.subs[c] = G.subs[c] || []).push(cb); setTimeout(() => cb(gSnap(c)), 0); return () => {}; },
      async add(d) { const id = gId(); await gMutate(v => { (v[c] = v[c] || {})[id] = JSON.parse(JSON.stringify(d)); }); return { id }; },
      doc(id) { return {
        async set(d) { await gMutate(v => { (v[c] = v[c] || {})[id] = JSON.parse(JSON.stringify(d)); }); },
        async update(d) { if (!(G.vault[c] || {})[id]) { const e = new Error('not found'); e.code = 'not_found'; throw e; } await gMutate(v => { if (v[c][id]) Object.assign(v[c][id], JSON.parse(JSON.stringify(d))); }); },
        async delete() { await gMutate(v => { if (v[c]) delete v[c][id]; }); }
      }; }
    };
  }
};
// 附件：加密後存在雲端硬碟「NuPro 系統/附件」
const gAssets = {
  async upload(file) {
    const id = gId(), bytes = new Uint8Array(await file.arrayBuffer());
    await gCloud('putFile', { id, content: JSON.stringify({ type: file.type, data: await gEncBytes(bytes) }) });
    G.blobs[id] = URL.createObjectURL(new Blob([bytes], { type: file.type }));
    return { id, contentType: file.type, sizeBytes: bytes.length };
  },
  async delete(id) { await gCloud('delFile', { id }); if (G.blobs[id]) { URL.revokeObjectURL(G.blobs[id]); delete G.blobs[id]; } }
};
const gBlobLoading = {};
async function gGetBlob(id) {
  if (G.blobs[id]) return (await fetch(G.blobs[id])).blob();
  const d = await gCloud('getFile', { id }); if (!d.exists) throw new Error('找不到附件');
  const f = JSON.parse(d.content), bytes = await gDecBytes(f.data), b = new Blob([bytes], { type: f.type || 'application/octet-stream' });
  G.blobs[id] = URL.createObjectURL(b); return b;
}
function gBlobUrl(id) {
  if (G.blobs[id]) return G.blobs[id];
  if (!gBlobLoading[id]) gBlobLoading[id] = gGetBlob(id).then(() => { document.querySelectorAll('img[data-blob="' + id + '"]').forEach(im => im.src = G.blobs[id]); }).catch(() => { delete gBlobLoading[id]; });
  return 'data:image/gif;base64,R0lGODlhAQABAAAAACH5BAEKAAEALAAAAAABAAEAAAICTAEAOw==';
}
function gDownload(filename, data) {
  const b = data instanceof Blob ? data : new Blob([data], { type: /\.csv$/i.test(filename) ? 'text/csv;charset=utf-8' : 'application/octet-stream' });
  const u = URL.createObjectURL(b), a = document.createElement('a'); a.href = u; a.download = filename; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(u), 60000);
}
const gDownloads = { async save({ filename, data }) { gDownload(filename, data); return { status: 'saved' }; } };
window.claude = { use: async k => { await G.ready; return { db: gDb, assets: gAssets, downloads: gDownloads, user: { can: async () => true } }[k] || null; } };

// ---------- 登入畫面 ----------
function gGate(html) { const g = g$('gate'); g.hidden = false; g.innerHTML = `<div class="g-card"><div class="g-logo">NuPro</div><h1>NuPro 系統</h1>${html}</div>`; const f = g.querySelector('input'); if (f) setTimeout(() => f.focus(), 50); }
function gMsg(t) { const m = g$('gMsg'); if (m) m.textContent = t; }
async function gBoot() {
  if (!(window.crypto && crypto.subtle)) return gGate('<p>這個瀏覽器不支援加密功能，請改用最新版 Safari 或 Chrome。</p>');
  if (!/^https:\/\/script\.google\.com\//.test(NP.GAS_URL)) return gGate('<p class="g-note">系統還差最後一步設定（連結 Google 雲端硬碟），完成後這裡就會顯示登入畫面。</p>');
  G.appKey = gLs().appKey || null;
  if (!G.appKey) return gShowKey();
  gGate('<p class="g-note">正在讀取資料…</p>');
  try {
    const d = await gCloud('load');
    if (!d.exists) return gShowSetup();
    const f = JSON.parse(d.content); G.salt = f.salt; G.iter = f.iter || NP.ITER; G.hash = d.hash; G._data = f.data;
    const rem = await gRemember.get();
    if (rem && rem.salt === G.salt && rem.exp > Date.now()) { try { G.key = rem.key; G.vault = Object.assign(gEmpty(), await gDecJSON(G._data)); return gOpen(); } catch (e) { gRemember.clear(); G.key = null; } }
    gShowUnlock();
  } catch (e) {
    if (gErr(e) === 'BAD_KEY') return gShowKey('通行碼不正確，請重新輸入。');
    gGate(`<div class="g-msg">${gEsc(gErr(e))}</div><button class="g-btn" onclick="gBoot()">重試</button>`);
  }
}
function gShowKey(note) {
  gGate(`<p class="g-note">${note ? '<b class="g-bad">' + gEsc(note) + '</b><br>' : ''}這台裝置第一次使用，請輸入<b>通行碼</b>。每台裝置只要輸入一次。</p>
  <form onsubmit="event.preventDefault();gSaveKey()"><label>通行碼<input id="gKey" type="password" autocapitalize="off" autocomplete="off"></label><button class="g-btn">確定</button></form><div id="gMsg" class="g-msg"></div>`);
}
function gSaveKey() { const k = g$('gKey').value.trim(); if (!k) return gMsg('請輸入通行碼'); gLsSet({ appKey: k }); gBoot(); }
function gShowSetup() {
  gGate(`<p class="g-note">已連上雲端硬碟。第一次使用，請設定<b>主密碼</b>。<br>⚠️ 主密碼不會存在任何地方，<b>忘記就無法打開資料</b>，請寫在紙上收好。</p>
  <form onsubmit="event.preventDefault();gDoSetup()"><label>主密碼（至少 8 個字元）<input id="gP1" type="password" autocomplete="new-password"></label>
  <label>再輸入一次<input id="gP2" type="password" autocomplete="new-password"></label>
  <label>匯入舊系統資料（選填，.json 檔）<input id="gImp" type="file" accept=".json,application/json"></label>
  <button class="g-btn" id="gGo">建立 NuPro 系統</button></form><div id="gMsg" class="g-msg"></div>`);
}
async function gDoSetup() {
  const a = g$('gP1').value, b = g$('gP2').value, file = g$('gImp').files[0];
  if (a.length < 8) return gMsg('主密碼至少要 8 個字元'); if (a !== b) return gMsg('兩次輸入的不一樣');
  let imp = null; if (file) { try { imp = JSON.parse(await file.text()); if (!imp || imp.app !== 'nupro-export') throw 0; } catch (e) { return gMsg('匯入檔格式不正確'); } }
  g$('gGo').disabled = true; g$('gGo').textContent = '建立中…';
  try {
    G.salt = gB64(crypto.getRandomValues(new Uint8Array(16))); G.iter = NP.ITER; G.key = await gDerive(a, G.salt, G.iter);
    G.vault = gEmpty(); if (imp) COLLS.forEach(c => G.vault[c] = imp[c] || {});
    if (imp && imp.files) { let i = 0; for (const [id, f] of Object.entries(imp.files)) { gMsg(`正在上傳附件 ${++i}/${Object.keys(imp.files).length}…`); await gCloud('putFile', { id, content: JSON.stringify({ type: f.type, data: await gEncBytes(gUnb64(f.b64)) }) }); } }
    G.hash = null; const r = await gCloud('save', { content: await gPack(), expectHash: null });
    if (r.conflict) throw new Error('雲端已經有資料檔了，請重新整理頁面。');
    G.hash = r.hash; gRemember.set({ key: G.key, salt: G.salt, exp: Date.now() + NP.REMEMBER_DAYS * 864e5 }); gOpen();
  } catch (e) { g$('gGo').disabled = false; g$('gGo').textContent = '建立 NuPro 系統'; gMsg(gErr(e)); }
}
function gShowUnlock(note) {
  gGate(`<p class="g-note">${note ? '<b class="g-bad">' + gEsc(note) + '</b><br>' : ''}請輸入主密碼。</p>
  <form onsubmit="event.preventDefault();gDoUnlock()"><label>主密碼<input id="gPw" type="password" autocomplete="current-password"></label>
  <label class="g-chk"><input id="gRem" type="checkbox" checked> 這台裝置 ${NP.REMEMBER_DAYS} 天內不用再輸入</label>
  <button class="g-btn" id="gGo">解鎖</button></form><div id="gMsg" class="g-msg"></div>`);
}
async function gDoUnlock() {
  const pw = g$('gPw').value; if (!pw) return gMsg('請輸入主密碼');
  g$('gGo').disabled = true; g$('gGo').textContent = '解鎖中…';
  try { G.key = await gDerive(pw, G.salt, G.iter); G.vault = Object.assign(gEmpty(), await gDecJSON(G._data)); }
  catch (e) { G.key = null; g$('gGo').disabled = false; g$('gGo').textContent = '解鎖'; return gMsg('主密碼不正確'); }
  if (g$('gRem').checked) gRemember.set({ key: G.key, salt: G.salt, exp: Date.now() + NP.REMEMBER_DAYS * 864e5 });
  gOpen();
}
function gOpen() { g$('gate').hidden = true; g$('gate').innerHTML = ''; G.last = Date.now(); delete G._data; if (G.readyRes) { G.readyRes(); G.readyRes = null; } else gNotify(); }
async function gLock(note) { await gRemember.clear(); G.key = null; G.vault = gEmpty(); gNotify(); try { const d = await gCloud('load'); const f = JSON.parse(d.content); G.salt = f.salt; G.iter = f.iter || NP.ITER; G.hash = d.hash; G._data = f.data; } catch (e) {} gShowUnlock(note); }

// 自動同步其他裝置的修改；長時間沒操作會自動上鎖（若沒勾記住裝置）
async function gSync() { if (!G.key || document.hidden) return; try { if (await gPull()) gNotify(); } catch (e) { if (gErr(e) === 'KEY_CHANGED') gLock('主密碼已在其他裝置更換，請重新解鎖。'); } }
setInterval(gSync, 60000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) gSync(); });
['click', 'keydown', 'touchstart'].forEach(ev => document.addEventListener(ev, () => G.last = Date.now(), { passive: true }));
setInterval(async () => { if (G.key && Date.now() - G.last > NP.IDLE_MIN * 6e4) { const r = await gRemember.get(); if (!r) gLock('閒置太久已自動上鎖。'); else G.last = Date.now(); } }, 30000);

// ---------- 設定：匯出備份 / 匯入 / 上鎖 ----------
function gMenu() {
  const g = g$('gate'); g.hidden = false;
  g.innerHTML = `<div class="g-card"><h1>設定</h1>
  <button class="g-btn sec" onclick="gExport()">匯出完整備份（.json，未加密）</button>
  <button class="g-btn sec" onclick="g$('gImp2').click()">從備份檔還原（會取代目前資料）</button><input id="gImp2" type="file" accept=".json,application/json" hidden onchange="gImport(this.files[0])">
  <button class="g-btn sec" onclick="gLock()">上鎖（這台裝置下次要輸入主密碼）</button>
  <button class="g-btn" onclick="g$('gate').hidden=true">關閉</button><div id="gMsg" class="g-msg"></div>
  <p class="g-note">資料加密後存在你的 Google 雲端硬碟「NuPro 系統」資料夾，每天自動保留一份備份。</p></div>`;
}
function gExport() { const o = { app: 'nupro-export', at: new Date().toISOString() }; COLLS.forEach(c => o[c] = G.vault[c]); gDownload('NuPro-備份-' + new Date().toISOString().slice(0, 10) + '.json', JSON.stringify(o, null, 1)); }
async function gImport(file) {
  if (!file) return; let imp; try { imp = JSON.parse(await file.text()); if (imp.app !== 'nupro-export') throw 0; } catch (e) { return gMsg('備份檔格式不正確'); }
  if (!g$('gImpYes')) { gMsg(''); const m = g$('gMsg'); m.innerHTML = `確定用「${gEsc(file.name)}」取代目前所有資料？ <button class="g-btn sm" id="gImpYes">確定還原</button>`; g$('gImpYes').onclick = () => gImport(file); return; }
  try { if (imp.files) for (const [id, f] of Object.entries(imp.files)) await gCloud('putFile', { id, content: JSON.stringify({ type: f.type, data: await gEncBytes(gUnb64(f.b64)) }) });
    await gMutate(v => COLLS.forEach(c => v[c] = imp[c] || {})); gMsg('已還原'); } catch (e) { gMsg(gErr(e)); }
}
document.addEventListener('DOMContentLoaded', gBoot);
