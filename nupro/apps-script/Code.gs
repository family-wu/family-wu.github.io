// ===================== 設定區 =====================
const DRIVE_FOLDER = 'NuPro 系統';          // Google 雲端硬碟裡的資料夾
const VAULT_NAME = 'NuPro.vault';           // 主資料檔（加密）
const FILES_FOLDER = '附件';                 // 附件（加密）放在 NuPro 系統/附件
// ==================================================
//
// 這支程式是 NuPro 系統和 Google 雲端硬碟之間的「中繼站」：
//  - 只轉送已加密的資料，看不到也不保存任何訂單內容。
//  - 通行碼存在「指令碼屬性」，不會出現在程式碼或 GitHub 網頁裡。
//  - 之後改存 pCloud 時，只要換掉這支程式的儲存部分，網址和用法都不變。
//
// 第一次設定（只要做一次）：
//  1. 上方選 setup_drive → 執行 → 依指示授權
//  2. 執行記錄會顯示「通行碼」，請抄下來
//  3. 部署 → 新增部署作業 → 網頁應用程式（執行身分：我／存取權：所有人）

const P = PropertiesService.getScriptProperties();

function setup_drive() {
  folder_();
  if (!P.getProperty('APP_KEY')) P.setProperty('APP_KEY', newKey_());
  Logger.log('✅ 設定完成（資料會加密後存在 Google 雲端硬碟「' + DRIVE_FOLDER + '」資料夾）\n\n通行碼：' +
    P.getProperty('APP_KEY') + '\n\n請把通行碼抄下來，下一步是「部署」。');
}
function showAppKey() { Logger.log('通行碼：' + (P.getProperty('APP_KEY') || '（尚未設定，請先執行 setup_drive）')); }
function resetAppKey() { P.setProperty('APP_KEY', newKey_()); showAppKey(); }
function newKey_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 20); }

function folder_() {
  const id = P.getProperty('FOLDER_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const it = DriveApp.getFoldersByName(DRIVE_FOLDER);
  const f = it.hasNext() ? it.next() : DriveApp.createFolder(DRIVE_FOLDER);
  P.setProperty('FOLDER_ID', f.getId());
  return f;
}
function filesFolder_() {
  const id = P.getProperty('FILES_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const root = folder_(), it = root.getFoldersByName(FILES_FOLDER);
  const f = it.hasNext() ? it.next() : root.createFolder(FILES_FOLDER);
  P.setProperty('FILES_ID', f.getId());
  return f;
}
function md5_(text) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8)); }
function vaultFile_() {
  const id = P.getProperty('VAULT_ID');
  if (id) { try { const f = DriveApp.getFileById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const it = folder_().getFilesByName(VAULT_NAME);
  if (it.hasNext()) { const f = it.next(); P.setProperty('VAULT_ID', f.getId()); return f; }
  return null;
}
function load_() {
  const f = vaultFile_();
  if (!f) return { exists: false };
  const c = f.getBlob().getDataAsString('UTF-8');
  return { exists: true, content: c, hash: md5_(c) };
}
function save_(content, expectHash) {
  if (typeof content !== 'string' || !content) return { error: '沒有資料' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const f = vaultFile_();
    const cur = f ? md5_(f.getBlob().getDataAsString('UTF-8')) : null;
    if ((expectHash || null) !== cur) return { conflict: true, hash: cur };
    if (f) {
      // 每天保留一份備份（最多 30 份）
      const day = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd');
      if (P.getProperty('BACKUP_DAY') !== day) {
        f.makeCopy('備份_' + day + '_' + VAULT_NAME, folder_());
        P.setProperty('BACKUP_DAY', day);
        pruneBackups_();
      }
      f.setContent(content);
    } else {
      const nf = folder_().createFile(VAULT_NAME, content, 'application/json');
      P.setProperty('VAULT_ID', nf.getId());
    }
    return { ok: true, hash: md5_(content) };
  } finally { lock.releaseLock(); }
}
function pruneBackups_() {
  const list = [], it = folder_().getFiles();
  while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf('備份_') === 0) list.push(f); }
  list.sort((a, b) => b.getName().localeCompare(a.getName()));
  list.slice(30).forEach(f => f.setTrashed(true));
}
function safeId_(id) { return /^[A-Za-z0-9_-]{4,80}$/.test(String(id || '')); }
function putFile_(id, content) {
  if (!safeId_(id) || typeof content !== 'string') return { error: 'bad file' };
  const fo = filesFolder_(), it = fo.getFilesByName(id + '.enc');
  if (it.hasNext()) it.next().setContent(content); else fo.createFile(id + '.enc', content, 'text/plain');
  return { ok: true };
}
function getFile_(id) {
  if (!safeId_(id)) return { error: 'bad file' };
  const it = filesFolder_().getFilesByName(id + '.enc');
  if (!it.hasNext()) return { exists: false };
  return { exists: true, content: it.next().getBlob().getDataAsString('UTF-8') };
}
function delFile_(id) {
  if (!safeId_(id)) return { error: 'bad file' };
  const it = filesFolder_().getFilesByName(id + '.enc');
  while (it.hasNext()) it.next().setTrashed(true);
  return { ok: true };
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: 'bad request' }); }
  const key = P.getProperty('APP_KEY');
  if (!key || b.key !== key) { Utilities.sleep(800); return out_({ error: 'BAD_KEY' }); }
  try {
    switch (b.action) {
      case 'ping': return out_({ ok: true });
      case 'load': return out_(load_());
      case 'save': return out_(save_(b.content, b.expectHash));
      case 'putFile': return out_(putFile_(b.id, b.content));
      case 'getFile': return out_(getFile_(b.id));
      case 'delFile': return out_(delFile_(b.id));
    }
    return out_({ error: 'bad action' });
  } catch (err) { return out_({ error: String(err && err.message || err) }); }
}
function doGet() { return out_({ ok: true, app: 'NuPro relay' }); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function testConnection() { const r = load_(); Logger.log(r.exists ? '✅ 讀到資料檔（' + r.content.length + ' 字元）' : '✅ 連線正常，尚未建立資料檔'); }
