/**
 * 書籍倉儲與出貨登錄平台：Google Apps Script 後端
 * 資料放在這份試算表的分頁：Users、Items、Moves、Addr、Wh、Sessions。
 * 網頁（GitHub Pages）用 POST 呼叫這個 Web App，每次都帶 token；
 * 權限在這裡檢查，客戶只拿得到自己公司的資料，也看不到倉庫區。
 */

// 客戶公司清單放在試算表的 Clients 分頁（id、name、alt），不寫在程式裡
function clients_() {
  const o = {};
  read_('Clients').forEach(c => { o[c.id] = { name: c.name, alt: c.alt || '' }; });
  return o;
}

const COLS = {
  Users: ['u', 'salt', 'hash', 'role', 'client', 'name', 'off'],
  Items: ['id', 'client', 'title', 'ed', 'unit', 'note', 'by', 'at'],
  Moves: ['id', 'item', 'date', 'type', 'qty', 'to', 'status', 'note', 'by', 'at', 'g', 'wh', 'addr', 'lg', 'no', 'eby', 'eat', 'oq'],
  Addr: ['id', 'name', 'addr', 'note', 'clients'],
  Wh: ['id', 'name', 'note'],
  Sessions: ['token', 'u', 'exp'],
  Clients: ['id', 'name', 'alt'],
};
const SESSION_HOURS = 12;

/* ---------------- 試算表存取 ---------------- */
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, COLS[name].length).setValues([COLS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:Z').setNumberFormat('@'); // 全部當文字存，避免日期被自動轉換
  } else if (sh.getLastColumn() < COLS[name].length) {
    // 舊表少了新欄位（例如最後修改人），補上表頭；新欄位都加在最後，舊資料不受影響
    sh.getRange(1, 1, 1, COLS[name].length).setValues([COLS[name]]).setFontWeight('bold');
  }
  return sh;
}
function read_(name) {
  const sh = sheet_(name);
  const v = sh.getDataRange().getValues();
  const head = v.shift() || COLS[name];
  return v.filter(r => r[0] !== '').map(r => {
    const o = {};
    head.forEach((h, i) => {
      let x = r[i];
      if (x instanceof Date) x = Utilities.formatDate(x, 'Asia/Taipei', 'yyyy-MM-dd');
      o[h] = x;
    });
    if ('qty' in o) o.qty = Number(o.qty) || 0;
    if ('off' in o) o.off = o.off === true || o.off === 'TRUE' || o.off === 'true';
    if ('clients' in o) o.clients = String(o.clients || '').split(',').filter(String);
    return o;
  });
}
function row_(name, o) {
  return COLS[name].map(c => {
    const x = o[c];
    if (Array.isArray(x)) return x.join(',');
    if (x === undefined || x === null) return '';
    return typeof x === 'boolean' ? String(x) : String(x);
  });
}
function append_(name, list) {
  if (!list.length) return;
  const sh = sheet_(name);
  sh.getRange(sh.getLastRow() + 1, 1, list.length, COLS[name].length).setNumberFormat('@').setValues(list.map(o => row_(name, o)));
}
function update_(name, key, val, patch) {
  const sh = sheet_(name);
  const v = sh.getDataRange().getValues();
  const head = v[0];
  const k = head.indexOf(key);
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][k]) === String(val)) {
      if (patch === null) { sh.deleteRow(i + 1); return true; }
      Object.keys(patch).forEach(p => {
        const c = head.indexOf(p);
        if (c >= 0) sh.getRange(i + 1, c + 1).setNumberFormat('@').setValue(String(patch[p]));
      });
      return true;
    }
  }
  return false;
}

function deleteWhere_(name, pred) {
  const sh = sheet_(name);
  const v = sh.getDataRange().getValues();
  const head = v[0];
  const keep = v.slice(1).filter(r => { const o = {}; head.forEach((h, i) => o[h] = String(r[i])); return !pred(o); });
  const removed = v.length - 1 - keep.length;
  if (removed) {
    sh.getRange(2, 1, Math.max(v.length - 1, 1), head.length).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, head.length).setNumberFormat('@').setValues(keep.map(r => r.map(x => x instanceof Date ? Utilities.formatDate(x, 'Asia/Taipei', 'yyyy-MM-dd') : String(x))));
  }
  return removed;
}

/* ---------------- 密碼與登入 ---------------- */
function hash_(salt, pw) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return b.map(x => ('0' + (x & 0xff).toString(16)).slice(-2)).join('');
}
function genPw_() {
  const a = 'abcdefghjkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < 8; i++) s += a[Math.floor(Math.random() * a.length)];
  return s;
}
function userOf_(token) {
  if (!token) throw new Error('請重新登入');
  const cache = CacheService.getScriptCache();
  let u = cache.get('t:' + token);
  if (!u) {
    const s = read_('Sessions').find(x => x.token === token && Number(x.exp) > Date.now());
    if (!s) throw new Error('登入已過期，請重新登入');
    u = s.u;
    cache.put('t:' + token, u, 600);
  }
  const user = read_('Users').find(x => x.u === u && !x.off);
  if (!user) throw new Error('帳號已停用');
  return user;
}
function pub_(u) { return { u: u.u, role: u.role, client: u.client || null, name: u.name }; }

/* ---------------- Web App 入口 ---------------- */
function doGet() {
  return ContentService.createTextOutput('倉儲平台後端運作中。');
}
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    out = { ok: true, data: handle_(req.action, req) };
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(action, r) {
  if (action === 'login') {
    // 帳號、密碼都不分大小寫（使用者要求）；舊的大小寫混合密碼照原樣輸入也能登入
    const uid = String(r.u || '').trim().toLowerCase(), pw = String(r.p || '').trim();
    const u = read_('Users').find(x => String(x.u).toLowerCase() === uid && !x.off);
    if (!u || (hash_(u.salt, pw.toLowerCase()) !== u.hash && hash_(u.salt, pw) !== u.hash)) {
      Utilities.sleep(800);
      throw new Error('帳號或密碼不正確，或帳號已停用。');
    }
    const token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
    append_('Sessions', [{ token, u: u.u, exp: Date.now() + SESSION_HOURS * 3600e3 }]);
    return { token, me: pub_(u) };
  }

  // ---- 給「印刷知識庫／助理阿哀」用的服務入口（2026/12/13）----
  // 用試算表的「指令碼屬性」SVC_KEY 驗證；沒設 SVC_KEY 就整段關閉。只回單一客戶的資料。
  if (String(action).startsWith('svc')) {
    const key = PropertiesService.getScriptProperties().getProperty('SVC_KEY');
    if (!key || String(r.key || '') !== key) { Utilities.sleep(800); throw new Error('服務金鑰不正確'); }
    if (action === 'svcClients') return clients_();
    if (action === 'svcCases') return svcCases_(String(r.match || ''));
    if (action === 'svcHistory') return svcHistory_(String(r.match || ''));
    const client = String(r.client || '');
    if (!clients_()[client]) throw new Error('找不到這個客戶');
    if (action === 'svcSummary') return svcSummary_(client);
    if (action === 'svcLink') {
      // 幫這個客戶的帳號開一個 30 分鐘的登入，讓知識庫直接帶進倉儲平台
      const u = read_('Users').find(x => x.client === client && x.role !== 'admin' && !x.off && (!r.u || x.u === r.u));
      if (!u) throw new Error('這個客戶還沒有倉儲帳號');
      const token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
      append_('Sessions', [{ token, u: u.u, exp: Date.now() + 30 * 60e3 }]);
      return { token };
    }
    throw new Error('不認得的服務動作');
  }

  const me = userOf_(r.token);
  const admin = me.role === 'admin';
  const lock = LockService.getScriptLock();

  if (action === 'load') return load_(me);
  if (action === 'logout') { update_('Sessions', 'token', r.token, null); CacheService.getScriptCache().remove('t:' + r.token); return true; }

  lock.waitLock(20000);
  try {
    const stamp = new Date().toISOString();
    switch (action) {
      case 'addMoves': {
        const items = read_('Items');
        const newItems = admin ? (r.items || []) : [];
        const known = new Set(items.concat(newItems).filter(i => admin || i.client === me.client).map(i => i.id));
        const moves = (r.moves || []).map(m => {
          if (!known.has(m.item)) throw new Error('沒有這本書的權限');
          if (!admin) {
            if (me.role !== 'edit') throw new Error('僅閱覽帳號不能新增');
            m = { item: m.item, date: m.date, to: m.to, qty: -Math.abs(Number(m.qty)), note: m.note, addr: m.addr, type: '出貨申請', status: 'req', wh: 'main' };
          }
          return Object.assign({}, m, { id: m.id || Utilities.getUuid().slice(0, 8), by: me.name, at: stamp, eby: '', eat: '' });
        });
        append_('Items', newItems.map(i => Object.assign({}, i, { id: i.id || Utilities.getUuid().slice(0, 8), by: me.name, at: stamp })));
        append_('Moves', moves);
        if (r.newAddr && (admin || me.role === 'edit')) {
          const A = read_('Addr');
          if (!A.some(a => a.name === r.newAddr.name)) append_('Addr', [{ id: Utilities.getUuid().slice(0, 8), name: r.newAddr.name, addr: r.newAddr.addr || '', note: '', clients: admin ? Object.keys(clients_()) : [me.client] }]);
        }
        return moves.length;
      }
      case 'setMove': {
        if (!admin) throw new Error('只有內部可以確認');
        const p = {};
        ['status', 'type', 'date', 'note', 'oq'].forEach(k => { if (k in r.patch) p[k] = r.patch[k]; });
        p.eby = me.name; p.eat = stamp;
        return update_('Moves', 'id', r.id, p);
      }
      case 'delMove': if (!admin) throw new Error('只有內部可以刪除'); return update_('Moves', 'id', r.id, null);
      case 'addAddr': {
        if (!admin && me.role !== 'edit') throw new Error('沒有權限');
        append_('Addr', [{ id: Utilities.getUuid().slice(0, 8), name: r.name, addr: r.addr, note: r.note, clients: admin ? Object.keys(clients_()) : [me.client] }]);
        return true;
      }
      case 'delItem': {
        if (!admin) throw new Error('只有內部可以刪除書籍');
        const n = deleteWhere_('Moves', m => m.item === String(r.id));
        deleteWhere_('Items', i => i.id === String(r.id));
        return n;
      }
      case 'delAddr': if (!admin) throw new Error('沒有權限'); return update_('Addr', 'id', r.id, null);
      case 'addWh': if (!admin) throw new Error('沒有權限'); append_('Wh', [{ id: 'w' + Utilities.getUuid().slice(0, 6), name: r.name, note: r.note }]); return true;
      case 'addUser': {
        if (!admin) throw new Error('沒有權限');
        if (read_('Users').some(x => String(x.u).toLowerCase() === String(r.u).trim().toLowerCase())) throw new Error('這個帳號已存在（帳號不分大小寫）');
        const pw = genPw_(), salt = Utilities.getUuid();
        append_('Users', [{ u: r.u, salt, hash: hash_(salt, pw), role: r.role, client: r.role === 'admin' ? '' : r.client, name: r.name, off: false }]);
        return { pw };
      }
      case 'resetPw': {
        if (!admin) throw new Error('沒有權限');
        const pw = genPw_(), salt = Utilities.getUuid();
        update_('Users', 'u', r.u, { salt, hash: hash_(salt, pw) });
        return { pw };
      }
      case 'setUser': {
        if (!admin) throw new Error('沒有權限');
        if (!['view', 'edit', 'admin'].includes(r.role)) throw new Error('權限不正確');
        if (r.role !== 'admin' && !clients_()[r.client]) throw new Error('客戶帳號要選公司');
        if (r.u === me.u && r.role !== 'admin') throw new Error('不能把自己改成客戶帳號');
        if (!read_('Users').some(x => x.u === r.u)) throw new Error('找不到這個帳號');
        return update_('Users', 'u', r.u, { name: String(r.name || '').trim() || r.u, role: r.role, client: r.role === 'admin' ? '' : r.client });
      }
      case 'toggleUser': {
        if (!admin) throw new Error('沒有權限');
        if (r.u === me.u) throw new Error('不能停用自己');
        const u = read_('Users').find(x => x.u === r.u);
        return update_('Users', 'u', r.u, { off: !u.off });
      }
      case 'changePw': {
        if (String(r.p || '').length < 6) throw new Error('新密碼至少 6 個字');
        const salt = Utilities.getUuid();
        return update_('Users', 'u', me.u, { salt, hash: hash_(salt, String(r.p).trim().toLowerCase()) });
      }
    }
    throw new Error('不認得的動作：' + action);
  } finally {
    lock.releaseLock();
  }
}

function load_(me) {
  const admin = me.role === 'admin';
  let items = read_('Items'), moves = read_('Moves'), addr = read_('Addr');
  if (!admin) {
    items = items.filter(i => i.client === me.client);
    const ids = new Set(items.map(i => i.id));
    // 客戶看到的是訂購數（oq），內部看實際數量（qty）
    moves = moves.filter(m => ids.has(m.item) && !String(m.type).startsWith('調倉')).map(m => {
      const c = Object.assign({}, m);
      if (c.oq !== '' && c.oq !== undefined && c.oq !== null && !isNaN(Number(c.oq))) c.qty = Number(c.oq);
      delete c.wh; delete c.oq; return c;
    });
    addr = addr.filter(a => a.clients.includes(me.client));
  }
  const out = { me: pub_(me), clients: clients_(), items, moves, addr };
  if (admin) {
    out.wh = read_('Wh');
    out.users = read_('Users').map(u => ({ u: u.u, role: u.role, client: u.client || null, name: u.name, off: u.off }));
  }
  return out;
}

/* ---------------- 第一次設定 ----------------
 * 在 Apps Script 編輯器選 setup 執行一次：建立分頁、匯入 Seed.gs 的資料、
 * 建立 admin 帳號（密碼會顯示在執行紀錄裡，登入後請到「帳號管理」改掉）。
 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(COLS).forEach(sheet_);
  if (read_('Items').length) { Logger.log('已經有資料，略過匯入。'); return; }
  append_('Clients', SEED.clients);
  append_('Wh', SEED.wh);
  append_('Items', SEED.items);
  append_('Moves', SEED.moves);
  append_('Addr', SEED.addr);
  const pw = genPw_(), salt = Utilities.getUuid();
  append_('Users', [{ u: 'admin', salt, hash: hash_(salt, pw), role: 'admin', client: '', name: '印研所 管理者', off: false }]);
  const def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  Logger.log('設定完成。admin 的密碼：' + pw);
}

/* 清掉過期的登入紀錄，可以設定成每天自動執行 */
function cleanSessions() {
  const sh = sheet_('Sessions');
  const v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (Number(v[i][2]) < Date.now()) sh.deleteRow(i + 1);
}

/* 重設 admin 密碼：在編輯器選 resetAdmin 執行，新密碼會顯示在執行紀錄。
 * admin 帳號不存在時會自動建立。不需要重新部署。 */
function resetAdmin() {
  const users = read_('Users');
  Logger.log('目前帳號數：' + users.length + '（' + users.map(u => u.u).join('、') + '）');
  const pw = genPw_(), salt = Utilities.getUuid();
  if (users.some(u => u.u === 'admin')) {
    update_('Users', 'u', 'admin', { salt, hash: hash_(salt, pw), off: false });
  } else {
    append_('Users', [{ u: 'admin', salt, hash: hash_(salt, pw), role: 'admin', client: '', name: '印研所 管理者', off: false }]);
    Logger.log('原本沒有 admin 帳號，已建立。');
  }
  Logger.log('admin 的新密碼：' + pw);
}

/* 給助理阿哀的摘要：每本書的庫存、最近出貨、預計出貨與待確認（客戶看得到的範圍，不含倉庫區與調倉） */
function svcSummary_(client) {
  const d = load_({ role: 'client', client: client, u: 'svc', name: 'svc' });
  const out = d.items.map(it => {
    const ms = d.moves.filter(m => m.item === it.id);
    const done = ms.filter(m => m.status === 'done');
    const stock = done.reduce((a, m) => a + Number(m.qty || 0), 0);
    const shipped = done.filter(m => m.type === '出貨').sort((a, b) => String(b.date || '').localeCompare(String(a.date || '')))
      .slice(0, 5).map(m => ({ date: m.date, to: m.to, qty: -Number(m.qty || 0) }));
    const open = ms.filter(m => m.status !== 'done').map(m => ({ date: m.date, type: m.type, status: m.status, to: m.to, qty: Number(m.qty || 0) }));
    return { title: it.title, ed: it.ed, unit: it.unit, stock: stock, shipped: shipped, open: open };
  });
  return { client: client, name: (d.clients[client] || {}).name || client, items: out, at: new Date().toISOString() };
}

/* 給助理阿哀的案件進度：讀 Daniel 的「AI 客戶案件總表」，只回客戶欄含關鍵字的案件，而且只回可以給客戶看的欄位
 * （不回負責人、來源訊息、確認層級、優先程度、待辦、異常備註）。第一次用要在編輯器執行一次 testCases 授權讀取那份試算表。 */
const CASE_SHEET_ID = '1Ox6NVnOpzMbBJg80LQi5V__qGWMpjGf-F-a58u7w9hI';
function svcCases_(match) {
  const keys = match.split(/[、,，\s]+/).map(k => k.trim()).filter(k => k.length >= 2);
  if (!keys.length) throw new Error('沒有案件關鍵字');
  const sh = SpreadsheetApp.openById(CASE_SHEET_ID).getSheetByName('案件總表');
  const v = sh.getDataRange().getDisplayValues();
  const h = v[0].map(String), col = n => h.findIndex(x => x.indexOf(n) >= 0);
  const C = { client: col('客戶'), item: col('品名'), kind: col('工作類別'), state: col('目前狀態'), due: col('預計交期'), done: col('實際完成日'), spec: col('數量'), note: col('最新進度'), upd: col('最後更新') };
  const old = Date.now() - 60 * 864e5, cut = (t, n) => String(t || '').slice(0, n);
  const rows = v.slice(1).filter(r => keys.some(k => String(r[C.client] || '').indexOf(k) >= 0)).filter(r => {
    const d = Date.parse(String(r[C.done] || '').replace(/\//g, '-')); return !d || d > old; });
  return rows.slice(0, 15).map(r => ({ item: cut(r[C.item], 80), kind: cut(r[C.kind], 20), state: cut(r[C.state], 200), due: cut(r[C.due], 120),
    done: cut(r[C.done], 30), spec: cut(r[C.spec], 300), note: cut(r[C.note], 500), upd: cut(r[C.upd], 30) }));
}
/** 這位客戶做過的案子：只回品名與月份（從案件ID取），不回狀態、進度、備註 */
function svcHistory_(match) {
  const keys = match.split(/[、,，\s]+/).map(k => k.trim()).filter(k => k.length >= 2);
  if (!keys.length) throw new Error('沒有案件關鍵字');
  const v = SpreadsheetApp.openById(CASE_SHEET_ID).getSheetByName('案件總表').getDataRange().getDisplayValues();
  const h = v[0].map(String), col = n => h.findIndex(x => x.indexOf(n) >= 0);
  const cId = col('案件ID'), cCl = col('客戶'), cIt = col('品名'), cKind = col('工作類別');
  const seen = {}, out = [];
  v.slice(1).forEach(r => {
    if (!keys.some(k => String(r[cCl] || '').indexOf(k) >= 0)) return;
    const item = String(r[cIt] || '').trim().slice(0, 80); if (!item || seen[item]) return; seen[item] = 1;
    const m = String(r[cId] || '').match(/^(\d{4})(\d{2})/);
    out.push({ item: item, month: m ? m[1] + '-' + m[2] : '', kind: String(r[cKind] || '').slice(0, 20) });
  });
  out.sort((a, b) => b.month.localeCompare(a.month));
  return out.slice(0, 60);
}
/** 一鍵設定：在編輯器選這個函式按「執行」。
 *  沒有 SVC_KEY 就自動產生一把存好；同時試讀案件總表（第一次會跳授權視窗）。
 *  執行紀錄會印出金鑰，複製到 Cloudflare 的 WAREHOUSE_KEY。 */
function setupService() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('SVC_KEY');
  if (!key) { key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); props.setProperty('SVC_KEY', key); }
  const n = SpreadsheetApp.openById(CASE_SHEET_ID).getSheetByName('案件總表').getLastRow() - 1;
  Logger.log('✅ 設定完成。案件總表讀取正常（共 ' + n + ' 列）。');
  Logger.log('下面這串就是金鑰，整串複製到 Cloudflare 的 WAREHOUSE_KEY（不要傳給別人）：');
  Logger.log(key);
}
function testCases() { Logger.log(JSON.stringify(svcCases_('鈔快')).slice(0, 500)); }
