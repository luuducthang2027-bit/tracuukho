/**
 * TRA CUU TON KHO NATCOM - 2 kho NEW va NOC (Google Apps Script gan vao Google Sheet)
 * Nguoi dung: mo link /exec
 * Admin (import file): mo link /exec?admin=1
 * Du lieu nam o 2 tab: TonKho_NEW va TonKho_NOC
 * v9: giao dien chi con 2 muc: Tong kho + Chi nhanh, du lieu tu 1 file Bao_cao_ton_kho (tab TonKho_ChiNhanh)
 *     Admin dang nhap bang tai khoan trang chu AssetHome. Cap quyen 1 lan: chay ham CAP_QUYEN_1_LAN.
 */
const SHEETS = { NEW: 'TonKho_NEW', NOC: 'TonKho_NOC' };
const HEAD = ['Code', 'Name', 'Unit', 'Manufacturer', 'Serial', 'PartNumber', 'Qty'];

// ADMIN = TAI KHOAN TRANG CHU ASSETHOME (dang nhap 1 lan, khong co mat khau rieng)
// Duoc import khi: role admin, hoac tick "Duoc import du lieu" va co quyen app 'ma' (Tra cuu ton kho).
const PORTAL_API = 'https://script.google.com/macros/s/AKfycbxckPvykXfmBZFyPcYOt0SL-CQGAUcwf8W2_VAT4l9aMD1oNZRhsk3xTeewobhVLGpu/exec';
const PORTAL_APP = 'ma';

function portal_(body) {
  const r = UrlFetchApp.fetch(PORTAL_API, {
    method: 'post', contentType: 'text/plain;charset=utf-8', payload: JSON.stringify(body),
    muteHttpExceptions: true, followRedirects: true
  });
  try { return JSON.parse(r.getContentText()); } catch (e) { return { ok: false, error: 'Không kết nối được trang chủ / Pa ka konekte ak pòtay la' }; }
}
function grant_(u, token) {
  if (!u) throw new Error('Không đọc được tài khoản');
  const apps = u.apps, allowed = u.role === 'admin' || apps === '*' || (Array.isArray(apps) && apps.indexOf(PORTAL_APP) > -1);
  if (!(u.role === 'admin' || (u.canImport && allowed))) throw new Error('Tài khoản không có quyền import / Kont sa a pa ka enpòte');
  const key = Utilities.getUuid();
  CacheService.getScriptCache().put('adm_' + key, String(u.username), 21600); // 6 gio
  return { key: key, token: token || '', user: u.username, name: u.name || u.username };
}
// Dang nhap bang tai khoan trang chu
function adminLogin(username, password) {
  const r = portal_({ action: 'login', username: String(username || ''), password: String(password || ''), dev: 'tracuukho' });
  if (!r || !r.ok) throw new Error((r && r.error) || 'Sai tên đăng nhập hoặc mật khẩu');
  return grant_(r.user, r.token);
}
// Tu dang nhap lai bang phien trang chu da nho tren may
function adminResume(token) {
  const r = portal_({ action: 'me', token: String(token || '') });
  if (!r || !r.ok) throw new Error('SESSION');
  return grant_(r.user, token);
}
// CHAY HAM NAY 1 LAN TRONG TRINH SOAN THAO (chon CAP_QUYEN_1_LAN > Chay > Cho phep)
// de cap quyen ket noi toi trang chu AssetHome (UrlFetchApp).
function CAP_QUYEN_1_LAN() {
  const r = UrlFetchApp.fetch(PORTAL_API, { muteHttpExceptions: true });
  Logger.log('Ket noi trang chu: HTTP ' + r.getResponseCode() + ' - OK, da cap quyen.');
}
function needAdmin_(key) {
  if (!key || !CacheService.getScriptCache().get('adm_' + key)) throw new Error('Phiên admin hết hạn, hãy đăng nhập lại / Sesyon an fini');
}

function wh_(w) {
  if (!SHEETS[w]) throw new Error('Invalid warehouse');
  return w;
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.data) { // ...?data=1&wh=NEW : tra ve JSON (cho app PWA)
    const w = SHEETS[p.wh] ? p.wh : 'NEW';
    return ContentService.createTextOutput(JSON.stringify(getData(w)))
      .setMimeType(ContentService.MimeType.JSON);
  }
  const t = HtmlService.createTemplateFromFile('Index');
  t.isAdmin = p.admin ? 'true' : 'false';
  return t.evaluate()
    .setTitle('NATCOM Stock Lookup / Chèche stòk NATCOM')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Doc du lieu 1 kho tu Sheet, gom theo ma hang
function getData(w) {
  w = wh_(w);
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS[w]);
  const date = PropertiesService.getScriptProperties().getProperty('DATA_DATE_' + w) || '';
  if (!sh || sh.getLastRow() < 2) return { date: date, items: [] };
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues();
  const map = {}, items = [];
  v.forEach(function (r) {
    const c = String(r[0]).trim();
    if (!c) return;
    let it = map[c];
    if (!it) {
      it = map[c] = { c: c, n: String(r[1]), u: String(r[2]), m: String(r[3]), q: 0, s: [], x: 0 };
      items.push(it);
    }
    const q = Number(r[6]) || 0, s = String(r[4]).trim();
    it.q += q;
    if (s) it.s.push([s, String(r[5]).trim()]); else it.x += q;
  });
  return { date: date, items: items };
}

// Tra ve nguyen bang du lieu (ca dong tieu de) de tai xuong
function getRows(w) {
  w = wh_(w);
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS[w]);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(1, 1, sh.getLastRow(), 7).getValues();
}

function ver() { return 'v9'; }

/* =====================================================================
 * v8: CHI NHANH + KHO THU HOI (tu file Bao_cao_ton_kho_dd-mm-yyyy.xls)
 * Tab Sheet: TonKho_ChiNhanh
 *  - Group CN : kho _NEW / _NOC cua 8 chi nhanh + NATCOM_NEW_CAP (Madeline NEW)
 *  - Group ROT: tat ca kho co duoi ..._ROTATIONAL (kho thu hoi)
 * ===================================================================== */
const RPT_SHEET = 'TonKho_ChiNhanh';
const RPT_HEAD = ['Group', 'WhCode', 'WhName', 'Code', 'Name', 'Unit', 'Good', 'Broken', 'Total'];

function getReport() {
  const sh = SpreadsheetApp.getActive().getSheetByName(RPT_SHEET);
  const date = PropertiesService.getScriptProperties().getProperty('DATA_DATE_RPT') || '';
  if (!sh || sh.getLastRow() < 2) return { date: date, rows: [] };
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  return {
    date: date,
    rows: v.filter(function (r) { return r[0] && r[3] !== ''; }).map(function (r) {
      return [String(r[0]), String(r[1]), String(r[2]), String(r[3]), String(r[4]), String(r[5]),
        Number(r[6]) || 0, Number(r[7]) || 0, Number(r[8]) || 0];
    })
  };
}

function saveReportChunk(rows, first, date, pass) {
  needAdmin_(pass);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(RPT_SHEET) || ss.insertSheet(RPT_SHEET);
    if (first) {
      sh.clear();
      sh.getRange('A:F').setNumberFormat('@'); // giu so 0 dau cua ma hang
      sh.getRange(1, 1, 1, 9).setValues([RPT_HEAD]);
      if (date) PropertiesService.getScriptProperties().setProperty('DATA_DATE_RPT', date);
    }
    if (rows && rows.length) {
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, 9).setValues(rows);
    }
    SpreadsheetApp.flush();
    return sh.getLastRow() - 1;
  } finally {
    lock.releaseLock();
  }
}

// Ghi du lieu 1 kho theo tung dot. first=true: xoa du lieu cu cua kho do va ghi tieu de
function saveChunk(w, rows, first, date, pass) {
  needAdmin_(pass);
  w = wh_(w);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(SHEETS[w]) || ss.insertSheet(SHEETS[w]);
    if (first) {
      sh.clear();
      sh.getRange('A:F').setNumberFormat('@'); // giu so 0 dau, serial dang so
      sh.getRange(1, 1, 1, 7).setValues([HEAD]);
      if (date) PropertiesService.getScriptProperties().setProperty('DATA_DATE_' + w, date);
    }
    if (rows && rows.length) {
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, 7).setValues(rows);
    }
    SpreadsheetApp.flush();
    return sh.getLastRow() - 1;
  } finally {
    lock.releaseLock();
  }
}
