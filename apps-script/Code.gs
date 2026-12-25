/**
 * NATCOM STOCK LOOKUP - v10
 * Giao dien: GitHub Pages (https://luuducthang2027-bit.github.io/tracuukho/) goi API cua file nay.
 * Link /exec van mo giao dien cu (Index.html) de du phong.
 *
 * Du lieu: 1 file Bao_cao_ton_kho_dd-mm-yyyy.xls -> tab TonKho_ChiNhanh
 *   Tong kho  : NATCOM_NEW, NATCOM_NOC, NATCOM_NEW_CAP (Madeline) + kho thu hoi cong ty (NATCOM_..._ROTATIONAL)
 *   Chi nhanh : ART, CEN, NOR, NOT, OUE01-03, SUD (_NEW, _NOC, _ROTATIONAL)
 * Admin: dang nhap bang tai khoan trang chu AssetHome. Cap quyen 1 lan: chay ham CAP_QUYEN_1_LAN.
 *
 * API:
 *   GET  /exec?api=meta  -> {ok, date, ver, n}            (rat nhe, de kiem tra co du lieu moi)
 *   GET  /exec?api=data  -> {ok, date, ver, wh:{}, rows:[[wh,code,name,unit,good,broken,total]]}
 *   POST /exec  body {action:'login', username, password} | {action:'resume', token}
 *                    {action:'save', key, rows, first, date}
 */

const RPT_SHEET = 'TonKho_ChiNhanh';
const RPT_HEAD = ['Group', 'WhCode', 'WhName', 'Code', 'Name', 'Unit', 'Good', 'Broken', 'Total'];
const PORTAL_API = 'https://script.google.com/macros/s/AKfycbxckPvykXfmBZFyPcYOt0SL-CQGAUcwf8W2_VAT4l9aMD1oNZRhsk3xTeewobhVLGpu/exec';
const PORTAL_APP = 'ma';

function ver() { return 'v10'; }

/* ================= WEB ================= */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.api === 'meta') return json_(getMeta_());
  if (p.api === 'data') return ContentService.createTextOutput(getDataJson_()).setMimeType(ContentService.MimeType.JSON);
  const t = HtmlService.createTemplateFromFile('Index');
  t.isAdmin = p.admin ? 'true' : 'false';
  return t.evaluate()
    .setTitle('NATCOM Stock Lookup')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) { return json_({ ok: false, error: 'Bad request' }); }
  try {
    if (b.action === 'login') return json_(Object.assign({ ok: true }, adminLogin(b.username, b.password)));
    if (b.action === 'resume') return json_(Object.assign({ ok: true }, adminResume(b.token)));
    if (b.action === 'save' && b.batch) return json_(Object.assign({ ok: true }, saveStaged_(b)));
    if (b.action === 'save') return json_({ ok: true, n: saveReportChunk(b.rows, b.first, b.date, b.key), ver: getMeta_().ver });
    return json_({ ok: false, error: 'Unknown action' });
  } catch (x) {
    return json_({ ok: false, error: String(x && x.message || x) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ================= DU LIEU + BO NHO DEM ================= */
function getMeta_() {
  const P = PropertiesService.getScriptProperties();
  return { ok: true, date: P.getProperty('DATA_DATE_RPT') || '', ver: P.getProperty('DATA_VER_RPT') || '', n: Number(P.getProperty('DATA_N_RPT') || 0) };
}

// JSON gon cho giao dien moi, luu san trong CacheService (chia nhieu khoi < 100KB)
function getDataJson_() {
  const C = CacheService.getScriptCache(), meta = getMeta_();
  const head = C.get('D_HEAD');
  if (head) {
    const h = JSON.parse(head);
    if (h.ver === meta.ver) {
      const keys = []; for (let i = 0; i < h.n; i++) keys.push('D_' + i);
      const got = C.getAll(keys);
      if (Object.keys(got).length === h.n) return keys.map(function (k) { return got[k]; }).join('');
    }
  }
  const sh = SpreadsheetApp.getActive().getSheetByName(RPT_SHEET);
  const wh = {}, rows = [];
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().forEach(function (r) {
      if (!r[1] || r[3] === '') return;
      const w = String(r[1]);
      if (!wh[w]) wh[w] = String(r[2]);
      rows.push([w, String(r[3]), String(r[4]), String(r[5]), Number(r[6]) || 0, Number(r[7]) || 0, Number(r[8]) || 0]);
    });
  }
  const s = JSON.stringify({ ok: true, date: meta.date, ver: meta.ver, wh: wh, rows: rows });
  try {
    const CH = 90000, put = {}; let n = 0;
    for (let i = 0; i < s.length; i += CH) put['D_' + (n++)] = s.substr(i, CH);
    C.putAll(put, 21600);
    C.put('D_HEAD', JSON.stringify({ ver: meta.ver, n: n }), 21600);
  } catch (x) {}
  return s;
}

// Giu cho giao dien cu tren /exec (Index.html)
function getReport() {
  const d = JSON.parse(getDataJson_());
  return { date: d.date, rows: d.rows.map(function (r) { return ['', r[0], d.wh[r[0]] || '', r[1], r[2], r[3], r[4], r[5], r[6]]; }) };
}

function saveReportChunk(rows, first, date, key) {
  needAdmin_(key);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(RPT_SHEET) || ss.insertSheet(RPT_SHEET);
    const P = PropertiesService.getScriptProperties();
    if (first) {
      sh.clear();
      sh.getRange('A:F').setNumberFormat('@'); // giu so 0 dau cua ma hang
      sh.getRange(1, 1, 1, 9).setValues([RPT_HEAD]);
      if (date) P.setProperty('DATA_DATE_RPT', date);
    }
    if (rows && rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 9).setValues(rows);
    SpreadsheetApp.flush();
    const n = sh.getLastRow() - 1;
    P.setProperty('DATA_VER_RPT', String(Date.now())); // doi ver -> bo nho dem cu tu het hieu luc
    P.setProperty('DATA_N_RPT', String(n));
    return n;
  } finally {
    lock.releaseLock();
  }
}

// Nap theo lo vao tab tam; du so dong moi thay ban dang dung. Rot mang giua chung thi du lieu cu con nguyen.
const TMP_SHEET = 'TonKho_DangNap';
function saveStaged_(b) {
  needAdmin_(b.key);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActive(), P = PropertiesService.getScriptProperties(), rows = b.rows || [];
    let sh = ss.getSheetByName(TMP_SHEET);
    if (b.first) {
      if (sh) ss.deleteSheet(sh);
      sh = ss.insertSheet(TMP_SHEET, ss.getNumSheets());
      sh.getRange('A:F').setNumberFormat('@');
      sh.getRange(1, 1, 1, 9).setValues([RPT_HEAD]).setFontWeight('bold').setBackground('#F26F21').setFontColor('#ffffff');
      sh.setFrozenRows(1);
      P.setProperty('BATCH_RPT', String(b.batch));
    } else if (!sh || P.getProperty('BATCH_RPT') !== String(b.batch)) throw new Error('Mất lượt nạp, hãy nạp lại file. Dữ liệu cũ vẫn giữ nguyên.');
    // vi tri ghi do trinh duyet gui (off) nen goi gui lai khong bi ghi hai lan
    if (rows.length) sh.getRange(2 + (Number(b.off) || 0), 1, rows.length, 9).setValues(rows);
    SpreadsheetApp.flush();
    if (!b.last) return { n: sh.getLastRow() - 1 };
    const n = sh.getLastRow() - 1;
    if (!n || n !== Number(b.total)) throw new Error('Chưa đủ dòng (' + n + '/' + b.total + '), hãy nạp lại. Dữ liệu cũ vẫn giữ nguyên.');
    const old = ss.getSheetByName(RPT_SHEET), prev = ss.getSheetByName(RPT_SHEET + '_Truoc');
    if (prev) ss.deleteSheet(prev);
    if (old) old.setName(RPT_SHEET + '_Truoc').hideSheet(); // giu ban ngay truoc de quay lai khi can
    sh.setName(RPT_SHEET);
    P.deleteProperty('BATCH_RPT');
    if (b.date) P.setProperty('DATA_DATE_RPT', String(b.date));
    P.setProperty('DATA_VER_RPT', String(Date.now()));
    P.setProperty('DATA_N_RPT', String(n));
    return { n: n, ver: getMeta_().ver };
  } finally { lock.releaseLock(); }
}

/* ================= ADMIN = TAI KHOAN TRANG CHU ASSETHOME ================= */
function portal_(body) {
  const r = UrlFetchApp.fetch(PORTAL_API, {
    method: 'post', contentType: 'text/plain;charset=utf-8', payload: JSON.stringify(body),
    muteHttpExceptions: true, followRedirects: true
  });
  try { return JSON.parse(r.getContentText()); } catch (e) { return { ok: false, error: 'Không kết nối được trang chủ' }; }
}
function grant_(u, token) {
  if (!u) throw new Error('Không đọc được tài khoản');
  const apps = u.apps, allowed = u.role === 'admin' || apps === '*' || (Array.isArray(apps) && apps.indexOf(PORTAL_APP) > -1);
  if (!(u.role === 'admin' || (u.canImport && allowed))) throw new Error('Tài khoản không có quyền import / Kont sa a pa ka enpòte');
  const key = Utilities.getUuid();
  CacheService.getScriptCache().put('adm_' + key, String(u.username), 21600); // 6 gio
  return { key: key, token: token || '', user: u.username, name: u.name || u.username };
}
function adminLogin(username, password) {
  const r = portal_({ action: 'login', username: String(username || ''), password: String(password || ''), dev: 'tracuukho' });
  if (!r || !r.ok) throw new Error((r && r.error) || 'Sai tên đăng nhập hoặc mật khẩu');
  return grant_(r.user, r.token);
}
function adminResume(token) {
  const r = portal_({ action: 'me', token: String(token || '') });
  if (!r || !r.ok) throw new Error('SESSION');
  return grant_(r.user, token);
}
function needAdmin_(key) {
  if (!key || !CacheService.getScriptCache().get('adm_' + key)) throw new Error('Phiên admin hết hạn, hãy đăng nhập lại / Sesyon an fini');
}

// CHAY 1 LAN TRONG TRINH SOAN THAO (chon CAP_QUYEN_1_LAN > Chay > Cho phep)
function CAP_QUYEN_1_LAN() {
  const r = UrlFetchApp.fetch(PORTAL_API, { muteHttpExceptions: true });
  Logger.log('Ket noi trang chu: HTTP ' + r.getResponseCode() + ' - OK, da cap quyen.');
}
