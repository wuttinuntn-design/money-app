/**
 * รายรับรายจ่าย: ตัวเชื่อม Google Sheet + เปิดแอปจาก Apps Script
 * วางโค้ดนี้ใน Extensions > Apps Script ของ Google Sheet ที่จะใช้เก็บข้อมูล
 * แล้วเปลี่ยน KEY ด้านล่างเป็นรหัสลับของคุณเอง (ตั้งยาว ๆ เดายาก)
 *
 * เปิดแอปจากลิงก์ Apps Script (ไม่ต้องใส่ลิงก์/รหัสในแอป):
 *   Deploy > New deployment > Web app, Execute as: Me, Who has access: Only myself
 *   แล้วเปิดลิงก์ /exec นั้นในมือถือ แอปจะดึงเวอร์ชันล่าสุดจาก GitHub ให้เอง
 */
const KEY = 'เปลี่ยนเป็นรหัสลับของคุณ';
const APP_SRC = 'https://raw.githubusercontent.com/wuttinuntn-design/money-app/main/index.html';

const TX_SHEET = 'รายการ';
const PLAN_SHEET = 'แผน';
const HEAD = ['id', 'วันที่', 'ประเภท', 'หมวด', 'จำนวนเงิน', 'บันทึก', 'ts'];

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(head);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, head.length).setFontWeight('bold');
  }
  return s;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function day_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return String(v);
}
function text_(v) { // stop text from being read as a formula
  v = String(v || '');
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

/* readable copy of cards and loans, rewritten on every plan save */
function debtSheet_(p) {
  const head = ['ประเภท', 'ชื่อ', 'ยอดต่อเดือน (ยอดเต็ม/ค่างวด)', 'แผนจ่าย', 'หนี้คงเหลือ', 'ดอกเบี้ย %/ปี', 'ครบกำหนดวันที่', 'สัญญาจบ'];
  const s = sheet_('หนี้', head);
  const rows = [];
  const add = (kind, name, cat) => {
    const ci = (p.cardInfo || {})[cat] || {};
    const end = ci.end ? (Number(ci.end.slice(5)) + '/' + (Number(ci.end.slice(0, 4)) + 543)) : '';
    rows.push([kind, text_(name), Number((p.due || {})[cat]) || '', Number((p.budgets || {})[cat]) || '', Number(ci.balance) || '',
      (p.rates || {})[cat] == null ? '' : Number(p.rates[cat]), ci.dueDay || '', end]);
  };
  (p.cards || []).forEach(n => add('บัตรเครดิต', n, 'บัตร ' + n));
  (p.loans || []).forEach(n => add('สินเชื่อ', n, 'สินเชื่อ ' + n));
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, head.length).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, head.length).setValues(rows);
  return rows.length;
}

function readAll_() {
  const s = sheet_(TX_SHEET, HEAD);
  const rows = s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, HEAD.length).getValues() : [];
  const tx = rows.filter(r => r[0]).map(r => ({
    id: String(r[0]), date: day_(r[1]), type: r[2] === 'รายรับ' ? 'in' : 'out',
    cat: String(r[3]), amount: Number(r[4]), note: String(r[5] || ''), ts: Number(r[6]) || 0
  }));
  const pv = sheet_(PLAN_SHEET, ['plan (ข้อมูลของแอป ห้ามแก้)']).getRange('A2').getValue();
  let plan = null;
  try { plan = pv ? JSON.parse(pv) : null; } catch (err) {}
  return { ok: true, tx: tx, plan: plan };
}

function writeOps_(ops) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_(TX_SHEET, HEAD);
    const n = s.getLastRow() - 1;
    const ids = n > 0 ? s.getRange(2, 1, n, 1).getValues() : [];
    const at = {};
    ids.forEach((r, i) => { if (r[0]) at[String(r[0])] = i + 2; });
    const drop = [];
    const res = { ok: true, v: 3 };
    (ops || []).forEach(op => {
      if (op.op === 'put' && op.obj) {
        const t = op.obj;
        const row = [op.id, t.date, t.type === 'in' ? 'รายรับ' : 'รายจ่าย', text_(t.cat), Number(t.amount) || 0, text_(t.note), t.ts || 0];
        if (at[op.id]) s.getRange(at[op.id], 1, 1, row.length).setValues([row]);
        else { s.appendRow(row); at[op.id] = s.getLastRow(); }
      } else if (op.op === 'del') {
        if (at[op.id]) { drop.push(at[op.id]); delete at[op.id]; }
      } else if (op.op === 'plan') {
        const ps = sheet_(PLAN_SHEET, ['plan (ข้อมูลของแอป ห้ามแก้)']);
        const prev = ps.getRange('A2').getValue();
        ps.getRange('A2').setValue(JSON.stringify(op.plan || {}));
        SpreadsheetApp.flush();           // the plan is saved even if the extras below fail
        res.plan = (op.plan || {})._ts || true;
        try { res.debts = debtSheet_(op.plan || {}); } catch (err) { res.warn = 'หนี้: ' + err.message; }
        try {
          if (prev) {                     // keep the last 100 versions, so an overwrite can be undone
            const h = sheet_('ประวัติแผน', ['เวลา', 'แผนก่อนหน้า']);
            h.appendRow([new Date(), prev]);
            if (h.getLastRow() > 101) h.deleteRows(2, h.getLastRow() - 101);
          }
        } catch (err) { res.warn = 'ประวัติ: ' + err.message; }
      }
    });
    drop.sort((x, y) => y - x).forEach(r => s.deleteRow(r));
    return res;
  } finally {
    lock.releaseLock();
  }
}

/* The app page, fetched from GitHub and cached for 10 minutes, so updates arrive by themselves. */
function appHtml_() {
  const c = CacheService.getScriptCache();
  const n = Number(c.get('app_n') || 0);
  if (n) {
    const parts = c.getAll(Array.from({ length: n }, (_, i) => 'app_' + i));
    if (Object.keys(parts).length === n) return Array.from({ length: n }, (_, i) => parts['app_' + i]).join('');
  }
  const html = UrlFetchApp.fetch(APP_SRC + '?t=' + Date.now()).getContentText('UTF-8');
  const size = 90000, put = {};
  let i = 0;
  for (let k = 0; k < html.length; k += size) put['app_' + (i++)] = html.slice(k, k + size);
  put.app_n = String(i);
  try { c.putAll(put, 600); } catch (err) {}
  return html;
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.action && !p.key) {
    return HtmlService.createHtmlOutput(appHtml_())
      .setTitle('รายรับรายจ่าย')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
      .setFaviconUrl('https://wuttinuntn-design.github.io/money-app/icon-192.png');
  }
  if (p.key !== KEY) return out_({ ok: false, error: 'รหัสลับไม่ถูกต้อง' });
  if (p.ops || p.ops64) {           // writes sent as GET (the app does this; Chrome on Mac may never finish a POST)
    try {
      const raw = p.ops64 ? Utilities.newBlob(Utilities.base64DecodeWebSafe(p.ops64 + '==='.slice((p.ops64.length + 3) % 4))).getDataAsString('UTF-8') : p.ops;
      return out_(writeOps_(JSON.parse(raw)));
    } catch (err) { return out_({ ok: false, error: 'Apps Script: ' + err.message }); }
  }
  const r = readAll_(); r.v = 3;
  return out_(r);
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad body' }); }
  if (b.key !== KEY) return out_({ ok: false, error: 'รหัสลับไม่ถูกต้อง' });
  try { return out_(writeOps_(b.ops)); } catch (err) { return out_({ ok: false, error: 'Apps Script: ' + err.message }); }
}

/* Called by the app page when it is opened from this script's own link. Only the Sheet's owner gets through. */
function gasApi(body) {
  const who = Session.getActiveUser().getEmail();
  if (!who || who !== Session.getEffectiveUser().getEmail()) return { ok: false, error: 'ไม่มีสิทธิ์' };
  return body && body.ops ? writeOps_(body.ops) : readAll_();
}
