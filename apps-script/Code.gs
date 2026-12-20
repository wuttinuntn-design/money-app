/**
 * รายรับรายจ่าย: ตัวเชื่อม Google Sheet
 * วางโค้ดนี้ใน Extensions > Apps Script ของ Google Sheet ที่จะใช้เก็บข้อมูล
 * แล้วเปลี่ยน KEY ด้านล่างเป็นรหัสลับของคุณเอง (ตั้งยาว ๆ เดายาก)
 */
const KEY = 'เปลี่ยนเป็นรหัสลับของคุณ';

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

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== KEY) return out_({ ok: false, error: 'รหัสลับไม่ถูกต้อง' });
  const s = sheet_(TX_SHEET, HEAD);
  const rows = s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, HEAD.length).getValues() : [];
  const tx = rows.filter(r => r[0]).map(r => ({
    id: String(r[0]), date: day_(r[1]), type: r[2] === 'รายรับ' ? 'in' : 'out',
    cat: String(r[3]), amount: Number(r[4]), note: String(r[5] || ''), ts: Number(r[6]) || 0
  }));
  const pv = sheet_(PLAN_SHEET, ['plan (ข้อมูลของแอป ห้ามแก้)']).getRange('A2').getValue();
  let plan = null;
  try { plan = pv ? JSON.parse(pv) : null; } catch (err) {}
  return out_({ ok: true, tx: tx, plan: plan });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad body' }); }
  if (b.key !== KEY) return out_({ ok: false, error: 'รหัสลับไม่ถูกต้อง' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_(TX_SHEET, HEAD);
    const n = s.getLastRow() - 1;
    const ids = n > 0 ? s.getRange(2, 1, n, 1).getValues() : [];
    const at = {};
    ids.forEach((r, i) => { if (r[0]) at[String(r[0])] = i + 2; });
    const drop = [];
    (b.ops || []).forEach(op => {
      if (op.op === 'put' && op.obj) {
        const t = op.obj;
        const row = [op.id, t.date, t.type === 'in' ? 'รายรับ' : 'รายจ่าย', text_(t.cat), Number(t.amount) || 0, text_(t.note), t.ts || 0];
        if (at[op.id]) s.getRange(at[op.id], 1, 1, row.length).setValues([row]);
        else { s.appendRow(row); at[op.id] = s.getLastRow(); }
      } else if (op.op === 'del') {
        if (at[op.id]) { drop.push(at[op.id]); delete at[op.id]; }
      } else if (op.op === 'plan') {
        sheet_(PLAN_SHEET, ['plan (ข้อมูลของแอป ห้ามแก้)']).getRange('A2').setValue(JSON.stringify(op.plan || {}));
      }
    });
    drop.sort((x, y) => y - x).forEach(r => s.deleteRow(r));
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
