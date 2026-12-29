/**
 * ระบบจัดสอนแทน: ตัวเชื่อมข้อมูลกลางผ่าน Google Sheets
 * วิธีติดตั้งอยู่ใน sheets/README.md
 * 1) วางโค้ดนี้ใน Google ชีต > ส่วนขยาย > Apps Script  2) เรียกใช้ฟังก์ชัน setup  3) ทำให้ใช้งานได้เป็นเว็บแอป
 */
const DATA = 'ข้อมูลระบบ (ห้ามแก้)';
const VIEW = 'รายการสอนแทน';
const CONF = 'รหัสเชื่อมต่อ';
const PATH = /^(records|timetable|signatures|settings)\/[A-Za-z0-9_-]{1,80}$/;
const CHUNK = 40000; // a cell holds at most 50,000 characters
const COLS = 12;     // up to 12 chunks per item

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());
  let code = props.getProperty('CODE');
  if (!code) {
    code = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    props.setProperty('CODE', code);
  }
  dataSheet_(ss);
  const c = ss.getSheetByName(CONF) || ss.insertSheet(CONF);
  c.getRange(1, 1, 2, 1).setValues([['รหัสเชื่อมต่อ (ใส่ในหน้าเว็บ เมนูตั้งค่า)'], [code]]);
  writeView_(ss);
}

/** เปลี่ยนรหัสใหม่ เมื่อรหัสเดิมรั่วไหล ทุกเครื่องต้องเชื่อมต่อใหม่ */
function resetCode() {
  PropertiesService.getScriptProperties().deleteProperty('CODE');
  setup();
}

function book_() {
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
}

function dataSheet_(ss) {
  let s = ss.getSheetByName(DATA);
  if (!s) {
    s = ss.insertSheet(DATA);
    s.getRange(1, 1, 1, 3).setValues([['path', 'rev', 'json']]);
    s.setFrozenRows(1);
    s.hideSheet();
  }
  return s;
}

function doGet() {
  return out_({ ok: true, app: 'substitute-teaching' });
}

function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    const code = PropertiesService.getScriptProperties().getProperty('CODE');
    if (!code || String(q.code) !== code) return out_({ err: 'code' });
    if (q.op === 'pull') return out_(pull_(Number(q.since) || 0));
    if (q.op === 'lock') return out_(locked_(function () { return lock_(q); }));
    if (q.op === 'set') return out_(locked_(function () { return set_(q); }));
    return out_({ err: 'invalid_argument' });
  } catch (x) {
    return out_({ err: 'unavailable', message: String(x && x.message || x) });
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function locked_(f) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(15000)) return { err: 'unavailable' };
  try { return f(); } finally { SpreadsheetApp.flush(); l.releaseLock(); }
}

function rev_() {
  const c = CacheService.getScriptCache();
  let v = c.get('rev');
  if (v === null) {
    v = PropertiesService.getScriptProperties().getProperty('REV') || '0';
    c.put('rev', v, 21600);
  }
  return Number(v);
}

/** every item changed after `since`; a deleted item has val null */
function pull_(since) {
  const rev = rev_();
  if (since === rev) return { rev: rev, docs: [] };
  const s = dataSheet_(book_());
  const n = s.getLastRow() - 1;
  const rows = n > 0 ? s.getRange(2, 1, n, 2 + COLS).getValues() : [];
  // a counter behind the page means that the sheet was replaced: send everything
  const from = since > rev ? 0 : since;
  const docs = rows.filter(function (r) { return r[0] && Number(r[1]) > from; }).map(function (r) {
    const j = r.slice(2).map(function (x) { return String(x).replace(/^~/, ''); }).join('');
    return { path: String(r[0]), rev: Number(r[1]), val: j ? JSON.parse(j) : null };
  });
  return { rev: rev, docs: docs, full: from === 0 };
}

function set_(q) {
  if (!PATH.test(q.path)) return { err: 'invalid_argument' };
  const json = q.val === null || q.val === undefined ? '' : JSON.stringify(q.val);
  if (json.length > CHUNK * COLS) return { err: 'invalid_argument' };
  const ss = book_();
  const s = dataSheet_(ss);
  const n = s.getLastRow() - 1;
  const paths = n > 0 ? s.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  const at = paths.indexOf(q.path);
  if (at < 0 && !json) return { rev: rev_() };
  const rev = rev_() + 1;
  const row = [q.path, rev];
  // "~" keeps a piece that starts with = or a digit from being read as a formula or number
  for (let i = 0; i < COLS; i++) {
    const part = json.substr(i * CHUNK, CHUNK);
    row.push(part ? '~' + part : '');
  }
  s.getRange(at < 0 ? n + 2 : at + 2, 1, 1, row.length).setValues([row]);
  SpreadsheetApp.flush();
  PropertiesService.getScriptProperties().setProperty('REV', String(rev));
  CacheService.getScriptCache().put('rev', String(rev), 21600);
  if (q.path.indexOf('records/') === 0) try { writeView_(ss); } catch (x) {}
  return { rev: rev };
}

/** short lease, so that two devices never save at the same moment */
function lock_(q) {
  const c = CacheService.getScriptCache();
  const now = Date.now();
  const cur = JSON.parse(c.get('lease') || 'null');
  if (cur && cur.h !== q.holder && cur.t > now) return { acquired: false };
  const ms = Math.min(30000, Math.max(0, Number(q.ttlMs) || 0));
  if (!ms) c.remove('lease');
  else c.put('lease', JSON.stringify({ h: String(q.holder), t: now + ms }), 60);
  return { acquired: true };
}

/** readable list for the academic office; the page never reads it back */
function writeView_(ss) {
  const d = dataSheet_(ss);
  const n = d.getLastRow() - 1;
  const out = [];
  (n > 0 ? d.getRange(2, 1, n, 2 + COLS).getValues() : []).forEach(function (r) {
    if (String(r[0]).indexOf('records/') !== 0 || !r[2]) return;
    const rec = JSON.parse(r.slice(2).map(function (x) { return String(x).replace(/^~/, ''); }).join(''));
    (rec.rows || []).forEach(function (x) {
      out.push([rec.date, x.n, x.time, x.subj, x.cls, rec.tname, x.subname || (x.sub >= 0 ? 'ครูลำดับ ' + (x.sub + 1) : 'ยังไม่ระบุ'),
        x.mode === 'swap' ? 'แลกคาบ' : 'สอนแทน'].map(plain_));
    });
  });
  out.sort(function (a, b) { return a[0] < b[0] ? 1 : a[0] > b[0] ? -1 : Number(a[1]) - Number(b[1]); });
  const v = ss.getSheetByName(VIEW) || ss.insertSheet(VIEW, 0);
  v.clearContents();
  const all = [['วันที่', 'คาบ', 'เวลา', 'วิชา', 'ชั้น', 'ครูที่ขอ', 'ครูที่สอนแทน', 'รูปแบบ']].concat(out);
  v.getRange(1, 1, all.length, 8).setNumberFormat('@').setValues(all);
  v.setFrozenRows(1);
}

function plain_(x) {
  const s = String(x === undefined || x === null ? '' : x);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
