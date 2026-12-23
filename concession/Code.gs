/**
 * Backend: ระบบติดตามรถสัมปทาน (FM-BR-062 / 059 / 004)
 * Google Apps Script + Google Sheets
 *
 * วิธีติดตั้ง
 * 1) สร้าง Google Sheet ใหม่ → ส่วนขยาย → Apps Script → วางไฟล์นี้แทน Code.gs
 * 2) รันฟังก์ชัน setup() หนึ่งครั้ง (อนุญาตสิทธิ์) — จะสร้างชีตทั้งหมดให้
 * 3) ใช้งานจริง → การทำให้ใช้งานได้ใหม่ → ประเภท: เว็บแอป
 *      ดำเนินการในฐานะ: ฉัน   ·   ผู้มีสิทธิ์เข้าถึง: ทุกคน
 * 4) คัดลอก URL ที่ลงท้าย /exec ไปใส่ในบรรทัด const API_URL = '...' ของ index.html
 * 5) อัปโหลด index.html ขึ้น GitHub Pages
 * 6) กรอกชีต Sites และ Carts (หรือใช้หน้า "ข้อมูลหลัก" ในเว็บแอป)
 * 7) นำเข้าประวัติเดิมผ่านหน้า "นำเข้าย้อนหลัง" ตามลำดับ 059 → 004 → 062
 *
 * ทุกคอลัมน์เก็บเป็นข้อความ (plain text) เพื่อไม่ให้ Sheets แปลงวันที่/เบอร์รถเอง
 * ชีต AuditLog เก็บทุกการบันทึก/แก้ไข: ใคร ทำอะไร เมื่อไร เหตุผล (ISO 9001 ข้อ 7.5.3)
 */

const SS_ID = ''; // เว้นว่างถ้าสคริปต์ผูกกับชีตนี้อยู่แล้ว
const TABLES = {
  sites: 'Sites',
  carts: 'Carts',
  daily: 'DailyCheck_062',
  bd: 'Breakdown_059',
  insp: 'Inspection_004',
  locks: 'MonthLock',
  log: 'AuditLog',
  legacy: 'Legacy_Excel',
  car: 'CAR_Actions'
};
const HEADERS = {
  sites: ['id', 'name', 'type', 'contract', 'spare', 'by', 'ts'],
  carts: ['id', 'site', 'no', 'serial', 'model', 'color', 'role', 'active', 'by', 'ts'],
  daily: ['id', 'site', 'date', 'cart', 'code', 'checker', 'verifier', 'src', 'by', 'ts'],
  bd: ['id', 'site', 'cart', 'date', 'code', 'usage', 'fail', 'symptom', 'reporter', 'repCart', 'techDate', 'techName', 'doneDate', 'doneTech', 'noon', 'remark', 'src', 'by', 'ts'],
  insp: ['id', 'site', 'cart', 'date', 'job', 'result', 'bd', 'items', 'battery', 'data', 'remark', 'tech', 'customer', 'src', 'by', 'ts'],
  locks: ['id', 'site', 'ym', 'at', 'snapshot', 'by', 'ts'],
  log: ['id', 'ts', 'user', 'role', 'table', 'ref', 'action', 'reason'],
  legacy: ['id', 'site', 'ym', 'contract', 'spare', 'header', 'ready', 'notReady', 'rep', 'pct'],
  car: ['id', 'status', 'owner', 'note', 'by', 'ts']
};

function ss_() {
  if (SS_ID) return SpreadsheetApp.openById(SS_ID);
  const active = SpreadsheetApp.getActive();
  if (active) return active;
  // สคริปต์แบบแยก (standalone): สร้างไฟล์ชีตให้ครั้งแรก แล้วจำ id ไว้
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SS_ID');
  if (!id) { id = SpreadsheetApp.create('ระบบรถสัมปทาน ISO — ฐานข้อมูล').getId(); props.setProperty('SS_ID', id); }
  return SpreadsheetApp.openById(id);
}

function sheet_(t) {
  const name = TABLES[t];
  if (!name) throw new Error('ไม่รู้จักตาราง ' + t);
  let sh = ss_().getSheetByName(name);
  if (!sh) {
    sh = ss_().insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), 40).setNumberFormat('@');
    sh.getRange(1, 1, 1, HEADERS[t].length).setValues([HEADERS[t]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function setup() {
  Object.keys(TABLES).forEach(sheet_);
  if (!readTable_('sites').length) upsert_('sites', [
    {id: 'PC', name: 'ภูเก็ตคันทรี', type: 'สัมปทาน', contract: 100, spare: 2, by: 'setup', ts: new Date().toISOString()},
    {id: 'TB', name: 'ทับละมุ', type: 'สัมปทาน', contract: 40, spare: 5, by: 'setup', ts: new Date().toISOString()},
    {id: 'KR', name: 'คีรีนารา', type: 'สัมปทาน', contract: 25, spare: 1, by: 'setup', ts: new Date().toISOString()}
  ]);
  Logger.log('ฐานข้อมูล: ' + ss_().getUrl());
}

function header_(sh) {
  const lc = sh.getLastColumn();
  return lc ? sh.getRange(1, 1, 1, lc).getValues()[0].map(String).filter(String) : [];
}

function readTable_(t) {
  const sh = sheet_(t), v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  const hd = v[0].map(String);
  return v.slice(1).filter(r => r[0] !== '').map(r => {
    const o = {};
    hd.forEach((k, i) => {
      if (!k) return;
      let x = r[i];
      if (x instanceof Date) x = Utilities.formatDate(x, 'Asia/Bangkok', 'yyyy-MM-dd');
      if (typeof x === 'string' && x.charAt(0) === '[') { try { x = JSON.parse(x); } catch (e) {} }
      o[k] = x === '' ? '' : x;
    });
    return o;
  });
}

function upsert_(t, rows) {
  if (!rows || !rows.length) return 0;
  const sh = sheet_(t);
  let hd = header_(sh);
  const extra = [];
  rows.forEach(r => Object.keys(r).forEach(k => { if (hd.indexOf(k) < 0 && extra.indexOf(k) < 0) extra.push(k); }));
  if (extra.length) {
    hd = hd.concat(extra);
    sh.getRange(1, 1, 1, hd.length).setValues([hd]).setFontWeight('bold');
  }
  const last = sh.getLastRow();
  const idx = new Map();
  if (last > 1) sh.getRange(2, 1, last - 1, 1).getValues().forEach((r, i) => idx.set(String(r[0]), i + 2));
  const toLine = r => hd.map(k => r[k] == null ? '' : (typeof r[k] === 'object' ? JSON.stringify(r[k]) : String(r[k])));
  const appends = [];
  rows.forEach(r => {
    const row = idx.get(String(r.id));
    if (row) sh.getRange(row, 1, 1, hd.length).setValues([toLine(r)]);
    else { appends.push(toLine(r)); idx.set(String(r.id), -1); }
  });
  if (appends.length) {
    const start = sh.getLastRow() + 1;
    sh.getRange(start, 1, appends.length, hd.length).setNumberFormat('@').setValues(appends);
  }
  return rows.length;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const action = (e.parameter.action || 'all');
    if (action === 'all') {
      const out = {};
      Object.keys(TABLES).forEach(t => { if (t !== 'log') out[t] = readTable_(t); });
      out.log = readTable_('log').slice(-200);
      return json_(out);
    }
    return json_({ok: false, error: 'unknown action'});
  } catch (err) {
    return json_({ok: false, error: String(err)});
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const body = JSON.parse(e.postData.contents);
    if (body.action !== 'upsert') return json_({ok: false, error: 'unknown action'});
    if (!TABLES[body.table] || body.table === 'log') return json_({ok: false, error: 'bad table'});
    // เดือนที่ผู้จัดการลงนามปิดแล้ว ห้ามแก้ 062/059/004 (ป้องกันซ้ำฝั่งเซิร์ฟเวอร์)
    if (['daily', 'bd', 'insp'].indexOf(body.table) >= 0) {
      const locks = readTable_('locks').map(l => l.id);
      const hit = body.rows.find(r => r.date && locks.indexOf(r.site + '|' + String(r.date).slice(0, 7)) >= 0);
      if (hit) return json_({ok: false, error: 'เดือนนี้ลงนามปิดแล้ว แก้ไขไม่ได้'});
    }
    const n = upsert_(body.table, body.rows);
    if (body.log) upsert_('log', [body.log]);
    return json_({ok: true, saved: n});
  } catch (err) {
    return json_({ok: false, error: String(err)});
  } finally {
    lock.releaseLock();
  }
}
