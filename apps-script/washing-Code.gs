/**
 * Apps Script สำหรับ Google Sheet แผนกฟอก (Washing) — แยกจากระบบแผนกเย็บและแผนกตัด
 * ใช้คู่กับ washing.html (หน้ากรอก, repo hourly) และหน้า Washing Dept ใน Dashboard Fac 1 (repo output)
 *
 * Flow ของงาน: รับจากเย็บ → คัดแยก / รอส่ง → ส่งฟอก → ค้างฟอก → รับฟอก
 *   คัดแยก / รอส่ง = รับจากเย็บ − ส่งฟอก
 *   ค้างฟอก        = ส่งฟอก − รับฟอก
 *   WIP Day        = นับจากวันส่งฟอกครั้งแรก ถึงวันรับฟอกครบ (ถ้ายังค้าง นับถึงวันนี้)
 *
 * วิธีติดตั้ง
 * 1. สร้าง Google Sheet ใหม่ (ชีตแผนกฟอก) > Extensions > Apps Script > วางโค้ดนี้ทับทั้งหมด
 * 2. ใส่ ID ของ Google Sheet แผนกตัด ที่ MASTER_SHEET_ID ด้านล่าง (ใช้ Master_LOT ชุดเดียวกับแผนกตัด)
 *    ID คือส่วนกลางของลิงก์ชีต: docs.google.com/spreadsheets/d/<<ID>>/edit
 * 3. Save > เลือกฟังก์ชัน setup แล้วกด Run หนึ่งครั้ง (สร้างแท็บให้ครบ + ขออนุญาตอ่านชีตแผนกตัด)
 * 4. Deploy > New deployment > Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. คัดลอก Web app URL ไปใส่ 2 ที่
 *    - washing-config.js ใน repo hourly (หน้ากรอก)
 *    - WASHING_API_URL ใน index.html ของ repo output (Dashboard Fac 1)
 *
 * แท็บในชีต
 * - Wash_Receive : รับจากเย็บ
 * - Wash_Send    : ส่งฟอก (พร้อมโรงฟอก)
 * - Wash_Return  : รับฟอก (โรงฟอกเติมให้เองจากที่ส่งไป)
 * - Wash_Vendors : รายชื่อโรงฟอกใน Dropdown (เลือก "อื่นๆ" แล้วพิมพ์ชื่อใหม่ ระบบจะเพิ่มให้เอง)
 */

const MASTER_SHEET_ID = '';   // ← ID ของ Google Sheet แผนกตัด (ว่าง = ใช้แท็บ Master_LOT ในชีตนี้แทน)
const SH_MASTER = 'Master_LOT';
const SH_RECV = 'Wash_Receive';
const SH_SEND = 'Wash_Send';
const SH_RET = 'Wash_Return';
const SH_VENDOR = 'Wash_Vendors';
const DEFAULT_VENDORS = ['Thai Charoenkij', 'Ruam Sang Sin', 'Thai Inter', 'APO'];

const HEAD_RECV = ['Timestamp', 'วันที่', 'LOT', 'Model', 'รับจากเย็บ', 'ผู้กรอก'];
const HEAD_SEND = ['Timestamp', 'วันที่', 'LOT', 'Model', 'โรงฟอก', 'ส่งฟอก', 'ผู้กรอก'];
const HEAD_RET = ['Timestamp', 'วันที่', 'LOT', 'Model', 'โรงฟอก', 'รับฟอก', 'ผู้กรอก'];
const HEAD_VENDOR = ['โรงฟอก'];

function setup() {
  const ss = SpreadsheetApp.getActive();
  [[SH_RECV, HEAD_RECV], [SH_SEND, HEAD_SEND], [SH_RET, HEAD_RET], [SH_VENDOR, HEAD_VENDOR]].forEach(([name, head]) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#dbeafe');
    sh.setFrozenRows(1);
    if (name !== SH_VENDOR) sh.getRange('B:B').setNumberFormat('@');   // วันที่เก็บเป็นข้อความ yyyy-MM-dd
    sh.getRange('C:C').setNumberFormat('@');
  });
  const v = ss.getSheetByName(SH_VENDOR);
  if (v.getLastRow() < 2) v.getRange(2, 1, DEFAULT_VENDORS.length, 1).setValues(DEFAULT_VENDORS.map(x => [x]));
  if (!MASTER_SHEET_ID && !ss.getSheetByName(SH_MASTER)) {
    const m = ss.insertSheet(SH_MASTER);
    m.getRange(1, 1, 1, 4).setValues([['LOT', 'Model', 'Order', 'Shipment']]).setFontWeight('bold');
    m.getRange('A:A').setNumberFormat('@');
  }
  const n = Object.keys(masterMap_()).length;
  Logger.log('Master_LOT อ่านได้ ' + n + ' LOT' + (MASTER_SHEET_ID ? ' (จากชีตแผนกตัด)' : ' (จากชีตนี้)'));
}

/* ---------------- GET ---------------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'getWashingLot') return json_(findLot_(p.lot));
    if (p.action === 'getVendors') return json_({ ok: true, vendors: vendors_() });
    if (p.action === 'getDashboard') return json_(dashboard_(p.from, p.to));
    return json_({ ok: true, msg: 'Washing API ready' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

/* ---------------- POST ---------------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const now = new Date();
    const who = String(d.updatedBy || '').trim();
    const date = String(d.date || '').trim();
    const rows = (Array.isArray(d.rows) ? d.rows : []).filter(r => norm_(r.lot) && Number(r.qty) > 0);
    if (!rows.length) return json_({ ok: false, error: 'no rows' });

    if (d.action === 'WASH_RECEIVE') {
      append_(SH_RECV, rows.map(r => [now, date, norm_(r.lot), r.model || '', Number(r.qty), who]));
    } else if (d.action === 'WASH_SEND') {
      rows.forEach(r => addVendor_(r.vendor));
      append_(SH_SEND, rows.map(r => [now, date, norm_(r.lot), r.model || '', String(r.vendor || '').trim(), Number(r.qty), who]));
    } else if (d.action === 'WASH_RETURN') {
      // โรงฟอกของ LOT = โรงที่ส่งไปล่าสุด (ส่งที่เดียวต่อรุ่น) ถ้าไม่มีบันทึกส่งใช้ค่าที่ฟอร์มส่งมา
      const last = lastVendorMap_();
      append_(SH_RET, rows.map(r => [now, date, norm_(r.lot), r.model || '', last[norm_(r.lot)] || String(r.vendor || '').trim(), Number(r.qty), who]));
    } else {
      return json_({ ok: false, error: 'unknown action' });
    }
    return json_({ ok: true, saved: rows.length });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- helpers ---------------- */
function norm_(v) { return String(v || '').trim().toUpperCase(); }
const num_ = v => Number(String(v == null ? '' : v).replace(/,/g, '')) || 0;

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function append_(name, rows) {
  if (!rows.length) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function values_(name, ss) {
  const sh = (ss || SpreadsheetApp.getActive()).getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}

function dateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v || '').trim();
}
function today_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function daysBetween_(a, b) {
  if (!a || !b) return 0;
  return Math.max(0, Math.round((new Date(b + 'T00:00:00') - new Date(a + 'T00:00:00')) / 86400000));
}

let MASTER_CACHE_ = null;
function masterMap_() {
  if (MASTER_CACHE_) return MASTER_CACHE_;
  const ss = MASTER_SHEET_ID ? SpreadsheetApp.openById(MASTER_SHEET_ID) : SpreadsheetApp.getActive();
  const map = {};
  // Master_LOT ของแผนกตัด: A = LOT, B = Model, C = Order, D = Shipment
  values_(SH_MASTER, ss).forEach(r => {
    const lot = norm_(r[0]);
    if (lot) map[lot] = { lot: lot, model: String(r[1] || ''), qty: num_(r[2]), shipment: dateStr_(r[3]) };
  });
  MASTER_CACHE_ = map;
  return map;
}

function vendors_() {
  const seen = {}, out = [];
  values_(SH_VENDOR).forEach(r => { const v = String(r[0] || '').trim(); if (v && !seen[v.toLowerCase()]) { seen[v.toLowerCase()] = 1; out.push(v); } });
  return out.length ? out : DEFAULT_VENDORS.slice();
}
function addVendor_(name) {
  const v = String(name || '').trim();
  if (!v) return;
  if (vendors_().some(x => x.toLowerCase() === v.toLowerCase())) return;
  append_(SH_VENDOR, [[v]]);
}
function lastVendorMap_() {
  const m = {};
  values_(SH_SEND).forEach(r => { const lot = norm_(r[2]), v = String(r[4] || '').trim(); if (lot && v) m[lot] = v; });
  return m;
}

/**
 * รวมยอดทุกขั้นต่อ LOT (ทุกวันที่) + รายการตามช่วงวันที่
 */
function collect_(from, to) {
  const inRange = d => (!from || d >= from) && (!to || d <= to);
  const master = masterMap_();
  const lots = {};
  const getLot = (lot, model) => lots[lot] || (lots[lot] = {
    lot: lot,
    model: (master[lot] && master[lot].model) || model || '',
    shipment: (master[lot] && master[lot].shipment) || '',
    order: (master[lot] && master[lot].qty) || 0,
    recv: 0, sent: 0, ret: 0, vendor: '',
    firstRecv: '', firstSend: '', lastSend: '', lastRet: '', last: ''
  });
  const minD = (a, b) => !a || (b && b < a) ? b : a;
  const maxD = (a, b) => !a || (b && b > a) ? b : a;
  const entries = [];
  const daily = {};
  const day = d => daily[d] || (daily[d] = { date: d, recv: 0, sent: 0, ret: 0 });
  const push = (kind, r, lot, qty, vendor) => {
    const d = dateStr_(r[1]);
    if (!inRange(d)) return;
    day(d)[kind] += qty;
    entries.push({ kind: kind, date: d, lot: lot, model: lots[lot].model, vendor: vendor || '', qty: qty,
      by: String(r[kind === 'recv' ? 5 : 6] || ''), at: r[0] instanceof Date ? r[0].getTime() : 0 });
  };

  values_(SH_RECV).forEach(r => {
    const lot = norm_(r[2]), qty = num_(r[4]), d = dateStr_(r[1]);
    if (!lot || !qty) return;
    const L = getLot(lot, r[3]);
    L.recv += qty; L.firstRecv = minD(L.firstRecv, d); L.last = maxD(L.last, d);
    push('recv', r, lot, qty);
  });
  values_(SH_SEND).forEach(r => {
    const lot = norm_(r[2]), qty = num_(r[5]), d = dateStr_(r[1]), v = String(r[4] || '').trim();
    if (!lot || !qty) return;
    const L = getLot(lot, r[3]);
    L.sent += qty; L.firstSend = minD(L.firstSend, d); L.lastSend = maxD(L.lastSend, d); L.last = maxD(L.last, d);
    if (v) L.vendor = v;
    push('sent', r, lot, qty, v);
  });
  values_(SH_RET).forEach(r => {
    const lot = norm_(r[2]), qty = num_(r[5]), d = dateStr_(r[1]), v = String(r[4] || '').trim();
    if (!lot || !qty) return;
    const L = getLot(lot, r[3]);
    L.ret += qty; L.lastRet = maxD(L.lastRet, d); L.last = maxD(L.last, d);
    if (v && !L.vendor) L.vendor = v;
    push('ret', r, lot, qty, v || L.vendor);
  });

  const today = today_();
  Object.keys(lots).forEach(k => {
    const L = lots[k];
    L.sorting = Math.max(0, L.recv - L.sent);          // คัดแยก / รอส่ง
    L.wip = Math.max(0, L.sent - L.ret);               // ค้างฟอก
    L.retPct = L.order ? Math.round(L.ret / L.order * 100) : 0;
    // WIP Day: ส่งครั้งแรก → รับครบ (ถ้ายังค้าง นับถึงวันนี้)
    L.wipDays = L.firstSend ? daysBetween_(L.firstSend, L.wip > 0 ? today : (L.lastRet || today)) : 0;
    L.stage = L.wip > 0 ? 'wash' : L.sorting > 0 ? 'sort' : (L.order && L.ret >= L.order) ? 'done' : L.ret > 0 ? 'back' : 'recv';
  });
  return { lots: lots, entries: entries, daily: daily };
}

function findLot_(lot) {
  const key = norm_(lot);
  const m = masterMap_()[key];
  const c = collect_('', '');
  const L = c.lots[key];
  if (!m && !L) return { found: false };
  return {
    found: !!m,
    model: (m && m.model) || (L && L.model) || '',
    qty: (m && m.qty) || 0,
    shipment: (m && m.shipment) || '',
    recv: L ? L.recv : 0, sent: L ? L.sent : 0, ret: L ? L.ret : 0,
    vendor: L ? L.vendor : '', firstSend: L ? L.firstSend : ''
  };
}

/**
 * ข้อมูลสำหรับ Dashboard
 * - lots    : ยอดสะสม "ทุกวัน" ต่อ LOT ทุกขั้น (คัดแยก / ค้างฟอก / WIP Day ตอนนี้)
 * - daily   : ยอดรับเย็บ / ส่งฟอก / รับฟอก รายวัน ในช่วงที่เลือก
 * - entries : รายการที่กรอก ในช่วงที่เลือก
 */
function dashboard_(from, to) {
  const c = collect_(from, to);
  return {
    ok: true,
    from: from || '', to: to || '', today: today_(),
    vendors: vendors_(),
    lots: Object.keys(c.lots).map(k => c.lots[k]).sort((a, b) => (b.last || '').localeCompare(a.last || '')),
    daily: Object.keys(c.daily).sort().map(k => c.daily[k]),
    entries: c.entries.sort((a, b) => b.date.localeCompare(a.date) || a.at - b.at),
    updated: new Date().toISOString()
  };
}
