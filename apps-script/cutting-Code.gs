/**
 * Apps Script สำหรับ Google Sheet แผนกตัด (แยกจากระบบแผนกเย็บ)
 * ใช้คู่กับ cutting.html (หน้ากรอก, repo hourly) และหน้า Cutting Dept ใน Dashboard Fac 1 (repo output)
 *
 * วิธีติดตั้ง
 * 1. สร้าง Google Sheet ใหม่ > Extensions > Apps Script > วางโค้ดนี้ทับทั้งหมด > Save
 * 2. เลือกฟังก์ชัน setup แล้วกด Run หนึ่งครั้ง (ระบบจะสร้างแท็บให้ครบ)
 * 3. Deploy > New deployment > Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. คัดลอก Web app URL ไปใส่ 2 ที่
 *    - cutting-config.js ใน repo hourly (หน้ากรอก)
 *    - CUTTING_API_URL ใน index.html ของ repo output (Dashboard Fac 1)
 *
 * แท็บในชีต
 * - Master_LOT     : LOT | Model | Order (ยอดสั่ง, ตัว) | Shipment (วันส่ง) | ปัก | สกรีน | LINE | ชื่อผ้า (H) | ปัก | สกรีน  (E/F: ใส่ Y หรืออะไรก็ได้ = ต้องทำ, ว่าง = ไม่มี)
 * - Cutting_Output : ยอดตัดที่กรอกจากหน้าฟอร์ม
 * - Cutting_Send   : ยอดส่งปัก / สกรีน
 * - Cutting_Plan   : แผนตัดคร่าวๆ ประจำวัน (หน้า cutting-plan.html) วันที่ | LOT | Model
 * - Cutting_Table  : โต๊ะตัดรายวัน ปูมือ / ปูเครื่อง / จำนวนคน (หน้ายอดตัดตอนเย็น)
 * - Cutting_Done   : วันที่ส่งลงเย็บครบของแต่ละ LOT (= วันจบ) (หน้าแผน แท็บ 2)
 * - Cutting_Repair : งานตีกลับมาเปลี่ยนชิ้น แยกต้นทาง / สาเหตุ (หน้าแผน แท็บ 3)
 * - Cutting_Return : ยอดรับกลับจากร้านปัก / สกรีน (รับได้หลายรอบต่อ LOT, ไม่มีของเสีย นับเต็มเสมอ)
 *
 * อัปเดตจากเวอร์ชันเดิม: วางโค้ดทับ > Run setup หนึ่งครั้ง (สร้างแท็บ Cutting_Return) > Deploy > Manage deployments > แก้ไข > New version
 */

const SH_MASTER = 'Master_LOT';
const SH_OUTPUT = 'Cutting_Output';
const SH_SEND = 'Cutting_Send';
const SH_NOTE = 'Cutting_Note';
const SH_RETURN = 'Cutting_Return';
const SH_PLAN = 'Cutting_Plan';
const SH_TABLE = 'Cutting_Table';
const SH_DONE = 'Cutting_Done';
const SH_REPAIR = 'Cutting_Repair';
const OVERDUE_DAYS = 7;   // ส่งไปเกินกี่วันแล้วยังรับกลับไม่ครบ ให้ Dashboard เตือน

const HEAD_NOTE = ['Timestamp', 'วันที่', 'โต๊ะ', 'หมายเหตุ', 'ผู้กรอก'];
const HEAD_MASTER = ['LOT', 'Model', 'Order', 'Shipment'];
const HEAD_OUTPUT = ['Timestamp', 'วันที่', 'โต๊ะ', 'LOT', 'Model', 'Shipment', 'ยอดตัด', 'หมายเหตุ', 'ผู้กรอก', 'วิธีปูผ้า', 'จำนวนโต๊ะ'];
const HEAD_SEND = ['Timestamp', 'วันที่', 'LOT', 'Model', 'Shipment', 'ส่งปัก', 'ส่งสกรีน', 'ผู้กรอก', 'ร้านปัก', 'ร้านสกรีน', 'ปัก ชิ้น/ตัว', 'สกรีน ชิ้น/ตัว'];
const HEAD_PLAN = ['Timestamp', 'วันที่', 'LOT', 'Model', 'Shipment', 'ผู้กรอก'];
const HEAD_TABLE = ['Timestamp', 'วันที่', 'โต๊ะ', 'ปูมือ', 'ปูเครื่อง', 'จำนวนคน', 'ผู้กรอก'];
const HEAD_DONE = ['Timestamp', 'วันที่ส่งลงเย็บครบ', 'LOT', 'Model', 'ผู้กรอก'];
const HEAD_REPAIR = ['Timestamp', 'วันที่', 'LOT', 'Model', 'ต้นทาง', 'สาเหตุ', 'จำนวน', 'ระบุเพิ่ม', 'ผู้กรอก'];
const HEAD_RETURN = ['Timestamp', 'วันที่', 'LOT', 'Model', 'Shipment', 'งาน', 'ร้าน', 'รับกลับ', 'ผู้กรอก'];
const JOB_NAME = { emb: 'ปัก', scr: 'สกรีน' };
const jobKey_ = v => { const t = String(v || '').trim(); return t === 'scr' || t === 'สกรีน' ? 'scr' : 'emb'; };

function setup() {
  const ss = SpreadsheetApp.getActive();
  [[SH_MASTER, HEAD_MASTER], [SH_OUTPUT, HEAD_OUTPUT], [SH_SEND, HEAD_SEND], [SH_NOTE, HEAD_NOTE], [SH_RETURN, HEAD_RETURN], [SH_PLAN, HEAD_PLAN], [SH_TABLE, HEAD_TABLE], [SH_DONE, HEAD_DONE], [SH_REPAIR, HEAD_REPAIR]].forEach(([name, head]) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0 || name !== SH_MASTER) {
      sh.getRange(1, 1, 1, head.length).setValues([head]);
      sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#ccfbf1');
      sh.setFrozenRows(1);
    }
  });
  // วันที่เก็บเป็นข้อความ yyyy-MM-dd ไม่ให้ชีตแปลงเป็น Date เอง
  ss.getSheetByName(SH_OUTPUT).getRange('B:B').setNumberFormat('@');
  ss.getSheetByName(SH_SEND).getRange('B:B').setNumberFormat('@');
  ss.getSheetByName(SH_NOTE).getRange('B:B').setNumberFormat('@');
  ss.getSheetByName(SH_RETURN).getRange('B:B').setNumberFormat('@');
  ss.getSheetByName(SH_PLAN).getRange('B:B').setNumberFormat('@');
  [SH_TABLE, SH_DONE, SH_REPAIR].forEach(n => ss.getSheetByName(n).getRange('B:B').setNumberFormat('@'));
  // Master_LOT: หัวคอลัมน์ E / F ถ้ายังว่าง
  const m = ss.getSheetByName(SH_MASTER);
  if (!m.getRange('E1').getValue()) m.getRange('E1').setValue('ปัก');
  if (!m.getRange('F1').getValue()) m.getRange('F1').setValue('สกรีน');
  ss.getSheetByName(SH_MASTER).getRange('A:A').setNumberFormat('@');
}

/* ---------------- GET ---------------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'getCuttingLot') return json_(findLot_(p.lot));
    if (p.action === 'getDashboard') return json_(dashboard_(p.from, p.to));
    if (p.action === 'getFabricList') return json_(fabricList_());
    return json_({ ok: true, msg: 'Cutting API ready' });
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
    const rows = Array.isArray(d.rows) ? d.rows : [];

    if (d.action === 'CUTTING_OUTPUT') {
      const out = rows.map(r => [now, date, d.table || '', norm_(r.lot), r.model || '', r.shipment || '',
        Number(r.qty) || 0, r.note || '', who, r.method || '', Number(r.tables) || '']);
      append_(SH_OUTPUT, out);
      // หมายเหตุอื่นๆ ของรอบนี้ (1 ข้อความต่อการกดบันทึก)
      const note = String(d.note || '').trim();
      if (note) append_(SH_NOTE, [[now, date, d.table || '', note, who]]);
      // จำนวนคนของโต๊ะ + วิธีปูผ้าที่ใช้ในรอบนี้ (สรุปจากรายรุ่น) · 1 แถวต่อการกดบันทึก
      const hand = d.hand || rows.some(r => r.method === 'ปูมือ'), machine = d.machine || rows.some(r => r.method === 'ปูเครื่อง');
      if (hand || machine || Number(d.people) > 0) append_(SH_TABLE, [[now, date, d.table || '', hand ? 'Y' : '', machine ? 'Y' : '', Number(d.people) || '', who]]);
    } else if (d.action === 'CUTTING_SEND') {
      const out = rows.map(r => [now, date, norm_(r.lot), r.model || '', r.shipment || '',
        Number(r.embroidery) || 0, Number(r.screen) || 0, who, r.embVendor || '', r.screenVendor || '',
        Number(r.embroidery) > 0 ? pcs_(r.embPcs) : '', Number(r.screen) > 0 ? pcs_(r.scrPcs) : '']);
      append_(SH_SEND, out);
    } else if (d.action === 'CUTTING_RETURN') {
      // งานเก็บเป็นคำไทย (ปัก / สกรีน) ให้อ่านในชีตได้ตรง ๆ
      const out = rows.filter(r => Number(r.qty) > 0).map(r => [now, date, norm_(r.lot), r.model || '', r.shipment || '',
        JOB_NAME[jobKey_(r.job)], String(r.vendor || '').trim(), Number(r.qty) || 0, who]);
      append_(SH_RETURN, out);
    } else if (d.action === 'CUTTING_DONE') {
      append_(SH_DONE, rows.map(r => [now, date, norm_(r.lot), r.model || '', who]));
    } else if (d.action === 'CUTTING_REPAIR') {
      // 1 แถวต่อ 1 สาเหตุ
      append_(SH_REPAIR, (d.items || []).filter(x => Number(x.qty) > 0).map(x =>
        [now, date, norm_(d.lot), d.model || '', x.source || '', x.reason || '', Number(x.qty) || 0, x.detail || '', who]));
    } else if (d.action === 'CUTTING_PLAN') {
      // แผนตัดคร่าวๆ: วันนี้จะตัดรุ่นไหนบ้าง (ไม่มีโต๊ะ ไม่มีจำนวน)
      const out = rows.map(r => [now, date, norm_(r.lot), r.model || '', r.shipment || '', who]);
      append_(SH_PLAN, out);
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

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function append_(name, rows) {
  if (!rows.length) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function values_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}

function dateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v || '').trim();
}

// คอลัมน์ชื่อผ้าใน Master_LOT: หาจากหัวคอลัมน์ (ผ้า / ชื่อผ้า / Fabric ...) ถ้าไม่เจอใช้คอลัมน์ H
function fabricCol_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH_MASTER);
  if (!sh || sh.getLastColumn() < 1) return 7;
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  for (let i = 7; i < head.length; i++) if (/^(ชื่อ)?ผ้า|fabric/i.test(String(head[i] || '').trim())) return i;
  return 7;
}

// ชิ้นต่อตัวของงานปัก / สกรีน (เลือกตอนส่ง เช่น กระเป๋า 2 ข้าง = 2) · ว่าง = 1
function pcs_(v) {
  const x = Number(v);
  return x >= 1 && x <= 20 ? Math.round(x) : 1;
}

// ชิ้น → ตัว (ปัดทศนิยม 1 ตำแหน่ง เผื่อส่งไม่ครบคู่)
function toPc_(q, p) {
  return p > 1 ? Math.round(q / p * 10) / 10 : q;
}

function masterMap_() {
  const map = {}, fc = fabricCol_();
  values_(SH_MASTER).forEach(r => {
    const lot = norm_(r[0]);
    // C = Order (ยอดสั่ง เป็นตัวเลข), D = Shipment (วันส่ง)
    // E = ปัก, F = สกรีน (มีค่าอะไรก็ได้ = ต้องทำ), G = LINE (ไลน์เย็บที่รับงาน), H = ชื่อผ้า (แผนกผ้าใช้)
    if (lot) map[lot] = { lot: lot, model: String(r[1] || ''), qty: Number(String(r[2]).replace(/,/g, '')) || 0, shipment: dateStr_(r[3]),
      needEmb: !!String(r[4] || '').trim(), needScr: !!String(r[5] || '').trim(), line: String(r[6] || '').trim(), fabric: String(r[fc] || '').trim() };
  });
  return map;
}

/**
 * รายชื่อผ้าไม่ซ้ำจาก Master_LOT คอลัมน์ H (สำหรับช่องพิมพ์แล้วเด้งรายการในฟอร์มแผนกผ้า)
 * ผ้าเดียวกันที่เขียนต่างกันแค่ช่องว่าง / ตัวพิมพ์เล็กใหญ่ นับเป็นผ้าเดียว (ใช้ชื่อที่เจอครั้งแรก)
 * คืน { ok, fabrics: [{ fabric, models[], lots[{ lot, model, qty, shipment, line }] }] } เรียงตามชื่อผ้า
 */
function fabricList_() {
  const master = masterMap_(), by = {};
  Object.keys(master).forEach(k => {
    const m = master[k], name = m.fabric;
    if (!name) return;
    const key = name.replace(/\s+/g, ' ').toUpperCase();
    const f = by[key] || (by[key] = { fabric: name, models: [], lots: [] });
    if (m.model && f.models.indexOf(m.model) < 0) f.models.push(m.model);
    f.lots.push({ lot: m.lot, model: m.model, qty: m.qty, shipment: m.shipment, line: m.line });
  });
  const fabrics = Object.keys(by).map(k => by[k]).sort((a, b) => a.fabric.localeCompare(b.fabric));
  fabrics.forEach(f => f.lots.sort((a, b) => a.lot.localeCompare(b.lot)));
  return { ok: true, fabrics: fabrics, updated: new Date().toISOString() };
}

function findLot_(lot) {
  const key = norm_(lot);
  const m = masterMap_()[key];
  if (!m) return { found: false };
  // ยอดตัดที่บันทึกไปแล้วทั้งหมดของ LOT นี้ (ใช้ล็อกไม่ให้กรอกเกิน Order)
  let cutDone = 0;
  values_(SH_OUTPUT).forEach(r => { if (norm_(r[3]) === key) cutDone += Number(r[6]) || 0; });
  // ยอดส่งปัก / สกรีนสะสม (ใช้ล็อกไม่ให้ส่งเกินยอดที่ตัดแล้ว)
  // ยอดส่งนับเป็นชิ้น · ชิ้นต่อตัวใช้ค่าที่เลือกครั้งล่าสุดของ LOT นี้ (เพดาน = ยอดตัด × ชิ้นต่อตัว)
  let embDone = 0, scrDone = 0, embPcs = 0, scrPcs = 0;
  values_(SH_SEND).forEach(r => { if (norm_(r[2]) === key) {
    embDone += Number(r[5]) || 0; scrDone += Number(r[6]) || 0;
    if (Number(r[5]) > 0) embPcs = pcs_(r[10]);
    if (Number(r[6]) > 0) scrPcs = pcs_(r[11]);
  } });
  // ส่งไป / รับกลับแล้ว แยกตามงาน + ร้าน (ใช้ล็อกไม่ให้รับกลับเกินยอดที่ส่งไปร้านนั้น)
  const shops = shopTrack_().filter(x => x.lot === key)
    .map(x => ({ job: x.job, vendor: x.vendor, sent: x.sent, ret: x.ret, out: x.sent - x.ret }));
  return { found: true, model: m.model, qty: m.qty, shipment: m.shipment, needEmb: m.needEmb, needScr: m.needScr, line: m.line, fabric: m.fabric, cutDone: cutDone, embDone: embDone, scrDone: scrDone, embPcs: embPcs, scrPcs: scrPcs, shops: shops };
}

/**
 * ยอดส่ง / รับกลับทั้งหมด ต่อ LOT + งาน + ร้าน
 * oldest = วันที่ส่งรอบที่ยังรับกลับไม่ครบ (นับแบบส่งก่อนรับก่อน) ใช้คิดว่าค้างที่ร้านมากี่วัน
 */
function shopTrack_() {
  const map = {};
  const get = (lot, job, vendor) => {
    const k = lot + '|' + job + '|' + vendor;
    return map[k] || (map[k] = { lot: lot, job: job, vendor: vendor, sent: 0, ret: 0, sends: [], lastRet: '', model: '', shipment: '' });
  };
  values_(SH_SEND).forEach(r => {
    const lot = norm_(r[2]), d = dateStr_(r[1]);
    if (!lot) return;
    [['emb', Number(r[5]) || 0, String(r[8] || '').trim()], ['scr', Number(r[6]) || 0, String(r[9] || '').trim()]].forEach(([job, q, v]) => {
      if (!q) return;
      const x = get(lot, job, v || 'ไม่ระบุร้าน');
      x.sent += q; x.sends.push([d, q]);
      x.model = x.model || String(r[3] || ''); x.shipment = x.shipment || dateStr_(r[4]);
    });
  });
  values_(SH_RETURN).forEach(r => {
    const lot = norm_(r[2]), q = Number(r[7]) || 0;
    if (!lot || !q) return;
    const x = get(lot, jobKey_(r[5]), String(r[6] || '').trim() || 'ไม่ระบุร้าน');
    x.ret += q;
    const d = dateStr_(r[1]);
    if (d > x.lastRet) x.lastRet = d;
  });
  return Object.keys(map).map(k => {
    const x = map[k];
    let left = x.ret, oldest = '';
    x.sends.sort((a, b) => a[0].localeCompare(b[0])).some(([d, q]) => { if (left >= q) { left -= q; return false; } oldest = d; return true; });
    delete x.sends;
    x.oldest = x.sent > x.ret ? oldest : '';
    return x;
  });
}

/**
 * ข้อมูลสำหรับ Dashboard
 * - daily / send : เฉพาะช่วงวันที่ที่เลือก
 * - lots         : ยอดตัดสะสม "ทั้งหมด" ต่อ LOT เทียบยอดสั่ง (Order ใน Master_LOT)
 */
function dashboard_(from, to) {
  const inRange = d => (!from || d >= from) && (!to || d <= to);
  const master = masterMap_();
  const lots = {};
  const getLot = (lot, model, shipment) => lots[lot] || (lots[lot] = {
    lot: lot,
    model: (master[lot] && master[lot].model) || model || '',
    shipment: (master[lot] && master[lot].shipment) || dateStr_(shipment) || '',
    orderQty: (master[lot] && master[lot].qty) || 0,
    needEmb: !!(master[lot] && master[lot].needEmb), needScr: !!(master[lot] && master[lot].needScr),
    line: (master[lot] && master[lot].line) || '',
    fabric: (master[lot] && master[lot].fabric) || '',
    cutAll: 0, cutRange: 0, emb: 0, scr: 0, embPcs: 0, scrPcs: 0, embPcsQty: 0, scrPcsQty: 0, embRet: 0, scrRet: 0, first: '', last: '', done: '', repair: 0
  });

  const daily = {};
  const cuts = [];
  values_(SH_OUTPUT).forEach(r => {
    const d = dateStr_(r[1]), lot = norm_(r[3]), qty = Number(r[6]) || 0;
    if (!lot) return;
    const L = getLot(lot, r[4], r[5]);
    L.cutAll += qty;
    if (d > L.last) L.last = d;
    if (d && (!L.first || d < L.first)) L.first = d;
    if (inRange(d)) {
      L.cutRange += qty;
      const t = String(r[2] || '-');
      daily[d] = daily[d] || { date: d, A: 0, B: 0, other: 0 };
      if (t === 'A' || t === 'B') daily[d][t] += qty; else daily[d].other += qty;
      cuts.push({ date: d, table: t, lot: lot, model: L.model, shipment: L.shipment, qty: qty,
        note: String(r[7] || ''), by: String(r[8] || ''), method: String(r[9] || ''), tables: Number(r[10]) || 0, at: r[0] instanceof Date ? r[0].getTime() : 0 });
    }
  });

  const send = [];
  values_(SH_SEND).forEach(r => {
    const d = dateStr_(r[1]), lot = norm_(r[2]);
    if (!lot) return;
    // หน้ากรอกนับเป็นชิ้น · Dashboard แปลงกลับเป็นตัว (ชิ้น ÷ ชิ้นต่อตัวของแถวนั้น) ให้เทียบ Order ได้ตรง
    const ep = pcs_(r[10]), sp = pcs_(r[11]);
    const embPc = Number(r[5]) || 0, scrPc = Number(r[6]) || 0, emb = toPc_(embPc, ep), scr = toPc_(scrPc, sp);
    const L = getLot(lot, r[3], r[4]);
    L.emb += emb; L.scr += scr; L.embPcsQty += embPc; L.scrPcsQty += scrPc;
    if (embPc > 0) L.embPcs = ep;
    if (scrPc > 0) L.scrPcs = sp;
    if (inRange(d)) send.push({ date: d, lot: lot, model: L.model, shipment: L.shipment, emb: emb, scr: scr, by: String(r[7] || ''),
      embVendor: String(r[8] || ''), scrVendor: String(r[9] || ''), embPcs: embPc > 0 ? ep : 0, scrPcs: scrPc > 0 ? sp : 0 });
  });

  const ret = [];
  values_(SH_RETURN).forEach(r => {
    const d = dateStr_(r[1]), lot = norm_(r[2]), q = Number(r[7]) || 0;
    if (!lot || !q) return;
    const job = jobKey_(r[5]), L = getLot(lot, r[3], r[4]), qt = toPc_(q, L[job + 'Pcs']);
    L[job + 'Ret'] += qt;
    if (inRange(d)) ret.push({ date: d, lot: lot, model: L.model, shipment: L.shipment, job: job, vendor: String(r[6] || '').trim() || 'ไม่ระบุร้าน',
      qty: qt, by: String(r[8] || ''), at: r[0] instanceof Date ? r[0].getTime() : 0 });
  });

  // ค้างที่ร้าน ณ ตอนนี้ (ไม่ขึ้นกับช่วงวันที่ที่เลือก)
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const dayDiff = (a, b) => Math.round((new Date(b + 'T00:00:00') - new Date(a + 'T00:00:00')) / 864e5);
  // ยอดค้างที่ร้านแปลงเป็นตัวด้วยชิ้นต่อตัวล่าสุดของ LOT
  const pcOf = x => (lots[x.lot] && lots[x.lot][x.job + 'Pcs']) || 1;
  const pending = shopTrack_().filter(x => x.sent > x.ret).map(x => ({
    lot: x.lot, model: (master[x.lot] && master[x.lot].model) || x.model, shipment: (master[x.lot] && master[x.lot].shipment) || x.shipment,
    job: x.job, vendor: x.vendor, sent: toPc_(x.sent, pcOf(x)), ret: toPc_(x.ret, pcOf(x)), out: toPc_(x.sent - x.ret, pcOf(x)), pcs: pcOf(x),
    since: x.oldest, days: x.oldest ? dayDiff(x.oldest, today) : 0, lastRet: x.lastRet
  })).sort((a, b) => b.days - a.days || b.out - a.out);
  const shopMap = {};
  pending.forEach(p => {
    const k = p.job + '|' + p.vendor;
    const s = shopMap[k] || (shopMap[k] = { job: p.job, vendor: p.vendor, out: 0, lots: 0, overdue: 0 });
    s.out += p.out; s.lots++; if (p.days > OVERDUE_DAYS) s.overdue++;
  });

  // แผนตัดคร่าวๆ (หน้า cutting-plan.html): วันที่ | LOT
  const plans = [], seenPlan = {};
  values_(SH_PLAN).forEach(r => {
    const d = dateStr_(r[1]), lot = norm_(r[2]);
    if (!lot || !inRange(d) || seenPlan[d + '|' + lot]) return;
    seenPlan[d + '|' + lot] = true;
    const m = master[lot] || {};
    plans.push({ date: d, lot: lot, model: m.model || String(r[3] || ''), shipment: m.shipment || dateStr_(r[4]), at: r[0] instanceof Date ? r[0].getTime() : 0 });
  });

  // ส่งลงเย็บครบ (วันจบ) · ใช้วันล่าสุดถ้ากรอกซ้ำ
  values_(SH_DONE).forEach(r => {
    const d = dateStr_(r[1]), lot = norm_(r[2]);
    if (!lot || !d) return;
    const L = getLot(lot, r[3], '');
    if (d > L.done) L.done = d;
  });
  // งานตีกลับเปลี่ยนชิ้น: รวมทุกช่วงต่อ LOT + รายการในช่วงที่เลือก
  const repairs = [];
  values_(SH_REPAIR).forEach(r => {
    const d = dateStr_(r[1]), lot = norm_(r[2]), q = Number(r[6]) || 0;
    if (!lot || !q) return;
    const L = getLot(lot, r[3], '');
    L.repair += q;
    if (inRange(d)) repairs.push({ date: d, lot: lot, model: L.model, source: String(r[4] || ''), reason: String(r[5] || ''), qty: q, detail: String(r[7] || '') });
  });
  // โต๊ะตัดรายวัน: รวมทุกครั้งที่บันทึกของ วัน+โต๊ะ (ปูมือ/เครื่อง ติ๊กครั้งไหนก็นับ, จำนวนคนใช้ค่ามากสุด)
  const tableMap = {};
  values_(SH_TABLE).forEach(r => {
    const d = dateStr_(r[1]), t = String(r[2] || '').trim();
    if (!d || !t || !inRange(d)) return;
    const x = tableMap[d + '|' + t] || (tableMap[d + '|' + t] = { date: d, table: t, hand: false, machine: false, people: 0 });
    x.hand = x.hand || !!String(r[3] || '').trim();
    x.machine = x.machine || !!String(r[4] || '').trim();
    x.people = Math.max(x.people, Number(r[5]) || 0);
  });
  // LOT ที่ลงแผนไว้แต่ยังไม่เริ่มตัด ให้มีในรายการติดตามด้วย
  values_(SH_PLAN).forEach(r => { const lot = norm_(r[2]); if (lot) getLot(lot, r[3], r[4]); });

  const notes = [];
  values_(SH_NOTE).forEach(r => {
    const d = dateStr_(r[1]), t = String(r[3] || '').trim();
    if (t && inRange(d)) notes.push({ date: d, table: String(r[2] || ''), note: t, at: r[0] instanceof Date ? r[0].getTime() : 0 });
  });

  return {
    ok: true,
    from: from || '', to: to || '',
    repairs: repairs.sort((a, b) => b.date.localeCompare(a.date)),
    tables: Object.keys(tableMap).sort().map(k => tableMap[k]),
    today: today,
    plans: plans.sort((a, b) => b.date.localeCompare(a.date) || a.at - b.at),
    notes: notes.sort((a, b) => b.date.localeCompare(a.date) || a.at - b.at),
    daily: Object.keys(daily).sort().map(k => daily[k]),
    cuts: cuts.sort((a, b) => b.date.localeCompare(a.date) || a.at - b.at),
    lots: Object.keys(lots).map(k => lots[k]).sort((a, b) => (b.last || '').localeCompare(a.last || '')),
    send: send.sort((a, b) => b.date.localeCompare(a.date)),
    ret: ret.sort((a, b) => b.date.localeCompare(a.date) || a.at - b.at),
    pending: pending,
    shops: Object.keys(shopMap).map(k => shopMap[k]).sort((a, b) => a.job.localeCompare(b.job) || b.out - a.out),
    overdueDays: OVERDUE_DAYS,
    updated: new Date().toISOString()
  };
}
