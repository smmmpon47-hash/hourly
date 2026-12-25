/**
 * Apps Script สำหรับ Google Sheet แผนกผ้า (Fabric) — แยกจากแผนกตัด / ฟอก / เย็บ
 * ใช้คู่กับ fabric.html (หน้ากรอก, repo hourly) และหน้า Fabric Dept ใน Dashboard Fac 1 (repo output)
 *
 * Flow ของงาน: ผ้าจะเข้า → รับผ้า → ตรวจผ้า (ทีละม้วน) → เบิกไปตัด (FIFO, ผูก LOT ตอนเบิก)
 *   ตอนรับผ้าไม่ต้องรู้ LOT · 1 PO = 1 ผ้า · ม้วน = PO + เลขที่ม้วน
 *   คะแนนตรวจ = แต้มรวม × 3600 ÷ ความยาวที่ตรวจ (หลา) ÷ หน้าผ้าเฉลี่ย หัว/กลาง/ท้าย (นิ้ว) · ไม่เกิน 18 = ผ่าน
 *   เกิน 18 = รอพิจารณา → หัวหน้าเลือก รับได้ / เคลม
 *   คงเหลือต่อม้วน = ยาวที่ตรวจ − หลาที่เบิกม้วนนั้น · ม้วนเคลมไม่นับเป็นพร้อมเบิก
 *
 * วิธีติดตั้ง
 * 1. สร้าง Google Sheet ใหม่ (ชีตแผนกผ้า) > Extensions > Apps Script > วางโค้ดนี้ทับทั้งหมด
 * 2. ใส่ ID ของ Google Sheet แผนกตัด ที่ MASTER_SHEET_ID ด้านล่าง (ชื่อผ้าอ่านจาก Master_LOT ของแผนกตัด
 *    คอลัมน์หัว "ผ้า" / "ชื่อผ้า" / "Fabric" ถ้าไม่เจอใช้คอลัมน์ H)
 * 3. Save > เลือกฟังก์ชัน setup แล้วกด Run หนึ่งครั้ง (สร้างแท็บ + ขออนุญาตอ่านชีตแผนกตัด)
 * 4. Deploy > New deployment > Web app · Execute as: Me · Who has access: Anyone
 * 5. คัดลอก Web app URL ไปใส่ fabric-config.js (repo hourly) และ FABRIC_API_URL ใน index.html (repo output)
 *
 * อัปเดตโค้ด: วางทับ > Run setup อีกครั้ง (ไม่ลบข้อมูลเดิม) > Deploy > Manage deployments > แก้ไข > New version
 */

const MASTER_SHEET_ID = '1P2sw4gyTp2gwnlBtBWHJsYcQdT2uLg544TnO7GPgpHk';   // ← ID ของ Google Sheet แผนกตัด (ว่าง = ใช้แท็บ Master_LOT ในชีตนี้)
const SH_MASTER = 'Master_LOT';
const SH_CUT_PLAN = 'Cutting_Plan';          // แผนตัดในชีตแผนกตัด (วันที่ | LOT | Model | Shipment)
const PASS_SCORE = 18;
const SH_INC = 'Fabric_Incoming';
const SH_RECV = 'Fabric_Receive';
const SH_INSP = 'Fabric_Inspect';
const SH_DEC = 'Fabric_Decide';
const SH_ISSUE = 'Fabric_Issue';
const SH_NAMES = 'Fabric_Names';
const SH_HIST = 'ผ้าเข้า_ประวัติ';   // ประวัติจากที่ประชุม (คนกรอกเอง) · สคริปต์อ่านอย่างเดียว ห้ามเขียน/ลบ · ไม่นับในคงเหลือ

const HEAD_INC = ['Timestamp', 'PO', 'ชื่อผ้า', 'วันที่คาดว่าเข้า', 'หลา', 'หน้าผ้าตาม PO (นิ้ว)', 'ผู้กรอก'];
const HEAD_RECV = ['Timestamp', 'วันที่ผ้าเข้า', 'PO', 'ชื่อผ้า', 'จำนวนม้วน', 'หลาตาม Supplier', 'หน้าผ้าตาม PO (นิ้ว)', 'ซัพพลายเออร์', 'ผู้กรอก'];
const HEAD_INSP = ['Timestamp', 'วันที่ตรวจ', 'PO', 'ชื่อผ้า', 'ลำดับ', 'เลขที่ม้วน', 'ยาวตาม Supplier', 'หน้าหัว', 'หน้ากลาง', 'หน้าท้าย',
  'ยาวที่ตรวจ', 'ปมด้ายนูน', 'ด้ายแซม', 'ตะขาบ', 'สองสี/ผ้าด่าง', 'แต้มรวม', 'คะแนน', 'ผล', 'หมายเหตุ', 'ผู้กรอก'];
const HEAD_DEC = ['Timestamp', 'วันที่', 'PO', 'เลขที่ม้วน', 'ผล', 'หมายเหตุ', 'ผู้กรอก'];
const HEAD_ISSUE = ['Timestamp', 'วันที่เบิก', 'PO', 'ชื่อผ้า', 'เลขที่ม้วน', 'หลาที่เบิก', 'LOT', 'Model', 'ผู้กรอก'];
const HEAD_NAMES = ['ชื่อผ้า (เพิ่มเองนอกแผนการผลิต)'];
const DEFECTS = ['ปมด้ายนูน', 'ด้ายแซม', 'ตะขาบ', 'สองสี/ผ้าด่าง'];

function setup() {
  const ss = SpreadsheetApp.getActive();
  [[SH_INC, HEAD_INC, 'B:C'], [SH_RECV, HEAD_RECV, 'B:D'], [SH_INSP, HEAD_INSP, 'B:F'], [SH_DEC, HEAD_DEC, 'B:D'],
   [SH_ISSUE, HEAD_ISSUE, 'B:G'], [SH_NAMES, HEAD_NAMES, 'A:A']].forEach(([name, head, txt]) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#dbeafe');
    sh.setFrozenRows(1);
    sh.getRange(txt).setNumberFormat('@');   // วันที่ (yyyy-MM-dd) / PO / เลขม้วน / LOT เก็บเป็นข้อความ
  });
  if (!MASTER_SHEET_ID && !ss.getSheetByName(SH_MASTER)) {
    const m = ss.insertSheet(SH_MASTER);
    m.getRange(1, 1, 1, 8).setValues([['LOT', 'Model', 'Order', 'Shipment', 'ปัก', 'สกรีน', 'LINE', 'ผ้า']]).setFontWeight('bold');
    m.getRange('A:A').setNumberFormat('@');
  }
  const mm = master_();
  Logger.log('Master_LOT อ่านได้ ' + Object.keys(mm.lots).length + ' LOT · มีชื่อผ้า ' + Object.keys(mm.fabrics).length + ' ชื่อ (คอลัมน์ ' + mm.col + ')');
}

/* ---------------- GET ---------------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'getFabricList') return json_({ ok: true, fabrics: fabricList_() });
    if (p.action === 'getLot') return json_(lotInfo_(p.lot));
    if (p.action === 'getPo') return json_(poInfo_(p.po));
    if (p.action === 'getRolls') return json_({ ok: true, rolls: rollsOf_(p.fabric) });
    if (p.action === 'getPending') return json_({ ok: true, rolls: build_().rolls.filter(r => r.result === 'รอพิจารณา') });
    if (p.action === 'getIncoming') return json_({ ok: true, incoming: build_().incoming.filter(x => !x.received) });
    if (p.action === 'getDashboard') return json_(dashboard_(p.from, p.to));
    return json_({ ok: true, msg: 'Fabric API ready' });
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
    const date = String(d.date || '').trim() || today_();
    const rows = Array.isArray(d.rows) ? d.rows : [];

    if (d.action === 'FABRIC_INCOMING') {
      const ok = rows.filter(r => normPo_(r.po) && name_(r.fabric));
      if (!ok.length) return json_({ ok: false, error: 'no rows' });
      ok.forEach(r => { r.fabric = canon_(r.fabric); addName_(r.fabric); });
      append_(SH_INC, ok.map(r => [now, normPo_(r.po), r.fabric, String(r.date || '').trim(), num_(r.yards) || '', num_(r.width) || '', who]));
      return json_({ ok: true, saved: ok.length });
    }
    if (d.action === 'FABRIC_RECEIVE') {
      const ok = rows.filter(r => normPo_(r.po) && name_(r.fabric) && num_(r.rolls) > 0);
      if (!ok.length) return json_({ ok: false, error: 'no rows' });
      ok.forEach(r => { r.fabric = canon_(r.fabric); addName_(r.fabric); });
      append_(SH_RECV, ok.map(r => [now, String(r.date || '').trim() || date, normPo_(r.po), r.fabric, num_(r.rolls), num_(r.yards) || '',
        num_(r.width) || '', String(r.supplier || '').trim(), who]));
      return json_({ ok: true, saved: ok.length });
    }
    if (d.action === 'FABRIC_INSPECT') {
      const po = normPo_(d.po);
      if (!po) return json_({ ok: false, error: 'missing po' });
      const info = poInfo_(po);
      const fabric = info.fabric || canon_(d.fabric);
      const have = {};
      info.rolls.forEach(r => have[r.roll] = 1);
      const ok = rows.filter(r => String(r.roll || '').trim() && num_(r.length) > 0);
      if (!ok.length) return json_({ ok: false, error: 'no rows' });
      const dup = ok.filter(r => have[normRoll_(r.roll)]).map(r => normRoll_(r.roll));
      if (dup.length) return json_({ ok: false, error: 'ม้วนนี้ตรวจไปแล้ว: ' + dup.join(', ') });
      let seq = info.nextSeq;
      append_(SH_INSP, ok.map(r => {
        const pts = DEFECTS.map((_, i) => num_((r.points || [])[i]));
        const total = pts.reduce((a, b) => a + b, 0);
        const sc = score_(total, num_(r.length), [num_(r.wHead), num_(r.wMid), num_(r.wTail)]);
        return [now, date, po, fabric, num_(r.seq) || seq++, normRoll_(r.roll), num_(r.supLength) || '', num_(r.wHead) || '', num_(r.wMid) || '', num_(r.wTail) || '',
          num_(r.length), pts[0], pts[1], pts[2], pts[3], total, sc, sc <= PASS_SCORE ? 'ผ่าน' : 'รอพิจารณา', String(r.note || '').trim(), who];
      }));
      return json_({ ok: true, saved: ok.length });
    }
    if (d.action === 'FABRIC_DECIDE') {
      const po = normPo_(d.po), roll = normRoll_(d.roll), res = String(d.result || '').trim();
      if (!po || !roll || ['รับได้', 'เคลม'].indexOf(res) < 0) return json_({ ok: false, error: 'missing po / roll / result' });
      append_(SH_DEC, [[now, date, po, roll, res, String(d.note || '').trim(), who]]);
      return json_({ ok: true });
    }
    if (d.action === 'FABRIC_ISSUE') {
      const b = build_();
      const byKey = {};
      b.rolls.forEach(r => byKey[r.po + '|' + r.roll] = r);
      const ok = rows.filter(r => normPo_(r.po) && normRoll_(r.roll) && num_(r.yards) > 0);
      if (!ok.length) return json_({ ok: false, error: 'no rows' });
      const used = {};
      for (const r of ok) {
        const k = normPo_(r.po) + '|' + normRoll_(r.roll), R = byKey[k];
        if (!R) return json_({ ok: false, error: 'ไม่พบม้วน ' + k.replace('|', ' / ') + ' (ต้องตรวจก่อนเบิก)' });
        used[k] = (used[k] || 0) + num_(r.yards);
        if (used[k] > R.remain + 0.05) return json_({ ok: false, error: 'ม้วน ' + k.replace('|', ' / ') + ' เหลือ ' + R.remain + ' หลา' });
      }
      const mm = master_();
      append_(SH_ISSUE, ok.map(r => {
        const R = byKey[normPo_(r.po) + '|' + normRoll_(r.roll)], lot = norm_(r.lot), m = mm.lots[lot];
        return [now, date, R.po, R.fabric, R.roll, num_(r.yards), lot, (m && m.model) || String(r.model || ''), who];
      }));
      return json_({ ok: true, saved: ok.length });
    }
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- คำนวณ ---------------- */
function score_(points, length, widths) {
  const w = widths.filter(x => x > 0);
  if (!(length > 0) || !w.length) return 0;
  const avg = w.reduce((a, b) => a + b, 0) / w.length;
  return Math.round(points * 3600 / length / avg * 10) / 10;
}

/**
 * รวมทุกแท็บเป็น PO / ม้วน
 * po.rollsIn = จำนวนม้วนตามที่รับ · po.inspected = ม้วนที่ตรวจแล้ว · po.remain = คงเหลือหลาของม้วนที่ไม่เคลม (+ หลายังไม่ตรวจ)
 */
let BUILD_CACHE_ = null;
function build_() {
  if (BUILD_CACHE_) return BUILD_CACHE_;
  const pos = {};
  const getPo = (po, fabric) => {
    const P = pos[po] || (pos[po] = { po: po, fabric: '', expDate: '', expYards: 0, widthPo: 0, supplier: '', firstRecv: '', lastRecv: '',
      rollsIn: 0, yardsIn: 0, inspected: 0, inspYards: 0, supYardsInsp: 0, short: 0, pass: 0, ok: 0, wait: 0, claim: 0, issued: 0, remain: 0,
      lastInsp: '', status: '' });
    if (fabric && !P.fabric) P.fabric = fabric;
    return P;
  };
  const minD = (a, b) => !a || (b && b < a) ? b : a;
  const maxD = (a, b) => !a || (b && b > a) ? b : a;

  const incoming = [];
  values_(SH_INC).forEach(r => {
    const po = normPo_(r[1]); if (!po) return;
    const P = getPo(po, name_(r[2]));
    P.expDate = dateStr_(r[3]) || P.expDate; P.expYards = num_(r[4]) || P.expYards; P.widthPo = num_(r[5]) || P.widthPo;
    incoming.push({ po: po, fabric: name_(r[2]), date: dateStr_(r[3]), yards: num_(r[4]), width: num_(r[5]), by: String(r[6] || '') });
  });
  const receives = [];
  values_(SH_RECV).forEach(r => {
    const po = normPo_(r[2]); if (!po) return;
    const d = dateStr_(r[1]);
    const P = getPo(po, name_(r[3]));
    P.rollsIn += num_(r[4]); P.yardsIn += num_(r[5]);
    if (num_(r[6])) P.widthPo = num_(r[6]);
    if (r[7]) P.supplier = String(r[7]).trim();
    P.firstRecv = minD(P.firstRecv, d); P.lastRecv = maxD(P.lastRecv, d);
    receives.push({ date: d, po: po, fabric: P.fabric, rolls: num_(r[4]), yards: num_(r[5]), supplier: String(r[7] || ''), by: String(r[8] || ''), at: ts_(r[0]) });
  });
  const dec = {};
  values_(SH_DEC).forEach(r => { const k = normPo_(r[2]) + '|' + normRoll_(r[3]); dec[k] = { result: String(r[4] || ''), note: String(r[5] || ''), date: dateStr_(r[1]), by: String(r[6] || '') }; });
  const rolls = [], byKey = {};
  values_(SH_INSP).forEach(r => {
    const po = normPo_(r[2]), roll = normRoll_(r[5]); if (!po || !roll) return;
    const k = po + '|' + roll;
    const D = dec[k];
    const R = { po: po, fabric: name_(r[3]), date: dateStr_(r[1]), seq: num_(r[4]), roll: roll, supLength: num_(r[6]),
      widths: [num_(r[7]), num_(r[8]), num_(r[9])], length: num_(r[10]), points: [num_(r[11]), num_(r[12]), num_(r[13]), num_(r[14])],
      total: num_(r[15]), score: num_(r[16]), result: D ? D.result : String(r[17] || ''), firstResult: String(r[17] || ''),
      note: String(r[18] || ''), decNote: D ? D.note : '', decDate: D ? D.date : '', by: String(r[19] || ''), issued: 0, remain: 0, recvDate: '' };
    byKey[k] = R; rolls.push(R);
  });
  const issues = [];
  values_(SH_ISSUE).forEach(r => {
    const po = normPo_(r[2]), roll = normRoll_(r[4]), y = num_(r[5]); if (!po || !y) return;
    const R = byKey[po + '|' + roll]; if (R) R.issued += y;
    getPo(po, name_(r[3])).issued += y;
    issues.push({ date: dateStr_(r[1]), po: po, fabric: name_(r[3]), roll: roll, yards: y, lot: norm_(r[6]), model: String(r[7] || ''), by: String(r[8] || ''), at: ts_(r[0]) });
  });
  rolls.forEach(R => {
    const P = getPo(R.po, R.fabric);
    if (!R.fabric) R.fabric = P.fabric;
    R.recvDate = P.firstRecv;
    R.remain = round1_(Math.max(0, R.length - R.issued));
    P.inspected += 1; P.inspYards += R.length; P.supYardsInsp += R.supLength;
    if (R.supLength && R.length < R.supLength) P.short += R.supLength - R.length;
    if (R.result === 'ผ่าน') P.pass += 1; else if (R.result === 'รับได้') P.ok += 1; else if (R.result === 'เคลม') P.claim += 1; else P.wait += 1;
    if (R.result !== 'เคลม') P.remain += R.remain;
    P.lastInsp = maxD(P.lastInsp, R.date);
  });
  Object.keys(pos).forEach(k => {
    const P = pos[k];
    // หลาที่ยังไม่ได้ตรวจ (ตามใบส่งของ) นับเป็นคงเหลือไว้ก่อน
    const uninspYards = Math.max(0, P.yardsIn - P.supYardsInsp);
    P.uninspYards = round1_(P.inspected < P.rollsIn ? uninspYards : 0);
    P.remain = round1_(P.remain + P.uninspYards);
    P.short = round1_(P.short); P.issued = round1_(P.issued); P.inspYards = round1_(P.inspYards); P.yardsIn = round1_(P.yardsIn);
    P.status = !P.rollsIn && !P.inspected ? 'รอเข้า' : P.inspected < P.rollsIn ? (P.inspected ? 'กำลังตรวจ' : 'รอตรวจ') : 'ตรวจจบ';
  });
  incoming.forEach(x => { x.received = !!(pos[x.po] && pos[x.po].rollsIn); });
  // FIFO: PO ที่เข้าก่อนขึ้นก่อน แล้วตามลำดับที่ตรวจ
  rolls.sort((a, b) => (a.recvDate || a.date).localeCompare(b.recvDate || b.date) || a.po.localeCompare(b.po) || a.seq - b.seq);
  BUILD_CACHE_ = { pos: pos, rolls: rolls, incoming: incoming, receives: receives, issues: issues };
  return BUILD_CACHE_;
}

function rollsOf_(fabric) {
  const key = fabKey_(fabric);
  return build_().rolls.filter(r => fabKey_(r.fabric) === key && r.result !== 'เคลม' && r.remain > 0);
}

function poInfo_(po) {
  const key = normPo_(po);
  const b = build_(), P = b.pos[key];
  const rolls = b.rolls.filter(r => r.po === key).sort((a, c) => a.seq - c.seq);
  const nextSeq = rolls.reduce((m, r) => Math.max(m, r.seq), 0) + 1;
  if (!P) return { found: false, po: key, rolls: [], nextSeq: 1 };
  return Object.assign({ found: true, rolls: rolls, nextSeq: nextSeq, models: (fabricMap_()[fabKey_(P.fabric)] || {}).models || [] }, P);
}

function lotInfo_(lot) {
  const key = norm_(lot), m = master_().lots[key];
  if (!m) return { found: false };
  const rolls = m.fabric ? rollsOf_(m.fabric) : [];
  const issued = build_().issues.filter(x => x.lot === key).reduce((a, x) => a + x.yards, 0);
  return { found: true, lot: key, model: m.model, qty: m.qty, shipment: m.shipment, fabric: m.fabric, issued: round1_(issued), rolls: rolls };
}

/* ---------------- Master_LOT (ชีตแผนกตัด) ---------------- */
let MASTER_CACHE_ = null;
function master_() {
  if (MASTER_CACHE_) return MASTER_CACHE_;
  const ss = MASTER_SHEET_ID ? SpreadsheetApp.openById(MASTER_SHEET_ID) : SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SH_MASTER);
  const out = { lots: {}, fabrics: {}, col: '-', ss: ss };
  if (!sh || sh.getLastRow() < 1) return (MASTER_CACHE_ = out);
  const lastCol = Math.max(sh.getLastColumn(), 8);
  const all = sh.getRange(1, 1, sh.getLastRow(), lastCol).getValues();
  const head = all[0].map(h => String(h || '').trim().toLowerCase());
  let fc = -1;
  for (let i = 7; i < head.length; i++) if (['ผ้า', 'ชื่อผ้า', 'fabric'].indexOf(head[i]) >= 0) { fc = i; break; }
  if (fc < 0) fc = 7;
  out.col = String.fromCharCode(65 + fc);
  all.slice(1).forEach(r => {
    const lot = norm_(r[0]); if (!lot) return;
    const fabric = name_(r[fc]);
    out.lots[lot] = { lot: lot, model: String(r[1] || ''), qty: num_(r[2]), shipment: dateStr_(r[3]), line: String(r[6] || ''), fabric: fabric };
    if (fabric) out.fabrics[fabKey_(fabric)] = 1;
  });
  return (MASTER_CACHE_ = out);
}

/** ชื่อผ้าทั้งหมด: จากแผนการผลิต (Master_LOT) + ที่เพิ่มเอง (Fabric_Names) + ที่เคยรับ/จะเข้า */
function fabricMap_() {
  const by = {};
  const add = (name, src) => {
    const n = name_(name); if (!n) return null;
    const k = fabKey_(n);
    return by[k] || (by[k] = { fabric: n, models: [], lots: [], inPlan: false, src: src });
  };
  const mm = master_();
  Object.keys(mm.lots).forEach(k => {
    const L = mm.lots[k]; if (!L.fabric) return;
    const f = add(L.fabric, 'plan'); f.inPlan = true;
    if (L.model && f.models.indexOf(L.model) < 0) f.models.push(L.model);
    f.lots.push({ lot: L.lot, model: L.model, qty: L.qty, shipment: L.shipment });
  });
  values_(SH_NAMES).forEach(r => add(r[0], 'added'));
  values_(SH_INC).forEach(r => add(r[2], 'added'));
  values_(SH_RECV).forEach(r => add(r[3], 'added'));
  history_().forEach(h => add(h.fabric, 'history'));
  return by;
}
function fabricList_() {
  const by = fabricMap_();
  return Object.keys(by).map(k => by[k]).sort((a, b) => a.fabric.localeCompare(b.fabric));
}
/** ชื่อที่สะกดต่างแค่ขีด / ช่องว่าง ใช้ชื่อตามแผนการผลิต (หรือชื่อที่มีอยู่แล้ว) */
function canon_(name) { const f = fabricMap_()[fabKey_(name)]; return f ? f.fabric : name_(name); }
function addName_(name) {
  const n = name_(name); if (!n) return;
  if (fabricMap_()[fabKey_(n)]) return;
  append_(SH_NAMES, [[n]]);
}

/** แท็บ ผ้าเข้า_ประวัติ: อ่านตามชื่อหัวคอลัมน์ (วันที่, ชื่อผ้า, PO, หลา, หมายเหตุ) · อ่านอย่างเดียว
 *  วันที่ในแท็บนี้ = วันประชุม ไม่ใช่วันที่ผ้าเข้าจริง */
function history_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH_HIST);
  if (!sh || sh.getLastRow() < 2) return [];
  const all = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const head = all[0].map(h => String(h).trim());
  const col = names => { for (const n of names) { const i = head.indexOf(n); if (i >= 0) return i; } return -1; };
  const cD = col(['วันที่']), cF = col(['ชื่อผ้า']), cP = col(['PO']), cY = col(['หลา']), cN = col(['หมายเหตุ']);
  const g = (r, c) => c < 0 ? '' : r[c];
  return all.slice(1).map(r => ({
    meetingDate: dateStr_(g(r, cD)), fabric: name_(g(r, cF)), po: String(g(r, cP) || '').trim(),
    yards: round1_(num_(g(r, cY))), note: String(g(r, cN) || '').trim()
  })).filter(h => h.fabric || h.po).sort((a, c) => c.meetingDate.localeCompare(a.meetingDate));
}

/* ---------------- Dashboard ---------------- */
function dashboard_(from, to) {
  const today = today_();
  from = from || addDays_(today, -6); to = to || today;
  const inRange = d => d && d >= from && d <= to;
  const b = build_(), fm = fabricMap_();
  const pos = Object.keys(b.pos).map(k => {
    const P = b.pos[k], f = fm[fabKey_(P.fabric)];
    return Object.assign({}, P, { models: f ? f.models : [], lots: f ? f.lots.map(x => x.lot) : [] });
  }).sort((a, c) => (c.lastRecv || c.expDate || '').localeCompare(a.lastRecv || a.expDate || ''));
  const week = addDays_(today, 7);
  const upcoming = b.incoming.filter(x => !x.received).sort((a, c) => (a.date || '').localeCompare(c.date || ''));
  const daily = {};
  const day = d => daily[d] || (daily[d] = { date: d, rolls: 0, yards: 0, inspected: 0, issued: 0 });
  b.receives.forEach(x => { if (inRange(x.date)) { day(x.date).rolls += x.rolls; day(x.date).yards += x.yards; } });
  b.rolls.forEach(x => { if (inRange(x.date)) day(x.date).inspected += 1; });
  b.issues.forEach(x => { if (inRange(x.date)) day(x.date).issued += x.yards; });

  // ผ้าพร้อมตัดไหม: LOT ในแผนตัด (วันนี้ถึง 7 วันข้างหน้า) เทียบผ้าคงเหลือ
  const plan = [];
  try {
    const mm = master_();
    values_(SH_CUT_PLAN, mm.ss).forEach(r => {
      const d = dateStr_(r[1]), lot = norm_(r[2]);
      if (!lot || d < today || d > week) return;
      const L = mm.lots[lot] || { model: String(r[3] || ''), fabric: '' };
      const key = fabKey_(L.fabric);
      let ready = 0, uninsp = 0, wait = 0;
      Object.keys(b.pos).forEach(k => { const P = b.pos[k]; if (key && fabKey_(P.fabric) === key) { uninsp += P.uninspYards; } });
      b.rolls.forEach(R => { if (key && fabKey_(R.fabric) === key) { if (R.result === 'ผ่าน' || R.result === 'รับได้') ready += R.remain; else if (R.result === 'รอพิจารณา') wait += R.remain; } });
      const exp = b.incoming.filter(x => !x.received && key && fabKey_(x.fabric) === key).map(x => x.date).sort()[0] || '';
      plan.push({ date: d, lot: lot, model: L.model, fabric: L.fabric, ready: round1_(ready), uninsp: round1_(uninsp), wait: round1_(wait), expected: exp,
        status: !L.fabric ? 'nofabric' : ready > 0 ? 'ready' : (uninsp > 0 || wait > 0) ? 'inspect' : 'none' });
    });
  } catch (e) { /* ไม่มีแท็บแผนตัด */ }
  plan.sort((a, c) => a.date.localeCompare(c.date) || a.lot.localeCompare(c.lot));

  const sum = (arr, f) => round1_(arr.reduce((a, x) => a + f(x), 0));
  const P = Object.keys(b.pos).map(k => b.pos[k]);
  return {
    ok: true, from: from, to: to, today: today, passScore: PASS_SCORE, defects: DEFECTS,
    kpi: {
      incomingYards: sum(upcoming.filter(x => !x.date || x.date <= week), x => x.yards),
      incomingPo: upcoming.filter(x => !x.date || x.date <= week).length,
      recvYards: sum(b.receives.filter(x => inRange(x.date)), x => x.yards),
      recvRolls: sum(b.receives.filter(x => inRange(x.date)), x => x.rolls),
      recvPo: Object.keys(b.receives.filter(x => inRange(x.date)).reduce((m, x) => (m[x.po] = 1, m), {})).length,
      waitInspRolls: sum(P, x => Math.max(0, x.rollsIn - x.inspected)),
      waitInspYards: sum(P, x => x.uninspYards),
      waitInspPo: P.filter(x => x.rollsIn > x.inspected).length,
      decideRolls: b.rolls.filter(r => r.result === 'รอพิจารณา').length,
      claimRolls: b.rolls.filter(r => r.result === 'เคลม').length,
      readyYards: sum(b.rolls.filter(r => r.result === 'ผ่าน' || r.result === 'รับได้'), r => r.remain)
    },
    pos: pos,
    upcoming: upcoming,
    decide: b.rolls.filter(r => r.result === 'รอพิจารณา' || (r.firstResult === 'รอพิจารณา' && r.decDate && inRange(r.decDate))),
    plan: plan,
    daily: Object.keys(daily).sort().reverse().map(k => daily[k]),
    issues: b.issues.filter(x => inRange(x.date)).sort((a, c) => c.date.localeCompare(a.date) || c.at - a.at),
    history: history_(),   // แสดงเป็นประวัติอย่างเดียว ไม่รวมใน kpi / คงเหลือ
    updated: new Date().toISOString()
  };
}

/* ---------------- helpers ---------------- */
function norm_(v) { return String(v == null ? '' : v).trim().toUpperCase(); }
function normPo_(v) { return String(v == null ? '' : v).trim().toUpperCase().replace(/\s+/g, ''); }
function normRoll_(v) { return String(v == null ? '' : v).trim().toUpperCase().replace(/\s+/g, ''); }
function name_(v) { return String(v == null ? '' : v).trim().replace(/\s+/g, ' ').toUpperCase(); }
function fabKey_(v) { return name_(v).replace(/[\s\-_.\/]/g, ''); }   // PM-0538 กับ PM0538 นับเป็นผ้าเดียว
const num_ = v => Number(String(v == null ? '' : v).replace(/,/g, '')) || 0;
const round1_ = v => Math.round((Number(v) || 0) * 10) / 10;
const ts_ = v => v instanceof Date ? v.getTime() : 0;

function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function append_(name, rows) {
  if (!rows.length) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  BUILD_CACHE_ = null;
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
function addDays_(iso, n) {
  const d = new Date(iso + 'T00:00:00'); d.setDate(d.getDate() + n);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
