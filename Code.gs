/**
 * ค่ายปีใหม่ 2027 · HIM Phuping — เว็บแอปลงทะเบียน (เชื่อมกับชีตนี้)
 * เปลี่ยนรหัสได้ที่ 2 บรรทัดด้านล่าง แล้วกด Deploy › Manage deployments › Edit › New version
 */
const LG_PIN = 'lg8912027';     // รหัสสำหรับหัวหน้า LG
const STAFF_PIN = 'admin8912027';  // รหัสสำหรับทีมงาน (ตรวจเงิน / จัดห้อง-รถ-กลุ่ม)

const SHEET_ID = '1gez3p3V358lJQOfMOKk5QR3vu3U1i4G4tpXsrgQFuNQ'; // Google Sheet ลงทะเบียนค่ายปีใหม่ 2027
const REG = 'ลงทะเบียน';
const F = {
  unit: 'หน่วย', lg: 'LG', name: 'ชื่อ-สกุล', nick: 'ชื่อเล่น', sex: 'เพศ', age: 'อายุ',
  mstatus: 'สถานะสมาชิก', isNew: 'คนใหม่', intend: 'ตั้งใจเข้าร่วม', confirm: 'ยืนยัน',
  stay: 'การพัก', travel: 'การเดินทาง', seats: 'ที่นั่งว่าง (รับคนได้)', phone: 'เบอร์โทร',
  emergency: 'ผู้ติดต่อฉุกเฉิน (ชื่อ/เบอร์)', health: 'โรคประจำตัว / ยา', allergy: 'แพ้อาหาร / ทานไม่ได้',
  fee: 'ค่าลงทะเบียน (บาท)', pay: 'สถานะจ่ายเงิน', paidOn: 'วันที่จ่าย',
  room: 'ห้องพัก', car: 'คันรถ', group: 'กลุ่มกิจกรรม', note: 'หมายเหตุ'
};
const LG_KEYS = ['name', 'nick', 'sex', 'age', 'isNew', 'intend', 'confirm', 'stay', 'travel', 'seats',
  'phone', 'emergency', 'health', 'allergy', 'fee', 'pay', 'note', 'car'];   // car = หัวหน้า LG จัดรถได้
const STAFF_KEYS = LG_KEYS.concat(['paidOn', 'room', 'group', 'unit', 'lg']);

/* ห้องพัก / รถ ที่ทีมงานตั้งค่าผ่านหน้าเว็บ — ตำแหน่งคอลัมน์ในแท็บ (A=1) และคอลัมน์สูตรที่ห้ามเขียนทับ */
const RES = {
  room: { sheet: 'ห้องพัก', regKey: 'room', cols: { name: 1, type: 2, cap: 3, note: 6 }, formulas: [4, 5] },
  car:  { sheet: 'รถ', regKey: 'car', cols: { name: 1, type: 2, driver: 3, cap: 4, leader: 7 }, formulas: [5, 6] }
};
const RES_START = 5;
const BOOL = { isNew: 1, intend: 1, confirm: 1 };
const NUM = { age: 1, seats: 1, fee: 1 };
const PAY_LG = ['ยังไม่จ่าย', 'จ่ายแล้ว รอตรวจ'];

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('ค่ายปีใหม่ 2027 · HIM Phuping')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function role_(pin) {
  pin = String(pin || '').trim().toLowerCase();
  if (pin === STAFF_PIN) return 'staff';
  if (pin === LG_PIN) return 'lg';
  return null;
}

function fmt_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v;
}

function read_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = ss.getSheetByName(REG);
  const v = sh.getDataRange().getValues();
  const hdr = v[0].map(String);
  const idx = {};
  Object.keys(F).forEach(function (k) { idx[k] = hdr.indexOf(F[k]); });
  const rows = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    const o = { row: i + 1 };
    Object.keys(F).forEach(function (k) { o[k] = idx[k] < 0 ? '' : fmt_(r[idx[k]]); });
    o.isNew = o.isNew === true; o.intend = o.intend === true; o.confirm = o.confirm === true;
    rows.push(o);
  }
  return { ss: ss, sh: sh, idx: idx, rows: rows };
}

function listCol_(ss, sheetName, startRow) {
  const sh = ss.getSheetByName(sheetName);
  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < startRow) return [];
  return sh.getRange(startRow, 1, last - startRow + 1, sh.getLastColumn()).getDisplayValues()
    .filter(function (r) { return r[0] && r[0] !== 'รวม'; });
}

function summary_(rows) {
  const named = rows.filter(function (r) { return String(r.name).trim(); });
  const c = named.filter(function (r) { return r.confirm; });
  const by = function (key) {
    const m = {};
    named.forEach(function (r) {
      const k = r[key] || '—';
      if (!m[k]) m[k] = { key: k, unit: r.unit, total: 0, intend: 0, confirm: 0, stay: 0, isNew: 0, paid: 0 };
      const s = m[k];
      s.total++; if (r.intend) s.intend++;
      if (r.confirm) { s.confirm++; if (r.stay === 'ค้างคืน') s.stay++; if (r.isNew) s.isNew++; if (r.pay === 'ตรวจแล้ว') s.paid++; }
    });
    return Object.keys(m).map(function (k) { return m[k]; });
  };
  const sum = function (arr, f) { return arr.reduce(function (a, r) { return a + (Number(f(r)) || 0); }, 0); };
  return {
    total: named.length,
    intend: named.filter(function (r) { return r.intend; }).length,
    confirm: c.length,
    isNew: c.filter(function (r) { return r.isNew; }).length,
    stay: c.filter(function (r) { return r.stay === 'ค้างคืน'; }).length,
    noStay: c.filter(function (r) { return r.stay === 'ไม่ค้าง'; }).length,
    stayF: c.filter(function (r) { return r.stay === 'ค้างคืน' && r.sex === 'หญิง'; }).length,
    stayM: c.filter(function (r) { return r.stay === 'ค้างคืน' && r.sex === 'ชาย'; }).length,
    paid: c.filter(function (r) { return r.pay === 'ตรวจแล้ว'; }).length,
    waiting: c.filter(function (r) { return r.pay === 'จ่ายแล้ว รอตรวจ'; }).length,
    money: sum(c.filter(function (r) { return r.pay === 'ตรวจแล้ว'; }), function (r) { return r.fee; }),
    bus: c.filter(function (r) { return r.travel === 'รถคริสตจักร'; }).length,
    self: c.filter(function (r) { return r.travel === 'ไปเอง'; }).length,
    drivers: c.filter(function (r) { return r.travel === 'ขับไป-รับคนได้'; }).length,
    seats: sum(c.filter(function (r) { return r.travel === 'ขับไป-รับคนได้'; }), function (r) { return r.seats; }),
    noTravel: c.filter(function (r) { return !r.travel; }).length,
    health: c.filter(function (r) { return String(r.health).trim(); }).length,
    allergy: c.filter(function (r) { return String(r.allergy).trim(); }).length,
    units: by('unit'),
    lgs: by('lg')
  };
}

/** ข้อมูลที่ไม่ต้องใช้รหัส: ตัวเลขสรุป โปรแกรม ห้อง/รถ/กลุ่ม (ไม่มีรายชื่อ) */
function getPublic() {
  const d = read_();
  const ss = d.ss;
  const dash = ss.getSheetByName('Dashboard');
  const info = dash ? dash.getRange('A2:B5').getDisplayValues() : [];
  const ps = ss.getSheetByName('โปรแกรม');
  const prog = ps && ps.getLastRow() >= 4
    ? ps.getRange(4, 1, ps.getLastRow() - 3, 4).getDisplayValues().filter(function (r) { return r[1] && r[2]; })
    : [];
  return {
    info: info,
    summary: summary_(d.rows),
    program: prog,
    rooms: listCol_(ss, 'ห้องพัก', 5).map(function (r) { return r.slice(0, 6); }),
    cars: listCol_(ss, 'รถ', 5).map(function (r) { return r.slice(0, 7); }),
    groups: listCol_(ss, 'กลุ่มกิจกรรม', 5).map(function (r) { return r.slice(0, 8); }),
    updated: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd/M/yyyy HH:mm')
  };
}

/** รายชื่อสำหรับหัวหน้า LG / ทีมงาน */
function getRows(pin) {
  const role = role_(pin);
  if (!role) throw new Error('รหัสไม่ถูกต้อง');
  const d = read_();
  const ss = d.ss;
  const lst = ss.getSheetByName('รายการ');
  let lgs = [];
  if (lst) lgs = lst.getRange(2, 3, Math.max(1, lst.getLastRow() - 1), 2).getDisplayValues()
    .filter(function (r) { return r[0]; }).map(function (r) { return { lg: r[0], unit: r[1] }; });
  const rows = d.rows.filter(function (r) { return r.unit || r.lg || String(r.name).trim(); });
  return {
    role: role,
    rows: rows,
    lgs: lgs,
    rooms: listCol_(ss, 'ห้องพัก', 5).map(function (r) { return r[0]; }),
    cars: listCol_(ss, 'รถ', 5).map(function (r) { return r[0]; }),
    groups: listCol_(ss, 'กลุ่มกิจกรรม', 5).map(function (r) { return r[0]; }),
    roomInfo: resList_(ss, 'room'),
    carInfo: resList_(ss, 'car')
  };
}

/* ---------- ตั้งค่าห้องพัก (ทีมงาน) / รถ (ทีมงาน + หัวหน้า LG) ---------- */
function resList_(ss, kind) {
  const c = RES[kind], sh = ss.getSheetByName(c.sheet);
  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < RES_START) return [];
  const v = sh.getRange(RES_START, 1, last - RES_START + 1, 8).getDisplayValues();
  const out = [];
  v.forEach(function (r, i) {
    const name = String(r[0]).trim();
    if (!name || name === 'รวม') return;
    const o = { row: RES_START + i };
    Object.keys(c.cols).forEach(function (k) { o[k] = r[c.cols[k] - 1]; });
    o.cap = o.cap === '' ? '' : Number(o.cap) || 0;
    out.push(o);
  });
  return out;
}
function staffOnly_(pin, kind) {
  if (!RES[kind]) throw new Error('ไม่รู้จักประเภท ' + kind);
  const role = role_(pin);
  if (role === 'staff') return RES[kind];
  if (role === 'lg' && kind === 'car') return RES[kind];   // หัวหน้า LG เพิ่ม/แก้/ลบรถได้
  throw new Error('เฉพาะทีมงาน');
}
function resVal_(key, value) {
  if (key === 'cap') { const n = Number(value); return value === '' || value == null || isNaN(n) ? '' : Math.max(0, Math.round(n)); }
  return clean_('note', value);
}
function ensureFormulas_(sh, c, row) {
  c.formulas.forEach(function (col) {
    if (!sh.getRange(row, col).getFormula()) sh.getRange(RES_START, col).copyTo(sh.getRange(row, col));
  });
}
/** แก้ช่องของห้อง/รถ 1 ช่อง ถ้าเปลี่ยนชื่อ จะเปลี่ยนชื่อในคนที่ถูกจัดไว้ให้ด้วย */
function saveResource(pin, kind, row, expectName, key, value) {
  const c = staffOnly_(pin, kind);
  if (!c.cols[key]) throw new Error('ไม่มีช่องนี้');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID), sh = ss.getSheetByName(c.sheet);
    row = Number(row);
    const old = String(sh.getRange(row, 1).getDisplayValue()).trim();
    if (row < RES_START || old !== String(expectName || '').trim()) throw new Error('ข้อมูลในชีตเปลี่ยนไป กรุณาโหลดใหม่');
    let v = resVal_(key, value);
    if (key === 'name') {
      v = String(v).trim();
      if (!v) throw new Error('ชื่อห้ามว่าง');
      if (v !== old && resList_(ss, kind).some(function (r) { return r.name === v; })) throw new Error('มีชื่อ "' + v + '" แล้ว');
    }
    sh.getRange(row, c.cols[key]).setValue(v);
    if (key === 'name' && v !== old) {
      const d = read_(), col = d.idx[c.regKey] + 1;
      d.rows.forEach(function (r) { if (String(r[c.regKey]).trim() === old) d.sh.getRange(r.row, col).setValue(v); });
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getRows(pin);
}
/** เพิ่มห้อง/รถ: ใช้แถวว่างก่อน ไม่มีค่อยต่อท้าย (คัดลอกสูตรจัดแล้ว/ว่างให้) */
function addResource(pin, kind, fields) {
  const c = staffOnly_(pin, kind);
  fields = fields || {};
  const name = String(resVal_('name', fields.name)).trim();
  if (!name) throw new Error('กรอกชื่อก่อน');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID), sh = ss.getSheetByName(c.sheet);
    if (!sh) throw new Error('ไม่พบแท็บ ' + c.sheet);
    if (resList_(ss, kind).some(function (r) { return r.name === name; })) throw new Error('มีชื่อ "' + name + '" แล้ว');
    const last = Math.max(sh.getLastRow(), RES_START - 1);
    let row = last + 1;
    if (last >= RES_START) {
      const a = sh.getRange(RES_START, 1, last - RES_START + 1, 1).getDisplayValues();
      for (let i = 0; i < a.length; i++) if (!String(a[i][0]).trim()) { row = RES_START + i; break; }
    }
    Object.keys(c.cols).forEach(function (k) {
      const v = k === 'name' ? name : resVal_(k, fields[k]);
      if (v !== '' || k === 'name') sh.getRange(row, c.cols[k]).setValue(v);
    });
    if (row > RES_START) ensureFormulas_(sh, c, row);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getRows(pin);
}
/** ลบห้อง/รถ (ล้างข้อมูล เก็บสูตรไว้) ได้เมื่อไม่มีใครถูกจัดอยู่ */
function deleteResource(pin, kind, row, expectName) {
  const c = staffOnly_(pin, kind);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID), sh = ss.getSheetByName(c.sheet);
    row = Number(row);
    const old = String(sh.getRange(row, 1).getDisplayValue()).trim();
    if (row < RES_START || !old || old !== String(expectName || '').trim()) throw new Error('ข้อมูลในชีตเปลี่ยนไป กรุณาโหลดใหม่');
    const used = read_().rows.filter(function (r) { return String(r[c.regKey]).trim() === old; }).length;
    if (used) throw new Error('ยังมีคนถูกจัดใน "' + old + '" อยู่ ' + used + ' คน ย้ายออกก่อนจึงลบได้');
    Object.keys(c.cols).forEach(function (k) { sh.getRange(row, c.cols[k]).clearContent(); });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getRows(pin);
}

function clean_(key, value) {
  if (BOOL[key]) return value === true || value === 'true';
  if (NUM[key]) { const n = Number(value); return value === '' || value === null || isNaN(n) ? '' : n; }
  value = String(value == null ? '' : value).slice(0, 300);
  if (/^[=+\-@]/.test(value)) value = "'" + value; // กันสูตร
  return value;
}

/** บันทึกทีละช่อง — expectName กันเขียนผิดแถวถ้ามีคนแทรกแถวในชีต */
function saveField(pin, row, expectName, key, value) {
  const role = role_(pin);
  if (!role) throw new Error('รหัสไม่ถูกต้อง');
  const allowed = role === 'staff' ? STAFF_KEYS : LG_KEYS;
  if (allowed.indexOf(key) < 0) throw new Error('ไม่มีสิทธิ์แก้ช่องนี้');
  if (key === 'pay' && role !== 'staff' && PAY_LG.indexOf(value) < 0) throw new Error('สถานะนี้ให้ฝ่ายทะเบียนเปลี่ยน');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = read_();
    row = Number(row);
    const cur = d.rows.filter(function (r) { return r.row === row; })[0];
    if (!cur) throw new Error('ไม่พบแถวนี้');
    if (role !== 'staff' && cur.pay === 'ตรวจแล้ว' && key === 'pay') throw new Error('ตรวจแล้ว แก้ไม่ได้');
    if (String(cur.name).trim() !== String(expectName || '').trim()) throw new Error('ข้อมูลในชีตเปลี่ยนไป กรุณาโหลดใหม่');
    d.sh.getRange(row, d.idx[key] + 1).setValue(clean_(key, value));
    SpreadsheetApp.flush();
    return read_().rows.filter(function (r) { return r.row === row; })[0];
  } finally {
    lock.releaseLock();
  }
}

/** เพิ่มคนใหม่: ใช้แถวว่างของ LG นั้นก่อน ไม่มีค่อยใช้แถวว่างท้ายตาราง */
function addPerson(pin, unit, lg, name, nick) {
  const role = role_(pin);
  if (!role) throw new Error('รหัสไม่ถูกต้อง');
  name = String(name || '').trim();
  if (!name) throw new Error('กรอกชื่อก่อน');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = read_();
    let slot = d.rows.filter(function (r) { return r.lg === lg && !String(r.name).trim(); })[0];
    if (!slot) slot = d.rows.filter(function (r) { return !r.unit && !r.lg && !String(r.name).trim(); })[0];
    let row;
    if (slot) row = slot.row; else { row = d.sh.getLastRow() + 1; }
    const set = function (k, v) { d.sh.getRange(row, d.idx[k] + 1).setValue(v); };
    set('unit', clean_('unit', unit)); set('lg', clean_('lg', lg)); set('name', clean_('name', name));
    set('nick', clean_('nick', nick)); set('isNew', true);
    if (!slot) {
      d.sh.getRange(row, d.idx.isNew + 1, 1, 3).insertCheckboxes();
      set('isNew', true); set('intend', false); set('confirm', false);
    }
    if (!slot || !slot.pay) set('pay', 'ยังไม่จ่าย');
    SpreadsheetApp.flush();
    return read_().rows.filter(function (r) { return r.row === row; })[0];
  } finally {
    lock.releaseLock();
  }
}

function include(name) { return HtmlService.createHtmlOutputFromFile(name).getContent(); }

/** API สำหรับหน้าเว็บที่อยู่นอก Google (แก้ปัญหาล็อกอินหลายบัญชี) */
function doPost(e) {
  var out;
  try {
    var b = JSON.parse(e.postData.contents);
    var fns = { getPublic: getPublic, getRows: getRows, saveField: saveField, addPerson: addPerson,
      saveResource: saveResource, addResource: addResource, deleteResource: deleteResource };
    if (!fns[b.fn]) throw new Error('unknown function');
    out = { ok: true, data: fns[b.fn].apply(null, b.args || []) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
