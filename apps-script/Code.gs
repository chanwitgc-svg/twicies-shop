/**
 * TWICIES สมุดสต็อก — ตัวเก็บข้อมูลใน Google Sheets
 * วิธีใช้: ดู README.md ขั้นตอนที่ 1–3
 * อัปเดตจากเวอร์ชันก่อน: วางโค้ดใหม่ทับ กด Run setup อีกครั้ง แล้ว Deploy เป็น New version
 *
 * 1) เปลี่ยน PIN ด้านล่างเป็นรหัสของคุณเอง (ตัวเลขหรือตัวอักษรก็ได้)
 * 2) กด Run ฟังก์ชัน setup หนึ่งครั้ง (สร้างแผ่นงานให้)
 * 3) Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone)
 */
const PIN = '1234';            // <-- เปลี่ยนรหัสตรงนี้
const SLIP_FOLDER = 'TWICIES สลิปโอน';

const TABLES = {
  shops:    ['id','name','type','phone','price','address','createdAt','channel','area','km'],
  moves:    ['id','kind','date','shopId','mode','price','sauce','nori','egg',
             'ret_sauce','ret_nori','ret_egg','dmg_sauce','dmg_nori','dmg_egg','note','createdAt'],
  payments: ['id','date','shopId','moveId','cash','transfer','slip','note','createdAt'],
  expenses: ['id','date','cat','amount','method','note','createdAt'],
  settings: ['flavor','cost','whole','retail'],
  trips:    ['id','date','purpose','shopIds','vehicle','km','fuel','toll','other','note','createdAt'],
  feedback: ['id','date','source','shopId','customer','channel','flavor','rating','tags','comment','status','action','createdAt'],
  config:   ['key','value']
};

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(TABLES).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const cols = TABLES[name];
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#1f2f86').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, sh.getMaxRows() - 1, cols.length).setNumberFormat('@'); // เก็บเป็นข้อความ ไม่ให้แปลงวันที่
  });
  const st = ss.getSheetByName('settings');
  if (st.getLastRow() < 2) st.getRange(2, 1, 3, 4).setValues([['sauce','','',''],['nori','','',''],['egg','','','']]);
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('แผ่นงาน1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  getFolder_();
}

function doGet() {
  return out_({ ok: true, msg: 'TWICIES API พร้อมใช้งาน' });
}

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_json' }); }
  if (String(p.pin) !== String(PIN)) return out_({ ok: false, error: 'pin' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    switch (p.action) {
      case 'all':    return out_({ ok: true, data: readAll_() });
      case 'batch':  (p.ops || []).forEach(applyOp_); return out_({ ok: true });
      case 'upload': return out_({ ok: true, id: upload_(p.data) });
      default:       return out_({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name) {
  if (!TABLES[name]) throw new Error('ไม่มีตาราง ' + name);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('ยังไม่ได้กด Run setup');
  return sh;
}

function readAll_() {
  const tz = Session.getScriptTimeZone();
  const res = {};
  Object.keys(TABLES).forEach(name => {
    const sh = sheet_(name), cols = TABLES[name], last = sh.getLastRow();
    if (last < 2) { res[name] = []; return; }
    const vals = sh.getRange(2, 1, last - 1, cols.length).getValues();
    res[name] = vals.filter(r => r.some(v => v !== '')).map(r => {
      const o = {};
      cols.forEach((c, i) => {
        let v = r[i];
        if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
        o[c] = v;
      });
      return o;
    });
  });
  return res;
}

function rowIndex_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function applyOp_(op) {
  const sh = sheet_(op.table), cols = TABLES[op.table];
  if (op.table === 'config') {
    const d = op.data || {}, keys = Object.keys(d);
    const last = sh.getLastRow();
    if (last > 1) sh.getRange(2, 1, last - 1, 2).clearContent();
    if (keys.length) sh.getRange(2, 1, keys.length, 2).setValues(keys.map(k => [k, d[k] ?? '']));
    return;
  }
  if (op.table === 'settings') {
    const rows = ['sauce','nori','egg'].map(k => {
      const d = (op.data || {})[k] || {};
      return [k, d.cost ?? '', d.whole ?? '', d.retail ?? ''];
    });
    sh.getRange(2, 1, 3, 4).setValues(rows);
    return;
  }
  if (op.op === 'add') {
    sh.appendRow(cols.map(c => op.data[c] ?? ''));
  } else if (op.op === 'update') {
    const r = rowIndex_(sh, op.id);
    if (r < 0) throw new Error('ไม่พบรายการ');
    const cur = sh.getRange(r, 1, 1, cols.length).getValues()[0];
    sh.getRange(r, 1, 1, cols.length).setValues([cols.map((c, i) => c in op.data ? (op.data[c] ?? '') : cur[i])]);
  } else if (op.op === 'delete') {
    const r = rowIndex_(sh, op.id);
    if (r > 0) sh.deleteRow(r);
  }
}

function getFolder_() {
  const it = DriveApp.getFoldersByName(SLIP_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(SLIP_FOLDER);
}

function upload_(d) {
  const bytes = Utilities.base64Decode(d.b64);
  const blob = Utilities.newBlob(bytes, d.mime || 'image/jpeg', d.name || ('slip-' + Date.now() + '.jpg'));
  const file = getFolder_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}
