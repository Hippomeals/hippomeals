/**
 * HIPPO Meals — ระบบหลังบ้าน (Google Apps Script)
 * วางโค้ดนี้ใน Google Sheet: ส่วนขยาย > Apps Script
 * แล้วเปลี่ยน PIN ด้านล่างเป็นรหัสของร้านเอง
 */
const PIN = '1234'; // <<< เปลี่ยนเป็นรหัสของร้าน (ต้องตรงกับที่ใส่ในหน้าเว็บ)

const SHEETS = {
  Products: ['id', 'name', 'price', 'unit', 'category', 'active'],
  Orders: ['id', 'date', 'customer', 'phone', 'deliveryDate', 'status', 'paid', 'payMethod',
           'subtotal', 'discount', 'total', 'note', 'itemsText', 'itemsJson', 'updatedAt',
           'customerAddress', 'customerTaxId', 'shipping', 'shipType', 'token', 'slipUrl', 'slipAt'],
  Settings: ['key', 'value']
};
// คอลัมน์ที่ต้องเก็บเป็นข้อความ (กันเลข 0 หน้าเบอร์โทรหาย และกันวันที่ถูกแปลง)
const TEXT_COLS = {
  Products: ['id', 'name', 'unit', 'category'],
  Orders: ['id', 'date', 'customer', 'phone', 'deliveryDate', 'status', 'paid', 'payMethod',
           'note', 'itemsText', 'itemsJson', 'updatedAt', 'customerAddress', 'customerTaxId', 'shipType',
           'token', 'slipUrl', 'slipAt'],
  Settings: ['key', 'value']
};

/** รันครั้งแรกครั้งเดียว เพื่อสร้างชีทและหัวตาราง */
function setup() {
  ensureSheets_();
  SpreadsheetApp.getUi && SpreadsheetApp.getActive().toast('ตั้งค่าชีทเรียบร้อย');
}

function doGet() {
  return json_({ ok: true, result: 'HIPPO Meals API พร้อมใช้งาน' });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    // คำสั่งสำหรับหน้าลูกค้า (ไม่ใช้ PIN แต่ต้องมีรหัสลับของบิล)
    if (String(body.action).indexOf('pub') === 0) {
      ensureSheets_();
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        return json_({ ok: true, result: handlePublic_(body.action, body.data || {}) });
      } finally {
        lock.releaseLock();
      }
    }
    if (String(body.pin) !== String(PIN)) return json_({ ok: false, error: 'รหัส PIN ไม่ถูกต้อง' });
    ensureSheets_();
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      return json_({ ok: true, result: handle_(body.action, body.data || {}) });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function handle_(action, d) {
  switch (action) {
    case 'ping': return 'ok';
    case 'getAll': return {
      products: readAll_('Products'),
      orders: readAll_('Orders'),
      settings: readSettings_()
    };
    case 'saveProduct':
      if (!d.id) d.id = 'P' + Date.now();
      upsert_('Products', d);
      return d;
    case 'deleteProduct': return remove_('Products', d.id);
    case 'saveOrder': {
      if (!d.id) d.id = newOrderId_(d.date);
      // เก็บรหัสลิงก์ลูกค้าและสลิปเดิมไว้ ไม่ให้การแก้บิลลบทิ้ง
      const prev = getRow_('Orders', d.id) || {};
      d.token = d.token || prev.token || newToken_();
      if (!d.slipUrl) { d.slipUrl = prev.slipUrl || ''; d.slipAt = prev.slipAt || ''; }
      d.updatedAt = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm');
      upsert_('Orders', d);
      return d;
    }
    case 'deleteOrder': return remove_('Orders', d.id);
    case 'saveSettings':
      Object.keys(d).forEach(k => upsertSetting_(k, d[k]));
      return readSettings_();
    default: throw new Error('ไม่รู้จักคำสั่ง: ' + action);
  }
}

/* ---------- หน้าลูกค้า: ดูยอดและแนบสลิป ---------- */
function handlePublic_(action, d) {
  const o = getRow_('Orders', d.id);
  if (!o || !o.token || String(o.token) !== String(d.token || '')) throw new Error('ไม่พบบิลนี้ หรือ ลิงก์ไม่ถูกต้อง');
  switch (action) {
    case 'pubGetBill': return publicBill_(o);
    case 'pubUploadSlip': {
      if (o.status === 'ยกเลิก') throw new Error('บิลนี้ถูกยกเลิกแล้ว');
      const mime = String(d.mime || '');
      if (!/^image\/(jpeg|png|webp|heic|heif)$|^application\/pdf$/.test(mime)) throw new Error('รองรับเฉพาะรูปภาพหรือ PDF');
      const bytes = Utilities.base64Decode(String(d.b64 || ''));
      if (!bytes.length || bytes.length > 8 * 1024 * 1024) throw new Error('ไฟล์ใหญ่เกินไป (ไม่เกิน 8 MB)');
      const stamp = Utilities.formatDate(new Date(), tz_(), 'yyyyMMdd-HHmmss');
      const ext = mime === 'application/pdf' ? 'pdf' : mime.split('/')[1].replace('jpeg', 'jpg');
      const file = slipFolder_().createFile(Utilities.newBlob(bytes, mime, o.id + '_' + stamp + '.' + ext));
      file.setDescription('สลิปโอนเงิน บิล ' + o.id + ' · ' + o.customer + ' · ยอด ' + o.total + ' บาท');
      o.slipUrl = file.getUrl();
      o.slipAt = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm');
      upsert_('Orders', o); // ไม่เปลี่ยนสถานะ "จ่ายแล้ว" อัตโนมัติ ให้ร้านตรวจสลิปก่อน
      return publicBill_(o);
    }
    default: throw new Error('ไม่รู้จักคำสั่ง: ' + action);
  }
}

function publicBill_(o) {
  const st = readSettings_();
  let items = [];
  try { items = JSON.parse(o.itemsJson || '[]'); } catch (e) {}
  return {
    id: o.id, date: o.date, deliveryDate: o.deliveryDate, customer: o.customer, status: o.status,
    items: items.map(i => ({ name: i.name, qty: i.qty, price: i.price, unit: i.unit })),
    subtotal: o.subtotal, discount: o.discount, shipping: o.shipping, shipType: o.shipType, total: o.total,
    paid: o.paid === true || o.paid === 'จ่ายแล้ว', slipAt: o.slipAt || '', slip: slipPreview_(o.slipUrl),
    shop: { shopName: st.shopName || 'Hippomeals', shopPhone: st.shopPhone || '', shopLine: st.shopLine || '',
            bank: st.bank || '', promptpay: st.promptpay || '' }
  };
}

/** ส่งรูปสลิปกลับไปโชว์ในหน้าลูกค้า (ไฟล์ใน Drive ยังเป็นส่วนตัว) */
function slipPreview_(url) {
  const m = String(url || '').match(/[-\w]{25,}/);
  if (!m) return null;
  try {
    const blob = DriveApp.getFileById(m[0]).getBlob();
    const mime = blob.getContentType();
    if (mime.indexOf('image/') !== 0) return { mime: mime };
    if (blob.getBytes().length > 4 * 1024 * 1024) return { mime: mime };
    return { mime: mime, data: 'data:' + mime + ';base64,' + Utilities.base64Encode(blob.getBytes()) };
  } catch (e) {
    return null;
  }
}

function slipFolder_() {
  const id = readSettings_().slipFolderId;
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const folder = DriveApp.createFolder('HIPPO สลิปโอนเงิน');
  upsertSetting_('slipFolderId', folder.getId());
  return folder;
}

function newToken_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 16);
}

/** รันครั้งเดียวหลังอัปเดตโค้ด เพื่อกดอนุญาตให้บันทึกสลิปลง Google Drive */
function authorizeDrive() {
  slipFolder_();
}

/* ---------- helpers ---------- */
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function tz_() { return Session.getScriptTimeZone() || 'Asia/Bangkok'; }

function ensureSheets_() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name);
    const h = SHEETS[name];
    if (!sh) sh = ss.insertSheet(name);
    const first = sh.getRange(1, 1, 1, h.length).getValues()[0];
    // เขียนหัวตารางที่ยังไม่มี (รองรับการเพิ่มคอลัมน์ใหม่ภายหลัง)
    h.forEach((k, i) => {
      if (String(first[i]) === k) return;
      if (first[i] !== '' && first[i] !== undefined) return; // ไม่เขียนทับหัวตารางเดิม
      if (TEXT_COLS[name].indexOf(k) >= 0) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@');
      sh.getRange(1, i + 1).setValue(k).setFontWeight('bold').setBackground('#fde7d2');
    });
    sh.setFrozenRows(1);
  });
}

function sheet_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }

function cell_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  return v;
}

function readAll_(name) {
  const values = sheet_(name).getDataRange().getValues();
  const h = values.shift();
  return values.filter(r => r[0] !== '').map(r => {
    const o = {};
    h.forEach((k, i) => o[k] = cell_(r[i]));
    return o;
  });
}

function upsert_(name, obj) {
  const sh = sheet_(name);
  const h = SHEETS[name];
  const row = h.map(k => obj[k] === undefined || obj[k] === null ? '' : obj[k]);
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < ids.length; i++) {
    if (String(ids[i][0]) === String(obj.id)) {
      sh.getRange(i + 1, 1, 1, h.length).setValues([row]);
      return;
    }
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, h.length).setValues([row]);
}

function getRow_(name, id) {
  if (!id) return null;
  const sh = sheet_(name);
  const h = SHEETS[name];
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      const r = sh.getRange(i + 1, 1, 1, h.length).getValues()[0];
      const o = {};
      h.forEach((k, j) => o[k] = cell_(r[j]));
      return o;
    }
  }
  return null;
}

function remove_(name, id) {
  const sh = sheet_(name);
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) { sh.deleteRow(i + 1); return true; }
  }
  return false;
}

function newOrderId_(date) {
  // รูปแบบเลขบิล: HM วันเดือนปี(ค.ศ. 2 หลัก)-ลำดับของวันนั้น เช่น 4 ธ.ค. 2026 บิลแรก = HM041226-001
  const d = String(date || Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd')).split('-');
  const prefix = 'HM' + d[2] + d[1] + d[0].slice(2) + '-';
  const sh = sheet_('Orders');
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(r => String(r[0]));
  let max = 0;
  ids.forEach(id => { if (id.indexOf(prefix) === 0) max = Math.max(max, parseInt(id.slice(prefix.length), 10) || 0); });
  return prefix + ('00' + (max + 1)).slice(-3);
}

function readSettings_() {
  const o = {};
  readAll_('Settings').forEach(r => o[r.key] = r.value);
  return o;
}

function upsertSetting_(key, value) {
  const sh = sheet_('Settings');
  const keys = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < keys.length; i++) {
    if (String(keys[i][0]) === key) { sh.getRange(i + 1, 2).setValue(String(value)); return; }
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 2).setValues([[key, String(value)]]);
}
