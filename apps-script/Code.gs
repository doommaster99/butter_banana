// =====================================================================
// ร้านกล้วยอบเนย - Google Apps Script (Code.gs)  *เวอร์ชันแก้ไขความปลอดภัย*
//
// ขั้นตอนหลังวางโค้ด:
//   1) เลือกฟังก์ชัน setup แล้วกด "เรียกใช้" 1 ครั้ง (อนุญาตสิทธิ์ตามที่ขอ)
//   2) Deploy > Manage deployments > แก้ไข > Version: New version > Deploy
//   3) เข้าหน้า Admin แล้วเปลี่ยนรหัสผ่านทันที
// =====================================================================

const SHEET_ID = '1G86sP-E_Kq22rwrPI6F7TbtHSQBMOgsdfC8HJsg0xUo';
const FOLDER_ID = '1N2I7aWib3kJxK-3CrIEMqYk0L_ldAAxX';

const TZ = 'Asia/Bangkok';
const DEFAULT_PASSWORD = '123456';   // ใช้ครั้งแรกเท่านั้น แล้วระบบจะบังคับให้เปลี่ยน
const TOKEN_TTL = 21600;             // อายุ token 6 ชั่วโมง (สูงสุดของ CacheService)
const MAX_FAILS = 5;                 // ใส่รหัสผิดได้กี่ครั้ง
const LOCK_SECONDS = 600;            // ล็อกการ login กี่วินาที (10 นาที)
const MAX_QTY = 500;                 // จำนวนสูงสุดต่อสินค้า 1 รายการ
const MAX_IMAGE_CHARS = 7000000;     // ขนาดข้อความ base64 สูงสุดของรูป

// สินค้าเริ่มต้น: ใช้สร้างชีต "Products" ครั้งแรกเท่านั้น หลังจากนั้นเพิ่ม/แก้ไข/ลบได้จากหน้า Admin
// (ราคา สต๊อก โปรโมชัน ทั้งหมดอยู่ในชีต Products ไม่ต้องแก้โค้ดอีก)
const DEFAULT_STOCK = 20;            // สต๊อกเริ่มต้นของสินค้าชุดแรก (ปรับได้ในหน้า Admin)
const MAX_PRODUCTS = 60;             // จำนวนสินค้าสูงสุด
const SEED_PRODUCTS = [
  { id: 'p1', name: 'กล้วยอบเนย',     unit: 'กล่อง',   price: 50 },
  { id: 'p2', name: 'กล้วยออริจินัล',  unit: 'กล่อง',   price: 50 },
  { id: 'p3', name: 'กล้วยอบเนย',     unit: 'ถัง',     price: 50 },
  { id: 'p4', name: 'กล้วยออริจินัล',  unit: 'ถัง',     price: 50 },
  { id: 'p5', name: 'กล้วยอบเนย',     unit: 'ห่อเล็ก', price: 20, promoQty: 12, promoPrice: 200 },
  { id: 'p6', name: 'กล้วยออริจินัล',  unit: 'ห่อเล็ก', price: 20, promoQty: 12, promoPrice: 200 }
];

// ---------------------------------------------------------------------
// เตรียมฐานข้อมูล (รันด้วยมือ 1 ครั้ง)
// ---------------------------------------------------------------------
function setup() {
  const ss = getSS_();
  ensureSheets_(ss);
  ensureAuth_(ss);
}

function getSS_() {
  return SpreadsheetApp.openById(SHEET_ID);
}

function ensureSheets_(ss) {
  let settings = ss.getSheetByName('Settings');
  if (!settings) {
    settings = ss.insertSheet('Settings');
    settings.appendRow(['Key', 'Value']);
  }
  settings.getRange('A:B').setNumberFormat('@');

  let orders = ss.getSheetByName('Orders');
  if (!orders) {
    orders = ss.insertSheet('Orders');
    orders.appendRow(['ID', 'Timestamp', 'Name', 'Phone', 'Items', 'Total', 'Address']);
  }
  // ตั้งเป็น Plain text กันเลข 0 นำหน้าหาย และกันข้อความถูกตีความเป็นสูตร
  orders.getRange('A:E').setNumberFormat('@');
  orders.getRange('G:G').setNumberFormat('@');

  // ชีตสินค้า + สต๊อก (สร้างครั้งแรกจาก SEED_PRODUCTS และย้ายรูปเดิมมาให้)
  let prod = ss.getSheetByName('Products');
  if (!prod) {
    prod = ss.insertSheet('Products');
    prod.appendRow(['ID', 'Name', 'Unit', 'Price', 'Stock', 'PromoQty', 'PromoPrice', 'Image', 'ImageFileId']);
    prod.getRange('A:C').setNumberFormat('@');
    prod.getRange('H:I').setNumberFormat('@');
    const st = getSettings_(ss);
    SEED_PRODUCTS.forEach(function (p) {
      prod.appendRow([p.id, p.name, p.unit, p.price, DEFAULT_STOCK, p.promoQty || 0, p.promoPrice || 0,
        st['IMG_' + p.id] || '', st['FILE_IMG_' + p.id] || '']);
    });
  }
}

// ---------------------------------------------------------------------
// Settings
// ---------------------------------------------------------------------
function getSettings_(ss) {
  const sheet = ss.getSheetByName('Settings');
  const data = sheet.getDataRange().getValues();
  const settings = {};
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] !== '' && data[i][0] !== null) {
      settings[String(data[i][0])] = String(data[i][1] === null ? '' : data[i][1]);
    }
  }
  return settings;
}

// เรียกภายใน withLock_ เท่านั้น
function updateSetting_(ss, key, value) {
  const sheet = ss.getSheetByName('Settings');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === key) {
      sheet.getRange(i + 1, 2).setValue(String(value));
      return;
    }
  }
  sheet.appendRow([key, String(value)]);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------
// รหัสผ่าน / token
// ---------------------------------------------------------------------
function hashPwd_(salt, pwd) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, salt + ':' + pwd, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function safeEqual_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

// ย้ายรหัสเดิม (plain text) ไปเป็น hash อัตโนมัติ ถ้ายังไม่เคยทำ
function ensureAuth_(ss) {
  let settings = getSettings_(ss);
  if (settings.PWD_HASH && settings.PWD_SALT) return settings;

  withLock_(function () {
    const cur = getSettings_(ss);
    if (cur.PWD_HASH && cur.PWD_SALT) return;
    const legacy = cur.ADMIN_PASSWORD && cur.ADMIN_PASSWORD !== '(moved to hash)'
      ? cur.ADMIN_PASSWORD : DEFAULT_PASSWORD;
    const salt = Utilities.getUuid();
    updateSetting_(ss, 'PWD_SALT', salt);
    updateSetting_(ss, 'PWD_HASH', hashPwd_(salt, legacy));
    updateSetting_(ss, 'PWD_MUST_CHANGE', legacy === DEFAULT_PASSWORD ? '1' : '0');
    if (cur.ADMIN_PASSWORD !== undefined) updateSetting_(ss, 'ADMIN_PASSWORD', '(moved to hash)');
  });
  return getSettings_(ss);
}

function login_(settings, params) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('login_fails') || 0);
  if (fails >= MAX_FAILS) {
    throw new Error('ใส่รหัสผิดหลายครั้งเกินไป กรุณารอ 10 นาทีแล้วลองใหม่');
  }
  const pwd = String(params.password || '');
  if (!safeEqual_(hashPwd_(settings.PWD_SALT, pwd), settings.PWD_HASH)) {
    cache.put('login_fails', String(fails + 1), LOCK_SECONDS);
    throw new Error('รหัสผ่านไม่ถูกต้อง');
  }
  cache.remove('login_fails');
  const token = Utilities.getUuid() + Utilities.getUuid();
  cache.put('tok_' + token, '1', TOKEN_TTL);
  return { token: token, mustChange: settings.PWD_MUST_CHANGE === '1' };
}

function requireAdmin_(params) {
  const token = String(params.token || '');
  if (!token || !CacheService.getScriptCache().get('tok_' + token)) {
    throw new Error('Unauthorized');
  }
}

function validateNewPassword_(pwd) {
  const letters = (pwd.match(/[a-zA-Z]/g) || []).length;
  if (!/^[a-zA-Z0-9]{6,64}$/.test(pwd) || letters < 3) {
    throw new Error('รหัสผ่านใหม่ต้องยาวอย่างน้อย 6 ตัว ใช้ได้เฉพาะ A-Z, a-z, 0-9 และมีตัวอักษรอย่างน้อย 3 ตัว');
  }
}

// ---------------------------------------------------------------------
// คำนวณราคา (ฝั่งเซิร์ฟเวอร์เป็นตัวตัดสิน)
// ---------------------------------------------------------------------
function calcTotal_(p, qty) {
  if (p.promoQty && qty >= p.promoQty) {
    return Math.floor(qty / p.promoQty) * p.promoPrice + (qty % p.promoQty) * p.price;
  }
  return qty * p.price;
}

// สร้างออเดอร์จากตะกร้า: คำนวณราคา + ตรวจสต๊อก (ต้องเรียกภายใน withLock_)
function buildOrder_(params, products) {
  const cart = params.cart;
  if (!cart || typeof cart !== 'object') throw new Error('ไม่พบรายการสินค้า');

  const known = {};
  products.forEach(function (p) { known[p.id] = true; });
  Object.keys(cart).forEach(function (id) {
    if (Number(cart[id]) > 0 && !known[id]) {
      throw new Error('STOCK:สินค้าบางรายการถูกนำออกจากระบบแล้ว กรุณาตรวจสอบรายการอีกครั้ง');
    }
  });

  const lines = [];
  const deductions = [];
  let total = 0;
  products.forEach(function (p) {
    const qty = Number(cart[p.id] || 0);
    if (!qty) return;
    if (!Number.isInteger(qty) || qty < 1 || qty > MAX_QTY) {
      throw new Error('จำนวนสินค้าไม่ถูกต้อง (1-' + MAX_QTY + ')');
    }
    if (p.stock <= 0) throw new Error('STOCK:' + p.name + (p.unit ? ' (' + p.unit + ')' : '') + ' หมดแล้ว');
    if (qty > p.stock) {
      throw new Error('STOCK:' + p.name + (p.unit ? ' (' + p.unit + ')' : '') + ' เหลือเพียง ' + p.stock + (p.unit ? ' ' + p.unit : ''));
    }
    total += calcTotal_(p, qty);
    lines.push(p.name + (p.unit ? ' (' + p.unit + ')' : '') + ' x' + qty);
    deductions.push({ product: p, qty: qty });
  });
  if (!lines.length) throw new Error('กรุณาเลือกสินค้าอย่างน้อย 1 รายการ');

  const name = String(params.name || '').trim();
  const phone = String(params.phone || '').replace(/\D/g, '');
  const address = String(params.address || '').trim();
  if (name.length < 1 || name.length > 100) throw new Error('ชื่อต้องยาว 1-100 ตัวอักษร');
  if (!/^\d{9,10}$/.test(phone)) throw new Error('เบอร์โทรต้องเป็นตัวเลข 9-10 หลัก');
  if (address.length > 500) throw new Error('ที่อยู่ยาวเกินไป (สูงสุด 500 ตัวอักษร)');

  return { name: name, phone: phone, address: address, items: lines.join(', '), total: total, deductions: deductions };
}

// ---------------------------------------------------------------------
// สินค้า / สต๊อก (ชีต Products)
// ---------------------------------------------------------------------
function getProducts_(ss) {
  const sheet = ss.getSheetByName('Products');
  const data = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (r[0] === '' || r[0] === null) continue;
    list.push({
      id: String(r[0]),
      name: String(r[1]),
      unit: String(r[2] === null ? '' : r[2]),
      price: Number(r[3]) || 0,
      stock: Math.max(0, Number(r[4]) || 0),
      promoQty: Number(r[5]) || 0,
      promoPrice: Number(r[6]) || 0,
      image: String(r[7] || ''),
      fileId: String(r[8] || ''),
      row: i + 1
    });
  }
  return list;
}

// ส่งให้หน้าเว็บเฉพาะฟิลด์ที่จำเป็น
function publicProducts_(list) {
  return list.map(function (p) {
    return { id: p.id, name: p.name, unit: p.unit, price: p.price, stock: p.stock,
             promoQty: p.promoQty, promoPrice: p.promoPrice, image: p.image };
  });
}

function isInt_(n) { return typeof n === 'number' && isFinite(n) && Math.floor(n) === n; }

function cleanProduct_(p) {
  const name = String(p.name || '').trim();
  const unit = String(p.unit || '').trim();
  if (name.length < 1 || name.length > 80) throw new Error('ชื่อสินค้าต้องยาว 1-80 ตัวอักษร');
  if (unit.length > 20) throw new Error('หน่วยยาวเกินไป (สูงสุด 20 ตัวอักษร)');

  const price = Number(p.price);
  if (!isInt_(price) || price < 1 || price > 100000) throw new Error('ราคาต้องเป็นจำนวนเต็ม 1-100,000 บาท');
  const stock = Number(p.stock);
  if (!isInt_(stock) || stock < 0 || stock > 100000) throw new Error('สต๊อกต้องเป็นจำนวนเต็ม 0-100,000');

  let promoQty = Number(p.promoQty || 0);
  let promoPrice = Number(p.promoPrice || 0);
  if (!promoQty && !promoPrice) {
    promoQty = 0; promoPrice = 0;
  } else if (!isInt_(promoQty) || promoQty < 2 || promoQty > 10000 || !isInt_(promoPrice) || promoPrice < 1 || promoPrice > 1000000) {
    throw new Error('โปรโมชันต้องกรอกทั้งจำนวน (อย่างน้อย 2) และราคารวม หรือเว้นว่างทั้งสองช่อง');
  }
  return { name: name, unit: unit, price: price, stock: stock, promoQty: promoQty, promoPrice: promoPrice };
}

// ---------------------------------------------------------------------
// หน้าเว็บ
// ---------------------------------------------------------------------
function doGet(e) {
  // ถ้ามีไฟล์ Index ในโปรเจกต์ จะแสดงหน้าเว็บ (ใช้งานผ่านลิงก์ script.google.com)
  // ถ้าใช้ GitHub Pages ไม่ต้องมีไฟล์ Index ที่นี่ จะตอบข้อความว่า API พร้อมใช้งานแทน
  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('ร้านกล้วยอบเนย')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    return ContentService.createTextOutput('API is running')
      .setMimeType(ContentService.MimeType.TEXT);
  }
}

// ---------------------------------------------------------------------
// API หลัก (เรียกจาก google.script.run และ doPost)
// ---------------------------------------------------------------------
function processApiAction(action, params) {
  try {
    params = params || {};
    const ss = getSS_();
    if (!ss.getSheetByName('Settings') || !ss.getSheetByName('Orders') || !ss.getSheetByName('Products')) {
      withLock_(function () { ensureSheets_(ss); });
    }
    const settings = ensureAuth_(ss);
    let result = {};

    if (action === 'init') {
      // ส่งเฉพาะค่าที่หน้าเว็บต้องใช้ ห้ามส่งรหัสผ่าน/hash
      if (settings.LOGO_URL) result.LOGO_URL = settings.LOGO_URL;
      result.products = publicProducts_(getProducts_(ss));
      result.ORDERS_OPEN = settings.ORDERS_OPEN === '0' ? '0' : '1';   // ค่าเริ่มต้น = เปิดรับออเดอร์
    }
    else if (action === 'login') {
      result = login_(settings, params);
    }
    else if (action === 'logout') {
      CacheService.getScriptCache().remove('tok_' + String(params.token || ''));
    }
    else if (action === 'changePassword') {
      requireAdmin_(params);
      const oldPwd = String(params.oldPassword || '');
      if (!safeEqual_(hashPwd_(settings.PWD_SALT, oldPwd), settings.PWD_HASH)) {
        throw new Error('รหัสผ่านเดิมไม่ถูกต้อง');
      }
      const newPwd = String(params.newPassword || '');
      validateNewPassword_(newPwd);
      withLock_(function () {
        const salt = Utilities.getUuid();
        updateSetting_(ss, 'PWD_SALT', salt);
        updateSetting_(ss, 'PWD_HASH', hashPwd_(salt, newPwd));
        updateSetting_(ss, 'PWD_MUST_CHANGE', '0');
      });
    }
    else if (action === 'setOrdersOpen') {
      requireAdmin_(params);
      const open = (params.open === true || params.open === 'true');
      withLock_(function () { updateSetting_(ss, 'ORDERS_OPEN', open ? '1' : '0'); });
      result = { open: open };
    }
    else if (action === 'saveOrder') {
      // ปิดรับออเดอร์อยู่ -> ปฏิเสธที่เซิร์ฟเวอร์ด้วย (กันการยิงข้ามหน้าเว็บ)
      if (settings.ORDERS_OPEN === '0') throw new Error('ORDERS_CLOSED');
      // ตรวจสต๊อก + หักสต๊อก + บันทึกออเดอร์ ทำรวดเดียวใน lock กันสั่งชนกันแล้วสต๊อกติดลบ
      result = withLock_(function () {
        const products = getProducts_(ss);
        const o = buildOrder_(params, products);
        const pSheet = ss.getSheetByName('Products');
        o.deductions.forEach(function (d) {
          pSheet.getRange(d.product.row, 5).setValue(d.product.stock - d.qty);
        });
        const sheet = ss.getSheetByName('Orders');
        const id = String(Date.now());
        const ts = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
        sheet.appendRow([id, ts, o.name, o.phone, o.items, o.total, o.address]);
        return { total: o.total, items: o.items, products: publicProducts_(getProducts_(ss)) };
      });
    }
    else if (action === 'saveProduct') {
      requireAdmin_(params);
      const src = params.product || {};
      const c = cleanProduct_(src);
      const pid = String(src.id || '');
      result = withLock_(function () {
        const sheet = ss.getSheetByName('Products');
        const list = getProducts_(ss);
        let savedId = pid;
        if (pid) {
          const cur = list.filter(function (x) { return x.id === pid; })[0];
          if (!cur) throw new Error('ไม่พบสินค้า (อาจถูกลบไปแล้ว)');
          sheet.getRange(cur.row, 2, 1, 6).setValues([[c.name, c.unit, c.price, c.stock, c.promoQty, c.promoPrice]]);
        } else {
          if (list.length >= MAX_PRODUCTS) throw new Error('เพิ่มสินค้าได้สูงสุด ' + MAX_PRODUCTS + ' รายการ');
          savedId = 'p' + Utilities.getUuid().replace(/-/g, '').substring(0, 8);
          sheet.appendRow([savedId, c.name, c.unit, c.price, c.stock, c.promoQty, c.promoPrice, '', '']);
        }
        return { id: savedId, products: publicProducts_(getProducts_(ss)) };
      });
    }
    else if (action === 'deleteProduct') {
      requireAdmin_(params);
      const pid = String(params.id || '');
      if (!pid) throw new Error('ไม่พบรหัสสินค้า');
      let oldFile = '';
      result = withLock_(function () {
        const cur = getProducts_(ss).filter(function (x) { return x.id === pid; })[0];
        if (!cur) throw new Error('ไม่พบสินค้า (อาจถูกลบไปแล้ว)');
        oldFile = cur.fileId;
        ss.getSheetByName('Products').deleteRow(cur.row);
        return { products: publicProducts_(getProducts_(ss)) };
      });
      if (oldFile) {
        try { DriveApp.getFileById(oldFile).setTrashed(true); } catch (e) { /* ไม่มีไฟล์แล้ว */ }
      }
    }
    else if (action === 'getOrders') {
      requireAdmin_(params);
      const data = ss.getSheetByName('Orders').getDataRange().getValues();
      const orders = [];
      for (let i = data.length - 1; i >= 1; i--) {   // ใหม่สุดก่อน
        const r = data[i];
        let ts = r[1];
        if (ts instanceof Date) ts = Utilities.formatDate(ts, TZ, 'yyyy-MM-dd HH:mm:ss');
        let phone = String(r[3]);
        if (/^\d{9}$/.test(phone)) phone = '0' + phone;   // กู้เลข 0 ที่หายจากข้อมูลเก่า (เฉพาะ 9 หลัก)
        orders.push({
          id: String(r[0]),
          timestamp: String(ts),
          name: String(r[2]),
          phone: phone,
          items: String(r[4]),
          total: Number(r[5]) || 0,
          address: String(r[6] === null ? '' : r[6])
        });
      }
      result = orders;
    }
    else if (action === 'deleteOrder') {
      requireAdmin_(params);
      const id = String(params.id || '');
      if (!id) throw new Error('ไม่พบรหัสรายการ');
      withLock_(function () {
        const sheet = ss.getSheetByName('Orders');
        const data = sheet.getDataRange().getValues();
        for (let i = data.length - 1; i >= 1; i--) {
          if (String(data[i][0]) === id) {
            sheet.deleteRow(i + 1);
            return;
          }
        }
        throw new Error('ไม่พบรายการที่ต้องการลบ (อาจถูกลบไปแล้ว)');
      });
    }
    else if (action === 'uploadImage') {
      requireAdmin_(params);
      const type = String(params.type || '');
      if (type !== 'logo' && !getProducts_(ss).some(function (x) { return x.id === type; })) {
        throw new Error('ไม่พบสินค้าที่ต้องการเปลี่ยนรูป');
      }

      const b64 = String(params.base64 || '');
      if (b64.length > MAX_IMAGE_CHARS) throw new Error('ไฟล์รูปใหญ่เกินไป');
      const comma = b64.indexOf(',');
      const head = comma > 0 ? b64.substring(0, comma) : '';
      const m = head.match(/^data:image\/(jpeg|png|webp);base64$/);
      if (!m) throw new Error('รองรับเฉพาะไฟล์ JPG, PNG, WEBP');

      const ext = m[1] === 'jpeg' ? 'jpg' : m[1];
      const bytes = Utilities.base64Decode(b64.substring(comma + 1));
      const blob = Utilities.newBlob(bytes, 'image/' + m[1], type + '_' + Date.now() + '.' + ext);

      const file = DriveApp.getFolderById(FOLDER_ID).createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      const imageUrl = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000';

      let oldFileId = '';
      withLock_(function () {
        if (type === 'logo') {
          oldFileId = settings.FILE_LOGO_URL || '';
          updateSetting_(ss, 'LOGO_URL', imageUrl);
          updateSetting_(ss, 'FILE_LOGO_URL', file.getId());
        } else {
          const cur = getProducts_(ss).filter(function (x) { return x.id === type; })[0];
          if (!cur) {
            file.setTrashed(true);
            throw new Error('ไม่พบสินค้า (อาจถูกลบไปแล้ว)');
          }
          oldFileId = cur.fileId;
          ss.getSheetByName('Products').getRange(cur.row, 8, 1, 2).setValues([[imageUrl, file.getId()]]);
        }
      });
      if (oldFileId) {
        try { DriveApp.getFileById(oldFileId).setTrashed(true); } catch (e) { /* ไม่มีไฟล์เก่าแล้ว */ }
      }
      result = { url: imageUrl };
    }
    else {
      throw new Error('ไม่รู้จักคำสั่ง');
    }

    return JSON.stringify({ success: true, data: result });

  } catch (err) {
    return JSON.stringify({ success: false, message: err.message });
  }
}

// รับคำสั่งจากภายนอก (กรณีโฮสต์หน้าเว็บที่อื่น)
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('No POST data received');
    }
    const params = JSON.parse(e.postData.contents);
    const responseStr = processApiAction(params.action, params);
    return ContentService.createTextOutput(responseStr).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
