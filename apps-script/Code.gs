const SHEET_ORDERS = 'Orders';
const SHEET_MEMBERS = 'Members';
const SHEET_PRODUCTS = 'Products';

const DEFAULT_PRODUCTS = [
  ['Original Cookie', 20, 'Classic chocolate chip', true],
  ["S'more Cookie", 25, 'Chocolate & marshmallow', true],
  ['Nutella Cookie', 25, 'Chocolate hazelnut', true],
  ['Matcha Cookie', 25, 'Matcha & white chocolate', true]
];

const SHIPPING_PICKUP = 0;
const SHIPPING_PROVINCE = 40;
const POINTS_PER_BAHT = 20;
const REWARD_POINTS = 15;
const MIN_ADVANCE_DAYS = 3;

// Run setupStore() once to create/reuse the database and slip folder.
function setupStore() {
  const props = PropertiesService.getScriptProperties();
  // Reuse the previous SPUTIP_DB_ID property from the first backend package when present.
  let sheetId = props.getProperty('SPUTIP_SHEET_ID') || props.getProperty('SPUTIP_DB_ID');
  let ss = sheetId ? SpreadsheetApp.openById(sheetId) : SpreadsheetApp.create('SPUTIP Store Database');
  props.setProperty('SPUTIP_SHEET_ID', ss.getId());

  let folderId = props.getProperty('SPUTIP_SLIP_FOLDER_ID');
  let folder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.createFolder('SPUTIP Order Slips');
  props.setProperty('SPUTIP_SLIP_FOLDER_ID', folder.getId());

  ensureSheet_(ss, SHEET_ORDERS, [
    'Order ID','Created At','Customer Name','Phone','Instagram','Items JSON',
    'Area','Pickup','Address','Desired Date','Note','Payment','Subtotal',
    'Shipping','Total','Slip URL','Status','Member ID','Points Awarded','Points Credited'
  ], {'Created At':'Created','Customer Name':'Name','Desired Date':'Receive Date'});
  ensureSheet_(ss, SHEET_MEMBERS, [
    'Member ID','Name','Instagram','Phone','Lifetime Spend','Points',
    'Redeemed','Created At','Updated At','Point Remainder'
  ], {'Created At':'Created'});
  const productSheet = ensureSheet_(ss, SHEET_PRODUCTS, ['Name','Price','Description','Active']);
  seedProductPrices_(productSheet);

  return {
    spreadsheetUrl: ss.getUrl(),
    slipFolderUrl: folder.getUrl(),
    message: 'ตั้งค่าฐานข้อมูลเรียบร้อย'
  };
}

// Change the placeholder, run this once, then remove the password literal from this function.
function setAdminPassword() {
  const password = 'CHANGE_THIS_TO_YOUR_PRIVATE_PASSWORD_10CHARS';
  if (!password || password.length < 10 || password.indexOf('CHANGE_THIS') === 0) {
    throw new Error('กรุณาแก้รหัสตัวอย่างเป็นรหัสส่วนตัวอย่างน้อย 10 ตัวอักษรก่อนรัน');
  }
  PropertiesService.getScriptProperties().setProperty('SPUTIP_ADMIN_PASSWORD', password);
  return 'บันทึกรหัสผ่านผู้ดูแลใน Script Properties แล้ว';
}

function ensureSheet_(ss, name, headers, aliases) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    return sh;
  }
  aliases = aliases || {};
  const values = sh.getDataRange().getValues();
  const oldHeaders = values[0].map(v => String(v || ''));
  const exact = headers.length === oldHeaders.length && headers.every((h,i) => h === oldHeaders[i]);
  if (exact) return sh;

  // Re-map older SPUTIP sheet layouts by header name instead of shifting or losing saved order data.
  const rows = values.slice(1).map(oldRow => {
    return headers.map(header => {
      let idx = oldHeaders.indexOf(header);
      if (idx < 0 && aliases[header]) idx = oldHeaders.indexOf(aliases[header]);
      if (idx >= 0) return oldRow[idx];
      if (header === 'Shipping') return oldRow[oldHeaders.indexOf('Area')] === 'ต่างจังหวัด' ? SHIPPING_PROVINCE : SHIPPING_PICKUP;
      if (header === 'Total') {
        const totalIdx = oldHeaders.indexOf('Total');
        if (totalIdx >= 0) return oldRow[totalIdx];
        const subtotalIdx = oldHeaders.indexOf('Subtotal');
        return subtotalIdx >= 0 ? (Number(oldRow[subtotalIdx]) || 0) + (oldRow[oldHeaders.indexOf('Area')] === 'ต่างจังหวัด' ? SHIPPING_PROVINCE : 0) : 0;
      }
      if (header === 'Updated At') return oldRow[oldHeaders.indexOf('Created')] || oldRow[oldHeaders.indexOf('Created At')] || new Date();
      if (header === 'Points Credited') {
        const statusIndex = oldHeaders.indexOf('Status');
        return statusIndex >= 0 && String(oldRow[statusIndex]) === 'สำเร็จ / รับสินค้าแล้ว';
      }
      if (header === 'Point Remainder') {
        const spendIndex = oldHeaders.indexOf('Lifetime Spend');
        return spendIndex >= 0 ? (Number(oldRow[spendIndex]) || 0) % POINTS_PER_BAHT : 0;
      }
      return '';
    });
  });
  sh.clearContents();
  sh.getRange(1,1,1,headers.length).setValues([headers]);
  if (rows.length) sh.getRange(2,1,rows.length,headers.length).setValues(rows);
  return sh;
}

function seedProductPrices_(sh) {
  const values = sh.getDataRange().getValues();
  const byName = {};
  for (let i = 1; i < values.length; i++) byName[String(values[i][0])] = i + 1;
  DEFAULT_PRODUCTS.forEach(product => {
    const row = byName[product[0]];
    if (!row) sh.appendRow(product);
    else {
      const currentPrice = Number(sh.getRange(row,2).getValue()) || 0;
      if (currentPrice <= 0) sh.getRange(row,2).setValue(product[1]);
      if (!sh.getRange(row,3).getValue()) sh.getRange(row,3).setValue(product[2]);
      if (sh.getRange(row,4).getValue() === '') sh.getRange(row,4).setValue(true);
    }
  });
}

function getDb_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPUTIP_SHEET_ID');
  if (!id) throw new Error('ยังไม่ได้ตั้งค่าฐานข้อมูล กรุณารัน setupStore()');
  return SpreadsheetApp.openById(id);
}

function output_(data) {
  return ContentService.createTextOutput(JSON.stringify({ok:true, data:data}))
    .setMimeType(ContentService.MimeType.JSON);
}
function errorOutput_(error) {
  return ContentService.createTextOutput(JSON.stringify({ok:false, error:error && error.message ? error.message : String(error)}))
    .setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return output_({service:'SPUTIP API', status:'online'});
}
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    let result;
    switch (String(body.action || '')) {
      case 'getProducts': result = apiGetProducts(); break;
      case 'createOrder': result = apiCreateOrder(body); break;
      case 'lookupMember': result = apiLookupMember(body.instagram, body.phone); break;
      case 'trackOrder': result = apiTrackOrder(body.id, body.phone); break;
      case 'adminLogin': result = {token:apiAdminLogin(body.password)}; break;
      case 'adminData': result = apiAdminData(body.token); break;
      case 'adminUpdateStatus': result = apiAdminUpdateStatus(body.token, body.id, body.status); break;
      case 'adminSaveProducts': result = apiAdminSaveProducts(body.token, body.products); break;
      case 'adminRedeem': result = apiAdminRedeem(body.token, body.instagram, body.phone); break;
      default: throw new Error('ไม่พบคำสั่ง API');
    }
    return output_(result);
  } catch (err) {
    return errorOutput_(err);
  }
}

function allProducts_() {
  const sh = getDb_().getSheetByName(SHEET_PRODUCTS);
  return sh.getDataRange().getValues().slice(1).filter(r => r[0])
    .map(r => ({name:String(r[0]),price:Number(r[1])||0,description:String(r[2]||''),active:String(r[3]).toLowerCase()!=='false'}));
}
function apiGetProducts() {
  return allProducts_().filter(p => p.active);
}
function normalizePhone_(phone) {
  return String(phone || '').replace(/\D/g,'');
}
function memberKey_(instagram, phone) {
  return String(instagram || '').trim().toLowerCase() + '|' + normalizePhone_(phone);
}
function findMemberRow_(sheet, instagram, phone) {
  const values = sheet.getDataRange().getValues();
  for (let i=1; i<values.length; i++) {
    if (memberKey_(values[i][2], values[i][3]) === memberKey_(instagram, phone)) return i+1;
  }
  return 0;
}
function createMemberIfNeeded_(name, instagram, phone) {
  const sh = getDb_().getSheetByName(SHEET_MEMBERS);
  let row = findMemberRow_(sh, instagram, phone);
  if (!row) {
    const id = 'SP-' + Utilities.getUuid().slice(0,8).toUpperCase();
    sh.appendRow([id,name,instagram,phone,0,0,0,new Date(),new Date(),0]);
    row = sh.getLastRow();
  } else {
    sh.getRange(row,2).setValue(name);
    sh.getRange(row,9).setValue(new Date());
  }
  const v = sh.getRange(row,1,1,10).getValues()[0];
  return {row:row,id:v[0],name:v[1],instagram:v[2],phone:v[3],spend:Number(v[4])||0,points:Number(v[5])||0,remainder:Number(v[9])||0};
}

function apiCreateOrder(data) {
  if (!data || !data.name || !data.phone || !data.instagram) throw new Error('กรุณากรอกชื่อ เบอร์โทรศัพท์ และ Instagram ให้ครบ');
  const desired = String(data.desiredDate || '');
  const date = new Date(desired + 'T00:00:00');
  const minimum = new Date(); minimum.setHours(0,0,0,0); minimum.setDate(minimum.getDate()+MIN_ADVANCE_DAYS);
  if (isNaN(date.getTime()) || date < minimum) throw new Error('ต้องสั่งล่วงหน้าอย่างน้อย 3 วัน');
  if (!Array.isArray(data.items) || !data.items.length) throw new Error('กรุณาเลือกสินค้า');

  const catalog = apiGetProducts();
  let subtotal = 0;
  const items = data.items.map(item => {
    const product = catalog.find(p => p.name === String(item.name));
    const quantity = Math.floor(Number(item.qty) || 0);
    if (!product || Number(product.price) <= 0) throw new Error('ไม่พบสินค้า หรือยังไม่ได้ตั้งราคา: ' + item.name);
    if (quantity < 1 || quantity > 99) throw new Error('จำนวนสินค้าต้องอยู่ระหว่าง 1–99 ชิ้น');
    subtotal += Number(product.price) * quantity;
    return {name:product.name, qty:quantity, price:Number(product.price)};
  });

  const area = String(data.area || '');
  if (!['สุพรรณบุรี','ต่างจังหวัด'].includes(area)) throw new Error('กรุณาเลือกพื้นที่รับสินค้า');
  if (area === 'สุพรรณบุรี' && !String(data.pickup || '').trim()) throw new Error('กรุณาเลือกจุดรับสินค้า');
  if (area === 'ต่างจังหวัด' && !String(data.address || '').trim()) throw new Error('กรุณากรอกที่อยู่จัดส่ง');

  const payment = String(data.payment || '');
  if (!['โอนธนาคาร','TrueMoney Wallet','เงินสด'].includes(payment)) throw new Error('กรุณาเลือกช่องทางชำระเงิน');
  if (payment === 'เงินสด' && area !== 'สุพรรณบุรี') throw new Error('เงินสดใช้ได้เฉพาะการรับสินค้าเอง');
  const shipping = area === 'ต่างจังหวัด' ? SHIPPING_PROVINCE : SHIPPING_PICKUP;
  const total = subtotal + shipping;

  let slipUrl = '';
  if (payment !== 'เงินสด') {
    if (!data.slipData) throw new Error('กรุณาแนบสลิปการชำระเงิน');
    const match = String(data.slipData).match(/^data:image\/(png|jpeg|webp);base64,(.+)$/);
    if (!match) throw new Error('ไฟล์สลิปต้องเป็น PNG, JPG หรือ WEBP');
    const bytes = Utilities.base64Decode(match[2]);
    if (bytes.length > 5*1024*1024) throw new Error('ไฟล์สลิปต้องมีขนาดไม่เกิน 5 MB');
    const folderId = PropertiesService.getScriptProperties().getProperty('SPUTIP_SLIP_FOLDER_ID');
    if (!folderId) throw new Error('ไม่พบโฟลเดอร์เก็บสลิป กรุณารัน setupStore() ใหม่');
    const extension = match[1] === 'jpeg' ? 'jpg' : match[1];
    const blob = Utilities.newBlob(bytes, 'image/'+match[1], 'SPUTIP-slip-'+Date.now()+'.'+extension);
    const file = DriveApp.getFolderById(folderId).createFile(blob);
    slipUrl = file.getUrl();
  }

  const member = createMemberIfNeeded_(String(data.name).trim(), String(data.instagram).trim(), String(data.phone).trim());
  const id = 'ST' + Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
  getDb_().getSheetByName(SHEET_ORDERS).appendRow([
    id,new Date(),String(data.name).trim(),String(data.phone).trim(),String(data.instagram).trim(),
    JSON.stringify(items),area,String(data.pickup||''),String(data.address||''),desired,
    String(data.note||''),payment,subtotal,shipping,total,slipUrl,'รอตรวจสอบ',member.id,0,false
  ]);
  return {id:id,total:total,subtotal:subtotal,shipping:shipping,memberId:member.id,status:'รอตรวจสอบ'};
}

function apiLookupMember(instagram, phone) {
  const sh = getDb_().getSheetByName(SHEET_MEMBERS);
  const row = findMemberRow_(sh, instagram, phone);
  if (!row) throw new Error('ไม่พบสมาชิก กรุณาตรวจสอบ Instagram และเบอร์โทรศัพท์');
  const v = sh.getRange(row,1,1,10).getValues()[0];
  const points = Number(v[5]) || 0;
  return {id:v[0],name:v[1],instagram:v[2],spend:Number(v[4])||0,points:points,needed:Math.max(0,REWARD_POINTS-points),canRedeem:points>=REWARD_POINTS};
}

function apiTrackOrder(id, phone) {
  const values = getDb_().getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  for (let i=1; i<values.length; i++) {
    if (String(values[i][0]) === String(id).trim() && normalizePhone_(values[i][3]) === normalizePhone_(phone)) {
      return {id:values[i][0],status:values[i][16],date:values[i][9],total:Number(values[i][14])||0,payment:values[i][11]};
    }
  }
  throw new Error('ไม่พบคำสั่งซื้อ กรุณาตรวจสอบเลขออเดอร์และเบอร์โทรศัพท์');
}

function apiAdminLogin(password) {
  const saved = PropertiesService.getScriptProperties().getProperty('SPUTIP_ADMIN_PASSWORD');
  if (!saved) throw new Error('ยังไม่ได้ตั้งรหัสผ่านผู้ดูแล กรุณาตั้งค่า SPUTIP_ADMIN_PASSWORD ใน Script Properties');
  if (String(password) !== saved) throw new Error('รหัสผ่านไม่ถูกต้อง');
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('sputip_admin_'+token,'1',21600);
  return token;
}
function requireAdmin_(token) {
  if (!token || CacheService.getScriptCache().get('sputip_admin_'+token) !== '1') {
    throw new Error('เซสชันผู้ดูแลหมดอายุ กรุณาเข้าสู่ระบบใหม่');
  }
}
function apiAdminData(token) {
  requireAdmin_(token);
  const db = getDb_();
  const orderValues = db.getSheetByName(SHEET_ORDERS).getDataRange().getValues().slice(1).reverse();
  const orders = orderValues.map(r => ({
    id:r[0],createdAt:r[1],name:r[2],phone:r[3],instagram:r[4],
    items:JSON.parse(r[5] || '[]'),area:r[6],pickup:r[7],address:r[8],
    date:r[9],note:r[10],payment:r[11],subtotal:Number(r[12])||0,
    shipping:Number(r[13])||0,total:Number(r[14])||0,slipUrl:r[15],
    status:r[16],memberId:r[17],pointsAwarded:Number(r[18])||0,pointsCredited:r[19]===true
  }));
  const memberValues = db.getSheetByName(SHEET_MEMBERS).getDataRange().getValues().slice(1);
  const members = memberValues.map(r => ({
    id:r[0],name:r[1],instagram:r[2],phone:r[3],spend:Number(r[4])||0,
    points:Number(r[5])||0,redeemed:Number(r[6])||0
  }));
  return {orders:orders,members:members,products:allProducts_()};
}

function apiAdminUpdateStatus(token, orderId, status) {
  requireAdmin_(token);
  const allowed = ['รอตรวจสอบ','ยืนยันแล้ว','กำลังทำ','พร้อมรับ/จัดส่ง','สำเร็จ / รับสินค้าแล้ว','ยกเลิก'];
  if (!allowed.includes(status)) throw new Error('สถานะไม่ถูกต้อง');
  const sh = getDb_().getSheetByName(SHEET_ORDERS);
  const values = sh.getDataRange().getValues();
  for (let i=1; i<values.length; i++) {
    if (String(values[i][0]) !== String(orderId)) continue;
    const row = i+1;
    sh.getRange(row,17).setValue(status);
    const alreadyCredited = values[i][19] === true || String(values[i][19]).toLowerCase() === 'true';
    const oldStatus = String(values[i][16] || '');
    if (status === 'สำเร็จ / รับสินค้าแล้ว' && oldStatus !== status && oldStatus !== 'ยกเลิก' && !alreadyCredited) {
      const memberSh = getDb_().getSheetByName(SHEET_MEMBERS);
      const memberRow = findMemberRow_(memberSh, values[i][4], values[i][3]);
      if (memberRow) {
        const m = memberSh.getRange(memberRow,1,1,10).getValues()[0];
        const oldSpend = Number(m[4]) || 0;
        const oldPoints = Number(m[5]) || 0;
        const remainder = Number(m[9]) || 0;
        const eligible = remainder + (Number(values[i][12]) || 0);
        const gained = Math.floor(eligible / POINTS_PER_BAHT);
        const newRemainder = eligible % POINTS_PER_BAHT;
        memberSh.getRange(memberRow,5).setValue(oldSpend + (Number(values[i][12]) || 0));
        memberSh.getRange(memberRow,6).setValue(oldPoints + gained);
        memberSh.getRange(memberRow,9).setValue(new Date());
        memberSh.getRange(memberRow,10).setValue(newRemainder);
        sh.getRange(row,19).setValue(gained);
      }
      sh.getRange(row,20).setValue(true);
    }
    return {ok:true,pointsCredited:status === 'สำเร็จ / รับสินค้าแล้ว'};
  }
  throw new Error('ไม่พบออเดอร์');
}

function apiAdminSaveProducts(token, products) {
  requireAdmin_(token);
  if (!Array.isArray(products) || !products.length) throw new Error('ข้อมูลสินค้าไม่ถูกต้อง');
  const sh = getDb_().getSheetByName(SHEET_PRODUCTS);
  sh.clearContents();
  sh.appendRow(['Name','Price','Description','Active']);
  products.forEach(p => {
    const name = String(p.name || '').trim();
    if (!name) return;
    const price = Math.max(0, Math.floor(Number(p.price) || 0));
    sh.appendRow([name,price,String(p.description||''),p.active !== false]);
  });
  return {ok:true};
}

function apiAdminRedeem(token, instagram, phone) {
  requireAdmin_(token);
  const sh = getDb_().getSheetByName(SHEET_MEMBERS);
  const row = findMemberRow_(sh, instagram, phone);
  if (!row) throw new Error('ไม่พบสมาชิก');
  const points = Number(sh.getRange(row,6).getValue()) || 0;
  if (points < REWARD_POINTS) throw new Error('แต้มไม่เพียงพอ ต้องมีอย่างน้อย 15 แต้ม');
  sh.getRange(row,6).setValue(points-REWARD_POINTS);
  sh.getRange(row,7).setValue((Number(sh.getRange(row,7).getValue())||0)+1);
  sh.getRange(row,9).setValue(new Date());
  return {points:points-REWARD_POINTS};
}
