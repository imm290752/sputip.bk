const SHEET_ORDERS = 'Orders';
const SHEET_MEMBERS = 'Members';
const SHEET_PRODUCTS = 'Products';

const DEFAULT_PRODUCTS = [
  ['Original Cookie',20,'Classic chocolate chip',true],
  ["S'more Cookie",25,'Chocolate & marshmallow',true],
  ['Nutella Cookie',25,'Chocolate hazelnut',true],
  ['Matcha Cookie',25,'Matcha & white chocolate',true]
];
const SHIPPING_PICKUP = 0;
const SHIPPING_PROVINCE = 40;
const POINTS_PER_BAHT = 20;
const REWARD_POINTS = 15;
const MIN_ADVANCE_DAYS = 3;

const ORDER_HEADERS = [
  'Order ID','Created At','Customer Name','Phone','Instagram','Items JSON',
  'Area','Pickup','Address','Desired Date','Note','Payment','Subtotal',
  'Shipping','Total','Slip URL','Status','Member ID','Points Awarded','Points Credited',
  'Contact Type','Contact Value'
];
const MEMBER_HEADERS = [
  'Member ID','Name','Instagram','Phone','Lifetime Spend','Points',
  'Redeemed','Created At','Updated At','Point Remainder','Contact Type','Contact Value'
];
const PRODUCT_HEADERS = ['Name','Price','Description','Active'];

/** Run once after replacing Code.gs. Existing sheets and rows are migrated by header name. */
function setupStore() {
  const props = PropertiesService.getScriptProperties();
  const existingId = props.getProperty('SPUTIP_SHEET_ID') || props.getProperty('SPUTIP_DB_ID');
  const ss = existingId ? SpreadsheetApp.openById(existingId) : SpreadsheetApp.create('SPUTIP Store Database');
  props.setProperty('SPUTIP_SHEET_ID',ss.getId());

  let folderId = props.getProperty('SPUTIP_SLIP_FOLDER_ID');
  let folder;
  try { folder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.createFolder('SPUTIP Order Slips'); }
  catch (e) { folder = DriveApp.createFolder('SPUTIP Order Slips'); }
  props.setProperty('SPUTIP_SLIP_FOLDER_ID',folder.getId());

  ensureSheet_(ss,SHEET_ORDERS,ORDER_HEADERS);
  ensureSheet_(ss,SHEET_MEMBERS,MEMBER_HEADERS);
  const productSheet = ensureSheet_(ss,SHEET_PRODUCTS,PRODUCT_HEADERS);
  seedProductPrices_(productSheet);
  return {spreadsheetUrl:ss.getUrl(),slipFolderUrl:folder.getUrl(),message:'SPUTIP database is ready.'};
}

/** Replace the placeholder with a private password (10+ chars), run once, then remove the literal. */
function setAdminPassword() {
  const password = 'CHANGE_THIS_TO_YOUR_PRIVATE_PASSWORD_10CHARS';
  if (!password || password.length < 10 || password.indexOf('CHANGE_THIS') === 0) {
    throw new Error('กรุณาแก้รหัสตัวอย่างเป็นรหัสส่วนตัวอย่างน้อย 10 ตัวอักษรก่อนรัน');
  }
  PropertiesService.getScriptProperties().setProperty('SPUTIP_ADMIN_PASSWORD',password);
  return 'บันทึกรหัสผ่านผู้ดูแลใน Script Properties แล้ว';
}

function ensureSheet_(ss,name,headers) {
  let sheet=ss.getSheetByName(name);
  if(!sheet)sheet=ss.insertSheet(name);
  if(sheet.getLastRow()===0){sheet.getRange(1,1,1,headers.length).setValues([headers]);return sheet;}
  const all=sheet.getDataRange().getValues();
  const oldHeaders=all[0].map(v=>String(v||''));
  const rows=all.slice(1).map(oldRow=>headers.map(header=>{
    const index=oldHeaders.indexOf(header);
    if(index>=0)return oldRow[index];
    if(header==='Shipping')return String(oldRow[oldHeaders.indexOf('Area')]||'')==='ต่างจังหวัด'?SHIPPING_PROVINCE:SHIPPING_PICKUP;
    if(header==='Total'){
      const subtotalIndex=oldHeaders.indexOf('Subtotal');
      const areaIndex=oldHeaders.indexOf('Area');
      return subtotalIndex>=0?(Number(oldRow[subtotalIndex])||0)+(areaIndex>=0&&String(oldRow[areaIndex])==='ต่างจังหวัด'?SHIPPING_PROVINCE:0):0;
    }
    if(header==='Points Credited'){
      const statusIndex=oldHeaders.indexOf('Status');
      return statusIndex>=0&&String(oldRow[statusIndex])==='สำเร็จ / รับสินค้าแล้ว';
    }
    if(header==='Point Remainder'){
      const spendIndex=oldHeaders.indexOf('Lifetime Spend');
      return spendIndex>=0?(Number(oldRow[spendIndex])||0)%POINTS_PER_BAHT:0;
    }
    if(header==='Updated At'){
      const createdIndex=oldHeaders.indexOf('Created At')>=0?oldHeaders.indexOf('Created At'):oldHeaders.indexOf('Created');
      return createdIndex>=0?oldRow[createdIndex]:new Date();
    }
    return '';
  }));
  const hasSameHeaders=headers.length===oldHeaders.length&&headers.every((h,i)=>h===oldHeaders[i]);
  if(hasSameHeaders)return sheet;
  sheet.clearContents();
  sheet.getRange(1,1,1,headers.length).setValues([headers]);
  if(rows.length)sheet.getRange(2,1,rows.length,headers.length).setValues(rows);
  return sheet;
}

function seedProductPrices_(sheet) {
  const values=sheet.getDataRange().getValues();
  const rows={};
  for(let i=1;i<values.length;i++)if(values[i][0])rows[String(values[i][0])]=i+1;
  DEFAULT_PRODUCTS.forEach(product=>{
    const row=rows[product[0]];
    if(!row)sheet.appendRow(product);
    else{
      // These are the shop's confirmed prices, so migrate older prices to the agreed values.
      sheet.getRange(row,2).setValue(product[1]);
      if(!sheet.getRange(row,3).getValue())sheet.getRange(row,3).setValue(product[2]);
      if(sheet.getRange(row,4).getValue()==='')sheet.getRange(row,4).setValue(true);
    }
  });
}

function getDb_(){
  const id=PropertiesService.getScriptProperties().getProperty('SPUTIP_SHEET_ID');
  if(!id)throw new Error('ยังไม่ได้ตั้งค่าฐานข้อมูล กรุณารัน setupStore()');
  return SpreadsheetApp.openById(id);
}
function output_(data){return ContentService.createTextOutput(JSON.stringify({ok:true,data:data})).setMimeType(ContentService.MimeType.JSON);}
function errorOutput_(error){return ContentService.createTextOutput(JSON.stringify({ok:false,error:error&&error.message?error.message:String(error)})).setMimeType(ContentService.MimeType.JSON);}
function doGet(){return output_({service:'SPUTIP API',status:'online'});}
function doPost(e){
  try{
    const body=JSON.parse((e&&e.postData&&e.postData.contents)||'{}');
    let result;
    switch(String(body.action||'')){
      case 'getProducts': result=apiGetProducts(); break;
      case 'createOrder': result=apiCreateOrder(body); break;
      case 'lookupMember': result=apiLookupMember(body.contactType,body.contactValue); break;
      case 'trackOrder': result=apiTrackOrder(body.id,body.contactType,body.contactValue); break;
      case 'adminLogin': result={token:apiAdminLogin(body.password)}; break;
      case 'adminData': result=apiAdminData(body.token); break;
      case 'adminUpdateStatus': result=apiAdminUpdateStatus(body.token,body.id,body.status); break;
      case 'adminSaveProducts': result=apiAdminSaveProducts(body.token,body.products); break;
      case 'adminRedeem': result=apiAdminRedeem(body.token,body.contactType,body.contactValue); break;
      default: throw new Error('ไม่พบคำสั่ง API');
    }
    return output_(result);
  }catch(error){return errorOutput_(error);}
}

function allProducts_(){
  const sheet=getDb_().getSheetByName(SHEET_PRODUCTS);
  return sheet.getDataRange().getValues().slice(1).filter(row=>row[0]).map(row=>({
    name:String(row[0]),price:Number(row[1])||0,description:String(row[2]||''),active:String(row[3]).toLowerCase()!=='false'
  }));
}
function apiGetProducts(){return allProducts_().filter(p=>p.active);}
function normalizeContactType_(type){
  const value=String(type||'').trim().toLowerCase();
  if(['ig','instagram'].includes(value))return 'instagram';
  if(['line','line id','lineid'].includes(value))return 'line';
  if(['phone','telephone','mobile'].includes(value))return 'phone';
  throw new Error('กรุณาเลือกประเภทข้อมูลติดต่อ');
}
function normalizeContactValue_(type,value){
  let result=String(value||'').trim();
  if(type==='phone'){
    result=result.replace(/\D/g,'');
    if(result.length<9||result.length>15)throw new Error('กรุณาตรวจสอบเบอร์โทรศัพท์');
  }else{
    result=result.replace(/^@+/,'').toLowerCase();
    if(!result||result.length>100)throw new Error('กรุณากรอกข้อมูลติดต่อให้ถูกต้อง');
  }
  return result;
}
function contactKey_(type,value){
  const normalizedType=normalizeContactType_(type);
  return normalizedType+'|'+normalizeContactValue_(normalizedType,value);
}
function findMemberRow_(sheet,type,value){
  const key=contactKey_(type,value),values=sheet.getDataRange().getValues();
  const headers=values[0].map(v=>String(v||''));
  const typeIndex=headers.indexOf('Contact Type'),valueIndex=headers.indexOf('Contact Value');
  for(let i=1;i<values.length;i++){
    const row=values[i];
    if(typeIndex>=0&&valueIndex>=0&&row[typeIndex]&&row[valueIndex]){
      try{if(contactKey_(row[typeIndex],row[valueIndex])===key)return i+1;}catch(ignore){}
    }
    // Backward compatibility: older members used a paired Instagram + phone key.
    if(normalizeContactType_(type)==='instagram'&&row[2]){
      try{if(contactKey_('instagram',row[2])===key)return i+1;}catch(ignore){}
    }
    if(normalizeContactType_(type)==='phone'&&row[3]){
      try{if(contactKey_('phone',row[3])===key)return i+1;}catch(ignore){}
    }
  }
  return 0;
}
function createMemberIfNeeded_(name,contactType,contactValue){
  const sheet=getDb_().getSheetByName(SHEET_MEMBERS);
  const type=normalizeContactType_(contactType),normalized=normalizeContactValue_(type,contactValue);
  let row=findMemberRow_(sheet,type,contactValue);
  const legacyInstagram=type==='instagram'?String(contactValue).trim().replace(/^@+/,''):'';
  const legacyPhone=type==='phone'?String(contactValue).trim():'';
  if(!row){
    const id='SP-'+Utilities.getUuid().slice(0,8).toUpperCase();
    sheet.appendRow([id,name,legacyInstagram,legacyPhone,0,0,0,new Date(),new Date(),0,type,String(contactValue).trim()]);
    row=sheet.getLastRow();
  }else{
    sheet.getRange(row,2).setValue(name);
    sheet.getRange(row,9).setValue(new Date());
    sheet.getRange(row,11).setValue(type);
    sheet.getRange(row,12).setValue(String(contactValue).trim());
    if(type==='instagram'&&!sheet.getRange(row,3).getValue())sheet.getRange(row,3).setValue(legacyInstagram);
    if(type==='phone'&&!sheet.getRange(row,4).getValue())sheet.getRange(row,4).setValue(legacyPhone);
  }
  const values=sheet.getRange(row,1,1,MEMBER_HEADERS.length).getValues()[0];
  return {row:row,id:values[0],name:values[1],instagram:values[2],phone:values[3],contactType:values[10],contactValue:values[11],spend:Number(values[4])||0,points:Number(values[5])||0,remainder:Number(values[9])||0};
}

function apiCreateOrder(data){
  if(!data||!String(data.name||data.customerName||'').trim())throw new Error('กรุณากรอกชื่อผู้รับ');
  // Accept the current single-contact form and older clients that sent phone + Instagram.
  let contactType=data.contactType;
  let contactValue=data.contactValue;
  if(!contactType||!String(contactValue||'').trim()){
    if(String(data.phone||'').trim()){
      contactType='phone';
      contactValue=data.phone;
    }else if(String(data.instagram||'').trim()){
      contactType='instagram';
      contactValue=data.instagram;
    }
  }
  contactType=normalizeContactType_(contactType);
  contactValue=String(contactValue||'').trim();
  normalizeContactValue_(contactType,contactValue);
  const desired=String(data.desiredDate||''),desiredDate=new Date(desired+'T00:00:00');
  const today=new Date();today.setHours(0,0,0,0);const minimum=new Date(today);minimum.setDate(minimum.getDate()+MIN_ADVANCE_DAYS);
  if(isNaN(desiredDate.getTime())||desiredDate<minimum)throw new Error('ต้องสั่งล่วงหน้าอย่างน้อย 3 วัน');
  if(!Array.isArray(data.items)||!data.items.length)throw new Error('กรุณาเลือกสินค้า');

  const catalog=apiGetProducts();let subtotal=0;
  const items=data.items.map(item=>{
    const product=catalog.find(p=>p.name===String(item.name));
    const quantity=Math.floor(Number(item.qty)||0);
    if(!product||Number(product.price)<=0)throw new Error('ไม่พบสินค้า หรือยังไม่ได้ตั้งราคา: '+String(item.name||''));
    if(quantity<1||quantity>99)throw new Error('จำนวนสินค้าต้องอยู่ระหว่าง 1–99 ชิ้น');
    subtotal+=Number(product.price)*quantity;
    return {name:product.name,qty:quantity,price:Number(product.price)};
  });
  const area=String(data.area||'');
  if(!['สุพรรณบุรี','ต่างจังหวัด'].includes(area))throw new Error('กรุณาเลือกพื้นที่รับสินค้า');
  if(area==='สุพรรณบุรี'&&!String(data.pickup||'').trim())throw new Error('กรุณาเลือกจุดรับสินค้า');
  if(area==='ต่างจังหวัด'&&!String(data.address||'').trim())throw new Error('กรุณากรอกที่อยู่จัดส่ง');
  const payment=String(data.payment||'');
  if(!['โอนธนาคาร','TrueMoney Wallet','เงินสด'].includes(payment))throw new Error('กรุณาเลือกช่องทางชำระเงิน');
  if(payment==='เงินสด'&&area!=='สุพรรณบุรี')throw new Error('เงินสดใช้ได้เฉพาะการรับสินค้าเอง');
  const shipping=area==='ต่างจังหวัด'?SHIPPING_PROVINCE:SHIPPING_PICKUP,total=subtotal+shipping;

  let slipUrl='';
  if(payment!=='เงินสด'){
    if(!data.slipData)throw new Error('กรุณาแนบสลิปการชำระเงิน');
    const match=String(data.slipData).match(/^data:image\/(png|jpeg|webp);base64,(.+)$/);
    if(!match)throw new Error('ไฟล์สลิปต้องเป็น PNG, JPG หรือ WEBP');
    const bytes=Utilities.base64Decode(match[2]);
    if(bytes.length>5*1024*1024)throw new Error('ไฟล์สลิปต้องมีขนาดไม่เกิน 5 MB');
    const folderId=PropertiesService.getScriptProperties().getProperty('SPUTIP_SLIP_FOLDER_ID');
    if(!folderId)throw new Error('ไม่พบโฟลเดอร์เก็บสลิป กรุณารัน setupStore()');
    const ext=match[1]==='jpeg'?'jpg':match[1];
    const blob=Utilities.newBlob(bytes,'image/'+match[1],'SPUTIP-slip-'+Date.now()+'.'+ext);
    slipUrl=DriveApp.getFolderById(folderId).createFile(blob).getUrl();
  }

  const recipient=String(data.name).trim();
  const member=createMemberIfNeeded_(recipient,contactType,contactValue);
  const orderId='ST'+Utilities.getUuid().replace(/-/g,'').slice(0,8).toUpperCase();
  const legacyPhone=contactType==='phone'?contactValue:'';
  const legacyInstagram=contactType==='instagram'?contactValue.replace(/^@+/,''):'';
  getDb_().getSheetByName(SHEET_ORDERS).appendRow([
    orderId,new Date(),recipient,legacyPhone,legacyInstagram,JSON.stringify(items),area,
    String(data.pickup||''),String(data.address||''),desired,String(data.note||''),payment,
    subtotal,shipping,total,slipUrl,'รอตรวจสอบ',member.id,0,false,contactType,contactValue
  ]);
  return {id:orderId,total:total,subtotal:subtotal,shipping:shipping,memberId:member.id,status:'รอตรวจสอบ'};
}

function apiLookupMember(contactType,contactValue){
  const type=normalizeContactType_(contactType),sheet=getDb_().getSheetByName(SHEET_MEMBERS);
  const row=findMemberRow_(sheet,type,contactValue);
  if(!row)throw new Error('ไม่พบสมาชิก กรุณาตรวจสอบข้อมูลที่ใช้สมัครสมาชิก');
  // Populate new identity columns for legacy members the first time they look up their account.
  sheet.getRange(row,11).setValue(type);sheet.getRange(row,12).setValue(String(contactValue).trim());
  const values=sheet.getRange(row,1,1,MEMBER_HEADERS.length).getValues()[0],points=Number(values[5])||0;
  return {id:values[0],name:values[1],instagram:values[2],phone:values[3],contactType:values[10],contactValue:values[11],spend:Number(values[4])||0,points:points,needed:Math.max(0,REWARD_POINTS-points),canRedeem:points>=REWARD_POINTS};
}
function apiTrackOrder(orderId,contactType,contactValue){
  const type=normalizeContactType_(contactType),key=contactKey_(type,contactValue);
  const sheet=getDb_().getSheetByName(SHEET_ORDERS),values=sheet.getDataRange().getValues(),headers=values[0].map(v=>String(v||''));
  const typeIndex=headers.indexOf('Contact Type'),valueIndex=headers.indexOf('Contact Value');
  for(let i=1;i<values.length;i++){
    const row=values[i];if(String(row[0])!==String(orderId).trim())continue;
    let matches=false;
    const savedType=typeIndex>=0?String(row[typeIndex]||''):'';
    const savedValue=valueIndex>=0?String(row[valueIndex]||''):'';
    if(savedType&&savedValue){try{matches=contactKey_(savedType,savedValue)===key;}catch(ignore){}}
    else if(type==='phone'&&row[3])matches=contactKey_('phone',row[3])===key;
    else if(type==='instagram'&&row[4])matches=contactKey_('instagram',row[4])===key;
    if(!matches)throw new Error('ข้อมูลติดต่อไม่ตรงกับคำสั่งซื้อนี้');
    return {id:row[0],status:row[16],date:row[9],total:Number(row[14])||0,payment:row[11]};
  }
  throw new Error('ไม่พบคำสั่งซื้อ กรุณาตรวจสอบเลขออเดอร์และข้อมูลติดต่อ');
}

function apiAdminLogin(password){
  const saved=PropertiesService.getScriptProperties().getProperty('SPUTIP_ADMIN_PASSWORD');
  if(!saved)throw new Error('ยังไม่ได้ตั้งรหัสผ่านผู้ดูแล');
  if(String(password)!==saved)throw new Error('รหัสผ่านไม่ถูกต้อง');
  const token=Utilities.getUuid();CacheService.getScriptCache().put('sputip_admin_'+token,'1',21600);return token;
}
function requireAdmin_(token){if(!token||CacheService.getScriptCache().get('sputip_admin_'+token)!=='1')throw new Error('เซสชันผู้ดูแลหมดอายุ กรุณาเข้าสู่ระบบใหม่');}
function apiAdminData(token){
  requireAdmin_(token);const db=getDb_();
  const orders=db.getSheetByName(SHEET_ORDERS).getDataRange().getValues().slice(1).reverse().map(row=>({
    id:row[0],createdAt:row[1],name:row[2],phone:row[3],instagram:row[4],items:JSON.parse(row[5]||'[]'),
    area:row[6],pickup:row[7],address:row[8],date:row[9],note:row[10],payment:row[11],
    subtotal:Number(row[12])||0,shipping:Number(row[13])||0,total:Number(row[14])||0,slipUrl:row[15],
    status:row[16],memberId:row[17],pointsAwarded:Number(row[18])||0,pointsCredited:row[19]===true,
    contactType:row[20]||'',contactValue:row[21]||''
  }));
  const members=db.getSheetByName(SHEET_MEMBERS).getDataRange().getValues().slice(1).map(row=>({
    id:row[0],name:row[1],instagram:row[2],phone:row[3],spend:Number(row[4])||0,points:Number(row[5])||0,redeemed:Number(row[6])||0,contactType:row[10]||'',contactValue:row[11]||''
  }));
  return {orders:orders,members:members,products:allProducts_()};
}
function apiAdminUpdateStatus(token,orderId,status){
  requireAdmin_(token);
  const allowed=['รอตรวจสอบ','ยืนยันแล้ว','กำลังทำ','พร้อมรับ/จัดส่ง','สำเร็จ / รับสินค้าแล้ว','ยกเลิก'];
  if(!allowed.includes(status))throw new Error('สถานะไม่ถูกต้อง');
  const sheet=getDb_().getSheetByName(SHEET_ORDERS),values=sheet.getDataRange().getValues(),headers=values[0].map(v=>String(v||''));
  const typeIndex=headers.indexOf('Contact Type'),valueIndex=headers.indexOf('Contact Value');
  for(let i=1;i<values.length;i++){
    const row=values[i];if(String(row[0])!==String(orderId))continue;
    const sheetRow=i+1,oldStatus=String(row[16]||''),credited=String(row[19]).toLowerCase()==='true';
    sheet.getRange(sheetRow,17).setValue(status);
    if(status==='สำเร็จ / รับสินค้าแล้ว'&&oldStatus!=='ยกเลิก'&&!credited){
      let type=typeIndex>=0?String(row[typeIndex]||''):'';
      let value=valueIndex>=0?String(row[valueIndex]||''):'';
      if(!type||!value){if(row[4]){type='instagram';value=row[4];}else if(row[3]){type='phone';value=row[3];}}
      const memberSheet=getDb_().getSheetByName(SHEET_MEMBERS);
      if(type&&value){
        const memberRow=findMemberRow_(memberSheet,type,value);
        if(memberRow){
          const member=memberSheet.getRange(memberRow,1,1,MEMBER_HEADERS.length).getValues()[0];
          const oldSpend=Number(member[4])||0,oldPoints=Number(member[5])||0,remainder=Number(member[9])||0;
          const eligible=remainder+(Number(row[12])||0),gained=Math.floor(eligible/POINTS_PER_BAHT),newRemainder=eligible%POINTS_PER_BAHT;
          memberSheet.getRange(memberRow,5).setValue(oldSpend+(Number(row[12])||0));
          memberSheet.getRange(memberRow,6).setValue(oldPoints+gained);
          memberSheet.getRange(memberRow,9).setValue(new Date());
          memberSheet.getRange(memberRow,10).setValue(newRemainder);
          if(typeIndex>=0&&valueIndex>=0){memberSheet.getRange(memberRow,11).setValue(type);memberSheet.getRange(memberRow,12).setValue(value);}
          sheet.getRange(sheetRow,19).setValue(gained);
        }
      }
      sheet.getRange(sheetRow,20).setValue(true);
    }
    return {ok:true,pointsCredited:status==='สำเร็จ / รับสินค้าแล้ว'};
  }
  throw new Error('ไม่พบออเดอร์');
}
function apiAdminSaveProducts(token,products){
  requireAdmin_(token);
  if(!Array.isArray(products)||!products.length)throw new Error('ข้อมูลสินค้าไม่ถูกต้อง');
  const sheet=getDb_().getSheetByName(SHEET_PRODUCTS);sheet.clearContents();sheet.appendRow(PRODUCT_HEADERS);
  products.forEach(product=>{
    const name=String(product.name||'').trim();if(!name)return;
    const price=Math.max(0,Math.floor(Number(product.price)||0));
    sheet.appendRow([name,price,String(product.description||''),product.active!==false]);
  });
  return {ok:true};
}
function apiAdminRedeem(token,contactType,contactValue){
  requireAdmin_(token);
  const type=normalizeContactType_(contactType),sheet=getDb_().getSheetByName(SHEET_MEMBERS),row=findMemberRow_(sheet,type,contactValue);
  if(!row)throw new Error('ไม่พบสมาชิก');
  const points=Number(sheet.getRange(row,6).getValue())||0;
  if(points<REWARD_POINTS)throw new Error('แต้มไม่เพียงพอ ต้องมีอย่างน้อย 15 แต้ม');
  sheet.getRange(row,6).setValue(points-REWARD_POINTS);
  sheet.getRange(row,7).setValue((Number(sheet.getRange(row,7).getValue())||0)+1);
  sheet.getRange(row,9).setValue(new Date());
  return {points:points-REWARD_POINTS};
}
