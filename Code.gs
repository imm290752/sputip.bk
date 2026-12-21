const SHEET_ORDERS = 'Orders';
const SHEET_MEMBERS = 'Members';
const SHEET_PRODUCTS = 'Products';
const SHEET_PRODUCTION = 'Production';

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
const ORDER_NOTIFICATION_EMAIL = 'pakwan.riew@gmail.com';

const ORDER_HEADERS = [
  'Order ID','Created At','Customer Name','Phone','Instagram','Items JSON',
  'Area','Pickup','Address','Desired Date','Note','Payment','Subtotal',
  'Shipping','Total','Slip URL','Status','Member ID','Points Awarded','Points Credited',
  'Contact Type','Contact Value','Customer Email','Tier Consent','Seller Message','Order Type','Redeem Qty','Request Key','Points Debited','Points Refunded','Contact Key',
  'Confirmed','Confirmation Email Sent At','Delivery Complete','Carrier','Tracking Number','Dispatch Date','Tracking Link','Production Synced At','Last Status Email Key'
];
const MEMBER_HEADERS = [
  'Member ID','Name','Instagram','Phone','Lifetime Spend','Points',
  'Redeemed','Created At','Updated At','Point Remainder','Contact Type','Contact Value','Lifetime Points','Tier Consent','Email','Contact Key'
];
const PRODUCT_HEADERS = ['Name','Price','Description','Active'];
const PRODUCTION_HEADERS = ['Delivery Date','Order ID','Customer Name','Contact','Area','Pickup / Delivery','Flavor','Quantity','Production Done','Updated At'];
const SHOP_PENDING_STATUS = 'รอตรวจสอบ';
const SHOP_CONFIRMED_STATUS = 'ยืนยันแล้ว';
const SHOP_PREPARING_STATUS = 'กำลังจัดเตรียมสินค้า';
const SHOP_READY_STATUS = 'จัดเตรียมของสำเร็จ รอจัดส่ง';
const SHOP_SHIPPED_STATUS = 'จัดส่งสำเร็จแล้ว';
const SHOP_PICKED_UP_STATUS = 'รับสินค้าแล้ว';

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

  const orders = ensureSheet_(ss,SHEET_ORDERS,ORDER_HEADERS);
  ensureSheet_(ss,SHEET_MEMBERS,MEMBER_HEADERS);
  const productSheet = ensureSheet_(ss,SHEET_PRODUCTS,PRODUCT_HEADERS);
  const production = ensureSheet_(ss,SHEET_PRODUCTION,PRODUCTION_HEADERS);
  seedProductPrices_(productSheet);
  initializeOrderCheckboxes_(orders);
  formatOrdersSheet_(orders);
  formatProductionSheet_(production);
  installStoreEditTrigger_(ss);
  removeLegacySellerReplyTrigger_();
  syncProductionSheet_();
  try { ss.getSheetByName(SHEET_MEMBERS).hideSheet(); } catch (ignore) {}
  try { ss.getSheetByName(SHEET_PRODUCTS).hideSheet(); } catch (ignore) {}
  return {spreadsheetUrl:ss.getUrl(),slipFolderUrl:folder.getUrl(),message:'SPUTIP Orders and Production sheets are ready.'};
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
    if(header==='Order Type')return 'sale';
    if(header==='Redeem Qty'||header==='Points Debited')return 0;
    if(header==='Tier Consent'||header==='Points Refunded')return false;
    if(header==='Lifetime Points'){
      const p=oldHeaders.indexOf('Points'),r=oldHeaders.indexOf('Redeemed');
      return (p>=0?Number(oldRow[p])||0:0)+(r>=0?(Number(oldRow[r])||0)*REWARD_POINTS:0);
    }
    if(header==='Contact Key'){
      const ti=oldHeaders.indexOf('Contact Type'),vi=oldHeaders.indexOf('Contact Value');
      if(ti>=0&&vi>=0&&oldRow[ti]&&oldRow[vi]){try{return contactKey_(oldRow[ti],oldRow[vi]);}catch(ignore){}}
      return '';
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
      case 'memberHistory': result=apiMemberHistory(body.contactType,body.contactValue); break;
      case 'redeemReward': result=apiRedeemReward(body); break;
      case 'getTierList': result=apiGetTierList(); break;
      case 'updateMemberSettings': result=apiUpdateMemberSettings(body); break;
      case 'adminLogin': result={token:apiAdminLogin(body.password)}; break;
      case 'adminData': result=apiAdminData(body.token); break;
      case 'adminUpdateStatus': result=apiAdminUpdateStatus(body.token,body.id,body.status,body.sellerMessage||body.message||''); break;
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
function createMemberIfNeeded_(name,contactType,contactValue,email,tierConsent){
  const sheet=getDb_().getSheetByName(SHEET_MEMBERS);
  const type=normalizeContactType_(contactType),normalized=normalizeContactValue_(type,contactValue);
  let row=findMemberRow_(sheet,type,contactValue);
  const legacyInstagram=type==='instagram'?normalized:'';
  const legacyPhone=type==='phone'?normalized:'';
  const emailValue=String(email||'').trim();
  if(emailValue&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(emailValue))throw new Error('กรุณาตรวจสอบอีเมล');
  if(!row){
    const id='SP-'+Utilities.getUuid().slice(0,8).toUpperCase();
    const values=[id,name,legacyInstagram,legacyPhone,0,0,0,new Date(),new Date(),0,type,normalized,0,!!tierConsent,emailValue,contactKey_(type,normalized)];
    sheet.appendRow(values);row=sheet.getLastRow();
  }else{
    sheet.getRange(row,2).setValue(name);
    sheet.getRange(row,9).setValue(new Date());
    sheet.getRange(row,11).setValue(type);
    sheet.getRange(row,12).setValue(normalized);
    if(tierConsent===true)sheet.getRange(row,14).setValue(true);
    if(emailValue)sheet.getRange(row,15).setValue(emailValue);
    sheet.getRange(row,16).setValue(contactKey_(type,normalized));
    if(type==='instagram'&&!sheet.getRange(row,3).getValue())sheet.getRange(row,3).setValue(legacyInstagram);
    if(type==='phone'&&!sheet.getRange(row,4).getValue())sheet.getRange(row,4).setValue(legacyPhone);
  }
  const values=sheet.getRange(row,1,1,MEMBER_HEADERS.length).getValues()[0];
  return {row:row,id:values[0],name:values[1],instagram:values[2],phone:values[3],contactType:values[10],contactValue:values[11],spend:Number(values[4])||0,points:Number(values[5])||0,remainder:Number(values[9])||0,lifetimePoints:Number(values[12])||0,tierConsent:values[13]===true,email:values[14]||''};
}

function saveSlip_(data){
  if(!data)return '';
  const match=String(data).match(/^data:image\/(png|jpeg|webp);base64,(.+)$/);
  if(!match)throw new Error('ไฟล์สลิปต้องเป็น PNG, JPG หรือ WEBP');
  const bytes=Utilities.base64Decode(match[2]);
  if(bytes.length>5*1024*1024)throw new Error('ไฟล์สลิปต้องมีขนาดไม่เกิน 5 MB');
  const folderId=PropertiesService.getScriptProperties().getProperty('SPUTIP_SLIP_FOLDER_ID');
  if(!folderId)throw new Error('ไม่พบโฟลเดอร์เก็บสลิป กรุณารัน setupStore()');
  const ext=match[1]==='jpeg'?'jpg':match[1];
  const blob=Utilities.newBlob(bytes,'image/'+match[1],'SPUTIP-slip-'+Date.now()+'.'+ext);
  return DriveApp.getFolderById(folderId).createFile(blob).getUrl();
}

function makeContactOrderId_(sheet,type,value){
  const key=contactKey_(type,value),values=sheet.getDataRange().getValues(),headers=values[0].map(String);
  const keyIndex=headers.indexOf('Contact Key'),typeIndex=headers.indexOf('Contact Type'),valueIndex=headers.indexOf('Contact Value');
  let maxSeq=0;
  for(let i=1;i<values.length;i++){
    const row=values[i];let matches=false;
    if(keyIndex>=0&&row[keyIndex])matches=String(row[keyIndex])===key;
    else if(typeIndex>=0&&valueIndex>=0&&row[typeIndex]&&row[valueIndex]){try{matches=contactKey_(row[typeIndex],row[valueIndex])===key;}catch(ignore){}}
    if(matches){const m=String(row[0]||'').match(/_(\d+)$/);if(m)maxSeq=Math.max(maxSeq,Number(m[1])||0);}
  }
  const normalized=normalizeContactValue_(type,value);
  let base;
  if(type==='phone'){
    const digest=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,key);
    const hash=digest.slice(0,3).map(b=>(b<0?b+256:b).toString(16).padStart(2,'0')).join('').slice(0,5);
    base='phone'+normalized.slice(-4)+'_'+hash;
  }else{
    const safe=normalized.replace(/[^a-z0-9]/g,'').slice(0,18)||type;
    base=(type==='line'?'line_':'')+safe;
  }
  const ids=new Set(values.slice(1).map(r=>String(r[0]||'')));
  let seq=maxSeq+1,id=base+'_'+String(seq).padStart(2,'0');
  while(ids.has(id)){seq++;id=base+'_'+String(seq).padStart(2,'0');}
  return id;
}

function appendOrderRecord_(record){
  const sheet=getDb_().getSheetByName(SHEET_ORDERS);
  const requestKey=String(record.requestKey||'').trim();
  if(requestKey){
    const rows=sheet.getDataRange().getValues(),heads=rows[0].map(String),idx=heads.indexOf('Request Key');
    if(idx>=0){for(let i=1;i<rows.length;i++)if(String(rows[i][idx]||'')===requestKey){return {id:rows[i][0],total:Number(rows[i][14])||0,subtotal:Number(rows[i][12])||0,shipping:Number(rows[i][13])||0,status:rows[i][16],duplicate:true};}}
  }
  const id=makeContactOrderId_(sheet,record.contactType,record.contactValue);
  const row=[id,new Date(),record.name,record.contactType==='phone'?record.contactValue:'',record.contactType==='instagram'?record.contactValue:'',JSON.stringify(record.items),record.area,record.pickup||'',record.address||'',record.desiredDate,record.note||'',record.payment,record.subtotal,record.shipping,record.total,record.slipUrl||'',SHOP_PENDING_STATUS,record.memberId,0,false,record.contactType,record.contactValue,record.email||'',!!record.tierConsent,record.sellerMessage||'',record.orderType||'sale',Number(record.redeemQty)||0,requestKey,Number(record.pointsDebited)||0,false,contactKey_(record.contactType,record.contactValue),false,'',false,'','','','','',''];
  sheet.appendRow(row);
  const newRow=sheet.getLastRow(),map=orderHeaderMap_(sheet),checkboxRule=SpreadsheetApp.newDataValidation().requireCheckbox().build();
  ['Confirmed','Delivery Complete'].forEach(name=>{if(map[name])sheet.getRange(newRow,map[name]).setDataValidation(checkboxRule).setValue(false);});
  return {id:id,total:record.total,subtotal:record.subtotal,shipping:record.shipping,status:'รอตรวจสอบ'};
}

function apiCreateOrder(data){
  if(!data||!String(data.name||data.customerName||'').trim())throw new Error('กรุณากรอกชื่อผู้รับ');
  let contactType=data.contactType,contactValue=data.contactValue;
  if(!contactType||!String(contactValue||'').trim()){
    if(String(data.phone||'').trim()){contactType='phone';contactValue=data.phone;}
    else if(String(data.instagram||'').trim()){contactType='instagram';contactValue=data.instagram;}
  }
  contactType=normalizeContactType_(contactType);contactValue=String(contactValue||'').trim();normalizeContactValue_(contactType,contactValue);
  validateDesiredDate_(data.desiredDate);
  if(!Array.isArray(data.items)||!data.items.length)throw new Error('กรุณาเลือกสินค้า');
  const catalog=apiGetProducts();let subtotal=0;
  const items=data.items.map(item=>{
    const product=catalog.find(p=>p.name===String(item.name));const quantity=Math.floor(Number(item.qty)||0);
    if(!product||Number(product.price)<=0)throw new Error('ไม่พบสินค้า หรือยังไม่ได้ตั้งราคา: '+String(item.name||''));
    if(quantity<1||quantity>99)throw new Error('จำนวนสินค้าต้องอยู่ระหว่าง 1–99 ชิ้น');
    subtotal+=Number(product.price)*quantity;return {name:product.name,qty:quantity,price:Number(product.price)};
  });
  const area=String(data.area||'');
  if(!['สุพรรณบุรี','ต่างจังหวัด'].includes(area))throw new Error('กรุณาเลือกพื้นที่รับสินค้า');
  if(area==='สุพรรณบุรี'&&!String(data.pickup||'').trim())throw new Error('กรุณาเลือกจุดรับสินค้า');
  if(area==='ต่างจังหวัด'&&!String(data.address||'').trim())throw new Error('กรุณากรอกที่อยู่จัดส่ง');
  const payment=String(data.payment||'');
  if(!['โอนธนาคาร','TrueMoney Wallet','เงินสด'].includes(payment))throw new Error('กรุณาเลือกช่องทางชำระเงิน');
  if(payment==='เงินสด'&&area!=='สุพรรณบุรี')throw new Error('เงินสดใช้ได้เฉพาะการรับสินค้าเอง');
  const shipping=area==='ต่างจังหวัด'?SHIPPING_PROVINCE:SHIPPING_PICKUP,total=subtotal+shipping;
  let slipUrl='';if(payment!=='เงินสด')slipUrl=saveSlip_(data.slipData);else if(data.slipData)slipUrl=saveSlip_(data.slipData);
  const recipient=String(data.name||data.customerName).trim(),email=String(data.email||'').trim(),tierConsent=data.tierConsent===true;
  if(email&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw new Error('กรุณาตรวจสอบอีเมล');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  let member,record;
  try{
    const requestKey=String(data.requestKey||'');
    if(requestKey){
      const rows=getDb_().getSheetByName(SHEET_ORDERS).getDataRange().getValues(),heads=rows[0].map(String),idx=heads.indexOf('Request Key');
      if(idx>=0){const found=rows.slice(1).find(row=>String(row[idx]||'')===requestKey);if(found)return {id:found[0],total:Number(found[14])||0,subtotal:Number(found[12])||0,shipping:Number(found[13])||0,memberId:found[17],status:found[16],duplicate:true};}
    }
    member=createMemberIfNeeded_(recipient,contactType,contactValue,email,tierConsent);
    record=appendOrderRecord_({name:recipient,contactType:contactType,contactValue:contactValue,items:items,area:area,pickup:String(data.pickup||''),address:String(data.address||''),desiredDate:String(data.desiredDate),note:String(data.note||''),payment:payment,subtotal:subtotal,shipping:shipping,total:total,slipUrl:slipUrl,memberId:member.id,email:(email||member.email),tierConsent:tierConsent,orderType:'sale',requestKey:String(data.requestKey||'')});
  } finally {lock.releaseLock();}
  try{sendNewOrderEmail_({id:record.id,name:recipient,contactType:contactType,contactValue:contactValue,items:items,area:area,pickup:String(data.pickup||''),address:String(data.address||''),desiredDate:String(data.desiredDate),note:String(data.note||''),payment:payment,subtotal:subtotal,shipping:shipping,total:total,slipUrl:slipUrl,email:(email||member.email),tierConsent:tierConsent});}catch(emailError){console.error('SPUTIP order email failed: '+emailError);}
  return {id:record.id,total:total,subtotal:subtotal,shipping:shipping,memberId:member.id,status:'รอตรวจสอบ',emailNotification:'attempted'};
}

function validateDesiredDate_(desired){
  const value=String(desired||''),desiredDate=new Date(value+'T00:00:00');
  const today=new Date();today.setHours(0,0,0,0);const minimum=new Date(today);minimum.setDate(minimum.getDate()+MIN_ADVANCE_DAYS);
  if(!value||isNaN(desiredDate.getTime())||desiredDate<minimum)throw new Error('ต้องสั่งล่วงหน้าอย่างน้อย 3 วัน');
}

function sendNewOrderEmail_(order) {
  const itemLines=order.items.map(item=>'• '+item.name+' x '+item.qty+' = '+(item.price*item.qty)+' บาท').join('\n');
  const subject='[SPUTIP] มีคำสั่งซื้อใหม่ '+order.id;
  const body=[
    'มีคำสั่งซื้อใหม่เข้ามาในร้าน SPUTIP','เลขออเดอร์: '+order.id,'ชื่อลูกค้า: '+order.name,
    'ช่องทางติดต่อ ('+order.contactType+'): '+order.contactValue,'อีเมลลูกค้า: '+(order.email||'ไม่ได้ให้ไว้'),'',
    'รายการสินค้า:',itemLines,'','พื้นที่รับสินค้า: '+order.area,'จุดรับสินค้า: '+(order.pickup||'-'),
    'ที่อยู่จัดส่ง: '+(order.address||'-'),'วันที่ต้องการรับสินค้า: '+order.desiredDate,'หมายเหตุ: '+(order.note||'-'),
    'วิธีชำระเงิน: '+order.payment,'ค่าสินค้า: '+order.subtotal+' บาท','ค่าจัดส่ง: '+order.shipping+' บาท',
    'ยอดรวม: '+order.total+' บาท','สลิป: '+(order.slipUrl||'ไม่มี / ชำระเงินสด'),'',
    'การจัดการออร์เดอร์:',
    '1) เปิดแท็บ Orders ใน Google Sheets แล้วติ๊ก Confirmed เพื่อยืนยันคำสั่งซื้อ',
    '2) ตรวจรายการผลิตแยกตามออร์เดอร์ในแท็บ Production และติ๊ก Production Done เมื่อทำแต่ละรสชาติเสร็จ',
    '3) กรอกข้อความถึงผู้รับใน Seller Message เพื่อแสดงบนหน้าเว็บไซต์',
    '4) เมื่อต้องจัดส่งต่างจังหวัด ให้กรอก Carrier และ Tracking Number ก่อนติ๊ก Delivery Complete'
  ].join('\n');
  MailApp.sendEmail({to:ORDER_NOTIFICATION_EMAIL,subject:subject,body:body});
}

function apiLookupMember(contactType,contactValue){
  const type=normalizeContactType_(contactType),sheet=getDb_().getSheetByName(SHEET_MEMBERS),row=findMemberRow_(sheet,type,contactValue);
  if(!row)throw new Error('ไม่พบสมาชิก กรุณาตรวจสอบข้อมูลที่ใช้สมัครสมาชิก');
  sheet.getRange(row,11).setValue(type);sheet.getRange(row,12).setValue(normalizeContactValue_(type,contactValue));sheet.getRange(row,16).setValue(contactKey_(type,contactValue));
  const values=sheet.getRange(row,1,1,MEMBER_HEADERS.length).getValues()[0],points=Number(values[5])||0,lifetime=Number(values[12])||0;
  return {id:values[0],name:values[1],instagram:values[2],phone:values[3],contactType:values[10],contactValue:values[11],spend:Number(values[4])||0,points:points,lifetimePoints:lifetime,needed:Math.max(0,REWARD_POINTS-points),canRedeem:points>=REWARD_POINTS,tierConsent:values[13]===true,email:values[14]||''};
}

function apiMemberHistory(contactType,contactValue){
  const type=normalizeContactType_(contactType),key=contactKey_(type,contactValue),sheet=getDb_().getSheetByName(SHEET_ORDERS),values=sheet.getDataRange().getValues(),heads=values[0].map(String),keyIdx=heads.indexOf('Contact Key'),typeIdx=heads.indexOf('Contact Type'),valueIdx=heads.indexOf('Contact Value'),messageIdx=heads.indexOf('Seller Message'),typeOrderIdx=heads.indexOf('Order Type');
  const result=[];
  for(let i=1;i<values.length;i++){
    const row=values[i];let match=false;
    if(keyIdx>=0&&row[keyIdx])match=String(row[keyIdx])===key;
    else if(typeIdx>=0&&valueIdx>=0&&row[typeIdx]&&row[valueIdx]){try{match=contactKey_(row[typeIdx],row[valueIdx])===key;}catch(ignore){}}
    if(!match){
      if(type==='instagram'&&row[4]){try{match=contactKey_('instagram',row[4])===key;}catch(ignore){}}
      if(type==='phone'&&row[3]){try{match=contactKey_('phone',row[3])===key;}catch(ignore){}}
    }
    if(!match)continue;
    let items=[];try{items=JSON.parse(row[5]||'[]');}catch(ignore){}
    result.push({id:String(row[0]),createdAt:row[1],items:items,total:Number(row[14])||0,subtotal:Number(row[12])||0,shipping:Number(row[13])||0,area:row[6],pickup:row[7],date:row[9],status:row[16],points:Number(row[18])||0,sellerMessage:messageIdx>=0?String(row[messageIdx]||''):'',orderType:typeOrderIdx>=0?String(row[typeOrderIdx]||'sale'):'sale'});
  }
  return result.reverse();
}

function apiUpdateMemberSettings(data){
  const type=normalizeContactType_(data.contactType),sheet=getDb_().getSheetByName(SHEET_MEMBERS),row=findMemberRow_(sheet,type,data.contactValue);
  if(!row)throw new Error('ไม่พบสมาชิก');
  const name=String(data.name||'').trim();if(name)sheet.getRange(row,2).setValue(name.slice(0,80));
  const email=String(data.email||'').trim();if(email&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw new Error('กรุณาตรวจสอบอีเมล');
  sheet.getRange(row,14).setValue(data.tierConsent===true);
  sheet.getRange(row,15).setValue(email);
  sheet.getRange(row,9).setValue(new Date());
  return {ok:true,tierConsent:data.tierConsent===true,email:email};
}

function apiGetTierList(){
  const db=getDb_(),orders=db.getSheetByName(SHEET_ORDERS).getDataRange().getValues(),oh=orders[0].map(String),members=db.getSheetByName(SHEET_MEMBERS).getDataRange().getValues();
  const orderTypeIdx=oh.indexOf('Order Type');const completed='สำเร็จ / รับสินค้าแล้ว';
  const popular={};
  for(let i=1;i<orders.length;i++){
    const row=orders[i];if(!isCompletedStatus_(String(row[16]||'')))continue;
    if(orderTypeIdx>=0&&String(row[orderTypeIdx]||'sale')!=='sale')continue;
    let items=[];try{items=JSON.parse(row[5]||'[]');}catch(ignore){}
    items.forEach(item=>{const n=String(item.name||'');if(n)popular[n]=(popular[n]||0)+(Number(item.qty)||0);});
  }
  const productRanks=Object.keys(popular).map(name=>({name,quantity:popular[name]})).sort((a,b)=>b.quantity-a.quantity).slice(0,5);
  const customerRanks=members.slice(1).filter(row=>row[13]===true).map(row=>({name:String(row[1]||'Cookie Lover'),lifetimePoints:Number(row[12])||0})).filter(x=>x.lifetimePoints>0).sort((a,b)=>b.lifetimePoints-a.lifetimePoints).slice(0,10);
  return {products:productRanks,customers:customerRanks};
}

function apiRedeemReward(data){
  const type=normalizeContactType_(data.contactType),value=String(data.contactValue||'').trim(),qty=Math.floor(Number(data.qty)||0);
  if(qty<1||qty>99)throw new Error('เลือกจำนวนคุกกี้แลกแต้มได้ 1–99 ชิ้น');
  validateDesiredDate_(data.desiredDate);
  const area=String(data.area||'');if(!['สุพรรณบุรี','ต่างจังหวัด'].includes(area))throw new Error('กรุณาเลือกพื้นที่รับสินค้า');
  if(area==='สุพรรณบุรี'&&!String(data.pickup||'').trim())throw new Error('กรุณาเลือกจุดรับสินค้า');
  if(area==='ต่างจังหวัด'&&!String(data.address||'').trim())throw new Error('กรุณากรอกที่อยู่จัดส่ง');
  const shipping=area==='ต่างจังหวัด'?SHIPPING_PROVINCE:SHIPPING_PICKUP,total=shipping;
  const payment=String(data.payment||'ไม่ต้องชำระ');
  if(total===0&&payment!=='ไม่ต้องชำระ'&&payment!=='เงินสด')throw new Error('การแลกแต้มรับสินค้าเองไม่ต้องชำระเงิน');
  if(total>0&&!['โอนธนาคาร','TrueMoney Wallet'].includes(payment))throw new Error('กรุณาชำระค่าจัดส่งล่วงหน้าด้วยการโอนหรือ TrueMoney Wallet');
  let slipUrl='';if(total>0)slipUrl=saveSlip_(data.slipData);
  const requestKey=String(data.requestKey||''),lock=LockService.getScriptLock();lock.waitLock(20000);
  let record,remaining,member;
  try{
    const orderSheet=getDb_().getSheetByName(SHEET_ORDERS),rows=orderSheet.getDataRange().getValues(),heads=rows[0].map(String),reqIdx=heads.indexOf('Request Key');
    const memberSheet=getDb_().getSheetByName(SHEET_MEMBERS),memberRow=findMemberRow_(memberSheet,type,value);
    if(!memberRow)throw new Error('ไม่พบสมาชิก');
    const m=memberSheet.getRange(memberRow,1,1,MEMBER_HEADERS.length).getValues()[0],points=Number(m[5])||0,needed=qty*REWARD_POINTS;
    if(requestKey&&reqIdx>=0){const old=rows.slice(1).find(r=>String(r[reqIdx]||'')===requestKey);if(old)return {id:old[0],total:Number(old[14])||0,points:points,duplicate:true};}
    if(points<needed)throw new Error('แต้มไม่เพียงพอ ต้องมี '+needed+' แต้ม');
    memberSheet.getRange(memberRow,6).setValue(points-needed);
    memberSheet.getRange(memberRow,7).setValue((Number(m[6])||0)+qty);
    memberSheet.getRange(memberRow,9).setValue(new Date());
    try{
      const idInfo=appendOrderRecord_({name:String(m[1]||'Cookie Lover'),contactType:type,contactValue:value,items:[{name:'Original Cookie',qty:qty,price:0}],area:area,pickup:String(data.pickup||''),address:String(data.address||''),desiredDate:String(data.desiredDate),note:'แลก '+qty+' ชิ้น ใช้ '+needed+' แต้ม',payment:payment,subtotal:0,shipping:shipping,total:total,slipUrl:slipUrl,memberId:m[0],email:String(data.email||m[14]||''),tierConsent:m[13]===true,orderType:'redeem',redeemQty:qty,pointsDebited:needed,requestKey:requestKey});
      record=idInfo;remaining=points-needed;member={id:m[0],name:m[1],email:String(data.email||m[14]||'')};
    }catch(appendError){memberSheet.getRange(memberRow,6).setValue(points);memberSheet.getRange(memberRow,7).setValue(Number(m[6])||0);throw appendError;}
  } finally {lock.releaseLock();}
  try{sendNewOrderEmail_({id:record.id,name:member.name,contactType:type,contactValue:value,items:[{name:'Original Cookie (แลกแต้ม)',qty:qty,price:0}],area:area,pickup:String(data.pickup||''),address:String(data.address||''),desiredDate:String(data.desiredDate),note:'แลกแต้ม '+(qty*REWARD_POINTS)+' แต้ม',payment:payment,subtotal:0,shipping:shipping,total:total,slipUrl:slipUrl,email:member.email,tierConsent:false});}catch(e){console.error(e);}
  return {id:record.id,total:total,points:remaining,status:'รอตรวจสอบ'};
}

function apiTrackOrder(orderId,contactType,contactValue){
  const type=normalizeContactType_(contactType),key=contactKey_(type,contactValue),sheet=getDb_().getSheetByName(SHEET_ORDERS),values=sheet.getDataRange().getValues(),headers=values[0].map(v=>String(v||''));
  const keyIndex=headers.indexOf('Contact Key'),typeIndex=headers.indexOf('Contact Type'),valueIndex=headers.indexOf('Contact Value'),messageIndex=headers.indexOf('Seller Message'),orderTypeIndex=headers.indexOf('Order Type');
  for(let i=1;i<values.length;i++){
    const row=values[i];if(String(row[0]).toLowerCase()!==String(orderId).trim().toLowerCase())continue;
    let matches=false;if(keyIndex>=0&&row[keyIndex])matches=String(row[keyIndex])===key;
    else if(typeIndex>=0&&valueIndex>=0&&row[typeIndex]&&row[valueIndex]){try{matches=contactKey_(row[typeIndex],row[valueIndex])===key;}catch(ignore){}}
    if(!matches&&type==='instagram'&&row[4]){try{matches=contactKey_('instagram',row[4])===key;}catch(ignore){}}
    if(!matches&&type==='phone'&&row[3]){try{matches=contactKey_('phone',row[3])===key;}catch(ignore){}}
    if(!matches)throw new Error('ข้อมูลติดต่อไม่ตรงกับคำสั่งซื้อนี้');
    let items=[];try{items=JSON.parse(row[5]||'[]');}catch(ignore){}
    const index=name=>headers.indexOf(name);
    return {id:row[0],status:row[16],date:row[9],createdAt:row[1],total:Number(row[14])||0,subtotal:Number(row[12])||0,shipping:Number(row[13])||0,payment:row[11],items:items,area:row[6],pickup:row[7],sellerMessage:messageIndex>=0?String(row[messageIndex]||''):'',orderType:orderTypeIndex>=0?String(row[orderTypeIndex]||'sale'):'sale',carrier:index('Carrier')>=0?String(row[index('Carrier')]||''):'',trackingNumber:index('Tracking Number')>=0?String(row[index('Tracking Number')]||''):'',dispatchDate:index('Dispatch Date')>=0?row[index('Dispatch Date')]||'':'',trackingLink:index('Tracking Link')>=0?String(row[index('Tracking Link')]||''):''};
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
  requireAdmin_(token);const db=getDb_(),orderRows=db.getSheetByName(SHEET_ORDERS).getDataRange().getValues(),oh=orderRows[0].map(String),memberRows=db.getSheetByName(SHEET_MEMBERS).getDataRange().getValues();
  const oi=name=>oh.indexOf(name);
  const orders=orderRows.slice(1).reverse().map(row=>({id:row[0],createdAt:row[1],name:row[2],phone:row[3],instagram:row[4],items:JSON.parse(row[5]||'[]'),area:row[6],pickup:row[7],address:row[8],date:row[9],note:row[10],payment:row[11],subtotal:Number(row[12])||0,shipping:Number(row[13])||0,total:Number(row[14])||0,slipUrl:row[15],status:row[16],memberId:row[17],pointsAwarded:Number(row[18])||0,pointsCredited:row[19]===true,contactType:row[20]||'',contactValue:row[21]||'',email:oi('Customer Email')>=0?row[oi('Customer Email')]||'':'',tierConsent:oi('Tier Consent')>=0?row[oi('Tier Consent')]===true:false,sellerMessage:oi('Seller Message')>=0?row[oi('Seller Message')]||'':'',orderType:oi('Order Type')>=0?row[oi('Order Type')]||'sale':'sale',redeemQty:oi('Redeem Qty')>=0?Number(row[oi('Redeem Qty')])||0:0}));
  const members=memberRows.slice(1).map(row=>({id:row[0],name:row[1],instagram:row[2],phone:row[3],spend:Number(row[4])||0,points:Number(row[5])||0,redeemed:Number(row[6])||0,contactType:row[10]||'',contactValue:row[11]||'',lifetimePoints:Number(row[12])||0,tierConsent:row[13]===true,email:row[14]||''}));
  return {orders:orders,members:members,products:allProducts_()};
}

function apiAdminUpdateStatus(token,orderId,status,sellerMessage){
  requireAdmin_(token);return updateOrderStatus_(orderId,status,sellerMessage||'');
}

function isCompletedStatus_(status){
  return [SHOP_SHIPPED_STATUS,SHOP_PICKED_UP_STATUS,'สำเร็จ / รับสินค้าแล้ว'].includes(String(status||''));
}

function orderHeaderMap_(sheet){
  const headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(v=>String(v||''));
  const map={};headers.forEach((name,i)=>map[name]=i+1);return map;
}

function initializeOrderCheckboxes_(sheet){
  const map=orderHeaderMap_(sheet),last=Math.max(sheet.getLastRow(),2),rule=SpreadsheetApp.newDataValidation().requireCheckbox().build();
  ['Confirmed','Delivery Complete'].forEach(name=>{const col=map[name];if(col)sheet.getRange(2,col,last-1,1).setDataValidation(rule);});
}

function installStoreEditTrigger_(ss){
  const triggers=ScriptApp.getProjectTriggers();
  if(!triggers.some(t=>t.getHandlerFunction()==='handleStoreSheetEdit')){
    ScriptApp.newTrigger('handleStoreSheetEdit').forSpreadsheet(ss).onEdit().create();
  }
}

function removeLegacySellerReplyTrigger_(){
  ScriptApp.getProjectTriggers().forEach(trigger=>{
    if(trigger.getHandlerFunction()==='processSellerReplies')ScriptApp.deleteTrigger(trigger);
  });
}

function formatOrdersSheet_(sheet){
  const map=orderHeaderMap_(sheet),lastCol=sheet.getLastColumn();
  sheet.setFrozenRows(1);sheet.getRange(1,1,1,lastCol).setBackground('#6B504D').setFontColor('#FFF5D9').setFontWeight('bold').setWrap(true);
  sheet.setRowHeight(1,42);sheet.setColumnWidth(1,170);sheet.setColumnWidth(2,145);sheet.setColumnWidth(3,150);
  if(map['Confirmed'])sheet.getRange(1,map['Confirmed']).setNote('ติ๊กช่องนี้เมื่อร้านตรวจข้อมูลและยืนยันคำสั่งซื้อแล้ว ระบบจะเพิ่มรายการสินค้าแยกตามออร์เดอร์ไปที่แท็บ Production และส่งอีเมลยืนยันให้ลูกค้าหากมีอีเมล');
  if(map['Customer Email'])sheet.getRange(1,map['Customer Email']).setNote('อีเมลเป็นข้อมูลไม่บังคับ หากมีอีเมล ระบบจะส่งข้อความยืนยันและแจ้งสถานะให้ลูกค้าเมื่อมีการเปลี่ยนสถานะ');
  if(map['Slip URL'])sheet.getRange(1,map['Slip URL']).setNote('ลิงก์ไฟล์สลิปที่ลูกค้าแนบไว้ คลิกเพื่อตรวจสอบยอดเงินด้วยตนเอง');
  if(map['Seller Message'])sheet.getRange(1,map['Seller Message']).setNote('ข้อความจากร้านถึงผู้รับ จะแสดงในหน้า Track My Order ของออร์เดอร์นี้');
  if(map['Delivery Complete'])sheet.getRange(1,map['Delivery Complete']).setNote('ติ๊กเมื่อส่งสินค้า/พัสดุสำเร็จแล้ว สำหรับต่างจังหวัดต้องกรอก Carrier และ Tracking Number ก่อน');
  ['Carrier','Tracking Number','Dispatch Date','Tracking Link'].forEach(n=>{if(map[n])sheet.getRange(1,map[n]).setNote(({Carrier:'ชื่อบริษัทขนส่ง เช่น ไปรษณีย์ไทย, Flash, Kerry', 'Tracking Number':'เลขติดตามพัสดุของออร์เดอร์นี้','Dispatch Date':'วันที่นำพัสดุส่งให้บริษัทขนส่ง','Tracking Link':'ลิงก์ติดตามพัสดุ (ถ้ามี)'}[n]));});
  ['Area','Pickup','Address','Desired Date','Note','Payment','Status','Seller Message','Customer Email','Slip URL','Confirmed','Delivery Complete','Carrier','Tracking Number','Dispatch Date','Tracking Link'].forEach(name=>{if(map[name])sheet.setColumnWidth(map[name],name==='Seller Message'?260:(name==='Address'?230:(name==='Customer Email'||name==='Slip URL'?210:145)));});
  [4,5,6,13,14,18,19,20,24,26,27,28,29,30,31,33,39,40].forEach(col=>{if(col<=lastCol)try{sheet.hideColumns(col);}catch(ignore){}});
  if(sheet.getLastRow()>1){initializeOrderCheckboxes_(sheet);}
}

function formatProductionSheet_(sheet){
  sheet.setFrozenRows(1);sheet.getRange(1,1,1,PRODUCTION_HEADERS.length).setBackground('#6B504D').setFontColor('#FFF5D9').setFontWeight('bold').setWrap(true);
  sheet.getRange(1,9).setNote('ติ๊กเมื่อผลิตสินค้ารสชาตินี้ครบสำหรับออร์เดอร์ที่ระบุ เมื่อทุกรสชาติในออร์เดอร์ถูกติ๊ก เว็บไซต์จะแสดงว่าจัดเตรียมของสำเร็จแล้ว');
  [130,170,150,150,120,170,150,90,120,145].forEach((w,i)=>sheet.setColumnWidth(i+1,w));
}

function syncProductionSheet_(){
  const db=getDb_(),orders=db.getSheetByName(SHEET_ORDERS),production=db.getSheetByName(SHEET_PRODUCTION);
  if(!orders||!production)return;
  const old=production.getDataRange().getValues(),oldDone={};
  try{const oldFilter=production.getFilter();if(oldFilter)oldFilter.remove();}catch(ignore){}
  try{production.getRange(1,12,Math.max(1,production.getMaxRows()),6).breakApart();}catch(ignore){}
  if(old.length>1){
    const oh=old[0].map(String),oi=n=>oh.indexOf(n);
    old.slice(1).forEach(r=>{const id=oi('Order ID')>=0?String(r[oi('Order ID')]||''):'';const flavor=oi('Flavor')>=0?String(r[oi('Flavor')]||''):'';if(id&&flavor)oldDone[id+'|'+flavor]=r[oi('Production Done')]===true;});
  }
  const rows=orders.getDataRange().getValues(),headers=rows[0].map(String),idx=n=>headers.indexOf(n),itemsOut=[],summary={};
  const confirmedStatuses=[SHOP_CONFIRMED_STATUS,SHOP_PREPARING_STATUS,SHOP_READY_STATUS,SHOP_SHIPPED_STATUS,SHOP_PICKED_UP_STATUS,'ยืนยันแล้ว','กำลังทำ','พร้อมรับ/จัดส่ง','สำเร็จ / รับสินค้าแล้ว'];
  for(let i=1;i<rows.length;i++){
    const r=rows[i],orderId=String(r[0]||'');if(!orderId||String(r[16]||'')==='ยกเลิก')continue;
    const confirmedIndex=idx('Confirmed'),confirmed=(confirmedIndex>=0&&r[confirmedIndex]===true)||confirmedStatuses.includes(String(r[16]||''));
    if(!confirmed)continue;
    let items=[];try{items=JSON.parse(r[5]||'[]');}catch(ignore){}
    const date=String(r[9]||'');if(!date)continue;
    const contact=String(r[idx('Contact Type')]||'')+': '+String(r[idx('Contact Value')]||'');
    const delivery=String(r[6]||'')==='ต่างจังหวัด'?'จัดส่งต่างจังหวัด':String(r[7]||'รับสินค้าเอง');
    const completed=isCompletedStatus_(String(r[16]||''));
    items.forEach(item=>{
      const flavor=String(item.name||'');if(!flavor)return;const key=orderId+'|'+flavor;
      const done=completed||oldDone[key]===true;
      itemsOut.push([date,orderId,String(r[2]||''),contact,String(r[6]||''),delivery,flavor,Number(item.qty)||0,done,new Date()]);
      if(!summary[date])summary[date]={};summary[date][flavor]=(summary[date][flavor]||0)+(Number(item.qty)||0);
    });
  }
  itemsOut.sort((a,b)=>String(a[0]).localeCompare(String(b[0]))||String(a[1]).localeCompare(String(b[1]))||String(a[6]).localeCompare(String(b[6])));
  production.clearContents();production.clearFormats();
  production.getRange(1,1,1,PRODUCTION_HEADERS.length).setValues([PRODUCTION_HEADERS]);
  if(itemsOut.length)production.getRange(2,1,itemsOut.length,PRODUCTION_HEADERS.length).setValues(itemsOut);
  if(itemsOut.length){
    production.getRange(2,9,itemsOut.length,1).insertCheckboxes();
    production.getRange(2,1,itemsOut.length,1).setNumberFormat('yyyy-mm-dd');
    production.getRange(2,10,itemsOut.length,1).setNumberFormat('dd mmm yyyy hh:mm');
  }
  const flavors=['Original Cookie',"S'more Cookie",'Nutella Cookie','Matcha Cookie'];
  const summaryRows=[['ยอดผลิตรวมตามวันที่','','','','',''],['วันที่ต้องจัดส่ง',...flavors,'รวม']];
  Object.keys(summary).sort().forEach(date=>{const vals=flavors.map(f=>summary[date][f]||0);summaryRows.push([date,...vals,vals.reduce((a,b)=>a+b,0)]);});
  production.getRange(1,12,summaryRows.length,6).setValues(summaryRows);
  production.getRange(1,1,1,10).setBackground('#6B504D').setFontColor('#FFF5D9').setFontWeight('bold').setWrap(true);
  production.getRange(1,9).setNote('ติ๊กเมื่อผลิตสินค้ารสชาตินี้ครบสำหรับออร์เดอร์ที่ระบุ เมื่อทุกรสชาติในออร์เดอร์ถูกติ๊ก เว็บไซต์จะแสดงว่า จัดเตรียมของสำเร็จ รอจัดส่ง');
  production.getRange(1,12,1,6).merge().setBackground('#6B504D').setFontColor('#FFF5D9').setFontWeight('bold').setHorizontalAlignment('center');
  production.getRange(2,12,1,6).setBackground('#C9E5F1').setFontColor('#6B504D').setFontWeight('bold').setWrap(true);
  if(summaryRows.length>2)production.getRange(3,12,summaryRows.length-2,1).setNumberFormat('yyyy-mm-dd');
  production.setFrozenRows(1);[130,170,150,150,120,170,150,90,120,145].forEach((w,i)=>production.setColumnWidth(i+1,w));
  production.setColumnWidth(12,135);for(let c=13;c<=17;c++)production.setColumnWidth(c,125);
  try{const f=production.getFilter();if(f)f.remove();if(itemsOut.length)production.getRange(1,1,itemsOut.length+1,10).createFilter();}catch(ignore){}
}

function findOrderRow_(sheet,orderId){
  const values=sheet.getDataRange().getValues();for(let i=1;i<values.length;i++)if(String(values[i][0])===String(orderId))return {row:i+1,values:values[i]};return null;
}

function notifyOrderStatus_(sheet,rowNo,row,status){
  const map=orderHeaderMap_(sheet),email=map['Customer Email']?String(row[map['Customer Email']-1]||'').trim():'';
  if(!email)return;
  const key=[status,map['Carrier']?row[map['Carrier']-1]:'',map['Tracking Number']?row[map['Tracking Number']-1]:''].join('|');
  const oldKey=map['Last Status Email Key']?String(row[map['Last Status Email Key']-1]||''):'';
  if(oldKey===key)return;
  const details={email:email,id:row[0],status:status,total:Number(row[14])||0,message:map['Seller Message']?String(row[map['Seller Message']-1]||''):'',carrier:map['Carrier']?String(row[map['Carrier']-1]||''):'',trackingNumber:map['Tracking Number']?String(row[map['Tracking Number']-1]||''):'',trackingLink:map['Tracking Link']?String(row[map['Tracking Link']-1]||''):''};
  try{sendCustomerStatusEmail_(details);if(map['Last Status Email Key'])sheet.getRange(rowNo,map['Last Status Email Key']).setValue(key);}catch(e){console.error('Customer status email failed: '+e);}
}

function refundRedeemedPoints_(db,sheet,rowNo,row){
  const map=orderHeaderMap_(sheet),type=map['Order Type']?String(row[map['Order Type']-1]||'sale'):'sale';
  const refundedCol=map['Points Refunded'],debitedCol=map['Points Debited'],qtyCol=map['Redeem Qty'];
  if(type!=='redeem'||(refundedCol&&row[refundedCol-1]===true))return false;
  const contactType=map['Contact Type']?String(row[map['Contact Type']-1]||''):'';
  const contactValue=map['Contact Value']?String(row[map['Contact Value']-1]||''):'';
  const memberSheet=db.getSheetByName(SHEET_MEMBERS),memberRow=contactType&&contactValue?findMemberRow_(memberSheet,contactType,contactValue):0;
  const qty=qtyCol?Number(row[qtyCol-1])||0:0,points=debitedCol?Number(row[debitedCol-1])||qty*REWARD_POINTS:qty*REWARD_POINTS;
  if(!memberRow)throw new Error('ไม่พบข้อมูลสมาชิกสำหรับคืนแต้มของออร์เดอร์นี้');
  const current=Number(memberSheet.getRange(memberRow,6).getValue())||0;
  const redeemed=Number(memberSheet.getRange(memberRow,7).getValue())||0;
  memberSheet.getRange(memberRow,6).setValue(current+points);
  memberSheet.getRange(memberRow,7).setValue(Math.max(0,redeemed-qty));
  memberSheet.getRange(memberRow,9).setValue(new Date());
  if(refundedCol)sheet.getRange(rowNo,refundedCol).setValue(true);
  return true;
}

function creditOrderPoints_(db,sheet,rowNo,row){
  const map=orderHeaderMap_(sheet),type=map['Contact Type']?String(row[map['Contact Type']-1]||''):String(row[20]||''),value=map['Contact Value']?String(row[map['Contact Value']-1]||''):String(row[21]||''),orderType=map['Order Type']?String(row[map['Order Type']-1]||'sale'):'sale';
  const creditedCol=map['Points Credited'],awardCol=map['Points Awarded'];
  if(orderType==='redeem'||(creditedCol&&row[creditedCol-1]===true))return;
  const memberSheet=db.getSheetByName(SHEET_MEMBERS),memberRow=type&&value?findMemberRow_(memberSheet,type,value):0;
  if(memberRow){
    const member=memberSheet.getRange(memberRow,1,1,MEMBER_HEADERS.length).getValues()[0];
    const oldSpend=Number(member[4])||0,oldPoints=Number(member[5])||0,remainder=Number(member[9])||0,lifetime=Number(member[12])||0;
    const eligible=remainder+(Number(row[12])||0),gained=Math.floor(eligible/POINTS_PER_BAHT),newRemainder=eligible%POINTS_PER_BAHT;
    memberSheet.getRange(memberRow,5).setValue(oldSpend+(Number(row[12])||0));memberSheet.getRange(memberRow,6).setValue(oldPoints+gained);memberSheet.getRange(memberRow,9).setValue(new Date());memberSheet.getRange(memberRow,10).setValue(newRemainder);memberSheet.getRange(memberRow,13).setValue(lifetime+gained);
    if(awardCol)sheet.getRange(rowNo,awardCol).setValue(gained);
  }
  if(creditedCol)sheet.getRange(rowNo,creditedCol).setValue(true);
}

function processOrderConfirmation_(sheet,rowNo,row){
  const map=orderHeaderMap_(sheet),email=map['Customer Email']?String(row[map['Customer Email']-1]||'').trim():'';
  sheet.getRange(rowNo, map['Status']).setValue(SHOP_CONFIRMED_STATUS);
  sheet.getRange(rowNo, map['Production Synced At']).setValue(new Date());
  syncProductionSheet_();
  const sent=map['Confirmation Email Sent At']?row[map['Confirmation Email Sent At']-1]:'';
  if(email&&!sent){
    try{sendCustomerConfirmationEmail_({email:email,id:row[0],name:row[2],date:row[9],items:JSON.parse(row[5]||'[]'),total:Number(row[14])||0});sheet.getRange(rowNo,map['Confirmation Email Sent At']).setValue(new Date());}
    catch(e){console.error('Customer confirmation email failed: '+e);}
  }
}

function handleStoreSheetEdit(e){
  if(!e||!e.range)return;
  const sheet=e.range.getSheet(),name=sheet.getName(),rowNo=e.range.getRow();if(rowNo<2)return;
  const map=orderHeaderMap_(sheet);
  if(name===SHEET_ORDERS){
    const col=e.range.getColumn(),confirmedCol=map['Confirmed'],deliverCol=map['Delivery Complete'];
    if(col===confirmedCol&&e.value==='TRUE'){
      const row=sheet.getRange(rowNo,1,1,sheet.getLastColumn()).getValues()[0];processOrderConfirmation_(sheet,rowNo,row);return;
    }
    if(col===deliverCol&&e.value==='TRUE'){
      const row=sheet.getRange(rowNo,1,1,sheet.getLastColumn()).getValues()[0],id=String(row[0]||''),ready=orderProductionComplete_(id);
      if(!ready){sheet.getRange(rowNo,deliverCol).setValue(false);SpreadsheetApp.getActive().toast('กรุณาติ๊กผลิตครบทุกบรรทัดในชีต Production ก่อน','SPUTIP',5);return;}
      const area=String(row[6]||''),carrier=map['Carrier']?String(row[map['Carrier']-1]||'').trim():'',tracking=map['Tracking Number']?String(row[map['Tracking Number']-1]||'').trim():'';
      if(area==='ต่างจังหวัด'&&(!carrier||!tracking)){
        sheet.getRange(rowNo,deliverCol).setValue(false);SpreadsheetApp.getActive().toast('กรุณากรอกชื่อขนส่งและเลข Tracking ก่อนติ๊กส่งสำเร็จ','SPUTIP',6);return;
      }
      if(area==='ต่างจังหวัด'&&map['Dispatch Date']&&!row[map['Dispatch Date']-1])sheet.getRange(rowNo,map['Dispatch Date']).setValue(new Date());
      const status=area==='ต่างจังหวัด'?SHOP_SHIPPED_STATUS:SHOP_PICKED_UP_STATUS;
      sheet.getRange(rowNo,map['Status']).setValue(status);
      creditOrderPoints_(getDb_(),sheet,rowNo,row);
      const updated=sheet.getRange(rowNo,1,1,sheet.getLastColumn()).getValues()[0];notifyOrderStatus_(sheet,rowNo,updated,status);return;
    }
    if(col===map['Status']&&e.value!==undefined){
      const status=String(e.value||''),oldStatus=typeof e.oldValue==='undefined'?SHOP_PENDING_STATUS:String(e.oldValue),row=sheet.getRange(rowNo,1,1,sheet.getLastColumn()).getValues()[0],id=String(row[0]||'');
      try{updateOrderStatus_(id,status,map['Seller Message']?String(row[map['Seller Message']-1]||''):'');}
      catch(error){sheet.getRange(rowNo,map['Status']).setValue(oldStatus);SpreadsheetApp.getActive().toast(error.message||'เปลี่ยนสถานะไม่สำเร็จ','SPUTIP',6);}
    }
  }else if(name===SHEET_PRODUCTION){
    if(e.range.getColumn()===9){const orderId=String(sheet.getRange(rowNo,2).getValue()||'');if(orderId)updateOrderProductionStatus_(orderId);}
  }
}

function orderProductionComplete_(orderId){
  const sheet=getDb_().getSheetByName(SHEET_PRODUCTION),rows=sheet.getDataRange().getValues();let found=0;
  for(let i=1;i<rows.length;i++)if(String(rows[i][1])===String(orderId)){found++;if(rows[i][8]!==true)return false;}
  return found>0;
}

function updateOrderProductionStatus_(orderId){
  const db=getDb_(),sheet=db.getSheetByName(SHEET_ORDERS),found=findOrderRow_(sheet,orderId);if(!found)return;
  const ready=orderProductionComplete_(orderId),map=orderHeaderMap_(sheet),row=found.values,old=String(row[map['Status']-1]||'');
  const status=ready?SHOP_READY_STATUS:SHOP_PREPARING_STATUS;
  if(old===SHOP_SHIPPED_STATUS||old===SHOP_PICKED_UP_STATUS||old==='สำเร็จ / รับสินค้าแล้ว'||old==='ยกเลิก')return;
  if(old!==status){sheet.getRange(found.row,map['Status']).setValue(status);const updated=sheet.getRange(found.row,1,1,sheet.getLastColumn()).getValues()[0];notifyOrderStatus_(sheet,found.row,updated,status);}
}

function updateOrderStatus_(orderId,status,sellerMessage){
  const lock=LockService.getScriptLock();lock.waitLock(20000);let result=null;
  try{
    const db=getDb_(),sheet=db.getSheetByName(SHEET_ORDERS),found=findOrderRow_(sheet,orderId);if(!found)throw new Error('ไม่พบออเดอร์');
    const rowNo=found.row,row=found.values,map=orderHeaderMap_(sheet),area=String(row[6]||'');
    const normalized=({'รอตรวจสอบ':'รอตรวจสอบ','ยืนยันแล้ว':SHOP_CONFIRMED_STATUS,'กำลังทำ':SHOP_PREPARING_STATUS,'กำลังจัดเตรียมสินค้า':SHOP_PREPARING_STATUS,'พร้อมรับ/จัดส่ง':SHOP_READY_STATUS,'พร้อมรับสินค้า':SHOP_READY_STATUS,'จัดเตรียมของสำเร็จ รอจัดส่ง':SHOP_READY_STATUS,'สำเร็จ / รับสินค้าแล้ว':area==='ต่างจังหวัด'?SHOP_SHIPPED_STATUS:SHOP_PICKED_UP_STATUS,'จัดส่งสำเร็จแล้ว':SHOP_SHIPPED_STATUS,'รับสินค้าแล้ว':SHOP_PICKED_UP_STATUS,'ยกเลิก':'ยกเลิก'})[String(status||'')];
    if(!normalized)throw new Error('สถานะไม่ถูกต้อง');
    const old=String(row[map['Status']-1]||'');
    if(normalized===SHOP_READY_STATUS&&!orderProductionComplete_(orderId))throw new Error('กรุณาติ๊กผลิตครบทุกบรรทัดในชีต Production ก่อนเปลี่ยนเป็นพร้อมจัดส่ง');
    if(isCompletedStatus_(normalized)){
      if(!orderProductionComplete_(orderId))throw new Error('กรุณาติ๊กผลิตครบทุกบรรทัดในชีต Production ก่อนปิดออร์เดอร์');
      if(area==='ต่างจังหวัด'){
        const carrier=map['Carrier']?String(sheet.getRange(rowNo,map['Carrier']).getValue()||'').trim():'';
        const tracking=map['Tracking Number']?String(sheet.getRange(rowNo,map['Tracking Number']).getValue()||'').trim():'';
        if(!carrier||!tracking)throw new Error('กรุณากรอกชื่อขนส่งและเลข Tracking ก่อนปิดออร์เดอร์');
      }
    }
    if(map['Seller Message']&&String(sellerMessage||'').trim())sheet.getRange(rowNo,map['Seller Message']).setValue(String(sellerMessage).trim().slice(0,1500));
    if(normalized==='ยกเลิก')refundRedeemedPoints_(db,sheet,rowNo,row);
    if(normalized===SHOP_CONFIRMED_STATUS&&map['Confirmed'])sheet.getRange(rowNo,map['Confirmed']).setValue(true);
    if(normalized===SHOP_CONFIRMED_STATUS){
      const fresh=sheet.getRange(rowNo,1,1,sheet.getLastColumn()).getValues()[0];
      processOrderConfirmation_(sheet,rowNo,fresh);
    }else{
      sheet.getRange(rowNo,map['Status']).setValue(normalized);
      if(normalized==='ยกเลิก')syncProductionSheet_();
      if(isCompletedStatus_(normalized)){
        if(map['Delivery Complete'])sheet.getRange(rowNo,map['Delivery Complete']).setValue(true);
        creditOrderPoints_(db,sheet,rowNo,row);
      }
    }
    if(old!==normalized&&normalized!==SHOP_CONFIRMED_STATUS){const updated=sheet.getRange(rowNo,1,1,sheet.getLastColumn()).getValues()[0];notifyOrderStatus_(sheet,rowNo,updated,normalized);}
    result={ok:true,status:normalized,pointsCredited:isCompletedStatus_(normalized)};
  } finally {lock.releaseLock();}
  return result;
}

function sendCustomerConfirmationEmail_(item){
  const lines=(item.items||[]).map(x=>'• '+x.name+' × '+x.qty).join('\n');
  const body=['สวัสดีคุณ '+(item.name||'ลูกค้า')+' ร้าน SPUTIP ยืนยันคำสั่งซื้อของคุณแล้วค่ะ','เลขออร์เดอร์: '+item.id,'วันที่ต้องจัดส่ง/รับสินค้า: '+item.date,'รายการสินค้า:',lines,'ยอดรวม: '+item.total+' บาท','','ร้านกำลังจัดเตรียมสินค้า สามารถตรวจสอบสถานะได้ที่เว็บไซต์ SPUTIP โดยใช้เลขออร์เดอร์และข้อมูลติดต่อเดิม','ขอบคุณที่อุดหนุน SPUTIP ค่ะ'].join('\n');
  MailApp.sendEmail({to:item.email,subject:'[SPUTIP] ยืนยันคำสั่งซื้อ '+item.id,body:body});
}

function sendCustomerStatusEmail_(item){
  const lines=['อัปเดตสถานะคำสั่งซื้อของคุณ','เลขออร์เดอร์: '+item.id,'สถานะล่าสุด: '+item.status,'ยอดรวม: '+item.total+' บาท'];
  if(item.carrier)lines.push('ขนส่ง: '+item.carrier);
  if(item.trackingNumber)lines.push('เลข Tracking: '+item.trackingNumber);
  if(item.trackingLink)lines.push('ติดตามพัสดุ: '+item.trackingLink);
  if(item.message)lines.push('ข้อความจากร้าน: '+item.message);
  lines.push('','ขอบคุณที่สั่งซื้อกับ SPUTIP');
  MailApp.sendEmail({to:item.email,subject:'[SPUTIP] อัปเดตคำสั่งซื้อ '+item.id+' — '+item.status,body:lines.join('\n')});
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


/** Run once and authorize Gmail/trigger access to process seller email replies every 5 minutes. */
function setupSellerReplyTrigger(){
  const triggers=ScriptApp.getProjectTriggers();
  if(!triggers.some(t=>t.getHandlerFunction()==='processSellerReplies'))ScriptApp.newTrigger('processSellerReplies').timeBased().everyMinutes(5).create();
  return 'ตั้งค่าตรวจอีเมลตอบกลับของร้านทุก 5 นาทีแล้ว';
}

function processSellerReplies(){
  const props=PropertiesService.getScriptProperties(),threads=GmailApp.search('from:me subject:SPUTIP newer_than:30d',0,50);
  let updated=0;
  threads.forEach(thread=>thread.getMessages().forEach(message=>{
    const subject=message.getSubject()||'';if(!/^(re|fw|fwd|ตอบกลับ|ส่งต่อ)\s*:/i.test(subject))return;
    const messageId=message.getId(),seenKey='SPUTIP_SELLER_REPLY_'+messageId;if(props.getProperty(seenKey))return;
    const m=subject.match(/(ST[A-Z0-9]{6,}|[a-z0-9]+(?:_[a-z0-9]+)*_\d{2,})/i);if(!m)return;
    let body=String(message.getPlainBody()||'');
    body=body.split(/\n(?:On .+wrote:|ในวันที่ .+เขียนว่า:)/i)[0].split(/\n>+/)[0];
    const first=(body.split(/\r?\n/).map(x=>x.trim()).filter(Boolean)[0]||'').replace(/^STATUS\s*:\s*/i,'').toUpperCase();
    const map={CONFIRM:'ยืนยันแล้ว',CONFIRMED:'ยืนยันแล้ว',YES:'ยืนยันแล้ว',PREPARING:'กำลังทำ',MAKING:'กำลังทำ',READY:'พร้อมรับ/จัดส่ง',COMPLETED:'สำเร็จ / รับสินค้าแล้ว',COMPLETE:'สำเร็จ / รับสินค้าแล้ว',DONE:'สำเร็จ / รับสินค้าแล้ว',CANCEL:'ยกเลิก',CANCELLED:'ยกเลิก'};
    const status=map[first];if(!status)return;
    const msgMatch=body.match(/MESSAGE\s*:\s*([\s\S]*)/i),sellerMessage=msgMatch?msgMatch[1].trim().slice(0,1500):'';
    updateOrderStatus_(m[1],status,sellerMessage);
    props.setProperty(seenKey,'1');message.markRead();updated++;
  }));
  return {updated:updated};
}
