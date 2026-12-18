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
  'Confirmed','Order ID','Desired Date','Customer Name','Contact Type','Contact Value','Items Summary',
  'Area','Pickup','Address','Subtotal','Shipping','Total','Payment','Slip URL','Status','Seller Message',
  'Carrier','Tracking Number','Dispatch Date','Tracking Link','Production Created',
  'Created At','Phone','Instagram','Items JSON','Note','Member ID','Points Awarded','Points Credited',
  'Customer Email','Tier Consent','Order Type','Redeem Qty','Request Key','Points Debited','Points Refunded','Contact Key'
];
const MEMBER_HEADERS = [
  'Member ID','Name','Instagram','Phone','Lifetime Spend','Points',
  'Redeemed','Created At','Updated At','Point Remainder','Contact Type','Contact Value','Lifetime Points','Tier Consent','Email','Contact Key'
];
const PRODUCT_HEADERS = ['Name','Price','Description','Active'];
const PRODUCTION_HEADERS = ['วันที่ต้องจัดส่ง','เลขออร์เดอร์','ชื่อลูกค้า','วิธีรับสินค้า','รสชาติ','จำนวนชิ้น','ทำเสร็จแล้ว','วันที่ทำเสร็จ','Production Key'];
const TRACKING_HEADERS = ["วันที่ต้องส่ง / นัดรับ","รวม Original Cookie","รวม S'more Cookie","รวม Nutella Cookie","รวม Matcha Cookie","รวมจำนวนชิ้น","จำนวนออร์เดอร์"];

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

  const orderSheet = ensureSheet_(ss,SHEET_ORDERS,ORDER_HEADERS);
  ensureSheet_(ss,SHEET_MEMBERS,MEMBER_HEADERS);
  const productSheet = ensureSheet_(ss,SHEET_PRODUCTS,PRODUCT_HEADERS);
  const productionSheet = ensureSheet_(ss,SHEET_PRODUCTION,PRODUCTION_HEADERS);
  seedProductPrices_(productSheet);
  setupOrderSheets_(ss,orderSheet,productionSheet);
  ss.setActiveSheet(orderSheet);
  const membersTab=ss.getSheetByName(SHEET_MEMBERS),productsTab=ss.getSheetByName(SHEET_PRODUCTS);
  if(membersTab&&!membersTab.isSheetHidden())membersTab.hideSheet();
  if(productsTab&&!productsTab.isSheetHidden())productsTab.hideSheet();
  // Bring previously confirmed orders into the production queue once, without duplicating tasks.
  const orderMap=headerMap_(orderSheet);
  if(orderSheet.getLastRow()>1){
    for(let r=2;r<=orderSheet.getLastRow();r++){
      if(isChecked_(orderSheet.getRange(r,orderMap['Confirmed']).getValue())&&!isChecked_(orderSheet.getRange(r,orderMap['Production Created']).getValue()))createProductionTasksForOrder_(ss,r);
    }
  }
  ensureSheetEditTrigger_(ss);
  return {spreadsheetUrl:ss.getUrl(),slipFolderUrl:folder.getUrl(),message:'SPUTIP database and two order-management sheets are ready.'};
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
    if(header==='Confirmed'){
      const si=oldHeaders.indexOf('Status');
      return si>=0 && ['ยืนยันแล้ว','กำลังทำ','ทำเสร็จแล้ว รอจัดส่ง','ทำเสร็จแล้ว รอรับสินค้า','จัดส่งแล้ว','สำเร็จ / รับสินค้าแล้ว'].includes(String(oldRow[si]||''));
    }
    if(header==='Items Summary'){
      const ii=oldHeaders.indexOf('Items JSON');
      if(ii>=0){try{return JSON.parse(oldRow[ii]||'[]').map(x=>String(x.name||'')+' × '+(Number(x.qty)||0)).join(', ');}catch(ignore){}}
      return '';
    }
    if(header==='Production Created')return false;
    if(header==='Carrier'||header==='Tracking Number'||header==='Tracking Link')return '';
    if(header==='Dispatch Date')return '';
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

function setupOrderSheets_(ss,orders,production){
  const brown='#6B504D',cream='#FFF5D9',pink='#F8D8E5',blue='#C9E5F1';
  [orders,production].forEach(sheet=>{
    sheet.setFrozenRows(1);
    const lastCol=sheet.getLastColumn();
    if(lastCol){sheet.getRange(1,1,1,lastCol).setBackground(brown).setFontColor(cream).setFontWeight('bold').setWrap(true);}
    sheet.setRowHeight(1,34);
    sheet.getDataRange().setVerticalAlignment('middle');
    sheet.getDataRange().setWrap(true);
  });
  const oh=orders.getRange(1,1,1,orders.getLastColumn()).getValues()[0].map(String);
  const confirmedCol=oh.indexOf('Confirmed')+1,createdCol=oh.indexOf('Production Created')+1,statusCol=oh.indexOf('Status')+1;
  const checkboxRule=SpreadsheetApp.newDataValidation().requireCheckbox().build();
  if(confirmedCol>0&&orders.getMaxRows()>1)orders.getRange(2,confirmedCol,orders.getMaxRows()-1,1).setDataValidation(checkboxRule);
  if(createdCol>0&&orders.getMaxRows()>1)orders.getRange(2,createdCol,orders.getMaxRows()-1,1).setDataValidation(checkboxRule);
  if(statusCol>0){
    const rule=SpreadsheetApp.newDataValidation().requireValueInList(['รอตรวจสอบ','ยืนยันแล้ว','กำลังทำ','ทำเสร็จแล้ว รอจัดส่ง','ทำเสร็จแล้ว รอรับสินค้า','จัดส่งแล้ว','สำเร็จ / รับสินค้าแล้ว','ยกเลิก'],true).setAllowInvalid(false).build();
    if(orders.getMaxRows()>1)orders.getRange(2,statusCol,orders.getMaxRows()-1,1).setDataValidation(rule);
  }
  const carrierCol=oh.indexOf('Carrier')+1;
  if(carrierCol>0){
    const carrierRule=SpreadsheetApp.newDataValidation().requireValueInList(['Flash Express','J&T Express','ไปรษณีย์ไทย','KEX Express','Best Express','อื่นๆ'],true).setAllowInvalid(true).build();
    if(orders.getMaxRows()>1)orders.getRange(2,carrierCol,orders.getMaxRows()-1,1).setDataValidation(carrierRule);
  }
  const ph=production.getRange(1,1,1,production.getLastColumn()).getValues()[0].map(String),doneCol=ph.indexOf('ทำเสร็จแล้ว')+1;
  if(doneCol>0&&production.getMaxRows()>1)production.getRange(2,doneCol,production.getMaxRows()-1,1).setDataValidation(checkboxRule);
  if(orders.getFilter())orders.getFilter().remove();
  orders.getRange(1,1,Math.min(orders.getMaxRows(),2000),21).createFilter();
  if(production.getFilter())production.getFilter().remove();
  production.getRange(1,1,Math.min(production.getMaxRows(),2000),8).createFilter();
  orders.setTabColor(pink);production.setTabColor(blue);
  orders.setFrozenColumns(2);
  [85,190,125,135,105,150,220,125,135,230,90,90,95,125,175,160,250,135,165,125,230].forEach((w,i)=>orders.setColumnWidth(i+1,w));
  if(orders.getMaxColumns()>21)orders.hideColumns(22,orders.getMaxColumns()-21);
  [125,180,130,155,160,95,105,125,120].forEach((w,i)=>production.setColumnWidth(i+1,w));
  production.hideColumns(9);
  production.getRange(1,11,1,TRACKING_HEADERS.length).setValues([TRACKING_HEADERS]).setBackground(brown).setFontColor(cream).setFontWeight('bold').setWrap(true);
  production.setColumnWidth(11,125);for(let c=12;c<=17;c++)production.setColumnWidth(c,115);
  refreshProductionSummary_(ss);
}

function ensureSheetEditTrigger_(ss){
  const triggers=ScriptApp.getProjectTriggers();
  // Retire the old email-reply polling trigger; order management now happens in Sheets.
  triggers.filter(t=>t.getHandlerFunction()==='processSellerReplies').forEach(t=>ScriptApp.deleteTrigger(t));
  if(!triggers.some(t=>t.getHandlerFunction()==='handleSputipSheetEdit')){
    ScriptApp.newTrigger('handleSputipSheetEdit').forSpreadsheet(ss).onEdit().create();
  }
}

function headerMap_(sheet){
  const headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(v=>String(v||''));
  const map={};headers.forEach((h,i)=>map[h]=i+1);return map;
}

function isChecked_(value){return value===true||String(value).toUpperCase()==='TRUE'||String(value).toLowerCase()==='ใช่';}

function createProductionTasksForOrder_(ss,orderRow){
  const orders=ss.getSheetByName(SHEET_ORDERS),production=ss.getSheetByName(SHEET_PRODUCTION),h=headerMap_(orders);
  const id=String(orders.getRange(orderRow,h['Order ID']).getValue()||'');
  if(!id)return;
  if(isChecked_(orders.getRange(orderRow,h['Production Created']).getValue()))return;
  let items=[];try{items=JSON.parse(orders.getRange(orderRow,h['Items JSON']).getValue()||'[]');}catch(e){}
  const name=String(orders.getRange(orderRow,h['Customer Name']).getValue()||'');
  const area=String(orders.getRange(orderRow,h['Area']).getValue()||'');
  const pickup=String(orders.getRange(orderRow,h['Pickup']).getValue()||'');
  const desired=orders.getRange(orderRow,h['Desired Date']).getValue();
  const method=area==='ต่างจังหวัด'?'จัดส่งต่างจังหวัด':('รับสินค้า: '+pickup);
  const existing=production.getLastRow()>1?production.getRange(2,9,production.getLastRow()-1,1).getValues().flat().map(String):[];
  const rows=[];
  items.forEach(item=>{
    const product=String(item.name||'');const qty=Math.max(0,Math.floor(Number(item.qty)||0));
    const key=id+'|'+product;
    if(product&&qty>0&&!existing.includes(key))rows.push([desired,id,name,method,product,qty,false,'',key]);
  });
  if(rows.length){
    const start=production.getLastRow()+1;
    production.getRange(start,1,rows.length,PRODUCTION_HEADERS.length).setValues(rows);
    production.getRange(start,7,rows.length,1).insertCheckboxes();
    production.getRange(start,1,rows.length,PRODUCTION_HEADERS.length).setVerticalAlignment('middle').setWrap(true);
    if(production.getLastRow()>2)production.getRange(2,1,production.getLastRow()-1,PRODUCTION_HEADERS.length).sort([{column:1,ascending:true},{column:2,ascending:true},{column:5,ascending:true}]);
  }
  orders.getRange(orderRow,h['Production Created']).setValue(true);
  orders.getRange(orderRow,h['Status']).setValue('ยืนยันแล้ว');
  refreshProductionSummary_(ss);
}

function findOrderRowById_(sheet,orderId){
  if(sheet.getLastRow()<2)return 0;
  const h=headerMap_(sheet),vals=sheet.getRange(2,h['Order ID'],sheet.getLastRow()-1,1).getValues();
  for(let i=0;i<vals.length;i++)if(String(vals[i][0]).toLowerCase()===String(orderId).toLowerCase())return i+2;
  return 0;
}

function updateProductionStatusForOrder_(ss,orderId){
  const orders=ss.getSheetByName(SHEET_ORDERS),production=ss.getSheetByName(SHEET_PRODUCTION),oh=headerMap_(orders);
  const orderRow=findOrderRowById_(orders,orderId);if(!orderRow)return;
  const oldStatus=String(orders.getRange(orderRow,oh['Status']).getValue()||'');
  if(oldStatus==='ยกเลิก')return;
  const last=production.getLastRow();let tasks=[];
  if(last>1)tasks=production.getRange(2,1,last-1,PRODUCTION_HEADERS.length).getValues().filter(r=>String(r[1])===String(orderId));
  if(!tasks.length)return;
  const allDone=tasks.every(r=>isChecked_(r[6]));
  const area=String(orders.getRange(orderRow,oh['Area']).getValue()||'');
  const nextStatus=allDone?(area==='ต่างจังหวัด'?'ทำเสร็จแล้ว รอจัดส่ง':'ทำเสร็จแล้ว รอรับสินค้า'):'กำลังทำ';
  orders.getRange(orderRow,oh['Status']).setValue(nextStatus);
  if(nextStatus!==oldStatus)notifyCustomerForSheetOrder_(ss,orderRow);
}

function refreshProductionSummary_(ss){
  const production=ss.getSheetByName(SHEET_PRODUCTION),orders=ss.getSheetByName(SHEET_ORDERS);
  if(!production)return;
  const summaryStart=11,summaryWidth=TRACKING_HEADERS.length;
  if(production.getMaxRows()>1)production.getRange(2,summaryStart,production.getMaxRows()-1,summaryWidth).clearContent();
  production.getRange(1,summaryStart,1,summaryWidth).setValues([TRACKING_HEADERS]);
  const statusById={};
  if(orders&&orders.getLastRow()>1){const oh=headerMap_(orders),data=orders.getDataRange().getValues();data.slice(1).forEach(r=>statusById[String(r[oh['Order ID']-1])]=String(r[oh['Status']-1]||''));}
  if(production.getLastRow()<2)return;
  const data=production.getRange(2,1,production.getLastRow()-1,PRODUCTION_HEADERS.length).getValues(),groups={};
  data.forEach(r=>{
    const date=r[0],id=String(r[1]||''),product=String(r[4]||''),qty=Number(r[5])||0;
    if(!date||!id||!product||statusById[id]==='ยกเลิก')return;
    const dateKey=date instanceof Date?Utilities.formatDate(date,Session.getScriptTimeZone(),'yyyy-MM-dd'):String(date);
    if(!groups[dateKey])groups[dateKey]={date:dateKey,products:{},orders:{},total:0};
    groups[dateKey].products[product]=(groups[dateKey].products[product]||0)+qty;groups[dateKey].orders[id]=true;groups[dateKey].total+=qty;
  });
  const rows=Object.keys(groups).sort().map(key=>{const g=groups[key];return [g.date,g.products['Original Cookie']||0,g.products["S'more Cookie"]||0,g.products['Nutella Cookie']||0,g.products['Matcha Cookie']||0,g.total,Object.keys(g.orders).length];});
  if(rows.length)production.getRange(2,summaryStart,rows.length,summaryWidth).setValues(rows);
}

function removeProductionTasksForOrder_(ss,orderId){
  const production=ss.getSheetByName(SHEET_PRODUCTION);
  if(!production||production.getLastRow()<2)return;
  const last=production.getLastRow(),ids=production.getRange(2,2,last-1,1).getValues();
  for(let i=ids.length-1;i>=0;i--)if(String(ids[i][0])===String(orderId))production.deleteRow(i+2);
  refreshProductionSummary_(ss);
}

function updateProductionDateForOrder_(ss,orderId,newDate){
  const production=ss.getSheetByName(SHEET_PRODUCTION);
  if(!production||production.getLastRow()<2)return;
  const last=production.getLastRow(),rows=production.getRange(2,1,last-1,PRODUCTION_HEADERS.length).getValues();
  rows.forEach((row,i)=>{if(String(row[1])===String(orderId))production.getRange(i+2,1).setValue(newDate);});
  if(production.getLastRow()>2)production.getRange(2,1,production.getLastRow()-1,PRODUCTION_HEADERS.length).sort([{column:1,ascending:true},{column:2,ascending:true},{column:5,ascending:true}]);
  refreshProductionSummary_(ss);
}

function refundRedeemForSheetOrder_(ss,orderRow){
  const orders=ss.getSheetByName(SHEET_ORDERS),h=headerMap_(orders);
  if(String(orders.getRange(orderRow,h['Order Type']).getValue()||'sale')!=='redeem')return;
  if(isChecked_(orders.getRange(orderRow,h['Points Refunded']).getValue()))return;
  const type=String(orders.getRange(orderRow,h['Contact Type']).getValue()||''),value=String(orders.getRange(orderRow,h['Contact Value']).getValue()||'');
  const memberSheet=ss.getSheetByName(SHEET_MEMBERS),memberRow=type&&value?findMemberRow_(memberSheet,type,value):0;
  if(memberRow){
    const points=Number(orders.getRange(orderRow,h['Points Debited']).getValue())||0,qty=Number(orders.getRange(orderRow,h['Redeem Qty']).getValue())||0;
    memberSheet.getRange(memberRow,6).setValue((Number(memberSheet.getRange(memberRow,6).getValue())||0)+points);
    memberSheet.getRange(memberRow,7).setValue(Math.max(0,(Number(memberSheet.getRange(memberRow,7).getValue())||0)-qty));
  }
  orders.getRange(orderRow,h['Points Refunded']).setValue(true);
}

function creditPointsForSheetOrder_(ss,orderRow){
  const orders=ss.getSheetByName(SHEET_ORDERS),h=headerMap_(orders),status=String(orders.getRange(orderRow,h['Status']).getValue()||'');
  if(status!=='สำเร็จ / รับสินค้าแล้ว')return;
  if(isChecked_(orders.getRange(orderRow,h['Points Credited']).getValue()))return;
  const type=String(orders.getRange(orderRow,h['Contact Type']).getValue()||'');
  const value=String(orders.getRange(orderRow,h['Contact Value']).getValue()||'');
  const orderType=String(orders.getRange(orderRow,h['Order Type']).getValue()||'sale');
  if(orderType!=='redeem'&&type&&value){
    const memberSheet=ss.getSheetByName(SHEET_MEMBERS),memberRow=findMemberRow_(memberSheet,type,value);
    if(memberRow){
      const m=memberSheet.getRange(memberRow,1,1,MEMBER_HEADERS.length).getValues()[0];
      const subtotal=Number(orders.getRange(orderRow,h['Subtotal']).getValue())||0;
      const eligible=(Number(m[9])||0)+subtotal,gained=Math.floor(eligible/POINTS_PER_BAHT),remainder=eligible%POINTS_PER_BAHT;
      memberSheet.getRange(memberRow,5).setValue((Number(m[4])||0)+subtotal);
      memberSheet.getRange(memberRow,6).setValue((Number(m[5])||0)+gained);
      memberSheet.getRange(memberRow,9).setValue(new Date());
      memberSheet.getRange(memberRow,10).setValue(remainder);
      memberSheet.getRange(memberRow,13).setValue((Number(m[12])||0)+gained);
      orders.getRange(orderRow,h['Points Awarded']).setValue(gained);
    }
  }
  orders.getRange(orderRow,h['Points Credited']).setValue(true);
}

function handleSputipSheetEdit(e){
  if(!e||!e.range)return;
  const sheet=e.range.getSheet(),name=sheet.getName(),row=e.range.getRow(),col=e.range.getColumn();
  if(row<2)return;
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const ss=sheet.getParent(),h=headerMap_(sheet),edited=Object.keys(h).find(k=>h[k]===col);
    if(name===SHEET_ORDERS){
      if(edited==='Confirmed'&&isChecked_(e.range.getValue())){
        const oldStatus=String(sheet.getRange(row,h['Status']).getValue()||'');
        createProductionTasksForOrder_(ss,row);
        if(String(sheet.getRange(row,h['Status']).getValue()||'')!==oldStatus)notifyCustomerForSheetOrder_(ss,row);
      }
      if(edited==='Desired Date'&&isChecked_(sheet.getRange(row,h['Production Created']).getValue())){
        updateProductionDateForOrder_(ss,String(sheet.getRange(row,h['Order ID']).getValue()||''),e.range.getValue());
      }
      if(['Carrier','Tracking Number','Dispatch Date','Tracking Link'].includes(edited)){
        const oldStatus=String(sheet.getRange(row,h['Status']).getValue()||'');
        const carrier=String(sheet.getRange(row,h['Carrier']).getValue()||'').trim();
        const track=String(sheet.getRange(row,h['Tracking Number']).getValue()||'').trim();
        const dispatch=sheet.getRange(row,h['Dispatch Date']).getValue();
        if(carrier&&track&&dispatch){
          sheet.getRange(row,h['Status']).setValue('จัดส่งแล้ว');
          if(oldStatus!=='จัดส่งแล้ว')notifyCustomerForSheetOrder_(ss,row);
        }
      }
      if(edited==='Seller Message')notifyCustomerForSheetOrder_(ss,row);
      if(edited==='Status'){
        const nextStatus=String(e.range.getValue()||''),oldStatus=String(e.oldValue||'');
        if(nextStatus==='สำเร็จ / รับสินค้าแล้ว')creditPointsForSheetOrder_(ss,row);
        if(nextStatus==='ยกเลิก'){
          refundRedeemForSheetOrder_(ss,row);
          removeProductionTasksForOrder_(ss,String(sheet.getRange(row,h['Order ID']).getValue()||''));
          sheet.getRange(row,h['Confirmed']).setValue(false);
          sheet.getRange(row,h['Production Created']).setValue(false);
        }
        if(nextStatus!==oldStatus)notifyCustomerForSheetOrder_(ss,row);
        refreshProductionSummary_(ss);
      }
    }else if(name===SHEET_PRODUCTION&&edited==='ทำเสร็จแล้ว'){
      const checked=isChecked_(e.range.getValue()),doneAtCol=h['วันที่ทำเสร็จ'];
      sheet.getRange(row,doneAtCol).setValue(checked?new Date():'');
      const orderId=String(sheet.getRange(row,h['เลขออร์เดอร์']).getValue()||'');
      if(orderId)updateProductionStatusForOrder_(ss,orderId);
      refreshProductionSummary_(ss);
    }
  }finally{lock.releaseLock();}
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
    sheet.getRange(row,14).setValue(tierConsent===true);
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
  const idIndex=headers.indexOf('Order ID'),keyIndex=headers.indexOf('Contact Key'),typeIndex=headers.indexOf('Contact Type'),valueIndex=headers.indexOf('Contact Value');
  let maxSeq=0;
  for(let i=1;i<values.length;i++){
    const row=values[i];let matches=false;
    if(keyIndex>=0&&row[keyIndex])matches=String(row[keyIndex])===key;
    else if(typeIndex>=0&&valueIndex>=0&&row[typeIndex]&&row[valueIndex]){try{matches=contactKey_(row[typeIndex],row[valueIndex])===key;}catch(ignore){}}
    if(matches){const m=String(row[idIndex]||'').match(/_(\d+)$/);if(m)maxSeq=Math.max(maxSeq,Number(m[1])||0);}
  }
  const normalized=normalizeContactValue_(type,value);
  let base='';
  if(type==='instagram')base='@'+normalized.replace(/[^a-z0-9._-]/g,'').slice(0,35);
  else if(type==='phone')base=normalized.replace(/\D/g,'');
  else base=normalized.replace(/^@/,'').replace(/[^a-z0-9._-]/g,'').slice(0,40)||'line';
  if(!base)base=type;
  const ids=new Set(values.slice(1).map(r=>String(r[idIndex]||'')));
  let seq=maxSeq+1,id=base+'_'+String(seq).padStart(2,'0');
  while(ids.has(id)){seq++;id=base+'_'+String(seq).padStart(2,'0');}
  return id;
}

function appendOrderRecord_(record){
  const sheet=getDb_().getSheetByName(SHEET_ORDERS),headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(String);
  const requestKey=String(record.requestKey||'').trim();
  if(requestKey){
    const rows=sheet.getDataRange().getValues(),reqIdx=headers.indexOf('Request Key'),idIdx=headers.indexOf('Order ID'),totalIdx=headers.indexOf('Total'),subtotalIdx=headers.indexOf('Subtotal'),shippingIdx=headers.indexOf('Shipping'),statusIdx=headers.indexOf('Status');
    if(reqIdx>=0){for(let i=1;i<rows.length;i++)if(String(rows[i][reqIdx]||'')===requestKey){return {id:rows[i][idIdx],total:Number(rows[i][totalIdx])||0,subtotal:Number(rows[i][subtotalIdx])||0,shipping:Number(rows[i][shippingIdx])||0,status:rows[i][statusIdx],duplicate:true};}}
  }
  const id=makeContactOrderId_(sheet,record.contactType,record.contactValue);
  const values={
    'Confirmed':false,'Order ID':id,'Desired Date':record.desiredDate,'Customer Name':record.name,
    'Contact Type':record.contactType,'Contact Value':record.contactValue,
    'Items Summary':(record.items||[]).map(item=>String(item.name)+' × '+Number(item.qty||0)).join(', '),
    'Area':record.area,'Pickup':record.pickup||'','Address':record.address||'',
    'Subtotal':record.subtotal,'Shipping':record.shipping,'Total':record.total,'Payment':record.payment,
    'Slip URL':record.slipUrl||'','Status':'รอตรวจสอบ','Seller Message':record.sellerMessage||'',
    'Carrier':'','Tracking Number':'','Dispatch Date':'','Tracking Link':'','Production Created':false,
    'Created At':new Date(),'Phone':record.contactType==='phone'?record.contactValue:'',
    'Instagram':record.contactType==='instagram'?record.contactValue:'','Items JSON':JSON.stringify(record.items),
    'Note':record.note||'','Member ID':record.memberId,'Points Awarded':0,'Points Credited':false,
    'Customer Email':record.email||'','Tier Consent':!!record.tierConsent,'Order Type':record.orderType||'sale',
    'Redeem Qty':Number(record.redeemQty)||0,'Request Key':requestKey,'Points Debited':Number(record.pointsDebited)||0,
    'Points Refunded':false,'Contact Key':contactKey_(record.contactType,record.contactValue)
  };
  sheet.appendRow(headers.map(header=>Object.prototype.hasOwnProperty.call(values,header)?values[header]:''));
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
      if(idx>=0){const found=rows.slice(1).find(row=>String(row[idx]||'')===requestKey);if(found)return {id:found[heads.indexOf('Order ID')],total:Number(found[heads.indexOf('Total')])||0,subtotal:Number(found[heads.indexOf('Subtotal')])||0,shipping:Number(found[heads.indexOf('Shipping')])||0,memberId:found[heads.indexOf('Member ID')],status:found[heads.indexOf('Status')],duplicate:true};}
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
  const sheetUrl=getDb_().getUrl();
  const body=[
    'มีคำสั่งซื้อใหม่เข้ามาในร้าน SPUTIP','เลขออร์เดอร์: '+order.id,'ชื่อลูกค้า: '+order.name,
    'ช่องทางติดต่อ ('+order.contactType+'): '+order.contactValue,'อีเมลลูกค้า: '+(order.email||'ไม่ได้ให้ไว้'),'','รายการสินค้า:',itemLines,'',
    'พื้นที่รับสินค้า: '+order.area,'จุดรับสินค้า: '+(order.pickup||'-'),'ที่อยู่จัดส่ง: '+(order.address||'-'),
    'วันที่ต้องจัดส่ง / รับสินค้า: '+order.desiredDate,'หมายเหตุ: '+(order.note||'-'),'วิธีชำระเงิน: '+order.payment,
    'ค่าสินค้า: '+order.subtotal+' บาท','ค่าจัดส่ง: '+order.shipping+' บาท','ยอดรวม: '+order.total+' บาท','สลิป: '+(order.slipUrl||'ไม่มี / ชำระเงินสด'),' ',
    'จัดการออร์เดอร์ใน Google Sheets: '+sheetUrl,
    '1) ไปที่แท็บ Orders แล้วติ๊ก Confirmed เพื่อยืนยันออร์เดอร์',
    '2) รายการคุกกี้จะแสดงในแท็บ Production แยกตามวันที่ต้องจัดส่ง',
    '3) ติ๊กช่อง ทำเสร็จแล้ว เมื่อผลิตครบทุกชิ้นของออร์เดอร์นั้น',
    '4) เมื่อจัดส่ง ให้กรอก Carrier, Tracking Number และ Dispatch Date ในแถวออร์เดอร์'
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
  const type=normalizeContactType_(contactType),key=contactKey_(type,contactValue),sheet=getDb_().getSheetByName(SHEET_ORDERS),values=sheet.getDataRange().getValues(),heads=values[0].map(String),ix=name=>heads.indexOf(name);
  const result=[];
  for(let i=1;i<values.length;i++){
    const row=values[i];let match=false;
    if(ix('Contact Key')>=0&&row[ix('Contact Key')])match=String(row[ix('Contact Key')])===key;
    else if(ix('Contact Type')>=0&&ix('Contact Value')>=0&&row[ix('Contact Type')]&&row[ix('Contact Value')]){try{match=contactKey_(row[ix('Contact Type')],row[ix('Contact Value')])===key;}catch(ignore){}}
    if(!match){if(type==='instagram'&&row[ix('Instagram')]){try{match=contactKey_('instagram',row[ix('Instagram')])===key;}catch(ignore){}}if(type==='phone'&&row[ix('Phone')]){try{match=contactKey_('phone',row[ix('Phone')])===key;}catch(ignore){}}}
    if(!match)continue;
    let items=[];try{items=JSON.parse(row[ix('Items JSON')]||'[]');}catch(ignore){}
    result.push({id:String(row[ix('Order ID')]),createdAt:row[ix('Created At')],items:items,total:Number(row[ix('Total')])||0,subtotal:Number(row[ix('Subtotal')])||0,shipping:Number(row[ix('Shipping')])||0,area:row[ix('Area')],pickup:row[ix('Pickup')],date:row[ix('Desired Date')],status:row[ix('Status')],points:Number(row[ix('Points Awarded')])||0,sellerMessage:String(row[ix('Seller Message')]||''),orderType:row[ix('Order Type')]||'sale',carrier:String(row[ix('Carrier')]||''),trackingNumber:String(row[ix('Tracking Number')]||''),dispatchDate:row[ix('Dispatch Date')]||'',trackingLink:String(row[ix('Tracking Link')]||'')});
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
  const db=getDb_(),orders=db.getSheetByName(SHEET_ORDERS).getDataRange().getValues(),oh=orders[0].map(String),members=db.getSheetByName(SHEET_MEMBERS).getDataRange().getValues(),ix=name=>oh.indexOf(name);
  const completed='สำเร็จ / รับสินค้าแล้ว',popular={};
  for(let i=1;i<orders.length;i++){
    const row=orders[i];if(String(row[ix('Status')])!==completed)continue;
    if(ix('Order Type')>=0&&String(row[ix('Order Type')]||'sale')!=='sale')continue;
    let items=[];try{items=JSON.parse(row[ix('Items JSON')]||'[]');}catch(ignore){}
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
    if(requestKey&&reqIdx>=0){const old=rows.slice(1).find(r=>String(r[reqIdx]||'')===requestKey);if(old)return {id:old[heads.indexOf('Order ID')],total:Number(old[heads.indexOf('Total')])||0,points:points,duplicate:true};}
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
  const type=normalizeContactType_(contactType),key=contactKey_(type,contactValue),sheet=getDb_().getSheetByName(SHEET_ORDERS),values=sheet.getDataRange().getValues(),headers=values[0].map(v=>String(v||'')),ix=name=>headers.indexOf(name);
  for(let i=1;i<values.length;i++){
    const row=values[i];if(String(row[ix('Order ID')]).toLowerCase()!==String(orderId).trim().toLowerCase())continue;
    let matches=false;if(ix('Contact Key')>=0&&row[ix('Contact Key')])matches=String(row[ix('Contact Key')])===key;
    else if(ix('Contact Type')>=0&&ix('Contact Value')>=0&&row[ix('Contact Type')]&&row[ix('Contact Value')]){try{matches=contactKey_(row[ix('Contact Type')],row[ix('Contact Value')])===key;}catch(ignore){}}
    if(!matches&&type==='instagram'&&row[ix('Instagram')]){try{matches=contactKey_('instagram',row[ix('Instagram')])===key;}catch(ignore){}}
    if(!matches&&type==='phone'&&row[ix('Phone')]){try{matches=contactKey_('phone',row[ix('Phone')])===key;}catch(ignore){}}
    if(!matches)throw new Error('ข้อมูลติดต่อไม่ตรงกับคำสั่งซื้อนี้');
    let items=[];try{items=JSON.parse(row[ix('Items JSON')]||'[]');}catch(ignore){}
    return {id:row[ix('Order ID')],status:row[ix('Status')],date:row[ix('Desired Date')],createdAt:row[ix('Created At')],total:Number(row[ix('Total')])||0,subtotal:Number(row[ix('Subtotal')])||0,shipping:Number(row[ix('Shipping')])||0,payment:row[ix('Payment')],items:items,area:row[ix('Area')],pickup:row[ix('Pickup')],sellerMessage:String(row[ix('Seller Message')]||''),orderType:row[ix('Order Type')]||'sale',carrier:String(row[ix('Carrier')]||''),trackingNumber:String(row[ix('Tracking Number')]||''),dispatchDate:row[ix('Dispatch Date')]||'',trackingLink:String(row[ix('Tracking Link')]||'')};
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
  requireAdmin_(token);const db=getDb_(),orderRows=db.getSheetByName(SHEET_ORDERS).getDataRange().getValues(),oh=orderRows[0].map(String),memberRows=db.getSheetByName(SHEET_MEMBERS).getDataRange().getValues(),oi=name=>oh.indexOf(name);
  const orders=orderRows.slice(1).reverse().map(row=>({id:row[oi('Order ID')],createdAt:row[oi('Created At')],name:row[oi('Customer Name')],phone:row[oi('Phone')],instagram:row[oi('Instagram')],items:JSON.parse(row[oi('Items JSON')]||'[]'),area:row[oi('Area')],pickup:row[oi('Pickup')],address:row[oi('Address')],date:row[oi('Desired Date')],note:row[oi('Note')],payment:row[oi('Payment')],subtotal:Number(row[oi('Subtotal')])||0,shipping:Number(row[oi('Shipping')])||0,total:Number(row[oi('Total')])||0,slipUrl:row[oi('Slip URL')],status:row[oi('Status')],memberId:row[oi('Member ID')],pointsAwarded:Number(row[oi('Points Awarded')])||0,pointsCredited:row[oi('Points Credited')]===true,contactType:row[oi('Contact Type')]||'',contactValue:row[oi('Contact Value')]||'',email:row[oi('Customer Email')]||'',tierConsent:row[oi('Tier Consent')]===true,sellerMessage:row[oi('Seller Message')]||'',orderType:row[oi('Order Type')]||'sale',redeemQty:Number(row[oi('Redeem Qty')])||0,confirmed:row[oi('Confirmed')]===true,carrier:row[oi('Carrier')]||'',trackingNumber:row[oi('Tracking Number')]||'',dispatchDate:row[oi('Dispatch Date')]||'',trackingLink:row[oi('Tracking Link')]||''}));
  const members=memberRows.slice(1).map(row=>({id:row[0],name:row[1],instagram:row[2],phone:row[3],spend:Number(row[4])||0,points:Number(row[5])||0,redeemed:Number(row[6])||0,contactType:row[10]||'',contactValue:row[11]||'',lifetimePoints:Number(row[12])||0,tierConsent:row[13]===true,email:row[14]||''}));
  return {orders:orders,members:members,products:allProducts_()};
}

function apiAdminUpdateStatus(token,orderId,status,sellerMessage){
  requireAdmin_(token);return updateOrderStatus_(orderId,status,sellerMessage||'');
}

function updateOrderStatus_(orderId,status,sellerMessage){
  const allowed=['รอตรวจสอบ','ยืนยันแล้ว','กำลังทำ','ทำเสร็จแล้ว รอจัดส่ง','ทำเสร็จแล้ว รอรับสินค้า','จัดส่งแล้ว','พร้อมรับ/จัดส่ง','สำเร็จ / รับสินค้าแล้ว','ยกเลิก'];
  if(!allowed.includes(status))throw new Error('สถานะไม่ถูกต้อง');
  const lock=LockService.getScriptLock();lock.waitLock(20000);let notification=null,result;
  try{
    const db=getDb_(),sheet=db.getSheetByName(SHEET_ORDERS),values=sheet.getDataRange().getValues(),headers=values[0].map(String),ix=name=>headers.indexOf(name);
    const msgIndex=ix('Seller Message'),typeIndex=ix('Contact Type'),valueIndex=ix('Contact Value'),typeOrderIndex=ix('Order Type'),debitedIndex=ix('Points Debited'),refundedIndex=ix('Points Refunded'),emailIndex=ix('Customer Email');
    for(let i=1;i<values.length;i++){
      const row=values[i];if(String(row[ix('Order ID')]).toLowerCase()!==String(orderId).trim().toLowerCase())continue;
      const rowNo=i+1,oldStatus=String(row[ix('Status')]||''),credited=String(row[ix('Points Credited')]).toLowerCase()==='true',orderType=typeOrderIndex>=0?String(row[typeOrderIndex]||'sale'):'sale';
      sheet.getRange(rowNo,ix('Status')+1).setValue(status);
      if(msgIndex>=0&&String(sellerMessage||'').trim())sheet.getRange(rowNo,msgIndex+1).setValue(String(sellerMessage).trim().slice(0,1500));
      if(status==='สำเร็จ / รับสินค้าแล้ว'&&oldStatus!=='ยกเลิก'&&!credited&&orderType!=='redeem'){
        let type=typeIndex>=0?String(row[typeIndex]||''):'';let value=valueIndex>=0?String(row[valueIndex]||''):'';
        if(!type||!value){if(row[ix('Instagram')]){type='instagram';value=row[ix('Instagram')];}else if(row[ix('Phone')]){type='phone';value=row[ix('Phone')];}}
        const memberSheet=db.getSheetByName(SHEET_MEMBERS);
        if(type&&value){const memberRow=findMemberRow_(memberSheet,type,value);if(memberRow){
          const member=memberSheet.getRange(memberRow,1,1,MEMBER_HEADERS.length).getValues()[0];
          const oldSpend=Number(member[4])||0,oldPoints=Number(member[5])||0,remainder=Number(member[9])||0,lifetime=Number(member[12])||0;
          const subtotal=Number(row[ix('Subtotal')])||0,eligible=remainder+subtotal,gained=Math.floor(eligible/POINTS_PER_BAHT),newRemainder=eligible%POINTS_PER_BAHT;
          memberSheet.getRange(memberRow,5).setValue(oldSpend+subtotal);memberSheet.getRange(memberRow,6).setValue(oldPoints+gained);memberSheet.getRange(memberRow,9).setValue(new Date());memberSheet.getRange(memberRow,10).setValue(newRemainder);memberSheet.getRange(memberRow,13).setValue(lifetime+gained);
          sheet.getRange(rowNo,ix('Points Awarded')+1).setValue(gained);
        }}
        sheet.getRange(rowNo,ix('Points Credited')+1).setValue(true);
      }
      if(status==='ยกเลิก'&&orderType==='redeem'&&debitedIndex>=0&&refundedIndex>=0&&row[refundedIndex]!==true){
        const type=typeIndex>=0?String(row[typeIndex]||''):'',value=valueIndex>=0?String(row[valueIndex]||''):'',memberSheet=db.getSheetByName(SHEET_MEMBERS),memberRow=type&&value?findMemberRow_(memberSheet,type,value):0;
        if(memberRow){const current=Number(memberSheet.getRange(memberRow,6).getValue())||0;memberSheet.getRange(memberRow,6).setValue(current+(Number(row[debitedIndex])||0));memberSheet.getRange(memberRow,7).setValue(Math.max(0,(Number(memberSheet.getRange(memberRow,7).getValue())||0)-(Number(row[ix('Redeem Qty')])||0)));}
        sheet.getRange(rowNo,refundedIndex+1).setValue(true);
      }
      const email=emailIndex>=0?String(row[emailIndex]||''):'';
      if(email)notification={email:email,id:row[ix('Order ID')],status:status,message:msgIndex>=0?(String(sellerMessage||'').trim()||String(row[msgIndex]||'')):String(sellerMessage||'').trim(),total:Number(row[ix('Total')])||0};
      result={ok:true,pointsCredited:status==='สำเร็จ / รับสินค้าแล้ว'};break;
    }
    if(!result)throw new Error('ไม่พบออร์เดอร์');
  }finally{lock.releaseLock();}
  if(notification){try{sendCustomerStatusEmail_(notification);}catch(e){console.error('Customer status email failed: '+e);}}
  return result;
}

function notifyCustomerForSheetOrder_(ss,orderRow){
  const sheet=ss.getSheetByName(SHEET_ORDERS),h=headerMap_(sheet);
  const email=String(sheet.getRange(orderRow,h['Customer Email']).getValue()||'').trim();
  if(!email)return;
  const item={
    email:email,id:String(sheet.getRange(orderRow,h['Order ID']).getValue()||''),
    status:String(sheet.getRange(orderRow,h['Status']).getValue()||''),
    total:Number(sheet.getRange(orderRow,h['Total']).getValue())||0,
    message:String(sheet.getRange(orderRow,h['Seller Message']).getValue()||''),
    carrier:String(sheet.getRange(orderRow,h['Carrier']).getValue()||''),
    trackingNumber:String(sheet.getRange(orderRow,h['Tracking Number']).getValue()||''),
    dispatchDate:sheet.getRange(orderRow,h['Dispatch Date']).getValue(),
    trackingLink:String(sheet.getRange(orderRow,h['Tracking Link']).getValue()||'')
  };
  try{sendCustomerStatusEmail_(item);}catch(e){console.error('Customer notification failed: '+e);}
}

function sendCustomerStatusEmail_(item){
  const subject='[SPUTIP] อัปเดตคำสั่งซื้อ '+item.id+' — '+item.status;
  const body=['อัปเดตสถานะคำสั่งซื้อของคุณ','เลขออเดอร์: '+item.id,'สถานะล่าสุด: '+item.status,'ยอดรวม: '+item.total+' บาท',
    item.carrier?'บริษัทขนส่ง: '+item.carrier:'',item.trackingNumber?'เลขพัสดุ: '+item.trackingNumber:'',item.dispatchDate?'วันที่จัดส่ง: '+item.dispatchDate:'',item.trackingLink?'ลิงก์ติดตามพัสดุ: '+item.trackingLink:'',
    '',item.message?'ข้อความจากร้าน: '+item.message:'ไม่มีข้อความเพิ่มเติม','', 'ขอบคุณที่สั่งซื้อกับ SPUTIP'].filter(Boolean).join('\n');
  MailApp.sendEmail({to:item.email,subject:subject,body:body});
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
