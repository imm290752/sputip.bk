/* SPUTIP Bakery Club storefront. Public checkout/member UI only; admin APIs remain server-side. */
const CONFIG = {
  pointsPerBaht: 20,
  rewardPoints: 15,
  minAdvanceDays: 3,
  pickupShipping: 0,
  provinceShipping: 40,
  walletPhone: "0885555484",
  walletName: "พาขวัญ ริ้วทอง"
};

const FALLBACK_PRODUCTS = [
  {name:"Original Cookie",price:20,description:"Classic chocolate chip",tag:"BEST LOVED",art:"original"},
  {name:"S'more Cookie",price:25,description:"Chocolate & marshmallow",tag:"SWEET & TOASTY",art:"smore"},
  {name:"Nutella Cookie",price:25,description:"Chocolate hazelnut",tag:"CHOCOLATE LOVE",art:"nutella"},
  {name:"Matcha Cookie",price:25,description:"Matcha & white chocolate",tag:"A LITTLE SPECIAL",art:"matcha"}
];
const FIXED_PRICES = {"Original Cookie":20,"S'more Cookie":25,"Nutella Cookie":25,"Matcha Cookie":25};
const $ = selector => document.querySelector(selector);
const $$ = (selector, root=document) => [...root.querySelectorAll(selector)];
const cart = {};
let PRODUCTS = [...FALLBACK_PRODUCTS];
let CURRENT_LANGUAGE = "th";
let CURRENT_MEMBER = null;
let REDEEM_QTY = 1;
const PROFILE_KEY = "sputipCustomerProfileV1";
const CALENDARS = {};
let TRACK_REQUEST = null;
let TRACK_POLL_TIMER = null;

const I18N = {
  navMenu:{th:"เมนู",en:"MENU"},
  navOrder:{th:"สั่งซื้อ",en:"ORDER"},
  navHowto:{th:"วิธีสั่งซื้อ",en:"HOW TO ORDER"},
  navContact:{th:"ช่องทางการติดต่อ",en:"CONTACT"},
  navMember:{th:"สะสมแต้ม",en:"MEMBER"},
  navTrack:{th:"สถานะคำสั่งซื้อ",en:"TRACK"},
  heroTierCaption:{th:"อันดับคุกกี้และสมาชิกของร้าน",en:"Cookie favourites and our top members."},
  viewTierList:{th:"ดูอันดับทั้งหมด →",en:"View full rankings →"},
  preparingStatus:{th:"กำลังจัดเตรียมสินค้า",en:"Preparing your cookies"},
  readyStatus:{th:"จัดเตรียมของสำเร็จ รอจัดส่ง",en:"Prepared successfully · awaiting dispatch"},
  shippedStatus:{th:"จัดส่งสำเร็จแล้ว",en:"Successfully shipped"},
  pickedUpStatus:{th:"รับสินค้าแล้ว",en:"Successfully collected"},
  carrierLabel:{th:"ขนส่ง",en:"Carrier"},
  trackingNumberLabel:{th:"เลข Tracking",en:"Tracking number"},
  dispatchDateLabel:{th:"วันที่จัดส่ง",en:"Dispatch date"},
  trackParcel:{th:"ติดตามพัสดุ",en:"Track parcel"},
  heroDescription:{th:"คุกกี้เนื้อนุ่ม หนึบ หอมอร่อย\nอบสดใหม่ด้วยความรักในทุกชิ้น",en:"Soft, chewy and delicious cookies\nFreshly baked with love in every bite."},
  chooseCookies:{th:"เลือกคุกกี้ของคุณ",en:"Choose your cookies"},
  howToOrder:{th:"วิธีสั่งซื้อ",en:"How to order"},
  menuIntro:{th:"เลือกความอร่อยที่ใช่สำหรับคุณ",en:"Find your favourite treat."},
  menuFootnote:{th:"รับสินค้าเองฟรี · จัดส่งต่างจังหวัด 40 บาท",en:"Free pickup · 40 THB delivery outside Suphan Buri."},
  orderIntro:{th:"กรอกข้อมูลให้ครบ แล้วส่งคำสั่งซื้อได้เลย",en:"Choose your cookies and complete the order form."},
  customerDetails:{th:"ข้อมูลผู้สั่งซื้อ",en:"CUSTOMER DETAILS"},
  recipientName:{th:"ชื่อผู้รับ",en:"Recipient name"},
  membershipContact:{th:"ข้อมูลที่ใช้สมัครสมาชิก",en:"Membership contact"},
  phoneOption:{th:"เบอร์โทรศัพท์",en:"Phone number"},
  membershipHint:{th:"เลือกข้อมูลติดต่อเพียง 1 อย่าง ข้อมูลนี้จะใช้สมัครสมาชิก ตรวจสอบแต้ม และติดตามคำสั่งซื้อ",en:"Choose one contact method. Use the same details for membership, points and order tracking."},
  chooseYourCookies:{th:"เลือกคุกกี้",en:"YOUR COOKIES"},
  menuInOrder:{th:"เลือกคุกกี้จากเมนู",en:"CHOOSE FROM THE MENU"},
  tapPlus:{th:"กด + เพื่อเพิ่มลงรายการ",en:"Tap + to add an item."},
  pickupDelivery:{th:"รับสินค้า / จัดส่ง",en:"PICKUP / DELIVERY"},
  chooseArea:{th:"เลือกพื้นที่รับสินค้า",en:"Pickup or delivery area"},
  selectArea:{th:"-- เลือกพื้นที่ --",en:"-- Select an area --"},
  localPickup:{th:"รับสินค้าในจังหวัดสุพรรณบุรี",en:"Pickup in Suphan Buri"},
  provinceDelivery:{th:"จัดส่งต่างจังหวัด",en:"Delivery to another province"},
  pickupPoint:{th:"เลือกจุดรับสินค้า",en:"Choose a pickup point"},
  selectPickup:{th:"-- เลือกจุดรับ --",en:"-- Select a pickup point --"},
  sahavith:{th:"โรงเรียนสหวิทย์",en:"Sahavith School"},
  songwanyi:{th:"โรงเรียนสงวนหญิง",en:"Songwanyi School"},
  otherPickup:{th:"อื่นๆ",en:"Other"},
  customPickup:{th:"ระบุสถานที่นัดรับ",en:"Enter pickup location"},
  shippingAddress:{th:"ที่อยู่จัดส่ง",en:"Delivery address"},
  desiredDate:{th:"วันที่ต้องการรับสินค้า / วันที่จัดส่ง",en:"Preferred pickup / delivery date"},
  advanceHint:{th:"ต้องสั่งล่วงหน้าอย่างน้อย 3 วัน",en:"Please order at least 3 days in advance."},
  orderNote:{th:"หมายเหตุเพิ่มเติม",en:"Additional notes"},
  payment:{th:"การชำระเงิน",en:"PAYMENT"},
  bankPromptPay:{th:"ธนาคาร / PromptPay",en:"Bank / PromptPay"},
  cashPickup:{th:"เงินสด (รับเอง)",en:"Cash (pickup only)"},
  scanToPay:{th:"สแกน QR Code เพื่อชำระเงิน ชื่อบัญชี น.ส. พาขวัญ ริ้วทอง",en:"Scan the QR code to pay. Account name: Pakwan Riewthong."},
  checkTransfer:{th:"ตรวจสอบยอดเงินก่อนยืนยันการโอนทุกครั้ง",en:"Please verify the amount before completing your transfer."},
  walletName:{th:"ชื่อบัญชี: พาขวัญ ริ้วทอง",en:"Account name: Pakwan Riewthong"},
  copyNumber:{th:"คัดลอกเบอร์",en:"Copy number"},
  uploadAfterTransfer:{th:"โอนแล้วแนบสลิปเพื่อให้ร้านตรวจสอบ",en:"Upload your transfer slip for manual review."},
  cashOnPickup:{th:"ชำระเงินสดเมื่อรับสินค้า",en:"Pay in cash when collecting your order."},
  cashOnlyLocal:{th:"ใช้ได้เฉพาะการรับสินค้าเองในจังหวัดสุพรรณบุรี",en:"Cash is available for local pickup only."},
  paymentSlip:{th:"แนบสลิปการชำระเงิน",en:"Attach payment slip"},
  manualSlip:{th:"ร้านจะตรวจสอบสลิปด้วยตนเอง ระบบไม่ได้ตรวจสอบเงินเข้าอัตโนมัติ",en:"The shop checks payment slips manually. Incoming payments are not verified automatically."},
  orderSummary:{th:"สรุปรายการสั่งซื้อ",en:"ORDER SUMMARY"},
  emptyCart:{th:"ยังไม่มีสินค้าในตะกร้า",en:"Your cart is empty."},
  subtotal:{th:"ยอดรวมสินค้า",en:"Subtotal"},
  shippingFee:{th:"ค่าจัดส่ง",en:"Delivery fee"},
  shippingHint:{th:"รับสินค้าเองฟรี · จัดส่งต่างจังหวัด 40 บาท",en:"Free pickup · 40 THB delivery outside the province."},
  submitOrder:{th:"ยืนยันคำสั่งซื้อ",en:"PLACE ORDER"},
  reviewBeforeSubmit:{th:"ตรวจสอบข้อมูลก่อนส่งคำสั่งซื้อ",en:"Review your details before submitting."},
  memberRewards:{th:"สิทธิพิเศษสมาชิก",en:"MEMBER REWARDS"},
  rewardRule:{th:"ครบ 15 แต้ม แลกรับ Original Cookie ฟรี 1 ชิ้น",en:"Redeem 15 points for one free Original Cookie."},
  seeRewards:{th:"ดูแต้มสะสมของฉัน →",en:"VIEW MY REWARDS →"},
  memberIntro:{th:"Every order brings a little more joy. Thank you for being part of our cookie club.",en:"Every order brings a little more joy. Thank you for being part of our cookie club."},
  memberCard:{th:"MEMBER CARD",en:"MEMBER CARD"},
  instagramUsername:{th:"Instagram Username",en:"Instagram username"},
  myRewards:{th:"MY REWARDS",en:"MY REWARDS"},
  checkPoints:{th:"CHECK MY POINTS",en:"CHECK MY POINTS"},
  memberLookupHint:{th:"กรอกข้อมูลที่ใช้สมัครสมาชิกเพื่อตรวจสอบแต้ม",en:"Enter your membership contact to view your points."},
  trackIntro:{th:"ตรวจสอบสถานะคำสั่งซื้อด้วยเลขออเดอร์และข้อมูลที่ใช้สมัครสมาชิก",en:"Track your order using your order number and membership contact."},
  orderNumber:{th:"เลขคำสั่งซื้อ",en:"Order number"},
  checkStatus:{th:"ตรวจสอบสถานะ",en:"CHECK ORDER STATUS"},
  howtoIntro:{th:"เลือกคุกกี้ เพิ่มลงตะกร้า กรอกข้อมูล และยืนยันคำสั่งซื้อ",en:"Choose your cookies, add them to your cart, complete your details and place your order."},
  howtoStep1:{th:"เลือกคุกกี้ที่ชอบและเพิ่มจำนวนที่ต้องการ",en:"Choose your favourites and add the quantity you need."},
  howtoStep2:{th:"ระบุชื่อผู้รับและข้อมูลติดต่อที่ใช้สมัครสมาชิก",en:"Enter the recipient name and one contact method for membership."},
  howtoStep3:{th:"เลือกวิธีชำระเงิน แนบสลิปถ้าจำเป็น แล้วส่งคำสั่งซื้อ",en:"Choose a payment method, attach your slip if required, then submit."},
  contactHeading:{th:"ช่องทางการติดต่อ",en:"CONTACT CHANNELS"},
  contactIntro:{th:"มีคำถามเกี่ยวกับคุกกี้หรือคำสั่งซื้อ ติดต่อเราได้เลย",en:"Questions about our cookies or your order? Get in touch."},
  emailOptional:{th:"อีเมล (ไม่บังคับ)",en:"Email (optional)"},
  tierConsent:{th:"ยินยอมให้แสดงชื่อเล่นและแต้มตลอดชีพใน Tier List ของร้าน (ไม่แสดงข้อมูลติดต่อ)",en:"I agree to show my nickname and lifetime points on the shop Tier List. Contact details will stay private."},
  navTier:{th:"อันดับร้าน",en:"TIER LIST"},
  redeemHeading:{th:"แลกแต้มรับคุกกี้ฟรี",en:"REDEEM YOUR POINTS"},
  redeemRule:{th:"ใช้ 15 แต้มต่อ Original Cookie 1 ชิ้น แต้มที่เหลือยังคงอยู่",en:"15 points per free Original Cookie. Your remaining points stay in your balance."},
  cookies:{th:"ชิ้น",en:"cookies"},
  redeemNow:{th:"แลกแต้มและส่งคำสั่งซื้อ",en:"REDEEM & PLACE ORDER"},
  redeemShipping:{th:"ค่าจัดส่ง 40 บาท ต้องชำระล่วงหน้า",en:"40 THB shipping must be paid in advance."},
  historyHeading:{th:"ประวัติการซื้อ",en:"PURCHASE HISTORY"},
  historyRefresh:{th:"ดูประวัติการซื้อ",en:"REFRESH HISTORY"},
  memberPreferences:{th:"ข้อมูลสมาชิก",en:"MEMBER PREFERENCES"},
  saveSettings:{th:"บันทึกข้อมูลสมาชิก",en:"SAVE MEMBER DETAILS"},
  lifetimePointsNote:{th:"Lifetime Points คือแต้มที่เคยได้รับทั้งหมด ใช้จัดอันดับและไม่ลดลงเมื่อแลกแต้ม",en:"Lifetime Points are all points ever earned. They determine rankings and never decrease when you redeem."},
  tierIntro:{th:"จัดอันดับจากคำสั่งซื้อที่สำเร็จเท่านั้น และแสดงเฉพาะสมาชิกที่ยินยอม",en:"Rankings use completed orders only. Customers appear only after opting in."},
  popularCookies:{th:"คุกกี้ยอดนิยม",en:"MOST POPULAR COOKIES"},
  topCustomers:{th:"สมาชิกที่สะสมแต้มสูงสุด",en:"TOP COOKIE LOVERS"},
  tierPrivacy:{th:"แสดงเฉพาะชื่อเล่นและ Lifetime Points ของผู้ที่ยินยอมเท่านั้น",en:"Only opted-in customers' nicknames and lifetime points are shown."},
  orderMessage:{th:"ข้อความจากร้าน",en:"Message from the shop"},
  clearProfile:{th:"ลบข้อมูลที่จำไว้ในอุปกรณ์นี้",en:"Forget saved details on this device"},
  monthSelect:{th:"เลือกวันที่",en:"Choose a date"}
};

const CONTACT_META = {
  instagram:{label:{th:"Instagram Username",en:"Instagram username"},placeholder:{th:"@yourusername",en:"@yourusername"},inputMode:"text"},
  line:{label:{th:"LINE ID",en:"LINE ID"},placeholder:{th:"กรอก LINE ID ของคุณ",en:"Enter your LINE ID"},inputMode:"text"},
  phone:{label:{th:"เบอร์โทรศัพท์",en:"Phone number"},placeholder:{th:"08X-XXX-XXXX",en:"08X-XXX-XXXX"},inputMode:"tel"}
};
const PRODUCT_COPY = {
  "Original Cookie":{description:{th:"ช็อกโกแลตชิปคลาสสิก",en:"Classic chocolate chip"},tag:"BEST LOVED"},
  "S'more Cookie":{description:{th:"ช็อกโกแลตและมาร์ชเมลโลว์",en:"Chocolate & marshmallow"},tag:"SWEET & TOASTY"},
  "Nutella Cookie":{description:{th:"ช็อกโกแลตเฮเซลนัต",en:"Chocolate hazelnut"},tag:"CHOCOLATE LOVE"},
  "Matcha Cookie":{description:{th:"มัทฉะและไวท์ช็อกโกแลต",en:"Matcha & white chocolate"},tag:"A LITTLE SPECIAL"}
};
const ERROR_COPY = {
  "ยังไม่ได้ใส่ URL ของ Apps Script ใน config.js":"The Apps Script URL is missing from config.js.",
  "เชื่อมต่อระบบไม่สำเร็จ":"Could not connect to the service.",
  "เกิดข้อผิดพลาดจากระบบ":"A system error occurred.",
  "กรุณาเลือกประเภทข้อมูลติดต่อและกรอกข้อมูลให้ครบ":"Choose a contact method and enter your details.",
  "กรุณาตรวจสอบเบอร์โทรศัพท์":"Please check your phone number.",
  "ไม่พบสมาชิก กรุณาตรวจสอบข้อมูลที่ใช้สมัครสมาชิก":"Member not found. Please check your membership contact.",
  "ไม่พบคำสั่งซื้อ กรุณาตรวจสอบเลขออเดอร์และข้อมูลติดต่อ":"Order not found. Please check the order number and contact details.",
  "กรุณากรอกชื่อผู้รับ":"Please enter the recipient name.",
  "กรุณาเลือกสินค้าอย่างน้อย 1 รายการ":"Please add at least one cookie to your order.",
  "กรุณาเลือกพื้นที่รับสินค้า":"Please choose a pickup or delivery area.",
  "กรุณาเลือกจุดรับสินค้า":"Please choose a pickup point.",
  "กรุณากรอกที่อยู่จัดส่ง":"Please enter your delivery address.",
  "เงินสดใช้ได้เฉพาะการรับสินค้าเอง":"Cash payment is available for local pickup only.",
  "กรุณาแนบสลิปการชำระเงิน":"Please attach your payment slip.",
  "ต้องสั่งล่วงหน้าอย่างน้อย 3 วัน":"Please order at least 3 days in advance.",
  "ไม่พบสินค้า หรือยังไม่ได้ตั้งราคา":"Product not found or price not configured.",
  "ข้อมูลติดต่อไม่ตรงกับคำสั่งซื้อนี้":"The contact details do not match this order."
};

function t(key){return I18N[key]?.[CURRENT_LANGUAGE] ?? key;}
function localizeError(message){
  const value=String(message||"");
  if(CURRENT_LANGUAGE!=="en") return value;
  if(ERROR_COPY[value]) return ERROR_COPY[value];
  return /[\u0E00-\u0E7F]/.test(value) ? "Something went wrong. Please check your information and try again." : value;
}
function money(amount){return `฿${Number(amount||0).toLocaleString(CURRENT_LANGUAGE==="en"?"en-US":"th-TH")}`;}
function escapeHtml(value){return String(value??"").replace(/[&<>"']/g,ch=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[ch]));}
function localDateString(date){return `${date.getFullYear()}-${String(date.getMonth()+1).padStart(2,"0")}-${String(date.getDate()).padStart(2,"0")}`;}
function formatDate(value){if(!value)return "—";const d=new Date(value);return Number.isNaN(d.getTime())?String(value):d.toLocaleDateString(CURRENT_LANGUAGE==="en"?"en-US":"th-TH",{day:"numeric",month:"short",year:"numeric"});}
function makeRequestKey(){try{return crypto.randomUUID();}catch(e){return 'sp-'+Date.now().toString(36)+'-'+Math.random().toString(36).slice(2,12);}}
function minOrderDate(){const d=new Date();d.setHours(0,0,0,0);d.setDate(d.getDate()+CONFIG.minAdvanceDays);return d;}
function initDatePicker(prefix){
  const input=$('#'+prefix+'Date'),toggle=$('#'+prefix+'DateToggle'),label=$('#'+prefix+'DateLabel'),popover=$('#'+prefix+'DatePopover'),monthLabel=$('#'+prefix+'DateMonth'),days=$('#'+prefix+'DateDays'),weekdays=$('#'+prefix+'DateWeekdays'),prev=$('#'+prefix+'DatePrev'),next=$('#'+prefix+'DateNext');
  if(!input||!toggle||!label||!popover||!monthLabel||!days||!weekdays||!prev||!next)return;
  if(!CALENDARS[prefix])CALENDARS[prefix]={year:minOrderDate().getFullYear(),month:minOrderDate().getMonth()};const state=CALENDARS[prefix];
  const names=CURRENT_LANGUAGE==='en'?['Sun','Mon','Tue','Wed','Thu','Fri','Sat']:['อา.','จ.','อ.','พ.','พฤ.','ศ.','ส.'];
  weekdays.replaceChildren(...names.map(name=>{const el=document.createElement('span');el.textContent=name;return el;}));
  const monthDate=new Date(state.year,state.month,1);monthLabel.textContent=monthDate.toLocaleDateString(CURRENT_LANGUAGE==='en'?'en-US':'th-TH',{month:'long',year:'numeric'});
  const firstDay=new Date(state.year,state.month,1).getDay(),count=new Date(state.year,state.month+1,0).getDate(),min=minOrderDate();days.replaceChildren();
  for(let i=0;i<firstDay;i++){const blank=document.createElement('span');blank.className='calendar-blank';days.append(blank);}
  for(let day=1;day<=count;day++){
    const date=new Date(state.year,state.month,day);date.setHours(0,0,0,0);const iso=localDateString(date),btn=document.createElement('button');btn.type='button';btn.textContent=String(day);btn.className='calendar-day';btn.disabled=date<min; if(input.value===iso)btn.classList.add('is-selected');
    btn.addEventListener('click',()=>{input.value=iso;label.textContent=date.toLocaleDateString(CURRENT_LANGUAGE==='en'?'en-US':'th-TH',{day:'numeric',month:'long',year:'numeric'});popover.classList.add('hidden');toggle.setAttribute('aria-expanded','false');renderCalendar(prefix);});days.append(btn);
  }
  const minMonth=min.getFullYear()*12+min.getMonth(),currentMonth=state.year*12+state.month;prev.disabled=currentMonth<=minMonth;next.disabled=false;
  if(input.value){const chosen=new Date(input.value+'T00:00:00');label.textContent=Number.isNaN(chosen.getTime())?t('monthSelect'):chosen.toLocaleDateString(CURRENT_LANGUAGE==='en'?'en-US':'th-TH',{day:'numeric',month:'long',year:'numeric'});}else label.textContent=t('monthSelect');
}
function renderCalendar(prefix){
  const state=CALENDARS[prefix];if(!state)return;const input=$('#'+prefix+'Date'),monthLabel=$('#'+prefix+'DateMonth'),days=$('#'+prefix+'DateDays'),weekdays=$('#'+prefix+'DateWeekdays'),prev=$('#'+prefix+'DatePrev'),next=$('#'+prefix+'DateNext');if(!input||!monthLabel||!days||!weekdays)return;
  const chosen=input.value;initDatePicker(prefix);if(chosen){input.value=chosen;const d=new Date(chosen+'T00:00:00');$('#'+prefix+'DateLabel').textContent=d.toLocaleDateString(CURRENT_LANGUAGE==='en'?'en-US':'th-TH',{day:'numeric',month:'long',year:'numeric'});}
}
function setupCalendars(){['desired','redeem'].forEach(prefix=>{
  if(!CALENDARS[prefix])initDatePicker(prefix);
  const toggle=$('#'+prefix+'DateToggle'),popover=$('#'+prefix+'DatePopover'),prev=$('#'+prefix+'DatePrev'),next=$('#'+prefix+'DateNext');if(!toggle||toggle.dataset.bound)return;toggle.dataset.bound='1';
  toggle.addEventListener('click',()=>{popover.classList.toggle('hidden');toggle.setAttribute('aria-expanded',String(!popover.classList.contains('hidden')));renderCalendar(prefix);});
  prev.addEventListener('click',()=>{const st=CALENDARS[prefix];st.month--;if(st.month<0){st.month=11;st.year--;}renderCalendar(prefix);});
  next.addEventListener('click',()=>{const st=CALENDARS[prefix];st.month++;if(st.month>11){st.month=0;st.year++;}renderCalendar(prefix);});
});}
function saveProfile(){try{const profile={name:$('#customerName')?.value||'',contactType:$('#contactType')?.value||'instagram',contactValue:$('#contactValue')?.value||'',email:$('#customerEmail')?.value||''};localStorage.setItem(PROFILE_KEY,JSON.stringify(profile));}catch(e){}}
function restoreProfile(){try{const profile=JSON.parse(localStorage.getItem(PROFILE_KEY)||'{}');if(profile.name)$('#customerName').value=profile.name;if(profile.contactType)$('#contactType').value=profile.contactType;if(profile.contactValue)$('#contactValue').value=profile.contactValue;if(profile.email)$('#customerEmail').value=profile.email; if(profile.contactType)$('#memberContactType').value=profile.contactType;if(profile.contactValue)$('#memberContactValue').value=profile.contactValue;if(profile.contactType)$('#trackContactType').value=profile.contactType;if(profile.contactValue)$('#trackContactValue').value=profile.contactValue;refreshContactFields();}catch(e){}}
function bindProfileMemory(){['customerName','contactType','contactValue','customerEmail'].forEach(id=>{const el=$('#'+id);if(el)el.addEventListener('change',saveProfile);if(el)el.addEventListener('blur',saveProfile);});const clear=$('#clearProfile');if(clear)clear.addEventListener('click',()=>{try{localStorage.removeItem(PROFILE_KEY);}catch(e){};['customerName','contactValue','customerEmail','memberContactValue','trackContactValue'].forEach(id=>{if($('#'+id))$('#'+id).value='';});alert(CURRENT_LANGUAGE==='en'?'Saved details have been cleared from this device.':'ลบข้อมูลที่จำไว้ในอุปกรณ์นี้แล้ว');});}
function API(){return window.SPUTIP_CONFIG?.API_URL||"";}
async function api(action,payload={}){
  const url=API();
  if(!url||url.includes("PASTE_YOUR"))throw new Error("ยังไม่ได้ใส่ URL ของ Apps Script ใน config.js");
  const response=await fetch(url,{method:"POST",headers:{"Content-Type":"text/plain;charset=utf-8"},body:JSON.stringify({action,...payload})});
  if(!response.ok)throw new Error(`เชื่อมต่อระบบไม่สำเร็จ (${response.status})`);
  const result=await response.json();
  if(!result.ok)throw new Error(result.error||"เกิดข้อผิดพลาดจากระบบ");
  return result.data;
}

function applyLanguage(language){
  CURRENT_LANGUAGE=language==="en"?"en":"th";
  document.documentElement.lang=CURRENT_LANGUAGE;
  document.body.dataset.language=CURRENT_LANGUAGE;
  document.title=CURRENT_LANGUAGE==="en"?"SPUTIP COOKIE CLUB — Soft & Chewy Cookies":"SPUTIP COOKIE CLUB — คุกกี้เนื้อนุ่มหนึบ";
  $$('[data-i18n]').forEach(el=>{const key=el.dataset.i18n;if(I18N[key])el.textContent=t(key);});
  $$('[data-placeholder-th]').forEach(el=>{el.placeholder=el.dataset[CURRENT_LANGUAGE==="en"?"placeholderEn":"placeholderTh"]||"";});
  $$('[data-language]').forEach(btn=>{const active=btn.dataset.language===CURRENT_LANGUAGE;btn.classList.toggle("is-active",active);btn.setAttribute("aria-pressed",String(active));});
  const menuToggle=$("#menuToggle");if(menuToggle)menuToggle.setAttribute("aria-label",CURRENT_LANGUAGE==="en"?"Open menu":"เปิดเมนู");
  refreshContactFields();renderProducts();renderOrderPicker();renderCart();
  setupCalendars();["desired","redeem"].forEach(renderCalendar);
  if(CURRENT_MEMBER)updateRedeemUi();
  try{localStorage.setItem("sputipLanguage",CURRENT_LANGUAGE);}catch(e){}
}
$$('[data-language]').forEach(btn=>btn.addEventListener("click",()=>applyLanguage(btn.dataset.language)));
try{CURRENT_LANGUAGE=localStorage.getItem("sputipLanguage")||"th";}catch(e){CURRENT_LANGUAGE="th";}

function updateContactField(typeId,inputId,labelId){
  const typeEl=$("#"+typeId),input=$("#"+inputId),label=$("#"+labelId);
  if(!typeEl||!input||!label)return;
  const meta=CONTACT_META[typeEl.value]||CONTACT_META.instagram;
  const labelText=label.querySelector("span");
  if(labelText)labelText.textContent=meta.label[CURRENT_LANGUAGE];
  input.placeholder=meta.placeholder[CURRENT_LANGUAGE];
  input.inputMode=meta.inputMode;
  input.autocomplete=typeEl.value==="phone"?"tel":"username";
  if(typeEl.value==="phone")input.pattern="[0-9+() -]{9,16}";else input.removeAttribute("pattern");
}
function refreshContactFields(){
  [["contactType","contactValue","contactValueLabel"],["memberContactType","memberContactValue","memberContactValueLabel"],["trackContactType","trackContactValue","trackContactValueLabel"]]
    .forEach(args=>updateContactField(...args));
}
function readContact(typeId,valueId){
  const contactType=$("#"+typeId).value;
  const contactValue=$("#"+valueId).value.trim();
  if(!["instagram","line","phone"].includes(contactType)||!contactValue)throw new Error("กรุณาเลือกประเภทข้อมูลติดต่อและกรอกข้อมูลให้ครบ");
  if(contactType==="phone"&&contactValue.replace(/\D/g,"").length<9)throw new Error("กรุณาตรวจสอบเบอร์โทรศัพท์");
  return {contactType,contactValue};
}

$("#year").textContent=new Date().getFullYear();
$("#menuToggle").addEventListener("click",()=>{
  const nav=$("#mainNav"),open=nav.classList.toggle("open");
  $("#menuToggle").setAttribute("aria-expanded",String(open));
});
$("#mainNav").querySelectorAll("a").forEach(a=>a.addEventListener("click",()=>{$("#mainNav").classList.remove("open");$("#menuToggle").setAttribute("aria-expanded","false");}));
[["contactType","contactValue","contactValueLabel"],["memberContactType","memberContactValue","memberContactValueLabel"],["trackContactType","trackContactValue","trackContactValueLabel"]].forEach(([tId,vId,lId])=>$("#"+tId).addEventListener("change",()=>updateContactField(tId,vId,lId)));

function productPrice(product){return Object.prototype.hasOwnProperty.call(FIXED_PRICES,product.name)?FIXED_PRICES[product.name]:Number(product.price)||0;}
function productDescription(product){return PRODUCT_COPY[product.name]?.description[CURRENT_LANGUAGE]||product.description||"";}
function productArt(product){
  const art=PRODUCT_COPY[product.name]?.tag||product.name;
  const visual=document.createElement("div");visual.className="product-art";
  const cookie=document.createElement("span");cookie.className="cookie-visual";cookie.setAttribute("aria-hidden","true");visual.append(cookie);
  return visual;
}
function renderProducts(){
  const grid=$("#productGrid");grid.replaceChildren();
  PRODUCTS.forEach((product,index)=>{
    const card=document.createElement("article");card.className=`product-card panel product-${(index%4)+1}`;
    card.append(productArt(product));
    const tag=document.createElement("span");tag.className="product-tag";tag.textContent=PRODUCT_COPY[product.name]?.tag||"BAKED WITH LOVE";
    const title=document.createElement("h3");title.textContent=product.name;
    const description=document.createElement("p");description.textContent=productDescription(product);
    const bottom=document.createElement("div");bottom.className="product-bottom";
    const price=document.createElement("strong");price.textContent=money(productPrice(product));
    const add=document.createElement("button");add.type="button";add.className="add-button";add.textContent=CURRENT_LANGUAGE==="en"?"ADD +":"เพิ่ม +";
    add.disabled=!(productPrice(product)>0);
    add.dataset.addProduct=product.name;
    add.setAttribute("aria-label",`${CURRENT_LANGUAGE==="en"?"Add":"เพิ่ม"} ${product.name} ${CURRENT_LANGUAGE==="en"?"to cart":"ลงตะกร้า"}`);
    bottom.append(price,add);card.append(tag,title,description,bottom);grid.append(card);
  });
}
function renderOrderPicker(){
  const grid=$("#orderProductGrid");grid.replaceChildren();
  PRODUCTS.forEach(product=>{
    const item=document.createElement("div");item.className="order-product";
    const info=document.createElement("div");info.className="order-product-info";
    const name=document.createElement("strong");name.textContent=product.name;
    const price=document.createElement("small");price.textContent=money(productPrice(product));
    info.append(name,price);
    const add=document.createElement("button");add.type="button";add.className="add-button";add.textContent="+";add.setAttribute("aria-label",`${CURRENT_LANGUAGE==="en"?"Add":"เพิ่ม"} ${product.name}`);
    add.disabled=!(productPrice(product)>0);add.dataset.addProduct=product.name;
    item.append(info,add);grid.append(item);
  });
}
// One delegated handler keeps add buttons working after the product cards are re-rendered.
document.addEventListener("click",event=>{
  const button=event.target.closest("button[data-add-product]");
  if(!button || button.disabled)return;
  event.preventDefault();
  event.stopPropagation();
  addToCart(button.dataset.addProduct,1);
  button.classList.add("is-added");
  window.setTimeout(()=>button.classList.remove("is-added"),180);
  if(button.closest('#productGrid')){
    const target=$('#orderProductGrid');
    if(target)target.scrollIntoView({behavior:window.matchMedia('(max-width: 760px)').matches?'auto':'smooth',block:'center'});
  }
});

function addToCart(name,quantity=1){
  const product=PRODUCTS.find(p=>p.name===name);if(!product||productPrice(product)<=0)return;
  cart[name]=Math.min(99,(cart[name]||0)+quantity);renderCart();
}
function getShippingFee(){if(!Object.values(cart).some(q=>q>0))return 0;return $("#areaSelect").value==="ต่างจังหวัด"?CONFIG.provinceShipping:CONFIG.pickupShipping;}
function renderCart(){
  const entries=Object.entries(cart).filter(([,qty])=>qty>0);
  $("#cartCount").textContent=entries.reduce((n,[,qty])=>n+qty,0);
  const orderItems=$("#orderItems");orderItems.replaceChildren();
  const summary=$("#summaryLines");summary.replaceChildren();
  if(!entries.length){const empty=document.createElement("p");empty.className="order-empty";empty.textContent=CURRENT_LANGUAGE==="en"?"No cookies added yet. Choose from the menu above.":"ยังไม่มีสินค้า กรุณาเลือกคุกกี้จากเมนูด้านบน";orderItems.append(empty);const summaryEmpty=document.createElement("p");summaryEmpty.className="muted";summaryEmpty.textContent=t("emptyCart");summary.append(summaryEmpty);}
  let subtotal=0;
  entries.forEach(([name,qty])=>{
    const product=PRODUCTS.find(p=>p.name===name),unit=product?productPrice(product):0,lineTotal=unit*qty;subtotal+=lineTotal;
    const row=document.createElement("div");row.className="order-row";
    const title=document.createElement("b");title.textContent=name;
    const input=document.createElement("input");input.type="number";input.min="0";input.max="99";input.value=qty;input.setAttribute("aria-label",`${CURRENT_LANGUAGE==="en"?"Quantity":"จำนวน"} ${name}`);
    input.addEventListener("change",()=>{const next=Math.max(0,Math.min(99,Math.floor(Number(input.value)||0)));if(next)cart[name]=next;else delete cart[name];renderCart();});
    const amount=document.createElement("strong");amount.textContent=money(lineTotal);row.append(title,input,amount);orderItems.append(row);
    const summaryLine=document.createElement("div");summaryLine.className="summary-line";summaryLine.textContent=`${name} × ${qty} — ${money(lineTotal)}`;summary.append(summaryLine);
  });
  const shipping=getShippingFee();$("#subtotal").textContent=money(subtotal);$("#shippingFee").textContent=money(shipping);$("#grandTotal").textContent=money(subtotal+shipping);
  return {entries,subtotal,shipping,total:subtotal+shipping};
}

function toggleOther(){const other=$("#pickupPoint").value==="อื่นๆ";$("#otherPlaceWrap").classList.toggle("hidden",!other);$("#otherPlace").required=other;if(!other)$("#otherPlace").value="";}
function toggleLocation(){
  const area=$("#areaSelect").value;
  $("#suphanFields").classList.toggle("hidden",area!=="สุพรรณบุรี");
  $("#shippingFields").classList.toggle("hidden",area!=="ต่างจังหวัด");
  $("#pickupPoint").required=area==="สุพรรณบุรี";
  $("#shippingAddress").required=area==="ต่างจังหวัด";
  if(area!=="สุพรรณบุรี"){$("#pickupPoint").value="";$("#otherPlace").value="";}
  if(area!=="ต่างจังหวัด")$("#shippingAddress").value="";
  toggleOther();updatePaymentOptions();renderCart();
}
$("#areaSelect").addEventListener("change",toggleLocation);
$("#pickupPoint").addEventListener("change",toggleOther);
function selectedPayment(){return $('input[name="payment"]:checked')?.value||"โอนธนาคาร";}
function updatePaymentOptions(){
  const payment=selectedPayment(),area=$("#areaSelect").value;
  $("#bankTransferFields").classList.toggle("hidden",payment!=="โอนธนาคาร");
  $("#trueMoneyFields").classList.toggle("hidden",payment!=="TrueMoney Wallet");
  $("#cashFields").classList.toggle("hidden",payment!=="เงินสด");
  const isCash=payment==="เงินสด";$("#slipLabel").classList.toggle("hidden",isCash);$("#slip").required=!isCash;
  if(isCash){$("#slip").value="";$("#slipPreview").replaceChildren();}
  const cashOption=$('input[name="payment"][value="เงินสด"]');cashOption.disabled=area==="ต่างจังหวัด";
  if(cashOption.disabled&&cashOption.checked){$('input[name="payment"][value="โอนธนาคาร"]').checked=true;updatePaymentOptions();}
}
$$('input[name="payment"]').forEach(r=>r.addEventListener("change",updatePaymentOptions));

// Save the original PromptPay QR image to the customer's device.
const saveQrButton = $("#saveQr");
if (saveQrButton) saveQrButton.addEventListener("click", () => {
  const link = document.createElement("a");
  link.href = new URL("assets/promptpay-qr.jpg", document.baseURI).href;
  link.download = "SPUTIP-PromptPay-QR.jpg";
  document.body.appendChild(link);
  link.click();
  link.remove();
});
$("#copyWallet").addEventListener("click",async()=>{
  try{await navigator.clipboard.writeText(CONFIG.walletPhone);$("#copyWallet").textContent=CURRENT_LANGUAGE==="en"?"Copied":"คัดลอกแล้ว";}
  catch{alert(`${CURRENT_LANGUAGE==="en"?"TrueMoney Wallet number":"เบอร์ TrueMoney Wallet"}: ${CONFIG.walletPhone}`);}
});
$("#slip").addEventListener("change",event=>{
  const file=event.target.files[0],preview=$("#slipPreview");preview.replaceChildren();if(!file)return;
  if(!/^image\/(png|jpeg|webp)$/.test(file.type)){event.target.value="";alert(CURRENT_LANGUAGE==="en"?"Only PNG, JPG or WEBP images are supported.":"รองรับเฉพาะไฟล์ PNG, JPG หรือ WEBP");return;}
  if(file.size>5*1024*1024){event.target.value="";alert(CURRENT_LANGUAGE==="en"?"The slip must be 5 MB or smaller.":"ไฟล์สลิปต้องมีขนาดไม่เกิน 5 MB");return;}
  const img=document.createElement("img");img.alt=CURRENT_LANGUAGE==="en"?"Payment slip preview":"ตัวอย่างสลิป";img.src=URL.createObjectURL(file);preview.append(img);
});
function readFile(file){return new Promise((resolve,reject)=>{if(!file)return resolve("");const reader=new FileReader();reader.onload=()=>resolve(reader.result);reader.onerror=()=>reject(new Error("อ่านไฟล์สลิปไม่สำเร็จ"));reader.readAsDataURL(file);});}

$("#orderForm").addEventListener("submit",async event=>{
  event.preventDefault();
  const cartState=renderCart();if(!cartState.entries.length){alert(CURRENT_LANGUAGE==="en"?"Please add at least one cookie.":"กรุณาเลือกสินค้าอย่างน้อย 1 รายการ");return;}
  const form=event.currentTarget;if(!form.reportValidity())return;
  const fd=new FormData(form),name=String(fd.get("customerName")||"").trim();
  if(!name){alert(CURRENT_LANGUAGE==="en"?"Please enter the recipient name.":"กรุณากรอกชื่อผู้รับ");return;}
  let contact;try{contact=readContact("contactType","contactValue");}catch(error){alert(localizeError(error.message));return;}
  const area=String(fd.get("area")||""),payment=String(fd.get("payment")||"");
  if(area==="สุพรรณบุรี"&&!String($("#pickupPoint").value||"")){alert(CURRENT_LANGUAGE==="en"?"Please choose a pickup point.":"กรุณาเลือกจุดรับสินค้า");return;}
  if(area==="สุพรรณบุรี"&&$("#pickupPoint").value==="อื่นๆ"&&!$("#otherPlace").value.trim()){alert(CURRENT_LANGUAGE==="en"?"Please enter your pickup location.":"กรุณาระบุสถานที่นัดรับ");return;}
  if(area==="ต่างจังหวัด"&&!String(fd.get("shippingAddress")||"").trim()){alert(CURRENT_LANGUAGE==="en"?"Please enter the delivery address.":"กรุณากรอกที่อยู่จัดส่ง");return;}
  if(payment==="เงินสด"&&area!=="สุพรรณบุรี"){alert(CURRENT_LANGUAGE==="en"?"Cash is available for local pickup only.":"เงินสดใช้ได้เฉพาะการรับสินค้าเอง");return;}
  if(payment!=="เงินสด"&&!$("#slip").files[0]){alert(CURRENT_LANGUAGE==="en"?"Please attach your payment slip.":"กรุณาแนบสลิปการชำระเงิน");return;}
  const desiredDate=String(fd.get("desiredDate")||"");if(!desiredDate||desiredDate<localDateString(minOrderDate())){alert(CURRENT_LANGUAGE==="en"?"Please choose a date at least 3 days ahead.":"กรุณาเลือกวันรับสินค้าล่วงหน้าอย่างน้อย 3 วัน");return;}
  const submit=$(".submit-button");submit.disabled=true;submit.classList.remove("is-success");submit.classList.add("is-processing");submit.textContent=CURRENT_LANGUAGE==="en"?"Confirming your order…":"กำลังยืนยันคำสั่งซื้อ…";
  try{
    const slipData=payment==="เงินสด"?"":await readFile($("#slip").files[0]);
    const result=await api("createOrder",{
      name,contactType:contact.contactType,contactValue:contact.contactValue,email:String(fd.get("email")||"").trim(),tierConsent:$("#tierConsent").checked,requestKey:makeRequestKey(),
      items:cartState.entries.map(([productName,qty])=>({name:productName,qty})),
      area,pickup:area==="สุพรรณบุรี"?($("#pickupPoint").value==="อื่นๆ"?$("#otherPlace").value.trim():$("#pickupPoint").value):"",
      address:area==="ต่างจังหวัด"?String(fd.get("shippingAddress")||"").trim():"",
      desiredDate,note:String(fd.get("note")||"").trim(),payment,slipData
    });
    const box=$("#orderSuccess");box.classList.remove("hidden");submit.classList.remove("is-processing");submit.classList.add("is-success");
    box.innerHTML=`<h3>${CURRENT_LANGUAGE==="en"?"THANK YOU FOR YOUR ORDER!":"ขอบคุณสำหรับคำสั่งซื้อ"}</h3>
      <p>${CURRENT_LANGUAGE==="en"?"Order number":"เลขออเดอร์ของคุณ"}: <b>${escapeHtml(result.id)}</b></p>
      <p>${CURRENT_LANGUAGE==="en"?"Total":"ยอดรวม"}: <b>${money(result.total)}</b> · ${escapeHtml(paymentLabel(payment))}</p>
      <p>Member ID: <b>${escapeHtml(result.memberId||"—")}</b></p>
      <p>${CURRENT_LANGUAGE==="en"?"Status":"สถานะ"}: ${escapeHtml(statusLabel(result.status))}</p>
      <p class="hint">${CURRENT_LANGUAGE==="en"?"Keep your order number and use the same membership contact to track your order.":"เก็บเลขออเดอร์ไว้ และใช้ข้อมูลสมาชิกเดิมเพื่อตรวจสอบสถานะ"}</p>`;
    saveProfile();Object.keys(cart).forEach(key=>delete cart[key]);form.reset();$("#slipPreview").replaceChildren();
    restoreProfile();$("#orderSuccess").scrollIntoView({behavior:window.matchMedia("(max-width: 760px)").matches?"auto":"smooth",block:"center"});toggleLocation();applyLanguage(CURRENT_LANGUAGE);loadTierList();
  }catch(error){alert(localizeError(error.message||"ส่งคำสั่งซื้อไม่สำเร็จ"));}
  finally{submit.disabled=false;submit.classList.remove("is-processing");submit.textContent=t("submitOrder");}
});
function paymentLabel(payment){if(CURRENT_LANGUAGE==="en")return ({"โอนธนาคาร":"Bank transfer","เงินสด":"Cash"})[payment]||payment;return ({"โอนธนาคาร":"โอนธนาคาร","เงินสด":"เงินสด"})[payment]||payment;}
function statusLabel(status){
  const labels={"รอตรวจสอบ":CURRENT_LANGUAGE==="en"?"Pending review":"รอตรวจสอบ","ยืนยันแล้ว":CURRENT_LANGUAGE==="en"?"Confirmed":"ยืนยันแล้ว","กำลังทำ":t('preparingStatus'),"กำลังจัดเตรียมสินค้า":t('preparingStatus'),"พร้อมรับ/จัดส่ง":t('readyStatus'),"พร้อมรับสินค้า":t('readyStatus'),"จัดเตรียมของสำเร็จ รอจัดส่ง":t('readyStatus'),"สำเร็จ / รับสินค้าแล้ว":CURRENT_LANGUAGE==="en"?"Completed":"สำเร็จ / รับสินค้าแล้ว","จัดส่งสำเร็จแล้ว":t('shippedStatus'),"รับสินค้าแล้ว":t('pickedUpStatus'),"ยกเลิก":CURRENT_LANGUAGE==="en"?"Cancelled":"ยกเลิก"};
  return labels[status]||status;
}

function updateRedeemUi(){
  const points=Number(CURRENT_MEMBER?.points)||0,max=Math.min(99,Math.floor(points/CONFIG.rewardPoints));REDEEM_QTY=Math.max(1,Math.min(REDEEM_QTY,Math.max(1,max)));
  $('#redeemQty').textContent=String(REDEEM_QTY);$('#redeemCost').textContent=CURRENT_LANGUAGE==='en'?`Uses ${REDEEM_QTY*CONFIG.rewardPoints} points`:`ใช้ ${REDEEM_QTY*CONFIG.rewardPoints} แต้ม`;
  $('#redeemMinus').disabled=REDEEM_QTY<=1;$('#redeemPlus').disabled=REDEEM_QTY>=max;$('#redeemButton').disabled=max<1||!$('#redeemArea').value;
}
function renderHistory(rows){
  const box=$('#purchaseHistory');box.replaceChildren();if(!rows.length){const p=document.createElement('p');p.className='hint';p.textContent=CURRENT_LANGUAGE==='en'?'No orders found yet.':'ยังไม่มีประวัติการสั่งซื้อ';box.append(p);return;}
  rows.forEach(order=>{const card=document.createElement('article');card.className='history-item';const head=document.createElement('div');head.className='history-head';const id=document.createElement('b');id.textContent=order.id;const status=document.createElement('span');status.textContent=statusLabel(order.status);head.append(id,status);const meta=document.createElement('p');meta.textContent=`${formatDate(order.createdAt||order.date)} · ${money(order.total)}`;const items=document.createElement('p');items.textContent=(order.items||[]).map(item=>`${item.name} × ${item.qty}`).join(', ');const earned=document.createElement('p');earned.textContent=(CURRENT_LANGUAGE==='en'?'Points earned: ':'แต้มที่ได้รับ: ')+(Number(order.points)||0);const details=document.createElement('p');details.textContent=order.area==='ต่างจังหวัด'?(CURRENT_LANGUAGE==='en'?'Delivery':'จัดส่งต่างจังหวัด'):(CURRENT_LANGUAGE==='en'?'Pickup: ':'รับสินค้า: ')+(order.pickup||'');const track=document.createElement('button');track.type='button';track.className='text-button';track.textContent=CURRENT_LANGUAGE==='en'?'Track this order':'ติดตามคำสั่งซื้อนี้';track.addEventListener('click',()=>{$('#trackOrderId').value=order.id;$('#trackContactType').value=CURRENT_MEMBER.contactType;$('#trackContactValue').value=CURRENT_MEMBER.contactValue;refreshContactFields();location.hash='#track';$('#trackOrderBtn').click();});card.append(head,meta,items,details,earned,track);if(order.sellerMessage){const msg=document.createElement('p');msg.className='history-message';msg.textContent=(CURRENT_LANGUAGE==='en'?'Shop message: ':'ข้อความจากร้าน: ')+order.sellerMessage;card.append(msg);}box.append(card);});
}
async function loadMemberHistory(){if(!CURRENT_MEMBER)return;const rows=await api('memberHistory',{contactType:CURRENT_MEMBER.contactType,contactValue:CURRENT_MEMBER.contactValue});renderHistory(rows);}
async function refreshMember(){if(!CURRENT_MEMBER)return;const fresh=await api('lookupMember',{contactType:CURRENT_MEMBER.contactType,contactValue:CURRENT_MEMBER.contactValue});CURRENT_MEMBER=fresh;$('#pointsValue').textContent=String(fresh.points);$('#pointsProgress').style.width=`${Math.min(100,(fresh.points%CONFIG.rewardPoints)/CONFIG.rewardPoints*100)}%`;
  $('#pointsMessage').textContent=CURRENT_LANGUAGE==='en'?`${fresh.points} redeemable points · ${fresh.lifetimePoints} lifetime points`:`มี ${fresh.points} แต้มที่ใช้แลกได้ · Lifetime Points ${fresh.lifetimePoints} แต้ม`;
  $('#memberDisplayName').textContent=fresh.name||'COOKIE LOVER';$('#memberIdDisplay').textContent=fresh.id||'—';$('#memberNickname').value=fresh.name||'';$('#memberEmail').value=fresh.email||'';$('#memberTierConsent').checked=!!fresh.tierConsent;$('#memberTools').classList.remove('hidden');updateRedeemUi();await loadMemberHistory();
}
$('#lookupMember').addEventListener('click',async()=>{
  let contact;try{contact=readContact('memberContactType','memberContactValue');}catch(error){alert(localizeError(error.message));return;}
  const button=$('#lookupMember');button.disabled=true;
  try{CURRENT_MEMBER={...contact};await refreshMember();}catch(error){$('#memberTools').classList.add('hidden');alert(localizeError(error.message||'ตรวจสอบสมาชิกไม่สำเร็จ'));}
  finally{button.disabled=false;}
});
$('#redeemMinus').addEventListener('click',()=>{REDEEM_QTY=Math.max(1,REDEEM_QTY-1);updateRedeemUi();});
$('#redeemPlus').addEventListener('click',()=>{REDEEM_QTY=Math.min(99,Math.floor((Number(CURRENT_MEMBER?.points)||0)/CONFIG.rewardPoints),REDEEM_QTY+1);updateRedeemUi();});
$('#redeemArea').addEventListener('change',()=>{
  const area=$('#redeemArea').value;$('#redeemPickupWrap').classList.toggle('hidden',area!=='สุพรรณบุรี');$('#redeemAddressWrap').classList.toggle('hidden',area!=='ต่างจังหวัด');$('#redeemSlipWrap').classList.toggle('hidden',area!=='ต่างจังหวัด');$('#redeemPaymentWrap').classList.toggle('hidden',area!=='ต่างจังหวัด');
  if(area!=='ต่างจังหวัด'){$('#redeemPayment').value='ไม่ต้องชำระ';$('#redeemSlip').value='';}
  else if($('#redeemPayment').value==='ไม่ต้องชำระ'){$('#redeemPayment').value='โอนธนาคาร';}
  updateRedeemUi();
});
$('#redeemPickup').addEventListener('change',()=>$('#redeemOtherWrap').classList.toggle('hidden',$('#redeemPickup').value!=='อื่นๆ'));
$('#redeemPayment').addEventListener('change',()=>{});
$('#redeemButton').addEventListener('click',async()=>{
  if(!CURRENT_MEMBER)return;const area=$('#redeemArea').value;if(!area){alert(CURRENT_LANGUAGE==='en'?'Choose pickup or delivery.':'กรุณาเลือกพื้นที่รับสินค้า');return;}
  const date=$('#redeemDate').value;if(!date||date<localDateString(minOrderDate())){alert(CURRENT_LANGUAGE==='en'?'Choose a date at least 3 days ahead.':'กรุณาเลือกวันล่วงหน้าอย่างน้อย 3 วัน');return;}
  if(area==='สุพรรณบุรี'&&!$('#redeemPickup').value){alert(CURRENT_LANGUAGE==='en'?'Choose a pickup point.':'กรุณาเลือกจุดรับสินค้า');return;}
  if(area==='สุพรรณบุรี'&&$('#redeemPickup').value==='อื่นๆ'&&!$('#redeemOther').value.trim()){alert(CURRENT_LANGUAGE==='en'?'Enter the pickup location.':'กรุณาระบุสถานที่นัดรับ');return;}
  if(area==='ต่างจังหวัด'&&!$('#redeemAddress').value.trim()){alert(CURRENT_LANGUAGE==='en'?'Enter your delivery address.':'กรุณากรอกที่อยู่จัดส่ง');return;}
  let slipData='';if(area==='ต่างจังหวัด'){if(!$('#redeemSlip').files[0]){alert(CURRENT_LANGUAGE==='en'?'Attach the shipping payment slip.':'กรุณาแนบสลิปค่าจัดส่ง');return;}try{slipData=await readFile($('#redeemSlip').files[0]);}catch(e){alert(e.message);return;}}
  const button=$('#redeemButton');button.disabled=true;button.textContent=CURRENT_LANGUAGE==='en'?'Submitting…':'กำลังส่งคำสั่งแลกแต้ม…';
  try{const result=await api('redeemReward',{contactType:CURRENT_MEMBER.contactType,contactValue:CURRENT_MEMBER.contactValue,qty:REDEEM_QTY,area,pickup:area==='สุพรรณบุรี'?($('#redeemPickup').value==='อื่นๆ'?$('#redeemOther').value.trim():$('#redeemPickup').value):'',address:area==='ต่างจังหวัด'?$('#redeemAddress').value.trim():'',desiredDate:date,payment:area==='ต่างจังหวัด'?$('#redeemPayment').value:'ไม่ต้องชำระ',slipData,requestKey:makeRequestKey()});
    $('#redeemResult').textContent=(CURRENT_LANGUAGE==='en'?'Redemption order ':'ส่งคำสั่งแลกแต้มแล้ว เลขออเดอร์ ')+result.id+(CURRENT_LANGUAGE==='en'?'. Remaining points: ':'. แต้มคงเหลือ: ')+result.points;
    $('#redeemArea').value='';$('#redeemPickup').value='';$('#redeemAddress').value='';$('#redeemDate').value='';$('#redeemDateLabel').textContent=t('monthSelect');$('#redeemSlip').value='';$('#redeemPayment').value='ไม่ต้องชำระ';$('#redeemPickupWrap').classList.add('hidden');$('#redeemAddressWrap').classList.add('hidden');$('#redeemSlipWrap').classList.add('hidden');$('#redeemPaymentWrap').classList.remove('hidden');
    await refreshMember();loadTierList();
  }catch(error){alert(localizeError(error.message||'แลกแต้มไม่สำเร็จ'));}
  finally{button.textContent=t('redeemNow');updateRedeemUi();}
});
$('#historyButton').addEventListener('click',async()=>{try{await loadMemberHistory();}catch(e){alert(localizeError(e.message));}});
$('#saveMemberSettings').addEventListener('click',async()=>{
  if(!CURRENT_MEMBER)return;const button=$('#saveMemberSettings');button.disabled=true;
  try{await api('updateMemberSettings',{...CURRENT_MEMBER,name:$('#memberNickname').value.trim(),email:$('#memberEmail').value.trim(),tierConsent:$('#memberTierConsent').checked});await refreshMember();loadTierList();alert(CURRENT_LANGUAGE==='en'?'Member details saved.':'บันทึกข้อมูลสมาชิกแล้ว');}
  catch(e){alert(localizeError(e.message));}finally{button.disabled=false;}
});

function fillRankingList(container,items,kind){
  if(!container)return;container.replaceChildren();
  if(!items.length){const empty=document.createElement('p');empty.className='ranking-empty';empty.textContent=kind==='products'?(CURRENT_LANGUAGE==='en'?'Cookie rankings will appear after completed orders.':'อันดับคุกกี้จะแสดงเมื่อมีออร์เดอร์ที่สำเร็จ'):(CURRENT_LANGUAGE==='en'?'Member rankings appear for customers who opt in.':'อันดับสมาชิกจะแสดงเฉพาะผู้ที่กดยินยอม');container.append(empty);return;}
  items.forEach((item,i)=>{const row=document.createElement('div');row.className='ranking-row';const rank=document.createElement('span');rank.className='ranking-number';rank.textContent=String(i+1);const name=document.createElement('b');name.textContent=item.name;const count=document.createElement('strong');count.textContent=kind==='products'?(CURRENT_LANGUAGE==='en'?`${item.quantity} sold`:`${item.quantity} ชิ้น`):`${item.lifetimePoints} pts`;row.append(rank,name,count);container.append(row);});
}
function fillHeroRanking(container,items,kind){
  if(!container)return;container.replaceChildren();
  if(!items.length){const empty=document.createElement('span');empty.textContent=CURRENT_LANGUAGE==='en'?'Coming soon':'รอข้อมูลอันดับ';container.append(empty);return;}
  items.slice(0,3).forEach((item,i)=>{const row=document.createElement('span');row.className='hero-ranking-row';const rank=document.createElement('i');rank.textContent=String(i+1);const name=document.createElement('b');name.textContent=item.name;const value=document.createElement('small');value.textContent=kind==='products'?`${item.quantity} ${CURRENT_LANGUAGE==='en'?'sold':'ชิ้น'}`:`${item.lifetimePoints} pts`;row.append(rank,name,value);container.append(row);});
}
async function loadTierList(){
  try{
    const data=await api('getTierList');
    fillRankingList($('#popularRanking'),data.products||[],'products');
    fillRankingList($('#customerRanking'),data.customers||[],'customers');
    fillHeroRanking($('#heroCookieRanking'),data.products||[],'products');
    fillHeroRanking($('#heroMemberRanking'),data.customers||[],'customers');
  }catch(e){
    console.warn('Tier list unavailable',e);
    fillRankingList($('#popularRanking'),[],'products');fillRankingList($('#customerRanking'),[],'customers');
    fillHeroRanking($('#heroCookieRanking'),[],'products');fillHeroRanking($('#heroMemberRanking'),[],'customers');
  }
}

function safeTrackingUrl(value){
  try{const url=new URL(String(value||''));return ['http:','https:'].includes(url.protocol)?url.href:'';}catch(e){return '';}
}
function renderTrackingResult(result){
  const box=$("#trackResult");
  const delivery=result.area==='ต่างจังหวัด'?(CURRENT_LANGUAGE==='en'?'Delivery':'จัดส่งต่างจังหวัด'):(result.pickup|| (CURRENT_LANGUAGE==='en'?'Pickup':'รับสินค้าเอง'));
  const trackUrl=safeTrackingUrl(result.trackingLink);
  box.innerHTML=`<div class="track-result-card"><div class="track-result-head"><b>${CURRENT_LANGUAGE==="en"?"Order":"ออร์เดอร์"} ${escapeHtml(result.id)}</b><span class="track-status">${escapeHtml(statusLabel(result.status))}</span></div>
    <p>${CURRENT_LANGUAGE==="en"?"Requested date":"วันที่ต้องรับ/จัดส่ง"}: ${escapeHtml(formatDate(result.date))}</p>
    <p>${CURRENT_LANGUAGE==="en"?"Items":"รายการ"}: ${escapeHtml((result.items||[]).map(x=>`${x.name} × ${x.qty}`).join(', '))}</p>
    <p>${CURRENT_LANGUAGE==="en"?"Delivery":"การรับสินค้า"}: ${escapeHtml(delivery)}</p>
    <p>${CURRENT_LANGUAGE==="en"?"Total":"ยอดรวม"}: ${money(result.total)}</p>
    <p>${CURRENT_LANGUAGE==="en"?"Payment":"ชำระเงิน"}: ${escapeHtml(paymentLabel(result.payment))}</p>
    ${result.carrier?`<p><b>${escapeHtml(t('carrierLabel'))}:</b> ${escapeHtml(result.carrier)}</p>`:''}
    ${result.trackingNumber?`<p><b>${escapeHtml(t('trackingNumberLabel'))}:</b> ${escapeHtml(result.trackingNumber)}</p>`:''}
    ${result.dispatchDate?`<p><b>${escapeHtml(t('dispatchDateLabel'))}:</b> ${escapeHtml(formatDate(result.dispatchDate))}</p>`:''}
    ${trackUrl?`<p><a class="tracking-link" href="${escapeHtml(trackUrl)}" target="_blank" rel="noopener">${escapeHtml(t('trackParcel'))} ↗</a></p>`:''}
    ${result.sellerMessage?`<p class="history-message"><b>${escapeHtml(t('orderMessage'))}:</b> ${escapeHtml(result.sellerMessage)}</p>`:''}
    <p class="tracking-auto-note">${CURRENT_LANGUAGE==='en'?'Status refreshes automatically while this page is open.':'สถานะจะอัปเดตอัตโนมัติขณะเปิดหน้านี้'}</p></div>`;
}
async function refreshTrackedOrder(silent=false){
  if(!TRACK_REQUEST)return;
  try{const result=await api('trackOrder',TRACK_REQUEST);renderTrackingResult(result);}
  catch(error){if(!silent)$('#trackResult').textContent=localizeError(error.message||'ไม่พบคำสั่งซื้อ');}
}
$('#trackOrderBtn').addEventListener('click',async()=>{
  const id=$('#trackOrderId').value.trim();if(!id){alert(CURRENT_LANGUAGE==='en'?'Please enter your order number.':'กรุณากรอกเลขออเดอร์');return;}
  let contact;try{contact=readContact('trackContactType','trackContactValue');}catch(error){alert(localizeError(error.message));return;}
  TRACK_REQUEST={id,...contact};const box=$('#trackResult'),button=$('#trackOrderBtn');box.textContent=CURRENT_LANGUAGE==='en'?'Checking…':'กำลังตรวจสอบ…';button.disabled=true;
  try{
    await refreshTrackedOrder(false);
    if(TRACK_POLL_TIMER)clearInterval(TRACK_POLL_TIMER);
    TRACK_POLL_TIMER=setInterval(()=>{if(document.visibilityState==='visible')refreshTrackedOrder(true);},20000);
  }catch(error){box.textContent=localizeError(error.message||'ไม่พบคำสั่งซื้อ');}
  finally{button.disabled=false;}
});

async function loadProducts(){
  try{
    const remote=await api("getProducts");
    if(Array.isArray(remote)&&remote.length){
      PRODUCTS=remote.filter(product=>product.active!==false).map(product=>({...product,price:productPrice(product)}));
      // Preserve the four agreed menu prices even if an old sheet contains outdated values.
      PRODUCTS=PRODUCTS.map(product=>({...product,price:productPrice(product)}));
    }
  }catch(error){console.warn("Using local cookie menu; product API could not be loaded.",error);}
  renderProducts();renderOrderPicker();renderCart();
}

function initialize(){
  $("#year").textContent=new Date().getFullYear();
  updateContactField("contactType","contactValue","contactValueLabel");
  updateContactField("memberContactType","memberContactValue","memberContactValueLabel");
  updateContactField("trackContactType","trackContactValue","trackContactValueLabel");
  setupCalendars();restoreProfile();bindProfileMemory();
  updatePaymentOptions();renderProducts();renderOrderPicker();renderCart();
  loadProducts();loadTierList();
}
applyLanguage(CURRENT_LANGUAGE);
initialize();
