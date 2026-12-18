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

const I18N = {
  navMenu:{th:"เมนู",en:"MENU"},
  navOrder:{th:"สั่งซื้อ",en:"ORDER"},
  navHowto:{th:"วิธีสั่งซื้อ",en:"HOW TO ORDER"},
  navContact:{th:"ช่องทางการติดต่อ",en:"CONTACT"},
  navMember:{th:"สะสมแต้ม",en:"MEMBER"},
  navTrack:{th:"สถานะคำสั่งซื้อ",en:"TRACK"},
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
  contactIntro:{th:"มีคำถามเกี่ยวกับคุกกี้หรือคำสั่งซื้อ ติดต่อเราได้เลย",en:"Questions about our cookies or your order? Get in touch."}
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
function formatDate(value){if(!value)return "—";const d=new Date(value);return Number.isNaN(d.getTime())?String(value):d.toLocaleDateString(CURRENT_LANGUAGE==="en"?"en-GB":"th-TH",{day:"numeric",month:"short",year:"numeric"});}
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

function setMinimumOrderDate(){const field=$("#desiredDate"),min=new Date();min.setHours(0,0,0,0);min.setDate(min.getDate()+CONFIG.minAdvanceDays);field.min=localDateString(min);}
setMinimumOrderDate();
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
  // After adding from the menu, take the customer straight to the order form.
  const orderSection=$("#order");
  if(orderSection){
    orderSection.scrollIntoView({behavior:"smooth",block:"start"});
    orderSection.classList.remove("order-section-highlight");
    requestAnimationFrame(()=>orderSection.classList.add("order-section-highlight"));
    window.setTimeout(()=>orderSection.classList.remove("order-section-highlight"),1100);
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
  const desiredDate=String(fd.get("desiredDate")||"");if(!desiredDate||desiredDate<$("#desiredDate").min){alert(CURRENT_LANGUAGE==="en"?"Please choose a date at least 3 days ahead.":"กรุณาเลือกวันรับสินค้าล่วงหน้าอย่างน้อย 3 วัน");return;}
  const submit=$(".submit-button");submit.disabled=true;submit.textContent=CURRENT_LANGUAGE==="en"?"Submitting…":"กำลังส่งคำสั่งซื้อ…";
  try{
    const slipData=payment==="เงินสด"?"":await readFile($("#slip").files[0]);
    const result=await api("createOrder",{
      name,contactType:contact.contactType,contactValue:contact.contactValue,
      items:cartState.entries.map(([productName,qty])=>({name:productName,qty})),
      area,pickup:area==="สุพรรณบุรี"?($("#pickupPoint").value==="อื่นๆ"?$("#otherPlace").value.trim():$("#pickupPoint").value):"",
      address:area==="ต่างจังหวัด"?String(fd.get("shippingAddress")||"").trim():"",
      desiredDate,note:String(fd.get("note")||"").trim(),payment,slipData
    });
    const box=$("#orderSuccess");box.classList.remove("hidden");
    box.innerHTML=`<h3>${CURRENT_LANGUAGE==="en"?"THANK YOU FOR YOUR ORDER!":"ขอบคุณสำหรับคำสั่งซื้อ"}</h3>
      <p>${CURRENT_LANGUAGE==="en"?"Order number":"เลขออเดอร์ของคุณ"}: <b>${escapeHtml(result.id)}</b></p>
      <p>${CURRENT_LANGUAGE==="en"?"Total":"ยอดรวม"}: <b>${money(result.total)}</b> · ${escapeHtml(paymentLabel(payment))}</p>
      <p>Member ID: <b>${escapeHtml(result.memberId||"—")}</b></p>
      <p>${CURRENT_LANGUAGE==="en"?"Status":"สถานะ"}: ${escapeHtml(statusLabel(result.status))}</p>
      <p class="hint">${CURRENT_LANGUAGE==="en"?"Keep your order number and use the same membership contact to track your order.":"เก็บเลขออเดอร์ไว้ และใช้ข้อมูลสมาชิกเดิมเพื่อตรวจสอบสถานะ"}</p>`;
    Object.keys(cart).forEach(key=>delete cart[key]);form.reset();$("#slipPreview").replaceChildren();
    $("#orderSuccess").scrollIntoView({behavior:"smooth",block:"center"});toggleLocation();applyLanguage(CURRENT_LANGUAGE);
  }catch(error){alert(localizeError(error.message||"ส่งคำสั่งซื้อไม่สำเร็จ"));}
  finally{submit.disabled=false;submit.textContent=t("submitOrder");}
});
function paymentLabel(payment){if(CURRENT_LANGUAGE==="en")return ({"โอนธนาคาร":"Bank transfer","เงินสด":"Cash"})[payment]||payment;return ({"โอนธนาคาร":"โอนธนาคาร","เงินสด":"เงินสด"})[payment]||payment;}
function statusLabel(status){if(CURRENT_LANGUAGE==="en")return ({"รอตรวจสอบ":"Pending review","ยืนยันแล้ว":"Confirmed","กำลังทำ":"Preparing","พร้อมรับ/จัดส่ง":"Ready for pickup / delivery","สำเร็จ / รับสินค้าแล้ว":"Completed / collected","ยกเลิก":"Cancelled"})[status]||status;return status;}

$("#lookupMember").addEventListener("click",async()=>{
  let contact;try{contact=readContact("memberContactType","memberContactValue");}catch(error){alert(localizeError(error.message));return;}
  const button=$("#lookupMember");button.disabled=true;
  try{
    const member=await api("lookupMember",contact);
    $("#memberDisplayName").textContent=member.name||member.contactValue||"YOUR NAME";
    $("#memberIdDisplay").textContent=member.id||"—";
    $("#pointsValue").textContent=Number(member.points)||0;
    $("#pointsProgress").style.width=`${Math.min(100,(Number(member.points)||0)/CONFIG.rewardPoints*100)}%`;
    $("#pointsMessage").textContent=member.canRedeem
      ?(CURRENT_LANGUAGE==="en"?"You can redeem one free Original Cookie. Please contact the shop.":"คุณมีสิทธิ์แลก Original Cookie ฟรี 1 ชิ้นแล้ว กรุณาแจ้งร้าน")
      :(CURRENT_LANGUAGE==="en"?`Earn ${member.needed} more points to redeem a free Original Cookie.`:`สะสมอีก ${member.needed} แต้ม เพื่อแลก Original Cookie ฟรี 1 ชิ้น`);
  }catch(error){alert(localizeError(error.message||"ตรวจสอบสมาชิกไม่สำเร็จ"));}
  finally{button.disabled=false;}
});

$("#trackOrderBtn").addEventListener("click",async()=>{
  const id=$("#trackOrderId").value.trim();if(!id){alert(CURRENT_LANGUAGE==="en"?"Please enter your order number.":"กรุณากรอกเลขออเดอร์");return;}
  let contact;try{contact=readContact("trackContactType","trackContactValue");}catch(error){alert(localizeError(error.message));return;}
  const box=$("#trackResult"),button=$("#trackOrderBtn");box.textContent=CURRENT_LANGUAGE==="en"?"Checking…":"กำลังตรวจสอบ…";button.disabled=true;
  try{
    const result=await api("trackOrder",{id,...contact});
    box.innerHTML=`<div class="track-result-card"><b>${CURRENT_LANGUAGE==="en"?"Order":"ออเดอร์"} ${escapeHtml(result.id)}</b>
      <p>${CURRENT_LANGUAGE==="en"?"Status":"สถานะ"}: <strong>${escapeHtml(statusLabel(result.status))}</strong></p>
      <p>${CURRENT_LANGUAGE==="en"?"Requested date":"วันที่รับสินค้า"}: ${escapeHtml(formatDate(result.date))}</p>
      <p>${CURRENT_LANGUAGE==="en"?"Total":"ยอดรวม"}: ${money(result.total)}</p>
      <p>${CURRENT_LANGUAGE==="en"?"Payment":"ชำระเงิน"}: ${escapeHtml(paymentLabel(result.payment))}</p></div>`;
  }catch(error){box.textContent=localizeError(error.message||"ไม่พบคำสั่งซื้อ");}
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
  setMinimumOrderDate();
  $("#year").textContent=new Date().getFullYear();
  updateContactField("contactType","contactValue","contactValueLabel");
  updateContactField("memberContactType","memberContactValue","memberContactValueLabel");
  updateContactField("trackContactType","trackContactValue","trackContactValueLabel");
  updatePaymentOptions();renderProducts();renderOrderPicker();renderCart();
  loadProducts();
}
applyLanguage(CURRENT_LANGUAGE);
initialize();
