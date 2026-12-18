/**
 * R&J COUTURE - Clothing Store Management
 * Google Apps Script + Google Sheets
 * Licensed build: owner-bound activation.
 */
const CFG = Object.freeze({
  STORE_NAME: 'RJ SOFT',
  PHONE: '01005883940',
  CURRENCY: 'ج.م',
  LICENSE_OWNER: 'Fady / R&J COUTURE',
  // Private license key for this build. Do not share it.
  LICENSE_KEY: 'RJ-COUTURE-FADY-2026-7Q4M-9K2X',
  SESSION_SECONDS: 21600
});

const HEADERS = {
  Products: ['ID','Barcode','Name','Category','Brand','Color','Size','PurchasePrice','SalePrice','Qty','MinQty','Supplier','Notes','CreatedAt','UpdatedAt','ImageURL','Online','Desc','Unit','Expiry','WarrantyMonths','TrackSerial','NoStock'],
  Sales: ['InvoiceNo','Date','Customer','PaymentMethod','Subtotal','Discount','Paid','Total','Change','User','UpdatedAt','OrderType','TableNo'],
  SaleItems: ['InvoiceNo','Barcode','ProductID','Name','Color','Size','Qty','UnitPrice','Discount','LineTotal','Note'],
  Customers: ['ID','Name','Phone','Address','Notes','CreatedAt'],
  Suppliers: ['ID','Name','Phone','Address','Notes','CreatedAt'],
  Expenses: ['ID','Date','Category','Amount','Notes','User'],
  Users: ['Username','PasswordHash','Name','Role','Active','CreatedAt','Permissions'],
  Settings: ['Key','Value'],
  Purchases: ['PurchaseNo','Date','Supplier','PaymentMethod','Subtotal','Discount','Total','Paid','Remaining','User'],
  PurchaseItems: ['PurchaseNo','Barcode','ProductID','Name','Color','Size','Qty','UnitCost','LineTotal'],
  Returns: ['ReturnNo','Date','InvoiceNo','Total','RefundMethod','Reason','Restocked','User'],
  ReturnItems: ['ReturnNo','InvoiceNo','Barcode','ProductID','Name','Size','Qty','UnitNet','LineTotal'],
  Vouchers: ['ID','Date','Type','Party','Amount','Method','Notes','User'],
  Shifts: ['ID','OpenedAt','OpenedBy','OpeningCash','ClosedAt','ClosedBy','ExpectedCash','CountedCash','Difference','Notes'],
  Quotes: ['QuoteNo','Date','Customer','Phone','Notes','ValidUntil','Subtotal','Discount','Total','Status','User','InvoiceNo'],
  QuoteItems: ['QuoteNo','Barcode','ProductID','Name','Color','Size','Unit','Qty','UnitPrice','Discount','LineTotal'],
  StockCounts: ['ID','StartedAt','StartedBy','Scope','Status','ApprovedAt','ApprovedBy','ItemsCount','DiffCount','DiffValue','Notes'],
  Drafts: ['DraftNo','Date','Customer','PaymentMethod','Discount','Notes','User','ItemsJson','OrderType','TableNo'],
  AddOns: ['ID','Name','Price','Category'],
  Serials: ['Serial','Barcode','ProductID','Name','InvoiceNo','SoldAt','Customer','WarrantyMonths','WarrantyEnd','Status','User'],
  StockCountItems: ['CountID','ProductID','Barcode','Name','Category','Unit','SystemQty','CountedQty','Diff','Cost']
};

function ensureStore_(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if(!ss) throw new Error('اربط المشروع بملف Google Sheets ثم أعد المحاولة.');

  Object.keys(HEADERS).forEach(name=>{
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    const headers = HEADERS[name];
    if(sh.getLastRow()===0){
      sh.getRange(1,1,1,headers.length).setValues([headers]);
    }else if(['Purchases','PurchaseItems','Returns','ReturnItems'].indexOf(name)<0){
      const current = sh.getRange(1,1,1,headers.length).getValues()[0];
      if(current.join('|')!==headers.join('|')){
        sh.getRange(1,1,1,headers.length).setValues([headers]);
      }
    }
    sh.setFrozenRows(1);
  });

  const users = ss.getSheetByName('Users');
  if(users.getLastRow()<2){
    users.appendRow(['admin',hash_('admin123'),'مدير المحل','admin',true,new Date()]);
  }
  return ss;
}

function requireAdmin_(token){
  const u = auth_(token);
  if(String(u.role||'').toLowerCase()!=='admin') throw new Error('هذه العملية متاحة لمدير المحل فقط.');
  return u;
}

function doGet(e){
  const page = e && e.parameter ? String(e.parameter.page || '').toLowerCase() : '';
  let name = CFG.STORE_NAME;
  try{ name = storeInfo_(SpreadsheetApp.getActiveSpreadsheet()).store || name; }catch(err){}
  if(page === 'store'){
    try{
      return HtmlService.createHtmlOutputFromFile('Store')
        .setTitle(name + ' - المتجر')
        .addMetaTag('viewport','width=device-width, initial-scale=1')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }catch(err){
      return HtmlService.createHtmlOutput('<div dir="rtl" style="font:16px Tahoma,Arial;padding:40px;text-align:center">ملف <b>Store.html</b> غير مضاف لمشروع Apps Script. أضفه (File ← New ← HTML باسم Store) ثم اعمل Deploy نسخة جديدة.</div>').setTitle(name);
    }
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(name + ' - نظام إدارة المحل')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function setupStore(){
  const ss = ensureStore_();
  const settings = ss.getSheetByName('Settings');
  const map = Object.fromEntries(
    settings.getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>[String(r[0]),r[1]])
  );
  const licenseHash = hash_(CFG.LICENSE_KEY);
  const boundId = ss.getId();

  if(map.LICENSE_HASH !== licenseHash || String(map.LICENSE_SPREADSHEET_ID||'') !== boundId){
    const keep = {
      STORE_NAME: CFG.STORE_NAME,
      PHONE: CFG.PHONE,
      LICENSE_OWNER: CFG.LICENSE_OWNER,
      LICENSE_HASH: licenseHash,
      LICENSE_SPREADSHEET_ID: boundId,
      LICENSE_STATUS: 'ACTIVE',
      ACTIVATED_AT: new Date().toISOString()
    };
    settings.clearContents();
    settings.getRange(1,1,1,2).setValues([['Key','Value']]);
    Object.keys(keep).forEach(k=>settings.appendRow([k,keep[k]]));
  }
  return {ok:true,store:CFG.STORE_NAME,license:'ACTIVE'};
}

function hash_(value){
  return Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(value),
    Utilities.Charset.UTF_8
  ).map(b=>('0'+(b & 255).toString(16)).slice(-2)).join('');
}

function license_(ss){
  const sh = ss.getSheetByName('Settings');
  if(!sh || sh.getLastRow()<2) throw new Error('شغّل setupStore مرة واحدة.');
  const m = Object.fromEntries(sh.getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>[String(r[0]),r[1]]));
  if(m.LICENSE_STATUS !== 'ACTIVE' || m.LICENSE_HASH !== hash_(CFG.LICENSE_KEY) || String(m.LICENSE_SPREADSHEET_ID) !== ss.getId()){
    throw new Error('الترخيص غير صالح لهذه النسخة.');
  }
  return true;
}

function ensureStoreOnce_(ss){
  // ترقية البرنامج بتضيف شيتات جديدة أحيانًا (زي Vouchers أو Shifts)؛ من غير الفحص ده، أي تركيب قديم
  // ميبقاش عنده الشيت الجديد غير لو حد شغّل "فحص الآن" يدويًا بعد الترقية، فتحصل أخطاء زي appendRow على شيت مش موجود.
  // هنا بنتأكد مرة واحدة بس (مش على كل طلب) إن كل الشيتات المطلوبة موجودة، وبنسجل إننا عملنا كده عشان مانعيدش الفحص كل مرة.
  try{
    const props = PropertiesService.getScriptProperties();
    const sig = Object.keys(HEADERS).sort().join(',');
    if(props.getProperty('STORE_ENSURED_FOR_HEADERS') === sig) return;
    ensureStore_();
    props.setProperty('STORE_ENSURED_FOR_HEADERS', sig);
  }catch(e){ /* لو فشل الفحص هنا منسيبش تسجيل الدخول يقع بسببه - الدوال اللي محتاجة الشيت هتفشل برسالة واضحة لو فعلاً ناقص */ }
}
function auth_(token){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  license_(ss);
  ensureStoreOnce_(ss);
  const cache = CacheService.getScriptCache(), key = 'RJ_SESSION_'+String(token||'');
  const raw = cache.get(key);
  if(!raw) throw new Error('انتهت الجلسة. سجّل الدخول مرة أخرى.');
  const s = JSON.parse(raw), v = usersVer_();
  if(s.ver!==v){
    const row = userRow_(s.username);
    if(!row || row[4]===false){ cache.remove(key); throw new Error('تم إيقاف هذا الحساب أو حذفه.'); }
    s.name = String(row[2]||s.username); s.role = String(row[3]||'staff'); s.perms = permsOf_(s.role,row[6]); s.ver = v;
    cache.put(key, JSON.stringify(s), CFG.SESSION_SECONDS);
  }
  return s;
}

function login(user, pass){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  license_(ss);
  const sh = ss.getSheetByName('Users');
  if(!sh) throw new Error('شغّل setupStore أولاً.');
  const username = String(user||'').trim();
  const password = String(pass||'');
  const data = sh.getDataRange().getValues();
  for(let i=1;i<data.length;i++){
    const row = data[i];
    if(String(row[0]).trim()===username && String(row[1])===hash_(password) && row[4]!==false){
      const token = Utilities.getUuid();
      const role=String(row[3]||'staff'); const session = {username, name:String(row[2]||username), role:role, perms:permsOf_(role,row[6]), ver:usersVer_()};
      CacheService.getScriptCache().put('RJ_SESSION_'+token, JSON.stringify(session), CFG.SESSION_SECONDS);
      return {ok:true, token, user:session, mustChange: String(row[1])===hash_('admin123')};
    }
  }
  return {ok:false,message:'اسم المستخدم أو كلمة المرور غير صحيحة'};
}

function logout(token){
  CacheService.getScriptCache().remove('RJ_SESSION_'+String(token||''));
  return true;
}

function rows_(name){
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if(!sh || sh.getLastRow()<2) return [];
  const values = sh.getDataRange().getValues();
  const headers = NEW_SHEETS_.indexOf(name)>=0 ? values[0].map(h=>hdrCanon_(h,name)) : values[0];
  return values.slice(1).filter(r=>r.some(v=>v!=='' && v!==null)).map(r=>{
    const o={}; headers.forEach((h,i)=>o[h]=(r[i] instanceof Date)?r[i].toISOString():r[i]); return o;
  });
}

function getProducts(t){const u=auth_(t); const rows=rows_('Products'); if(!can_(u,'see_cost')) rows.forEach(r=>{r.PurchasePrice=0;}); return rows;}

function getPublicProducts(){
  license_(SpreadsheetApp.getActiveSpreadsheet());
  return storeProducts_().map(p=>({ID:p.id,Name:p.name,Category:p.category,Brand:p.brand,Color:p.color,Size:p.size,SalePrice:p.price,Qty:p.stock,ImageURL:p.img,Desc:p.desc}));
}

function customerBalance_(sales,vouchers,name){
  let owed=0;
  sales.forEach(s=>{ if(String(s.Customer||'').trim()===name) owed+=(Number(s.Total)||0)-(Number(s.Paid)||0); });
  vouchers.forEach(v=>{ if(String(v.Type)==='قبض' && String(v.Party||'').trim()===name) owed-=Number(v.Amount)||0; });
  return owed;
}
function supplierBalance_(purchases,vouchers,name){
  let owed=0;
  purchases.forEach(p=>{ if(String(p.Supplier||'').trim()===name) owed+=(Number(p.Total)||0)-(Number(p.Paid)||0); });
  vouchers.forEach(v=>{ if(String(v.Type)==='دفع' && String(v.Party||'').trim()===name) owed-=Number(v.Amount)||0; });
  return owed;
}
function getCustomers(t){
  requireAny_(t,['customers_view','sale']);
  const list=rows_('Customers'), sales=rows_('Sales'), vouchers=rows_('Vouchers');
  return list.map(c=>{ const o=Object.assign({},c); o.Balance=customerBalance_(sales,vouchers,String(c.Name||'').trim()); return o; });
}
function getSuppliers(t){
  requireAny_(t,['suppliers','purchases']);
  const list=rows_('Suppliers'), purchases=rows_('Purchases'), vouchers=rows_('Vouchers');
  return list.map(c=>{ const o=Object.assign({},c); o.Balance=supplierBalance_(purchases,vouchers,String(c.Name||'').trim()); return o; });
}
function getVouchers(t){ requireAny_(t,['vouchers']); return rows_('Vouchers'); }
function addVoucher(t,v){
  const u=requirePerm_(t,'vouchers');
  const type=String(v.Type||'').trim(); if(['قبض','دفع'].indexOf(type)<0) throw new Error('نوع السند غير صحيح.');
  const party=String(v.Party||'').trim(); if(!party) throw new Error('اسم العميل أو المورد مطلوب.');
  const amount=Number(v.Amount)||0; if(amount<=0) throw new Error('المبلغ غير صحيح.');
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Vouchers').appendRow(['V'+Date.now(), new Date(), type, party, amount, String(v.Method||'نقدي'), String(v.Notes||''), u.username]);
  return true;
}
function deleteVoucher(t,id){ return deleteById_(t,'Vouchers',id,'vouchers'); }
function getExpenses(t){requireAny_(t,['expenses_view','dashboard','reports']); return rows_('Expenses');}
function getSales(t){requireAny_(t,['invoices_view','dashboard','reports','returns']); return rows_('Sales');}

function dashboard(t){
  requirePerm_(t,'dashboard');
  const products=rows_('Products'), sales=rows_('Sales'), expenses=rows_('Expenses');
  const tz=Session.getScriptTimeZone() || 'Africa/Cairo';
  const today=Utilities.formatDate(new Date(),tz,'yyyy-MM-dd');
  const salesToday=sales.filter(x=>dateKey_(x.Date,tz)===today);
  const expToday=expenses.filter(x=>dateKey_(x.Date,tz)===today);
  return {
    products:products.length,
    units:products.reduce((a,x)=>a+(q3_(x.Qty)),0),
    stockValue:products.reduce((a,x)=>a+(q3_(x.Qty))*(Number(x.PurchasePrice)||0),0),
    saleValue:products.reduce((a,x)=>a+(q3_(x.Qty))*(Number(x.SalePrice)||0),0),
    low:products.filter(x=>(q3_(x.Qty))<=(Number(x.MinQty)||0)).length,
    todaySales:salesToday.reduce((a,x)=>a+(Number(x.Total)||0),0),
    todayExpenses:expToday.reduce((a,x)=>a+(Number(x.Amount)||0),0),
    invoicesToday:salesToday.length
  };
}

function dateKey_(v,tz){
  if(!v) return '';
  const d=v instanceof Date ? v : new Date(v);
  if(isNaN(d)) return '';
  return Utilities.formatDate(d,tz,'yyyy-MM-dd');
}

function findProductRaw_(t,q){
  auth_(t);

  const normalize = v => String(v ?? '')
    .trim()
    .toLowerCase()
    .replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d))
    .replace(/[۰-۹]/g, d => '۰۱۲۳۴۵۶۷۸۹'.indexOf(d))
    .replace(/\s+/g,'');

  const query = normalize(q);
  if(!query) return null;

  return rows_('Products').find(p => {
    const barcode = normalize(p.Barcode);
    const id = normalize(p.ID);
    const name = normalize(p.Name);

    return barcode === query ||
           id === query ||
           name === query ||
           name.includes(query);
  }) || null;
}

function saveProduct(t,p){
  const u_=requirePerm_(t,'products_edit');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Products');
  const headers=HEADERS.Products;
  const data=sh.getDataRange().getValues();
  const id=String(p.ID||'').trim() || 'P'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  const barcode=String(p.Barcode||'').trim() || String(Date.now()).slice(-10);
  const existingBarcode=data.findIndex((r,i)=>i>0 && String(r[1]).trim()===barcode && String(r[0]).trim()!==id);
  if(existingBarcode>=1) throw new Error('الباركود مستخدم بالفعل.');
  const now=new Date();
  const obj={ID:id,Barcode:barcode,Name:String(p.Name||'').trim(),Category:String(p.Category||''),Brand:String(p.Brand||''),Color:String(p.Color||''),Size:String(p.Size||''),PurchasePrice:Number(p.PurchasePrice)||0,SalePrice:Number(p.SalePrice)||0,Qty:Number(p.Qty)||0,MinQty:Number(p.MinQty)||0,Supplier:String(p.Supplier||''),Notes:String(p.Notes||''),CreatedAt:now,UpdatedAt:now,ImageURL:imgForSheet_(p.ImageURL),Online:(p.Online===false||String(p.Online)==='لا'||String(p.Online)==='false')?'لا':'نعم',Desc:String(p.Desc||'').trim().slice(0,400),Unit:String(p.Unit||'').trim().slice(0,20),Expiry:expNorm_(p.Expiry),WarrantyMonths:Math.max(0,Math.floor(Number(p.WarrantyMonths)||0)),TrackSerial:(p.TrackSerial===true||p.TrackSerial==='نعم')?'نعم':'',NoStock:(p.NoStock===true||p.NoStock==='نعم')?'نعم':''};
  if(!obj.Name) throw new Error('اسم الصنف مطلوب.');
  let row=-1;
  for(let i=1;i<data.length;i++) if(String(data[i][0])===id){row=i+1;break;}
  if(!can_(u_,'see_cost')) obj.PurchasePrice=(row>0?(Number(data[row-1][7])||0):0);
  if(row>0){ ['Expiry','WarrantyMonths','TrackSerial','NoStock'].forEach(k=>{ if(p[k]===undefined){ const ix=headers.indexOf(k); obj[k]=(k==='Expiry')?expNorm_(data[row-1][ix]):(k==='WarrantyMonths'?(Number(data[row-1][ix])||0):String(data[row-1][ix]||'')); } }); }
  const vals=headers.map(h=>obj[h]===undefined?'':obj[h]);
  if(row>0){ vals[13]=sh.getRange(row,14).getValue()||now; sh.getRange(row,1,1,headers.length).setValues([vals]); }
  else sh.appendRow(vals);
  return {ok:true,id,barcode};
}

function deleteProduct(t,id,bc){
  requirePerm_(t,'products_delete');
  const key=String(id==null?'':id).trim(), code=String(bc==null?'':bc).trim();
  if(!key && !code) throw new Error('لم يتم تحديد الصنف المراد حذفه.');
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Products');
    if(!sh) throw new Error('شيت الأصناف غير موجود.');
    const data=sh.getDataRange().getValues();
    const idOf=i=>String(data[i][0]).trim(), bcOf=i=>String(data[i][1]).trim();
    const find=fn=>{ for(let i=1;i<data.length;i++){ if(fn(i)) return i+1; } return -1; };
    let row=-1;
    if(key&&code) row=find(i=>idOf(i)===key&&bcOf(i)===code);   // نفس الـ ID ونفس الباركود
    if(row<0&&key) row=find(i=>idOf(i)===key);                  // بالـ ID
    if(row<0&&code) row=find(i=>!idOf(i)&&bcOf(i)===code);      // صنف بدون ID
    if(row<0&&code) row=find(i=>bcOf(i)===code);                // بالباركود
    if(row<0&&key)  row=find(i=>bcOf(i)===key);                 // توافق قديم: الـ ID اتبعت كباركود
    if(row<0) throw new Error('الصنف غير موجود.');
    sh.deleteRow(row);
    SpreadsheetApp.flush();
    return true;
  }finally{lock.releaseLock();}
}

function saveCustomer(t,c){
  requirePerm_(t,'customers_edit');
  const name=String(c.Name||'').trim();
  if(!name) throw new Error('اسم العميل مطلوب.');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Customers');
  if(c.ID){
    requirePerm_(t,'customers_edit');
    const row=rowById_(sh,c.ID); if(row<0) throw new Error('غير موجود.');
    sh.getRange(row,2,1,4).setValues([[name,String(c.Phone||''),String(c.Address||''),String(c.Notes||'')]]);
    return true;
  }
  sh.appendRow(['C'+Date.now(),name,String(c.Phone||''),String(c.Address||''),String(c.Notes||''),new Date()]);
  return true;
}
function saveSupplier(t,c){
  requirePerm_(t,'suppliers');
  const name=String(c.Name||'').trim();
  if(!name) throw new Error('اسم المورد مطلوب.');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Suppliers');
  if(c.ID){
    requirePerm_(t,'suppliers');
    const row=rowById_(sh,c.ID); if(row<0) throw new Error('غير موجود.');
    sh.getRange(row,2,1,4).setValues([[name,String(c.Phone||''),String(c.Address||''),String(c.Notes||'')]]);
    return true;
  }
  sh.appendRow(['S'+Date.now(),name,String(c.Phone||''),String(c.Address||''),String(c.Notes||''),new Date()]);
  return true;
}
function addExpense(t,e){const u=requireAny_(t,['expenses_add','expenses_edit']);const amount=Number(e.Amount)||0;if(amount<=0)throw new Error('المبلغ غير صحيح.');SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Expenses').appendRow(['E'+Date.now(),new Date(),String(e.Category||'مصروف'),amount,String(e.Notes||''),u.username]);return true;}

function createSale(t,sale){
  const u=requirePerm_(t,'sale'), ss=SpreadsheetApp.getActiveSpreadsheet(), ps=ss.getSheetByName('Products'), sales=ss.getSheetByName('Sales'), items=ss.getSheetByName('SaleItems');
  const list=Array.isArray(sale.items)?sale.items:[]; if(!list.length) throw new Error('الفاتورة فارغة.');
  if(!can_(u,'discount') && ((Number(sale.Discount)||0)>0 || list.some(x=>(Number(x.Discount)||0)>0))) throw new Error('ليس لديك صلاحية منح خصم.');
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const data=ps.getDataRange().getValues(); const byBarcode={};
    for(let i=1;i<data.length;i++) byBarcode[String(data[i][1]).trim()]={row:i+1,qty:Number(data[i][9])||0,name:String(data[i][2]||''),unit:String(data[i][18]||''),wm:Number(data[i][20])||0,track:String(data[i][21]||'')==='نعم',ns:String(data[i][22]||'')==='نعم'};
    const soldSer={}; rows_('Serials').forEach(s=>{ if(String(s.Status)==='مباع') soldSer[String(s.Serial).trim().toLowerCase()]=1; }); const seenSer={};
    let subtotal=0;
    list.forEach(x=>{
      const rec=byBarcode[String(x.Barcode).trim()]; if(!rec) throw new Error('الصنف غير موجود: '+x.Name);
      const q=q3_(x.Qty); if(q<=0 || (!rec.ns && q>rec.qty)) throw new Error('الكمية المتاحة لـ '+rec.name+' هي '+rec.qty);
      if(rec.track){
        const sl=serList_(x.Serials!==undefined?x.Serials:x.Ser);
        if(sl.length!==q) throw new Error('اكتب '+q+' سيريال لـ '+rec.name+' (المكتوب '+sl.length+')');
        sl.forEach(s=>{ const k=s.toLowerCase(); if(seenSer[k]) throw new Error('السيريال '+s+' مكرر في الفاتورة.'); if(soldSer[k]) throw new Error('السيريال '+s+' مسجل كمباع قبل كده.'); seenSer[k]=1; });
        x._sl=sl;
      }
      subtotal = m2_(subtotal + q*(Number(x.UnitPrice)||0) - (Number(x.Discount)||0));
    });
    const discount=Math.max(0,Number(sale.Discount)||0), total=m2_(Math.max(0,subtotal-discount)), paid=Math.max(0,Number(sale.Paid)||0);
    const method=String(sale.PaymentMethod||'نقدي');
    if(method!=='آجل' && paid<total) throw new Error('المدفوع أقل من الإجمالي.');
    const change=m2_(Math.max(0,paid-total)), tz=Session.getScriptTimeZone()||'Africa/Cairo';
    const invoice='INV-'+Utilities.formatDate(new Date(),tz,'yyyyMMdd-HHmmss')+'-'+Math.floor(Math.random()*900+100);
    const ot=['محلي','تيك أواي','توصيل'].indexOf(String(sale.OrderType||''))>=0?String(sale.OrderType):'', tb=String(sale.Table||'').slice(0,20);
    sales.appendRow([invoice,new Date(),String(sale.Customer||''),method,subtotal,discount,paid,total,change,u.username,'',ot,tb]);
    list.forEach(x=>{
      const rec=byBarcode[String(x.Barcode).trim()]; const q=q3_(x.Qty); const line=m2_(q*(Number(x.UnitPrice)||0)-(Number(x.Discount)||0));
      if(!rec.ns) ps.getRange(rec.row,10).setValue(q3_(rec.qty-q));
      items.appendRow([invoice,x.Barcode,x.ProductID||'',x.Name||'',x.Color||'',x.Size||'',q,Number(x.UnitPrice)||0,Number(x.Discount)||0,line,String(x.Note||'').slice(0,200)]);
      if(rec.track && x._sl){ const sd=new Date(), we=rec.wm>0?Utilities.formatDate(addMonths_(sd,rec.wm),tz,'yyyy-MM-dd'):''; x._sl.forEach(s=>appendByHeaders_('Serials',{Serial:s,Barcode:x.Barcode,ProductID:x.ProductID||'',Name:x.Name||'',InvoiceNo:invoice,SoldAt:sd,Customer:String(sale.Customer||''),WarrantyMonths:rec.wm,WarrantyEnd:we,Status:'مباع',User:u.username})); }
    });
    const nowD=new Date(), info=storeInfo_(ss);
    return {ok:true,invoice,total,paid,change,subtotal,discount,orderType:ot,table:tb,
      date:nowD.toISOString(), dateText:fmtDate_(nowD),
      store:info.store, phone:info.phone, customer:String(sale.Customer||''), method, user:u.name||u.username,
      items:list.map(x=>{const q=q3_(x.Qty),pr=Number(x.UnitPrice)||0,d=Number(x.Discount)||0;
        return {Barcode:x.Barcode,Name:x.Name||'',Color:x.Color||'',Size:x.Size||'',Unit:(byBarcode[String(x.Barcode).trim()]||{}).unit||'',Qty:q,UnitPrice:pr,Discount:d,LineTotal:m2_(q*pr-d)};})};
  }finally{lock.releaseLock();}
}

function serList_(v){ return String(v==null?'':(Array.isArray(v)?v.join('\n'):v)).split(/[\s,،;]+/).map(s=>s.trim()).filter(Boolean); }
function expNorm_(v){ const m=String(v==null?'':v).match(/^(\d{4})-(\d{2})-(\d{2})/); return m?m[0]:''; }
function addMonths_(d,m){ const r=new Date(d.getTime()); r.setMonth(r.getMonth()+m); return r; }
function serView_(s){
  const today=Utilities.formatDate(new Date(),Session.getScriptTimeZone()||'Africa/Cairo','yyyy-MM-dd'), we=expNorm_(s.WarrantyEnd);
  let st=String(s.Status||'مباع'), w;
  if(st==='مرتجع') w='مرتجع'; else if(!we) w='بدون ضمان'; else w=(we>=today)?'ساري':'منتهي';
  return {Serial:String(s.Serial),Name:s.Name,Barcode:s.Barcode,InvoiceNo:s.InvoiceNo,SoldAt:s.SoldAt,Customer:s.Customer,WarrantyEnd:we,Status:st,Warranty:w};
}
function getSerials(t,q){
  requireAny_(t,['sale','invoices_view','reports']);
  const k=String(q||'').trim().toLowerCase(); if(!k) return [];
  return rows_('Serials').filter(s=>String(s.Serial).toLowerCase().indexOf(k)>=0 || String(s.InvoiceNo).toLowerCase().indexOf(k)>=0 || String(s.Customer||'').toLowerCase().indexOf(k)>=0).slice(-100).reverse().map(serView_);
}
function setSerialStatus(t,serial,status){
  requirePerm_(t,'sale');
  if(['مباع','مرتجع'].indexOf(status)<0) throw new Error('حالة غير صحيحة.');
  const sh=sheetOf_('Serials'), data=sh.getDataRange().getValues(), hdr=data[0].map(String), ci=hdr.indexOf('Serial'), si=hdr.indexOf('Status'); let row=-1;
  for(let i=data.length-1;i>=1;i--) if(String(data[i][ci]).trim().toLowerCase()===String(serial).trim().toLowerCase()){ row=i+1; break; }
  if(row<0) throw new Error('السيريال غير موجود.');
  sh.getRange(row,si+1).setValue(status); return {ok:true};
}

/* ===== مسودات الفواتير ===== */
function draftItems_(list){
  return (Array.isArray(list)?list:[]).slice(0,200).map(x=>({Barcode:String(x.Barcode||''),ProductID:String(x.ProductID||''),Name:String(x.Name||''),Color:String(x.Color||''),Size:String(x.Size||''),Unit:String(x.Unit||''),Qty:Number(x.Qty)||0,UnitPrice:Number(x.UnitPrice)||0,Discount:Number(x.Discount)||0,Ser:String(x.Ser||'').slice(0,500),Note:String(x.Note||'').slice(0,200),Add:String(x.Add||'').slice(0,200),Sent:Number(x.Sent)||0,Base:Number(x.Base)||0}));
}
function saveDraft(t,d){
  const u=requirePerm_(t,'sale'); d=d||{};
  const items=draftItems_(d.items); if(!items.length) throw new Error('المسودة فاضية.');
  const json=JSON.stringify(items); if(json.length>45000) throw new Error('المسودة كبيرة جدًا.');
  const sh=sheetOf_('Drafts'), data=sh.getDataRange().getValues();
  const ot=['محلي','تيك أواي','توصيل'].indexOf(String(d.OrderType||''))>=0?String(d.OrderType):'', tb=String(d.TableNo||'').slice(0,20);
  if(tb){ const hit=rows_('Drafts').find(r=>String(r.TableNo)===tb && String(r.DraftNo)!==String(d.DraftNo||'')); if(hit) throw new Error('الطاولة '+tb+' عليها طلب مفتوح.'); }
  let no=String(d.DraftNo||'').trim(), row=-1;
  if(no){ for(let i=1;i<data.length;i++) if(String(data[i][0])===no){ row=i+1; break; } }
  if(!no||row<0) no='DR-'+Utilities.formatDate(new Date(),Session.getScriptTimeZone()||'Africa/Cairo','yyyyMMdd-HHmmss')+'-'+Math.floor(Math.random()*900+100);
  const vals=[no,new Date(),String(d.Customer||'').slice(0,100),String(d.PaymentMethod||'نقدي').slice(0,30),Number(d.Discount)||0,String(d.Notes||'').slice(0,200),u.username,json,ot,tb];
  if(row>0) sh.getRange(row,1,1,vals.length).setValues([vals]); else sh.appendRow(vals);
  return {ok:true,no};
}
function getDrafts(t){
  requirePerm_(t,'sale');
  return rows_('Drafts').slice().reverse().map(r=>{ let it=[]; try{ it=JSON.parse(r.ItemsJson||'[]'); }catch(e){}
    const total=Math.max(0,it.reduce((a,x)=>a+(Number(x.Qty)||0)*(Number(x.UnitPrice)||0)-(Number(x.Discount)||0),0)-(Number(r.Discount)||0));
    return {DraftNo:r.DraftNo,Date:r.Date,Customer:r.Customer,User:r.User,Count:it.length,Total:Math.round(total*100)/100,OrderType:r.OrderType||'',TableNo:r.TableNo||''}; });
}
function getDraft(t,no){
  requirePerm_(t,'sale');
  const r=rows_('Drafts').find(x=>String(x.DraftNo)===String(no)); if(!r) throw new Error('المسودة غير موجودة.');
  let it=[]; try{ it=JSON.parse(r.ItemsJson||'[]'); }catch(e){}
  return {DraftNo:r.DraftNo,Customer:r.Customer,PaymentMethod:r.PaymentMethod,Discount:Number(r.Discount)||0,OrderType:r.OrderType||'',TableNo:r.TableNo||'',items:it};
}
function deleteDraft(t,no){
  requirePerm_(t,'sale');
  const sh=sheetOf_('Drafts'), data=sh.getDataRange().getValues();
  for(let i=data.length-1;i>=1;i--) if(String(data[i][0])===String(no)){ sh.deleteRow(i+1); return {ok:true}; }
  throw new Error('المسودة غير موجودة.');
}

/* ===== إضافات الأصناف (مطاعم/كافيهات) ===== */
function getAddOns(t){ requireAny_(t,['sale','products_edit']); return rows_('AddOns').map(a=>({ID:a.ID,Name:a.Name,Price:Number(a.Price)||0,Category:a.Category||''})); }
function saveAddOn(t,a){
  requirePerm_(t,'products_edit'); a=a||{};
  const name=String(a.Name||'').trim().slice(0,60); if(!name) throw new Error('اسم الإضافة مطلوب.');
  const price=Math.max(0,Number(a.Price)||0);
  appendByHeaders_('AddOns',{ID:'AD'+Date.now()+Math.floor(Math.random()*900+100),Name:name,Price:price,Category:String(a.Category||'').slice(0,60)});
  return {ok:true};
}
function deleteAddOn(t,id){
  requirePerm_(t,'products_edit');
  const sh=sheetOf_('AddOns'), data=sh.getDataRange().getValues();
  for(let i=data.length-1;i>=1;i--) if(String(data[i][0])===String(id)){ sh.deleteRow(i+1); return {ok:true}; }
  throw new Error('الإضافة غير موجودة.');
}

function getUsers(t){
  requireAdmin_(t);
  return rows_('Users').map(u=>({
    Username:String(u.Username||''),
    Name:String(u.Name||''),
    Role:String(u.Role||'staff').toLowerCase()==='admin'?'admin':'staff',
    Active:u.Active!==false,
    Configured:String(u.Permissions==null?'':u.Permissions).trim()!=='',
    Permissions:permsOf_(u.Role,u.Permissions)
  }));
}

function saveUser(t,u){
  requireAdmin_(t);
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const username=String(u.Username||'').trim();
  const password=String(u.Password||'');
  const name=String(u.Name||username).trim();
  const role=String(u.Role||'staff').toLowerCase()==='admin'?'admin':'staff';
  if(!username) throw new Error('اسم المستخدم مطلوب.');
  if(password.length<6) throw new Error('كلمة المرور 6 أحرف على الأقل.');
  const data=sh.getDataRange().getValues();
  const existing=data.findIndex((r,i)=>i>0 && String(r[0]).trim().toLowerCase()===username.toLowerCase());
  if(existing>=1) throw new Error('اسم المستخدم موجود بالفعل.');
  sh.appendRow([username,hash_(password),name,role,u.Active===false?false:true,new Date(),role==='admin'?'':permsCell_(u.Permissions)]);
  bumpUsersVer_();
  return true;
}

/** تعديل مستخدم: الاسم، النوع، الحالة، الصلاحيات، وكلمة المرور (اختيارية) */
function updateUser(t,u){
  const me=requireAdmin_(t);
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const username=String(u.Username||'').trim();
  const data=sh.getDataRange().getValues();
  const idx=data.findIndex((r,i)=>i>0 && String(r[0]).trim()===username);
  if(idx<1) throw new Error('المستخدم غير موجود.');
  const row=idx+1, cur=data[idx];
  const newRole=u.Role===undefined?String(cur[3]||'staff'):(String(u.Role).toLowerCase()==='admin'?'admin':'staff');
  const newActive=u.Active===undefined?(cur[4]!==false):!!u.Active;
  const wasAdmin=String(cur[3]||'staff').toLowerCase()==='admin';
  if(username===me.username){
    if(newRole!=='admin') throw new Error('لا يمكنك تقليل صلاحيات حسابك الحالي.');
    if(!newActive) throw new Error('لا يمكنك إيقاف حسابك الحالي.');
  }
  if(wasAdmin && (newRole!=='admin'||!newActive)){
    const others=data.filter((r,i)=>i>0 && i!==idx && String(r[3]||'staff').toLowerCase()==='admin' && r[4]!==false).length;
    if(others<1) throw new Error('لازم يفضل مدير واحد فعّال على الأقل.');
  }
  if(u.Password!==undefined && String(u.Password)!==''){
    if(String(u.Password).length<6) throw new Error('كلمة المرور 6 أحرف على الأقل.');
    sh.getRange(row,2).setValue(hash_(String(u.Password)));
  }
  if(u.Name!==undefined) sh.getRange(row,3).setValue(String(u.Name||username).trim());
  sh.getRange(row,4).setValue(newRole);
  sh.getRange(row,5).setValue(newActive);
  if(u.Permissions!==undefined || newRole==='admin') sh.getRange(row,7).setValue(newRole==='admin'?'':permsCell_(u.Permissions));
  bumpUsersVer_();
  return true;
}
/** بيانات الجلسة الحالية (الصلاحيات المحدّثة) */
function getMe(t){ const u=auth_(t); return {username:u.username,name:u.name,role:u.role,perms:u.perms}; }
function getPermissionsInfo(t){ requireAdmin_(t); return {perms:PERMS_,presets:PRESETS_}; }

function setUserActive(t,username,active){
  return updateUser(t,{Username:username,Active:!!active});
}

function deleteUser(t,username){
  const me=requireAdmin_(t);
  username=String(username||'').trim();
  if(username===me.username) throw new Error('لا يمكن حذف المستخدم الحالي.');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const data=sh.getDataRange().getValues();
  for(let i=1;i<data.length;i++){
    if(String(data[i][0]).trim()===username){
      if(String(data[i][3]||'staff').toLowerCase()==='admin' && data.filter((r,j)=>j>0&&j!==i&&String(r[3]||'staff').toLowerCase()==='admin'&&r[4]!==false).length<1) throw new Error('لازم يفضل مدير واحد فعّال على الأقل.');
      sh.deleteRow(i+1);
      bumpUsersVer_();
      return true;
    }
  }
  throw new Error('المستخدم غير موجود.');
}

function changePassword(t,oldP,newP){
  const u=auth_(t); if(String(newP||'').length<6) throw new Error('كلمة المرور الجديدة 6 أحرف على الأقل.');
  if(String(newP)==='admin123') throw new Error('اختار كلمة مرور غير الافتراضية.');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users'), data=sh.getDataRange().getValues();
  for(let i=1;i<data.length;i++) if(String(data[i][0])===u.username){
    if(String(data[i][1])!==hash_(oldP)) throw new Error('كلمة المرور الحالية غير صحيحة.');
    sh.getRange(i+1,2).setValue(hash_(newP)); return true;
  }
  throw new Error('المستخدم غير موجود.');
}

function getPublicLicenseStatus(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  try{license_(ss);return {active:true};}catch(e){return {active:false,message:e.message};}
}

function activateLicense(key){
  const ss=ensureStore_();
  if(hash_(String(key||'').trim())!==hash_(CFG.LICENSE_KEY)){
    return {ok:false,message:'مفتاح الترخيص غير صحيح.'};
  }
  const sh=ss.getSheetByName('Settings');
  sh.clearContents();
  sh.getRange(1,1,1,2).setValues([['Key','Value']]);
  const vals={
    STORE_NAME:CFG.STORE_NAME,
    PHONE:CFG.PHONE,
    LICENSE_OWNER:CFG.LICENSE_OWNER,
    LICENSE_HASH:hash_(CFG.LICENSE_KEY),
    LICENSE_SPREADSHEET_ID:ss.getId(),
    LICENSE_STATUS:'ACTIVE',
    ACTIVATED_AT:new Date().toISOString()
  };
  Object.keys(vals).forEach(k=>sh.appendRow([k,vals[k]]));
  return {ok:true};
}

function getLicenseInfo(t){
  auth_(t); const ss=SpreadsheetApp.getActiveSpreadsheet(), sh=ss.getSheetByName('Settings');
  const m=Object.fromEntries(sh.getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>[r[0],r[1]]));
  return {status:m.LICENSE_STATUS||'ACTIVE',owner:m.LICENSE_OWNER||CFG.LICENSE_OWNER,store:m.STORE_NAME||CFG.STORE_NAME,spreadsheetId:ss.getId(),activatedAt:m.ACTIVATED_AT||''};
}


function fmtDate_(d){
  const dt=d instanceof Date?d:new Date(d);
  if(isNaN(dt)) return '';
  return Utilities.formatDate(dt,Session.getScriptTimeZone()||'Africa/Cairo','dd/MM/yyyy hh:mm a');
}

function storeInfo_(ss){
  const sh=ss.getSheetByName('Settings');
  let m={};
  if(sh && sh.getLastRow()>1){
    m=Object.fromEntries(sh.getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>[String(r[0]),r[1]]));
  }
  return {store:String(m.STORE_NAME||CFG.STORE_NAME), phone:(m.PHONE===undefined?String(CFG.PHONE||''):fixPhone_(m.PHONE))};
}

/** يرجّع بيانات فاتورة كاملة للطباعة (اسم المحل + التاريخ + الأصناف) */
function getInvoice(t,invoiceNo){
  requireAny_(t,['invoices_view','invoices_print','invoices_edit','returns','sale']);
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const key=keyOf_(invoiceNo);
  if(!key) throw new Error('رقم الفاتورة مطلوب.');
  const sv_=ss.getSheetByName('Sales').getDataRange().getValues(), hi_=findInvoiceRow_(sv_,key);
  if(hi_<0) throw invNotFound_(sv_,key);
  const head=sv_[hi_], realKey=cleanInv_(head[0]);
  const left=Object.assign({},returnedMap_(realKey));
  const ratio=(Number(head[4])||0)>0?(Number(head[7])||0)/(Number(head[4])||1):1;
  const um_={}; ss.getSheetByName('Products').getDataRange().getValues().slice(1).forEach(r=>{ um_[String(r[1]).trim()]=String(r[18]||''); });
  const items=ss.getSheetByName('SaleItems').getDataRange().getValues().slice(1)
    .filter(r=>invKey_(r[0])===invKey_(key))
    .map(r=>{
      const q=q3_(r[6]), b=String(r[1]).trim(), used=Math.min(left[b]||0,q), lt=Number(r[9])||0;
      left[b]=q3_((left[b]||0)-used);
      return {Barcode:r[1],ProductID:r[2],Name:r[3],Color:r[4],Size:r[5],Unit:um_[b]||'',Qty:q,UnitPrice:Number(r[7])||0,Discount:Number(r[8])||0,LineTotal:lt,
              Returned:used,Returnable:q3_(Math.max(0,q-used)),UnitNet:q>0?Math.round(lt/q*ratio*100)/100:0};
    });
  const info=storeInfo_(ss);
  const d=head[1] instanceof Date?head[1]:new Date(head[1]);
  const upd=head[10]?fmtDate_(head[10]):'';
  const out={ok:true,invoiceNo:realKey,orderType:String(head[11]||''),table:String(head[12]||''),
    date:isNaN(d)?'':d.toISOString(), dateText:fmtDate_(d),
    store:info.store, phone:info.phone,
    customer:String(head[2]||''), method:String(head[3]||''),
    subtotal:Number(head[4])||0, discount:Number(head[5])||0, paid:Number(head[6])||0,
    total:Number(head[7])||0, change:Number(head[8])||0, user:String(head[9]||''), updatedAt:upd, items:items};
  out.invoice={InvoiceNo:realKey,Date:out.date,Customer:out.customer,PaymentMethod:out.method,Subtotal:out.subtotal,Discount:out.discount,Paid:out.paid,Total:out.total,Change:out.change,User:out.user,UpdatedAt:upd};
  return out;
}

/** كل أصناف الفواتير (للداشبورد وحساب الربح) */
function getSaleItems(t){requireAny_(t,['invoices_view','dashboard','reports']); return rows_('SaleItems');}

/** تعديل فاتورة (للمدير فقط): بيرجّع المخزون القديم ويخصم الجديد */
function updateSale(t,invoiceNo,sale){
  requirePerm_(t,'invoices_edit');
  const ss=SpreadsheetApp.getActiveSpreadsheet(), ps=ss.getSheetByName('Products'), sales=ss.getSheetByName('Sales'), itemsSh=ss.getSheetByName('SaleItems');
  let key=keyOf_(invoiceNo);
  const list=Array.isArray(sale.items)?sale.items:[]; if(!list.length) throw new Error('الفاتورة لازم فيها صنف واحد على الأقل.');
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const sv=sales.getDataRange().getValues(); let srow=-1;
    const hi=findInvoiceRow_(sv,key); if(hi>=0) srow=hi+1;
    if(srow<0) throw invNotFound_(sv,key);
    key=cleanInv_(sv[srow-1][0]);
    if(hasReturns_(key)) throw new Error('الفاتورة دي عليها مرتجعات، لا يمكن تعديلها أو حذفها.');
    const iv=itemsSh.getDataRange().getValues(), oldRows=[];
    for(let i=1;i<iv.length;i++){ if(invKey_(iv[i][0])===invKey_(key)) oldRows.push({row:i+1,barcode:String(iv[i][1]).trim(),qty:Number(iv[i][6])||0}); }
    const pd=ps.getDataRange().getValues(), by={};
    for(let i=1;i<pd.length;i++) by[String(pd[i][1]).trim()]={row:i+1,qty:Number(pd[i][9])||0,name:String(pd[i][2]||''),ns:String(pd[i][22]||'')==='نعم'};
    const touched={}, need={}; let subtotal=0;
    oldRows.forEach(o=>{ touched[o.barcode]=true; if(by[o.barcode]) by[o.barcode].qty+=o.qty; });
    list.forEach(x=>{
      const b=String(x.Barcode).trim(), q=q3_(x.Qty);
      if(!by[b]) throw new Error('الصنف غير موجود: '+x.Name);
      if(q<=0) throw new Error('كمية غير صحيحة: '+x.Name);
      need[b]=(need[b]||0)+q; touched[b]=true;
      subtotal=m2_(subtotal+q*(Number(x.UnitPrice)||0)-(Number(x.Discount)||0));
    });
    Object.keys(need).forEach(b=>{ if(!by[b].ns && need[b]>by[b].qty) throw new Error('الكمية المتاحة لـ '+by[b].name+' هي '+by[b].qty); });
    const discount=Math.max(0,Number(sale.Discount)||0), total=m2_(Math.max(0,subtotal-discount)), paid=Math.max(0,Number(sale.Paid)||0);
    const method=String(sale.PaymentMethod||'نقدي');
    if(method!=='آجل' && paid<total) throw new Error('المدفوع أقل من الإجمالي.');
    const change=m2_(Math.max(0,paid-total));
    Object.keys(touched).forEach(b=>{ if(by[b] && !by[b].ns) ps.getRange(by[b].row,10).setValue(q3_(by[b].qty-(need[b]||0))); });
    oldRows.map(o=>o.row).sort((a,b)=>b-a).forEach(r=>itemsSh.deleteRow(r));
    list.forEach(x=>{
      const q=q3_(x.Qty), line=m2_(q*(Number(x.UnitPrice)||0)-(Number(x.Discount)||0));
      itemsSh.appendRow([key,x.Barcode,x.ProductID||'',x.Name||'',x.Color||'',x.Size||'',q,Number(x.UnitPrice)||0,Number(x.Discount)||0,line]);
    });
    sales.getRange(srow,3,1,7).setValues([[String(sale.Customer||''),method,subtotal,discount,paid,total,change]]);
    sales.getRange(1,11).setValue('UpdatedAt'); sales.getRange(srow,11).setValue(new Date());
  } finally { lock.releaseLock(); }
  return getInvoice(t,key);
}

/* ====== أدوات مساعدة ====== */
function rowById_(sh,id){
  const v=sh.getDataRange().getValues(), k=String(id).trim();
  for(let i=1;i<v.length;i++){ if(String(v[i][0]).trim()===k) return i+1; }
  return -1;
}
function deleteById_(t,sheetName,id,perm){
  if(perm) requirePerm_(t,perm); else requireAdmin_(t);
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const row=rowById_(sh,id); if(row<0) throw new Error('غير موجود.');
  sh.deleteRow(row); return true;
}
function deleteCustomer(t,id){return deleteById_(t,'Customers',id,'customers_delete');}
function deleteSupplier(t,id){return deleteById_(t,'Suppliers',id,'suppliers');}
function deleteExpense(t,id){return deleteById_(t,'Expenses',id,'expenses_edit');}
function updateExpense(t,e){
  requirePerm_(t,'expenses_edit');
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Expenses');
  const row=rowById_(sh,e.ID); if(row<0) throw new Error('المصروف غير موجود.');
  const amount=Number(e.Amount)||0; if(amount<=0) throw new Error('المبلغ غير صحيح.');
  sh.getRange(row,3,1,3).setValues([[String(e.Category||'مصروف'),amount,String(e.Notes||'')]]);
  return true;
}

/* ====== حذف فاتورة (للمدير) — بيرجّع الكميات للمخزون ====== */
function deleteSale(t,invoiceNo){
  requirePerm_(t,'invoices_delete');
  const ss=SpreadsheetApp.getActiveSpreadsheet(), ps=ss.getSheetByName('Products'), sales=ss.getSheetByName('Sales'), itemsSh=ss.getSheetByName('SaleItems');
  let key=keyOf_(invoiceNo);
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const sv=sales.getDataRange().getValues(); let srow=-1;
    const hi=findInvoiceRow_(sv,key); if(hi>=0) srow=hi+1;
    if(srow<0) throw invNotFound_(sv,key);
    key=cleanInv_(sv[srow-1][0]);
    if(hasReturns_(key)) throw new Error('الفاتورة دي عليها مرتجعات، لا يمكن تعديلها أو حذفها.');
    const iv=itemsSh.getDataRange().getValues(), rows=[];
    for(let i=1;i<iv.length;i++){ if(invKey_(iv[i][0])===invKey_(key)) rows.push({row:i+1,barcode:String(iv[i][1]).trim(),qty:Number(iv[i][6])||0}); }
    const pd=ps.getDataRange().getValues(), by={};
    for(let i=1;i<pd.length;i++) by[String(pd[i][1]).trim()]={row:i+1,qty:Number(pd[i][9])||0};
    const add={}; rows.forEach(o=>{add[o.barcode]=(add[o.barcode]||0)+o.qty;});
    Object.keys(add).forEach(b=>{ if(by[b]) ps.getRange(by[b].row,10).setValue(q3_(by[b].qty+add[b])); });
    rows.map(o=>o.row).sort((a,b)=>b-a).forEach(r=>itemsSh.deleteRow(r));
    sales.deleteRow(srow);
  } finally { lock.releaseLock(); }
  return true;
}

/* ====== إعدادات المحل والفاتورة ====== */
function q3_(n){ return Math.round((Number(n)||0)*1000)/1000; }
function m2_(n){ return Math.round((Number(n)||0)*100)/100; }
const SETTING_KEYS_ = ['STORE_NAME','SUBTITLE','PHONE','POLICY','FOOTER','PAPER_W','STORE_ON','WHATSAPP','STORE_NOTE','STORE_SHIP','BIZ_TYPE','SETUP_DONE','STORE_LOGO','STORE_ADDR','STORE_EMAIL','INV_LOGO','INV_QR','INV_QR_TXT','INV_FONT','INV_PAY','INV_ADDR','INV_TPL','TABLES_N'];
function getSettings(t){
  auth_(t);
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Settings'), out={};
  if(sh && sh.getLastRow()>1) sh.getDataRange().getValues().slice(1).forEach(r=>{ if(SETTING_KEYS_.indexOf(String(r[0]))>=0) out[String(r[0])]=(String(r[0])==='PHONE'?fixPhone_(r[1]):r[1]); });
  return out;
}

function saveSettings(t,o){
  requirePerm_(t,'settings');
  o=o||{};
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Settings');
  const v=sh.getDataRange().getValues();
  SETTING_KEYS_.forEach(k=>{
    if(o[k]===undefined) return;
    let val=String(o[k]).slice(0,k==='STORE_LOGO'?220000:500);
    if(k==='STORE_LOGO' && val && !/^data:image\/(png|jpeg|jpg|webp);base64,[A-Za-z0-9+\/=]+$/.test(val)) throw new Error('صورة اللوجو غير صالحة.');
    if(k==='TABLES_N'){ const n=Math.floor(Number(val)); val=(n>=0&&n<=80)?String(n):'0'; }
    if(k==='INV_TPL' && ['cashier','compact','a4','a4en'].indexOf(val)<0) val='cashier';
    if(k==='PAPER_W'){ const n=Number(val); val=(n>=30&&n<=200)?n:48; }
    let row=-1; for(let i=1;i<v.length;i++){ if(String(v[i][0])===k){row=i+1;break;} }
    if(row<0){ sh.appendRow([k,'']); row=sh.getLastRow(); }
    const cell=sh.getRange(row,2);
    if(k!=='PAPER_W') cell.setNumberFormat('@');
    cell.setValue(val);
  });
  return getSettings(t);
}

function invKey_(v){
  return String(v==null?'':v).replace(/[\u200e\u200f\u202a-\u202e\u2066-\u2069\u00a0\ufeff\s]/g,'')
    .replace(/[٠-٩]/g,function(d){return '٠١٢٣٤٥٦٧٨٩'.indexOf(d);}).toUpperCase();
}
function findInvoiceRow_(vals,key){
  const k=invKey_(key);
  for(let i=1;i<vals.length;i++){ if(invKey_(vals[i][0])===k) return i; }
  return -1;
}
function invNotFound_(vals,key){
  const n=Math.max(0,vals.length-1), last=n?String(vals[vals.length-1][0]):'-';
  return new Error('الفاتورة غير موجودة: ['+String(key)+'] — عدد الفواتير في الشيت: '+n+' — آخر فاتورة: '+last);
}

/* =====================================================================
 *  إضافات: المشتريات والمرتجعات وفحص النظام
 *  (الأعمدة بتتقرأ وتتكتب بأسماء العناوين، فآمن حتى لو الشيتات اتعدلت)
 * ===================================================================== */
const VERSION_ = '2026.11.27-r15';
function getVersion(){ return VERSION_; }

function keyOf_(v){
  if(v && typeof v==='object') v = v.InvoiceNo || v.invoiceNo || v.invoice || '';
  return String(v==null?'':v).trim();
}
function cleanInv_(v){
  return String(v==null?'':v).replace(/[\u200e\u200f\u202a-\u202e\u2066-\u2069\ufeff]/g,'').trim();
}
function sheetOf_(name){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  let sh=ss.getSheetByName(name);
  if(!sh){
    sh=ss.insertSheet(name);
    const h=HEADERS[name]; if(h){ sh.getRange(1,1,1,h.length).setValues([h]); sh.setFrozenRows(1); }
  }
  return sh;
}
function appendByHeaders_(name,obj){
  const sh=sheetOf_(name);
  if(NEW_SHEETS_.indexOf(name)>=0) fixHeaders_(name);
  const hdr=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getValues()[0];
  sh.appendRow(hdr.map(h=>Object.prototype.hasOwnProperty.call(obj,h)?obj[h]:''));
}
/** سطر صنف مرتجع "يتيم": مرتجعه اتمسح من سجل المرتجعات وفضل هو في ReturnItems */
function retItemIsOrphan_(r,idx){
  const n=String(r.ReturnNo==null?'':r.ReturnNo).trim(), k=invKey_(r.InvoiceNo);
  if(n) return !(idx.rn[n] || idx.blank[k]);   // مرتجعه مش موجود (ومفيش مرتجع قديم من غير رقم لنفس الفاتورة)
  return !idx.all[k];                          // من غير رقم: بيتحسب بس لو الفاتورة ليها مرتجع
}
function retIndex_(){
  const idx={rn:{},blank:{},all:{}};
  rows_('Returns').forEach(r=>{ const n=String(r.ReturnNo==null?'':r.ReturnNo).trim(), k=invKey_(r.InvoiceNo); idx.all[k]=1; if(n) idx.rn[n]=1; else idx.blank[k]=1; });
  return idx;
}
function returnedMap_(invKey){
  const m={}, k=invKey_(invKey), idx=retIndex_();
  rows_('ReturnItems').forEach(r=>{
    if(invKey_(r.InvoiceNo)!==k || retItemIsOrphan_(r,idx)) return;
    const b=String(r.Barcode).trim(); m[b]=(m[b]||0)+(q3_(r.Qty));
  });
  return m;
}
/** أرقام صفوف ReturnItems اليتيمة (للفحص والتنظيف) */
function orphanReturnItems_(){
  const ss=SpreadsheetApp.getActiveSpreadsheet(), is=ss.getSheetByName('ReturnItems'), out={rows:[],info:[]};
  if(!is||is.getLastRow()<2) return out;
  fixHeaders_('ReturnItems');
  const idx=retIndex_(), iv=is.getDataRange().getValues(), ih=iv[0].map(String);
  const col=n=>ih.findIndex(h=>hdrCanon_(h,'ReturnItems')===n), cNo=col('ReturnNo'), cInv=col('InvoiceNo'), cName=col('Name'), cQty=col('Qty'), cBar=col('Barcode');
  if(cNo<0||cInv<0) return out;
  for(let i=1;i<iv.length;i++){
    if(iv[i].every(v=>v===''||v===null)) continue;
    const r={ReturnNo:iv[i][cNo],InvoiceNo:iv[i][cInv]};
    if(retItemIsOrphan_(r,idx)){ out.rows.push(i+1); out.info.push((cName>=0&&iv[i][cName]?String(iv[i][cName]):(cBar>=0?String(iv[i][cBar]):'صنف'))+' × '+(cQty>=0?(Number(iv[i][cQty])||0):'?')+' (فاتورة '+cleanInv_(iv[i][cInv])+')'); }
  }
  return out;
}
function purgeOrphanReturnItems_(){
  const o=orphanReturnItems_(); if(!o.rows.length) return [];
  const is=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ReturnItems');
  o.rows.slice().sort((a,b)=>b-a).forEach(r=>is.deleteRow(r));
  return ['تم مسح '+o.rows.length+' سطر مرتجع يتيم (مرتجعه كان اتحذف وفضلت أصنافه تتحسب على الفاتورة): '+o.info.slice(0,8).join('، ')+(o.info.length>8?' ...':'')+'. لو القطع دي كانت رجعت للمخزون راجع كمية الأصناف دي.'];
}
function hasReturns_(invKey){
  const k=invKey_(invKey);
  return rows_('Returns').some(r=>invKey_(r.InvoiceNo)===k) || Object.keys(returnedMap_(invKey)).length>0;
}
function isSvcSafe_(cat){ return (typeof isSvc_==='function') ? isSvc_(cat) : false; }
function newNo_(prefix){
  const tz=Session.getScriptTimeZone()||'Africa/Cairo';
  return prefix+'-'+Utilities.formatDate(new Date(),tz,'yyyyMMdd-HHmmss')+'-'+Math.floor(100+Math.random()*900);
}

/* ---------- المشتريات ---------- */
function createPurchaseV3(t,p){
  const u=requirePerm_(t,'purchases'); p=p||{};
  const list=Array.isArray(p.items)?p.items:[];
  if(!list.length) throw new Error('فاتورة الشراء فارغة.');
  const ss=SpreadsheetApp.getActiveSpreadsheet(), ps=ss.getSheetByName('Products');
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const pd=ps.getDataRange().getValues(), by={};
    for(let i=1;i<pd.length;i++) by[String(pd[i][1]).trim()]={row:i+1,qty:Number(pd[i][9])||0,id:pd[i][0],name:String(pd[i][2]||'')};
    // صنف جديد داخل فاتورة الشراء: بيتسجل في المخزون (بكمية 0) وبعدها الشراء بيزوّد كميته
    list.forEach(x=>{
      const b0=String(x.Barcode==null?'':x.Barcode).trim();
      if(!(b0&&by[b0])&&!x.New) throw new Error('الصنف غير موجود: '+(x.Name||b0));
      if(!(b0&&by[b0])&&!String(x.Name||'').trim()) throw new Error('اسم الصنف الجديد مطلوب.');
      if((q3_(x.Qty))<=0) throw new Error('كمية غير صحيحة: '+(x.Name||b0));
    });
    list.forEach(x=>{
      let b0=String(x.Barcode==null?'':x.Barcode).trim();
      if(b0&&by[b0]) return;
      if(!b0){ do{ b0=String(Date.now()).slice(-9)+Math.floor(Math.random()*10); }while(by[b0]); }
      const id='P'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase(), now=new Date(), nm=String(x.Name).trim();
      const obj={ID:id,Barcode:b0,Name:nm,Category:String(x.Category||''),Brand:String(x.Brand||''),Color:String(x.Color||''),Size:String(x.Size||''),PurchasePrice:Number(x.UnitCost)||0,SalePrice:Number(x.SalePrice)||0,Qty:0,Unit:String(x.Unit||'').trim().slice(0,20),MinQty:Number(x.MinQty)||0,Supplier:String(x.Supplier||''),Notes:'',CreatedAt:now,UpdatedAt:now,ImageURL:'',Online:'نعم',Desc:''};
      ps.appendRow(HEADERS.Products.map(h=>obj[h]===undefined?'':obj[h]));
      by[b0]={row:ps.getLastRow(),qty:0,id:id,name:nm}; x.Barcode=b0; x.ProductID=id;
    });
    let subtotal=0; const clean=[];
    list.forEach(x=>{
      const b=String(x.Barcode==null?'':x.Barcode).trim(), rec=by[b];
      if(!rec) throw new Error('الصنف غير موجود: '+(x.Name||b));
      const q=q3_(x.Qty), c=Number(x.UnitCost)||0;
      if(q<=0) throw new Error('كمية غير صحيحة: '+rec.name);
      if(c<0) throw new Error('سعر الشراء غير صحيح: '+rec.name);
      subtotal=m2_(subtotal+q*c); clean.push({x:x,b:b,rec:rec,q:q,c:c});
    });
    const discount=Math.max(0,Number(p.Discount)||0);
    if(discount>subtotal) throw new Error('الخصم أكبر من إجمالي الفاتورة.');
    const total=m2_(subtotal-discount), method=String(p.PaymentMethod||'نقدي');
    const paidIn=(p.Paid===''||p.Paid==null)?null:Number(p.Paid);
    const paid=paidIn==null?(method==='آجل'?0:total):Math.max(0,paidIn);
    const remaining=Math.max(0,total-paid), no=newNo_('PUR');
    const add={}; clean.forEach(c=>{add[c.b]=(add[c.b]||0)+c.q;});
    Object.keys(add).forEach(b=>ps.getRange(by[b].row,10).setValue(q3_(by[b].qty+add[b])));
    clean.forEach(c=>ps.getRange(c.rec.row,8).setValue(c.c));
    appendByHeaders_('Purchases',{PurchaseNo:no,Date:new Date(),Supplier:String(p.Supplier||''),PaymentMethod:method,Subtotal:subtotal,Discount:discount,Total:total,Paid:paid,Remaining:remaining,User:u.name||u.username});
    clean.forEach(c=>appendByHeaders_('PurchaseItems',{PurchaseNo:no,Barcode:c.x.Barcode,ProductID:c.x.ProductID||c.rec.id,Name:c.x.Name||c.rec.name,Color:c.x.Color||'',Size:c.x.Size||'',Qty:c.q,UnitCost:c.c,LineTotal:m2_(c.q*c.c)}));
    return {ok:true,purchaseNo:no,subtotal:subtotal,discount:discount,total:total,paid:paid,remaining:remaining};
  } finally { lock.releaseLock(); }
}
function getPurchases(t){ requirePerm_(t,'purchases'); return rows_('Purchases'); }

/* ---------- المرتجعات ---------- */
function createReturn(t,r){
  const u=requirePerm_(t,'returns'); r=r||{};
  const key=keyOf_(r.InvoiceNo);
  if(!key) throw new Error('رقم الفاتورة مطلوب.');
  const list=(Array.isArray(r.items)?r.items:[]).filter(x=>Number(x.Qty)>0);
  if(!list.length) throw new Error('اختر صنفًا واحدًا على الأقل للمرتجع.');
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const inv=getInvoice(t,key), ps=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Products');
    const left={}; let total=0; const clean=[];
    inv.items.forEach(i=>{ left[String(i.Barcode).trim()]=q3_((left[String(i.Barcode).trim()]||0)+i.Returnable); });
    list.forEach(x=>{
      const b=String(x.Barcode).trim(), it=inv.items.find(i=>String(i.Barcode).trim()===b);
      if(!it) throw new Error('الصنف غير موجود في الفاتورة.');
      const q=q3_(x.Qty);
      if(q>(left[b]||0)) throw new Error('الكمية المرتجعة أكبر من المتاح للصنف: '+it.Name);
      left[b]=q3_(left[b]-q);
      const line=Math.round(q*it.UnitNet*100)/100; total+=line; clean.push({it:it,q:q,line:line});
    });
    total=Math.round(total*100)/100;
    const restock=!!r.Restock;
    if(restock){
      const pd=ps.getDataRange().getValues(), by={};
      for(let i=1;i<pd.length;i++) by[String(pd[i][1]).trim()]={row:i+1,qty:Number(pd[i][9])||0,svc:isSvcSafe_(pd[i][3])};
      const add={}; clean.forEach(c=>{const b=String(c.it.Barcode).trim(); add[b]=(add[b]||0)+c.q;});
      Object.keys(add).forEach(b=>{ if(by[b]&&!by[b].svc) ps.getRange(by[b].row,10).setValue(q3_(by[b].qty+add[b])); });
    }
    const no=newNo_('RET');
    appendByHeaders_('Returns',{ReturnNo:no,Date:new Date(),InvoiceNo:inv.invoiceNo,Total:total,RefundMethod:String(r.RefundMethod||'نقدي'),Reason:String(r.Reason||''),Restocked:restock,User:u.name||u.username});
    clean.forEach(c=>appendByHeaders_('ReturnItems',{ReturnNo:no,InvoiceNo:inv.invoiceNo,Barcode:c.it.Barcode,ProductID:c.it.ProductID||'',Name:c.it.Name,Size:c.it.Size||'',Qty:c.q,UnitNet:c.it.UnitNet,LineTotal:c.line}));
    return {ok:true,returnNo:no,total:total,restocked:restock};
  } finally { lock.releaseLock(); }
}
function getReturns(t){ requireAny_(t,['returns','reports']); return rows_('Returns'); }

/* ---------- فحص النظام وإصلاحه ---------- */
function systemCheck(t){
  requireAdmin_(t);
  const ss=SpreadsheetApp.getActiveSpreadsheet(), out=[];
  const add=(level,title,detail)=>out.push({level:level,title:title,detail:detail||''});
  const names=Object.keys(HEADERS);
  const missing=names.filter(n=>!ss.getSheetByName(n));
  add(missing.length?'warn':'ok','الشيتات المطلوبة',missing.length?('ناقصة: '+missing.join('، ')+' (الإصلاح التلقائي هينشئها)'):('كلها موجودة ('+names.length+')'));
  const badHdr=[];
  ['Products','Sales','SaleItems','Customers','Suppliers','Expenses','Users','Settings'].forEach(n=>{
    const sh=ss.getSheetByName(n); if(!sh||sh.getLastRow()<1) return;
    const cur=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getValues()[0].map(String);
    const lack=HEADERS[n].filter(h=>cur.indexOf(h)<0); if(lack.length) badHdr.push(n+': '+lack.join('، '));
  });
  add(badHdr.length?'error':'ok','عناوين الأعمدة',badHdr.length?badHdr.join(' | '):'سليمة');
  const products=rows_('Products'), sales=rows_('Sales'), items=rows_('SaleItems');
  const seen={}, dup=[]; products.forEach(p=>{const b=String(p.Barcode).trim(); if(!b)return; if(seen[b]) dup.push(b+' ('+p.Name+')'); else seen[b]=1;});
  try{ const h=retHealth_(); const bad=h.missing.length||h.noNo||h.itemsNoNo;
    add(bad?'warn':'ok','شيتات المرتجعات',bad?((h.missing.length?('أعمدة ناقصة أو بأسماء قديمة: '+h.missing.join('، ')+'. '):'')+(h.noNo?(h.noNo+' مرتجع بدون رقم. '):'')+(h.itemsNoNo?(h.itemsNoNo+' سطر صنف مش مربوط بمرتجع. '):'')+'«إصلاح تلقائي» بيعالجهم.'):'سليمة'); }catch(e){}
  try{ const o=orphanReturnItems_(); add(o.rows.length?'error':'ok','سطور مرتجعات يتيمة',o.rows.length?(o.rows.length+' سطر: '+o.info.slice(0,5).join('، ')+(o.info.length>5?' ...':'')+' — بتتحسب على الفاتورة رغم إن مرتجعها اتحذف. «إصلاح تلقائي» بيمسحها.'):'لا يوجد'); }catch(e){}
  add(dup.length?'error':'ok','تكرار الباركود',dup.length?dup.slice(0,8).join('، ')+(dup.length>8?' ...':'')+' — «إصلاح تلقائي» بيدّي المكرر كود جديد':'لا يوجد تكرار');
  const seenIds={}; let badIds=0; products.forEach(p=>{const i=String(p.ID).trim(); if(!i||seenIds[i]) badIds++; else seenIds[i]=1;});
  add(badIds?'error':'ok','معرّفات الأصناف (ID)',badIds?(badIds+' صنف بمعرّف مكرر أو فارغ — بيمنع تعديلهم أو حذفهم، والإصلاح التلقائي بيعالجه'):'سليمة');
  const noName=products.filter(p=>!String(p.Name||'').trim()||!String(p.Barcode).trim()).length;
  add(noName?'warn':'ok','أصناف بدون اسم أو باركود',noName?(noName+' صنف'):'لا يوجد');
  const neg=products.filter(p=>(Number(p.Qty)||0)<0).map(p=>p.Name);
  add(neg.length?'error':'ok','كميات سالبة في المخزون',neg.length?(neg.slice(0,8).join('، ')+' — «إصلاح تلقائي» بيرفعها لصفر'):'لا يوجد');
  const loss=products.filter(p=>!isSvcSafe_(p.Category)&&(Number(p.SalePrice)||0)<(Number(p.PurchasePrice)||0)).length;
  add(loss?'warn':'ok','أصناف سعر بيعها أقل من سعر شرائها',loss?(loss+' صنف'):'لا يوجد');
  const keys={}; sales.forEach(s=>{keys[invKey_(s.InvoiceNo)]=s;});
  const itemKeys={}; items.forEach(i=>{const k=invKey_(i.InvoiceNo); (itemKeys[k]=itemKeys[k]||[]).push(i);});
  const noItems=Object.keys(keys).filter(k=>!itemKeys[k]).map(k=>cleanInv_(keys[k].InvoiceNo));
  add(noItems.length?'error':'ok','فواتير بدون أصناف',noItems.length?noItems.slice(0,6).join('، '):'لا يوجد');
  const orphan=Object.keys(itemKeys).filter(k=>!keys[k]);
  add(orphan.length?'warn':'ok','أصناف فواتير يتيمة (فاتورتها غير موجودة)',orphan.length?(orphan.length+' فاتورة — «إصلاح تلقائي» بيمسحها'):'لا يوجد');
  const mism=[]; Object.keys(keys).forEach(k=>{
    const s=keys[k], its=itemKeys[k]||[]; if(!its.length) return;
    const lines=its.reduce((a,x)=>a+(Number(x.LineTotal)||0),0), exp=Math.max(0,lines-(Number(s.Discount)||0));
    if(Math.abs(exp-(Number(s.Total)||0))>0.01) mism.push(cleanInv_(s.InvoiceNo));
  });
  add(mism.length?'warn':'ok','إجمالي فاتورة لا يطابق أصنافها',mism.length?(mism.length+' فاتورة: '+mism.slice(0,5).join('، ')+' — «إصلاح تلقائي» بيصحح الإجمالي ليطابق مجموع الأصناف'):'كل الإجماليات سليمة');
  const dirty=sales.filter(s=>String(s.InvoiceNo)!==cleanInv_(s.InvoiceNo)).length+items.filter(i=>String(i.InvoiceNo)!==cleanInv_(i.InvoiceNo)).length;
  add(dirty?'warn':'ok','أرقام فواتير فيها مسافات أو رموز خفية',dirty?(dirty+' خلية (الإصلاح التلقائي ينضفها)'):'لا يوجد');
  const unpaid=sales.filter(s=>String(s.PaymentMethod)!=='آجل'&&(Number(s.Paid)||0)+0.001<(Number(s.Total)||0)).length;
  add(unpaid?'warn':'ok','فواتير غير آجلة مدفوعها أقل من إجماليها',unpaid?(unpaid+' فاتورة'):'لا يوجد');
  const users=rows_('Users'), adm=users.find(u=>String(u.Username).toLowerCase()==='admin');
  add(adm&&String(adm.PasswordHash)===hash_('admin123')?'error':'ok','كلمة سر المدير','admin'===(adm&&String(adm.Username).toLowerCase())&&String(adm.PasswordHash)===hash_('admin123')?'لسه الافتراضية admin123 — غيّرها من الإعدادات فورًا':'تم تغييرها');
  add('ok','الإصدار',VERSION_);
  const counts={products:products.length,sales:sales.length,items:items.length,customers:rows_('Customers').length,suppliers:rows_('Suppliers').length,expenses:rows_('Expenses').length,purchases:rows_('Purchases').length,returns:rows_('Returns').length};
  return {ok:true,version:VERSION_,checks:out,counts:counts};
}
function repairSystem(t){
  requireAdmin_(t);
  const ss=SpreadsheetApp.getActiveSpreadsheet(), done=[];
  ensureStore_(); done.push('تم التأكد من الشيتات والعناوين');
  let fixed=0;
  ['Sales','SaleItems','Returns','ReturnItems'].forEach(n=>{
    const sh=ss.getSheetByName(n); if(!sh||sh.getLastRow()<2) return;
    const col=1+((sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getValues()[0].map(String).indexOf('InvoiceNo')>=0)?sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getValues()[0].map(String).indexOf('InvoiceNo'):0);
    const rng=sh.getRange(2,col,sh.getLastRow()-1,1), v=rng.getValues();
    let ch=false; v.forEach(r=>{const c=cleanInv_(r[0]); if(String(r[0])!==c){r[0]=c; ch=true; fixed++;}});
    if(ch) rng.setValues(v);
  });
  done.push(fixed?('تم تنظيف '+fixed+' رقم فاتورة'):'أرقام الفواتير سليمة');
  // الأصناف: معرّف (ID) فريد لكل صنف + فك تكرار الباركود — بدون حذف أي صنف
  try{
    const ps=ss.getSheetByName('Products');
    if(ps && ps.getLastRow()>1){
      const hdr=ps.getRange(1,1,1,ps.getLastColumn()).getValues()[0].map(String);
      const cId=hdr.indexOf('ID'), cBc=hdr.indexOf('Barcode'), cNm=hdr.indexOf('Name');
      if(cId>=0 && cBc>=0){
        const v=ps.getRange(2,1,ps.getLastRow()-1,ps.getLastColumn()).getValues();
        const seenId={}, seenBc={}, used={}; let maxNum=100000, idFix=0; const bcFix=[];
        v.forEach(r=>{ const b=String(r[cBc]).trim(); if(b){ used[b]=1; if(/^\d{1,7}$/.test(b) && Number(b)>maxNum) maxNum=Number(b); } });
        const nextBc=()=>{ do{ maxNum++; }while(used[String(maxNum)]); used[String(maxNum)]=1; return String(maxNum); };
        v.forEach((r,i)=>{
          const row=i+2, id=String(r[cId]).trim();
          if(!id || seenId[id]){ const nid='P'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase(); ps.getRange(row,cId+1).setValue(nid); seenId[nid]=1; idFix++; }
          else seenId[id]=1;
          const b=String(r[cBc]).trim();
          if(!b || seenBc[b]){ const nb=nextBc(); ps.getRange(row,cBc+1).setValue(nb); bcFix.push((cNm>=0?String(r[cNm]):'صنف')+': '+(b||'فارغ')+' ← '+nb); }
          else seenBc[b]=1;
        });
        done.push(idFix?('تم إعطاء '+idFix+' صنف معرّف (ID) جديد فريد'):'معرّفات الأصناف سليمة');
        done.push(bcFix.length?('تم فك تكرار الباركود لـ '+bcFix.length+' صنف (الصنف الأول احتفظ بكوده):\n  '+bcFix.slice(0,10).join('\n  ')+(bcFix.length>10?'\n  ...':'')+'\nاطبع ملصقات جديدة لهذه الأصناف، أو احذف النسخة الزيادة من المخزون.'):'لا يوجد تكرار في الباركود');
      }
    }
  }catch(e){ done.push('تعذّر فحص الأصناف: '+e.message); }
  try{ repairNewSheets_().forEach(m=>done.push(m)); }catch(e){ done.push('تعذّر فحص شيتات المشتريات والمرتجعات: '+e.message); }
  try{ const pm=purgeOrphanReturnItems_(); if(pm.length) pm.forEach(m=>done.push(m)); else done.push('مفيش سطور مرتجعات يتيمة'); }catch(e){ done.push('تعذّر فحص سطور المرتجعات اليتيمة: '+e.message); }

  // الفواتير: تصحيح الإجمالي ليطابق مجموع الأصناف بعد الخصم (الأصناف هي السجل الصحيح لما تم بيعه فعليًا)
  try{
    const sh=ss.getSheetByName('Sales');
    if(sh && sh.getLastRow()>1){
      const hdr=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
      const cInv=hdr.indexOf('InvoiceNo'), cTot=hdr.indexOf('Total'), cDisc=hdr.indexOf('Discount');
      if(cInv>=0 && cTot>=0){
        const sumByInv={};
        rows_('SaleItems').forEach(it=>{ const k=invKey_(it.InvoiceNo); sumByInv[k]=(sumByInv[k]||0)+(Number(it.LineTotal)||0); });
        const v=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues();
        let totFix=0;
        v.forEach(r=>{
          const k=invKey_(r[cInv]), lines=sumByInv[k];
          if(lines===undefined) return; // فاتورة بدون أصناف أصلًا — خارج نطاق هذا الإصلاح، تحتاج مراجعة يدوية
          const disc=cDisc>=0?(Number(r[cDisc])||0):0, exp=Math.max(0,lines-disc);
          if(Math.abs(exp-(Number(r[cTot])||0))>0.01){ r[cTot]=exp; totFix++; }
        });
        if(totFix) sh.getRange(2,1,v.length,sh.getLastColumn()).setValues(v);
        done.push(totFix?('تم تصحيح إجمالي '+totFix+' فاتورة ليطابق مجموع أصنافها'):'إجماليات الفواتير مطابقة لأصنافها');
      }
    }
  }catch(e){ done.push('تعذّر تصحيح إجماليات الفواتير: '+e.message); }

  // المخزون: الكميات السالبة غير ممكنة فعليًا — تُرفع لصفر (تحتاج مراجعة سبب حدوثها)
  try{
    const ps2=ss.getSheetByName('Products');
    if(ps2 && ps2.getLastRow()>1){
      const hdr=ps2.getRange(1,1,1,ps2.getLastColumn()).getValues()[0].map(String);
      const cQty=hdr.indexOf('Qty'), cNm2=hdr.indexOf('Name');
      if(cQty>=0){
        const v=ps2.getRange(2,1,ps2.getLastRow()-1,ps2.getLastColumn()).getValues();
        let negFix=0; const negNames=[];
        v.forEach(r=>{ const q=Number(r[cQty])||0; if(q<0){ r[cQty]=0; negFix++; if(cNm2>=0) negNames.push(String(r[cNm2])); } });
        if(negFix) ps2.getRange(2,1,v.length,ps2.getLastColumn()).setValues(v);
        done.push(negFix?('تم تصفير '+negFix+' كمية سالبة في المخزون: '+negNames.slice(0,8).join('، ')+(negNames.length>8?' ...':'')+' — راجع حركة هذه الأصناف لمعرفة السبب'):'لا كميات سالبة في المخزون');
      }
    }
  }catch(e){ done.push('تعذّر فحص الكميات السالبة: '+e.message); }

  // أصناف فواتير غير مربوطة بفاتورة موجودة (الفاتورة الأصلية محذوفة) — بيانات تالفة تُحذف
  try{
    const shI=ss.getSheetByName('SaleItems');
    if(shI && shI.getLastRow()>1){
      const validKeys={}; rows_('Sales').forEach(s=>{ validKeys[invKey_(s.InvoiceNo)]=1; });
      const hdr=shI.getRange(1,1,1,shI.getLastColumn()).getValues()[0].map(String);
      const cInv2=hdr.indexOf('InvoiceNo');
      if(cInv2>=0){
        const last=shI.getLastRow(), v=shI.getRange(2,1,last-1,shI.getLastColumn()).getValues();
        const keepRows=[]; let removed=0;
        v.forEach(r=>{ if(validKeys[invKey_(r[cInv2])]) keepRows.push(r); else removed++; });
        if(removed){
          shI.getRange(2,1,last-1,shI.getLastColumn()).clearContents();
          if(keepRows.length) shI.getRange(2,1,keepRows.length,shI.getLastColumn()).setValues(keepRows);
        }
        done.push(removed?('تم حذف '+removed+' سطر صنف غير مربوط بفاتورة موجودة'):'لا سطور أصناف يتيمة في الفواتير');
      }
    }
  }catch(e){ done.push('تعذّر فحص سطور الفواتير اليتيمة: '+e.message); }

  SpreadsheetApp.flush();
  return {ok:true,done:done};
}
function findProduct(t,q){ const u=auth_(t); const p=findProductRaw_(t,q); if(p && typeof p==='object' && !can_(u,'see_cost')) p.PurchasePrice=0; return p; }

/* =====================================================================
 *  تقفيل الشيفت (تسوية الكاش في الدرج)
 *  الحساب: الكاش الافتتاحي + مبيعات نقدي (Paid) + سندات قبض نقدي
 *          - المصروفات (كلها بتتحسب نقدي، مفيش طريقة دفع مسجلة لها)
 *          - سندات دفع نقدي - مرتجعات اترد نقدي - مشتريات اتدفعت نقدي
 * ===================================================================== */
function getOpenShift_(){ const list=rows_('Shifts'); return list.find(s=>!String(s.ClosedAt||'').trim()) || null; }

function shiftCashDelta_(fromDate,toDate){
  const inRange=d=>{ const dt=(d instanceof Date)?d:new Date(d); return !isNaN(dt) && dt>=fromDate && dt<=toDate; };
  let v=0;
  rows_('Sales').forEach(s=>{ if(String(s.PaymentMethod)==='نقدي' && inRange(s.Date)) v+=Number(s.Paid)||0; });
  rows_('Vouchers').forEach(x=>{ if(String(x.Method)==='نقدي' && inRange(x.Date)){ if(String(x.Type)==='قبض') v+=Number(x.Amount)||0; else if(String(x.Type)==='دفع') v-=Number(x.Amount)||0; } });
  rows_('Expenses').forEach(e=>{ if(inRange(e.Date)) v-=Number(e.Amount)||0; });
  rows_('Returns').forEach(r=>{ if(String(r.RefundMethod)==='نقدي' && inRange(r.Date)) v-=Number(r.Total)||0; });
  rows_('Purchases').forEach(p=>{ if(String(p.PaymentMethod)==='نقدي' && inRange(p.Date)) v-=Number(p.Paid)||0; });
  return v;
}

function getShiftStatus(t){
  requirePerm_(t,'shifts');
  const open=getOpenShift_();
  if(!open) return {open:false};
  const from=new Date(open.OpenedAt), now=new Date();
  return {open:true, shift:open, expectedNow:(Number(open.OpeningCash)||0)+shiftCashDelta_(from,now)};
}

function openShift(t,openingCash){
  const u=requirePerm_(t,'shifts');
  if(getOpenShift_()) throw new Error('فيه شيفت مفتوح بالفعل، لازم تقفله الأول.');
  const amt=Number(openingCash);
  if(isNaN(amt)||amt<0) throw new Error('الكاش الافتتاحي غير صحيح.');
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Shifts').appendRow(['SH'+Date.now(), new Date(), u.username, amt, '', '', '', '', '', '']);
  return true;
}

function closeShift(t,countedCash,notes){
  const u=requirePerm_(t,'shifts');
  const open=getOpenShift_(); if(!open) throw new Error('مفيش شيفت مفتوح دلوقتي.');
  const cc=Number(countedCash); if(isNaN(cc)||cc<0) throw new Error('العدد الفعلي غير صحيح.');
  const from=new Date(open.OpenedAt), now=new Date();
  const expected=(Number(open.OpeningCash)||0)+shiftCashDelta_(from,now);
  const diff=cc-expected;
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Shifts');
  const data=sh.getDataRange().getValues(), hdr=data[0], cId=hdr.indexOf('ID');
  for(let i=1;i<data.length;i++){
    if(String(data[i][cId])===String(open.ID)){
      const row=i+1;
      sh.getRange(row,hdr.indexOf('ClosedAt')+1).setValue(now);
      sh.getRange(row,hdr.indexOf('ClosedBy')+1).setValue(u.username);
      sh.getRange(row,hdr.indexOf('ExpectedCash')+1).setValue(expected);
      sh.getRange(row,hdr.indexOf('CountedCash')+1).setValue(cc);
      sh.getRange(row,hdr.indexOf('Difference')+1).setValue(diff);
      sh.getRange(row,hdr.indexOf('Notes')+1).setValue(String(notes||''));
      break;
    }
  }
  return {expected:expected, counted:cc, difference:diff};
}

function getShifts(t){ requirePerm_(t,'shifts'); return rows_('Shifts').slice().reverse(); }

/* =====================================================================
 *  الصلاحيات (يتحكم فيها المدير لكل موظف)
 * ===================================================================== */
const PERMS_ = [{"k": "sale", "g": "المبيعات", "l": "إنشاء فواتير بيع"}, {"k": "discount", "g": "المبيعات", "l": "منح خصم على الأصناف والفاتورة"}, {"k": "invoices_view", "g": "الفواتير", "l": "عرض الفواتير"}, {"k": "invoices_print", "g": "الفواتير", "l": "إعادة طباعة فاتورة قديمة"}, {"k": "invoices_edit", "g": "الفواتير", "l": "تعديل الفواتير"}, {"k": "invoices_delete", "g": "الفواتير", "l": "حذف الفواتير"}, {"k": "returns", "g": "الفواتير", "l": "المرتجعات"}, {"k": "products_view", "g": "المخزون", "l": "عرض المخزون"}, {"k": "products_edit", "g": "المخزون", "l": "إضافة وتعديل الأصناف"}, {"k": "products_delete", "g": "المخزون", "l": "حذف الأصناف"}, {"k": "see_cost", "g": "المخزون", "l": "رؤية سعر الشراء والأرباح"}, {"k": "purchases", "g": "المخزون", "l": "المشتريات"}, {"k": "suppliers", "g": "المخزون", "l": "الموردين"}, {"k": "customers_view", "g": "العملاء", "l": "عرض العملاء"}, {"k": "customers_edit", "g": "العملاء", "l": "إضافة وتعديل العملاء"}, {"k": "customers_delete", "g": "العملاء", "l": "حذف العملاء"}, {"k": "vouchers", "g": "السندات", "l": "سندات القبض والدفع"}, {"k": "shifts", "g": "الكاشير", "l": "تقفيل الشيفت (تسوية الكاش)"}, {"k": "expenses_view", "g": "المصروفات", "l": "عرض المصروفات"}, {"k": "expenses_add", "g": "المصروفات", "l": "إضافة مصروف"}, {"k": "expenses_edit", "g": "المصروفات", "l": "تعديل وحذف المصروفات"}, {"k": "dashboard", "g": "الإدارة", "l": "لوحة التحكم المالية"}, {"k": "reports", "g": "الإدارة", "l": "التقارير"}, {"k": "settings", "g": "الإدارة", "l": "إعدادات المحل والفاتورة"}];
const PRESETS_ = {"cashier": {"l": "كاشير", "p": ["sale", "invoices_view", "invoices_print", "products_view", "customers_view", "customers_edit", "returns", "shifts"]}, "seller": {"l": "بائع", "p": ["sale", "products_view", "customers_view"]}, "storekeeper": {"l": "أمين مخزن", "p": ["products_view", "products_edit", "purchases", "suppliers", "see_cost"]}, "accountant": {"l": "محاسب", "p": ["invoices_view", "invoices_print", "customers_view", "suppliers", "vouchers", "purchases", "expenses_view", "expenses_add", "expenses_edit", "dashboard", "reports", "see_cost"]}, "supervisor": {"l": "مشرف", "p": ["sale", "discount", "invoices_view", "invoices_print", "invoices_edit", "returns", "products_view", "products_edit", "see_cost", "purchases", "suppliers", "customers_view", "customers_edit", "vouchers", "shifts", "expenses_view", "expenses_add", "expenses_edit", "dashboard", "reports"]}, "all": {"l": "كل الصلاحيات", "p": ["sale", "discount", "invoices_view", "invoices_print", "invoices_edit", "invoices_delete", "returns", "products_view", "products_edit", "products_delete", "see_cost", "purchases", "suppliers", "customers_view", "customers_edit", "customers_delete", "vouchers", "shifts", "expenses_view", "expenses_add", "expenses_edit", "dashboard", "reports", "settings"]}, "none": {"l": "بدون صلاحيات", "p": []}};
function permLabel_(k){ const x=PERMS_.filter(p=>p.k===k)[0]; return x?x.l:k; }
function permsOf_(role,cell){
  if(String(role||'').toLowerCase()==='admin') return ['*'];
  const raw=String(cell==null?'':cell).trim();
  if(raw==='') return PRESETS_.cashier.p.slice();      /* حساب قديم لم تُحدد له صلاحيات: قالب الكاشير */
  if(raw==='-') return [];
  const valid=PERMS_.map(p=>p.k);
  return raw.split(',').map(s=>s.trim()).filter(s=>valid.indexOf(s)>=0);
}
function permsCell_(arr){
  if(!Array.isArray(arr)) return '';
  const valid=PERMS_.map(p=>p.k), clean=arr.filter((k,i)=>valid.indexOf(k)>=0 && arr.indexOf(k)===i);
  return clean.length?clean.join(','):'-';
}
function can_(u,perm){
  if(!u) return false;
  if(String(u.role||'').toLowerCase()==='admin') return true;
  return (u.perms||[]).indexOf(perm)>=0;
}
function requirePerm_(t,perm){ const u=auth_(t); if(!can_(u,perm)) throw new Error('ليس لديك صلاحية: '+permLabel_(perm)); return u; }
function requireAny_(t,list){ const u=auth_(t); for(let i=0;i<list.length;i++){ if(can_(u,list[i])) return u; } throw new Error('ليس لديك صلاحية لهذه العملية.'); }
function usersVer_(){ return CacheService.getScriptCache().get('RJ_USERS_VER')||'0'; }
function bumpUsersVer_(){ CacheService.getScriptCache().put('RJ_USERS_VER',Date.now()+'.'+Math.floor(Math.random()*1e9),21600); }
function userRow_(username){
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users'), d=sh.getDataRange().getValues();
  for(let i=1;i<d.length;i++){ if(String(d[i][0]).trim()===String(username).trim()) return d[i]; }
  return null;
}
function fixPhone_(v){ let s=String(v==null?'':v).trim(); if(/^1\d{9}$/.test(s)) s='0'+s; return s; }

/* =====================================================================
 *  المتجر الإلكتروني (صفحة عامة للعملاء: ?page=store)
 *  لا يظهر فيها: سعر الشراء، المورد، الباركود، الكمية الحقيقية (بحد أقصى 10)
 * ===================================================================== */
function normImg_(u){
  u=String(u==null?'':u).trim();
  if(!u) return '';
  let m=u.match(/drive\.google\.com\/file\/d\/([\w-]{10,})/) || u.match(/drive\.google\.com\/(?:open|uc|thumbnail)\?[^#]*?\bid=([\w-]{10,})/);
  if(m) return 'https://drive.google.com/thumbnail?id='+m[1]+'&sz=w900';
  if(/^https?:\/\/[^\s"'<>]+$/i.test(u)) return u;
  if(/^data:image\/(png|jpe?g|webp|gif|svg\+xml);base64,[A-Za-z0-9+\/=]+$/.test(u) && u.length<45000) return u;
  return '';
}
function storeProducts_(){
  return rows_('Products').filter(p=>{
    if(!String(p.Name||'').trim()) return false;
    if(String(p.Online==null?'':p.Online).trim()==='لا') return false;
    if(isSvcSafe_(p.Category)) return false;
    return (Number(p.SalePrice)||0)>0;
  }).map(p=>({
    id:String(p.ID||''), name:String(p.Name||'').trim(), category:String(p.Category||'').trim(), brand:String(p.Brand||'').trim(),
    color:String(p.Color||'').trim(), size:String(p.Size||'').trim(), price:Number(p.SalePrice)||0,
    stock:Math.max(0,Math.min(10,Math.floor(Number(p.Qty)||0))), img:normImg_(p.ImageURL), desc:String(p.Desc||'').trim()
  }));
}
function storeSettings_(ss){
  const sh=ss.getSheetByName('Settings'); let m={};
  if(sh && sh.getLastRow()>1) m=Object.fromEntries(sh.getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>[String(r[0]),r[1]]));
  return m;
}
function getStoreData(){
  try{
    const ss=SpreadsheetApp.getActiveSpreadsheet();
    license_(ss);
    const m=storeSettings_(ss), si=storeInfo_(ss);
    const info={
      store:si.store, subtitle:(m.SUBTITLE!==undefined?String(m.SUBTITLE):'ملابس لجميع الأعمار'), phone:si.phone,
      whatsapp:fixPhone_(m.WHATSAPP||si.phone), note:String(m.STORE_NOTE||''), ship:String(m.STORE_SHIP||''),
      policy:(m.POLICY!==undefined?String(m.POLICY):''), footer:(m.FOOTER!==undefined?String(m.FOOTER):''), currency:CFG.CURRENCY
    };
    const enabled=String(m.STORE_ON==null||m.STORE_ON===''?'1':m.STORE_ON)!=='0';
    if(!enabled) return {ok:true,enabled:false,info:info,products:[]};
    return {ok:true,enabled:true,info:info,products:storeProducts_(),at:new Date().toISOString()};
  }catch(e){
    return {ok:false,error:'تعذر تحميل المتجر الآن. حاول مرة أخرى بعد قليل.'};
  }
}
/** رابط المتجر العام (للمدير) */
function getStoreLink(t){
  requirePerm_(t,'settings');
  let url=''; try{ url=ScriptApp.getService().getUrl()||''; }catch(e){}
  return {url:url?(url+(url.indexOf('?')>=0?'&':'?')+'page=store'):'', admin:url};
}

/* ---------- رفع صورة المنتج من الجهاز (بتتخزن في Google Drive وبيتحفظ الرابط) ---------- */
function imgFolder_(){
  const props=PropertiesService.getScriptProperties(); let f=null;
  const id=props.getProperty('IMG_FOLDER_ID');
  if(id){ try{ f=DriveApp.getFolderById(id); f.getName(); }catch(e){ f=null; } }
  if(!f){
    const it=DriveApp.getFoldersByName('RJ Store Images');
    f=it.hasNext()?it.next():DriveApp.createFolder('RJ Store Images');
    props.setProperty('IMG_FOLDER_ID',f.getId());
  }
  return f;
}
function uploadProductImage(t,p){
  requirePerm_(t,'products_edit');
  p=p||{};
  const mime=String(p.mime||'image/jpeg').toLowerCase();
  if(['image/jpeg','image/png','image/webp'].indexOf(mime)<0) throw new Error('نوع الصورة غير مدعوم (JPG أو PNG أو WEBP).');
  const b64=String(p.data||'');
  if(!b64) throw new Error('لم يتم استلام الصورة.');
  let bytes;
  try{ bytes=Utilities.base64Decode(b64); }catch(e){ throw new Error('ملف الصورة غير صالح.'); }
  if(bytes.length>3*1024*1024) throw new Error('الصورة كبيرة (أكتر من 3 ميجا).');
  try{
    const ext=mime==='image/png'?'png':(mime==='image/webp'?'webp':'jpg');
    const file=imgFolder_().createFile(Utilities.newBlob(bytes,mime,'p-'+Date.now()+'.'+ext));
    try{ file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW); }
    catch(e){ throw new Error('مش قادر أخلّي الصورة عامة للمتجر — إعدادات حسابك بتمنع المشاركة بالرابط.'); }
    const id=file.getId();
    return {ok:true,id:id,url:'https://drive.google.com/thumbnail?id='+id+'&sz=w900'};
  }catch(e){
    const m=String(e&&e.message||e);
    if(/DriveApp|Drive|authori|permission|scope|access/i.test(m)&&!/المتجر/.test(m))
      throw new Error('محتاج إذن Google Drive: افتح Apps Script، شغّل الدالة authorizeDrive مرة واحدة ووافق على الإذن، وبعدها Deploy ← New version.');
    throw e;
  }
}
/** شغّلها مرة واحدة من محرر Apps Script لمنح إذن Google Drive */
function authorizeDrive(){ const f=imgFolder_(); return 'تم — مجلد الصور: '+f.getName(); }

/* حدّ الطول لخانة الصورة: الرابط 2000 حرف، والصورة المصغّرة المدمجة 49000 حرف */
function imgForSheet_(u){
  u=String(u==null?'':u).trim();
  return /^data:image\//i.test(u)?u.slice(0,49000):u.slice(0,2000);
}

/* ===== تعديل فاتورة شراء ===== */
function getPurchaseV3(t,no){
  requireAdmin_(t); const k=String(no||'').trim();
  const head=pv3Rows_('Purchases').find(r=>String(r.PurchaseNo).trim()===k);
  if(!head) throw new Error('فاتورة الشراء غير موجودة.');
  const items=pv3Rows_('PurchaseItems').filter(r=>String(r.PurchaseNo).trim()===k)
    .map(r=>({ProductID:r.ProductID,Barcode:r.Barcode,Name:r.Name,Color:r.Color,Size:r.Size,Qty:q3_(r.Qty),UnitCost:Number(r.UnitCost)||0}));
  return {ok:true,purchaseNo:k,Supplier:String(head.Supplier||''),PaymentMethod:String(head.PaymentMethod||''),Discount:Number(head.Discount)||0,Paid:Number(head.Paid)||0,items:items};
}
function updatePurchaseV3(t,no,p){
  requireAdmin_(t); p=p||{}; const k=String(no||'').trim();
  const list=Array.isArray(p.items)?p.items:[];
  if(!list.length) throw new Error('فاتورة الشراء لازم فيها صنف واحد على الأقل.');
  const ss=SpreadsheetApp.getActiveSpreadsheet(), ps=ss.getSheetByName('Products'), phs=pv3Sheet_('Purchases'), pis=pv3Sheet_('PurchaseItems');
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const hv=phs.getDataRange().getValues(), hh=hv[0].map(String), cNo=pv3Col_(hh,'PurchaseNo');
    let hr=-1; for(let i=1;i<hv.length;i++) if(String(hv[i][cNo]).trim()===k){hr=i+1;break;}
    if(hr<0) throw new Error('فاتورة الشراء غير موجودة.');
    const iv=pis.getDataRange().getValues(), ih=iv[0].map(String), iNo=pv3Col_(ih,'PurchaseNo'), iB=pv3Col_(ih,'Barcode'), iQ=pv3Col_(ih,'Qty');
    const pd=ps.getDataRange().getValues(), by={};
    for(let i=1;i<pd.length;i++) by[String(pd[i][1]).trim()]={row:i+1,qty:Number(pd[i][9])||0,id:pd[i][0],name:String(pd[i][2]||'')};
    const delta={}, oldRows=[];
    for(let i=1;i<iv.length;i++) if(String(iv[i][iNo]).trim()===k){ oldRows.push(i+1); const b=String(iv[i][iB]).trim(); delta[b]=(delta[b]||0)-(Number(iv[i][iQ])||0); }
    let subtotal=0; const clean=[];
    list.forEach(x=>{
      const b=String(x.Barcode==null?'':x.Barcode).trim(), rec=by[b];
      if(!rec) throw new Error('الصنف غير موجود: '+(x.Name||b));
      const q=q3_(x.Qty), c=Number(x.UnitCost)||0;
      if(q<=0) throw new Error('كمية غير صحيحة: '+rec.name);
      if(c<0) throw new Error('سعر الشراء غير صحيح: '+rec.name);
      subtotal=m2_(subtotal+q*c); delta[b]=(delta[b]||0)+q; clean.push({x:x,b:b,rec:rec,q:q,c:c});
    });
    Object.keys(delta).forEach(b=>{ const r=by[b]; if(r && q3_(r.qty+delta[b])<0) throw new Error('التعديل ده هيخلي مخزون "'+r.name+'" بالسالب (اتباع جزء من الكمية). قلّل التعديل.'); });
    const discount=Math.max(0,Number(p.Discount)||0);
    if(discount>subtotal) throw new Error('الخصم أكبر من إجمالي الفاتورة.');
    const total=m2_(subtotal-discount), method=String(p.PaymentMethod||'نقدي');
    const paid=(p.Paid===''||p.Paid==null)?(method==='آجل'?0:total):Math.max(0,Number(p.Paid)||0);
    Object.keys(delta).forEach(b=>{ const r=by[b]; if(r && delta[b]) ps.getRange(r.row,10).setValue(q3_(r.qty+delta[b])); });
    clean.forEach(c=>ps.getRange(c.rec.row,8).setValue(c.c));
    oldRows.sort((a,b)=>b-a).forEach(row=>pis.deleteRow(row));
    clean.forEach(c=>pv3Append_('PurchaseItems',{PurchaseNo:k,Barcode:c.b,ProductID:c.x.ProductID||c.rec.id,Name:c.x.Name||c.rec.name,Color:c.x.Color||'',Size:c.x.Size||'',Qty:c.q,UnitCost:c.c,LineTotal:m2_(c.q*c.c)}));
    const set={Supplier:String(p.Supplier||''),PaymentMethod:method,Subtotal:subtotal,Discount:discount,Total:total,Paid:paid,Remaining:Math.max(0,total-paid)};
    Object.keys(set).forEach(h=>phs.getRange(hr,pv3Col_(hh,h)+1).setValue(set[h]));
    SpreadsheetApp.flush();
    return {ok:true,purchaseNo:k,total:total,remaining:Math.max(0,total-paid)};
  } finally { lock.releaseLock(); }
}

/* ---------- المرتجعات ---------- */



/* ---------- فحص النظام وإصلاحه ---------- */

/* --- مساعدات خاصة بنسخة V3 (أسماء فريدة عشان ما يتعارضش معاها أي ملف تاني في المشروع) --- */
function pv3Sheet_(name){
  const ss=SpreadsheetApp.getActiveSpreadsheet(); let sh=ss.getSheetByName(name);
  if(!sh){ try{ ensureStore_(); }catch(e){} sh=ss.getSheetByName(name); }
  if(!sh) throw new Error('الشيت غير موجود: '+name+' — شغّل «إصلاح تلقائي» من الإعدادات.');
  return sh;
}
function pv3Rows_(name){
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if(!sh||sh.getLastRow()<2) return [];
  const v=sh.getDataRange().getValues(), h=v[0];
  return v.slice(1).filter(r=>r.some(x=>x!==''&&x!==null)).map(r=>{const o={};h.forEach((k,i)=>o[k]=(r[i] instanceof Date)?r[i].toISOString():r[i]);return o});
}
function pv3Append_(name,obj){
  const sh=pv3Sheet_(name), hdr=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getValues()[0].map(String);
  sh.appendRow(hdr.map(h=>obj[h]===undefined?'':obj[h]));
}
function pv3NewNo_(prefix){
  const tz=Session.getScriptTimeZone()||'Africa/Cairo';
  return prefix+'-'+Utilities.formatDate(new Date(),tz,'yyyyMMdd-HHmmss')+'-'+Math.floor(100+Math.random()*900);
}
/* أسماء قديمة بتفضل شغالة وبتحوّل للنسخة الجديدة */
function createPurchase(t,p){ return createPurchaseV3(t,p); }
function getPurchase(t,no){ return getPurchaseV3(t,no); }
function updatePurchase(t,no,p){ return updatePurchaseV3(t,no,p); }

/* ===== مطابقة أسماء الأعمدة بتسامح: مسافات زيادة / حروف كبيرة وصغيرة / أسماء قديمة ===== */
function hdrKey_(s){ return String(s==null?'':s).replace(/[\u200b-\u200f\u202a-\u202e\ufeff\u00a0]/g,' ').replace(/[\s_\-\.]+/g,'').toLowerCase(); }
const HDR_ALIASES_ = {
  ReturnNo:['returnid','returnnumber','returncode','retno','retid','رقمالمرتجع','المرتجع'],
  PurchaseNo:['purchaseid','purchasenumber','purchasecode','رقمفاتورةالشراء','رقمالشراء'],
  InvoiceNo:['invoiceid','invoicenumber','رقمالفاتورة']
};
/** الاسم القياسي للعمود (لو معروف) وإلا النص بعد التنضيف */
function hdrCanon_(h,sheet){
  const k=hdrKey_(h), want=HEADERS[sheet]||[];
  for(let i=0;i<want.length;i++) if(hdrKey_(want[i])===k) return want[i];
  for(let i=0;i<want.length;i++){ const al=HDR_ALIASES_[want[i]]; if(al && al.indexOf(k)>=0) return want[i]; }
  return String(h==null?'':h).trim();
}
function pv3Col_(hdr,name){
  const k=hdrKey_(name); let i=hdr.findIndex(h=>hdrKey_(h)===k);
  if(i<0){ const al=HDR_ALIASES_[name]||[]; i=hdr.findIndex(h=>al.indexOf(hdrKey_(h))>=0); }
  if(i<0) throw new Error('عمود ناقص في الشيت: '+name+' — الأعمدة الموجودة: '+hdr.map(String).filter(x=>x.trim()).slice(0,14).join(' | ')+'. شغّل «إصلاح تلقائي» من الإعدادات.');
  return i;
}
const NEW_SHEETS_ = ['Purchases','PurchaseItems','Returns','ReturnItems'];
/** يصلّح عناوين الشيت: يوحّد الأسماء القديمة ويضيف أي عمود ناقص في الآخر (بدون حذف أي بيانات) */
function fixHeaders_(name){
  const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name), want=HEADERS[name];
  if(!sh||!want) return {renamed:0,added:0};
  if(sh.getLastRow()===0){ sh.getRange(1,1,1,want.length).setValues([want]); return {renamed:0,added:want.length}; }
  const hdr=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getValues()[0].map(String);
  let renamed=0, added=0; const have={};
  hdr.forEach((h,i)=>{ const c=hdrCanon_(h,name); if(c!==h){ sh.getRange(1,i+1).setValue(c); renamed++; } have[c]=true; });
  want.forEach(c=>{ if(!have[c]){ sh.getRange(1,hdr.length+added+1).setValue(c); added++; } });
  return {renamed:renamed,added:added};
}

/* ---------- حذف وتعديل المرتجعات ---------- */
function retTrue_(v){ return v===true||String(v).toLowerCase()==='true'||String(v)==='نعم'; }
function retLoad_(no){
  const k=String(no||'').trim();
  if(!k||k==='undefined') throw new Error('المرتجع ده قديم وملوش رقم. شغّل «إصلاح تلقائي» من الإعدادات وبعدها جرّب تاني.');
  fixHeaders_('Returns'); fixHeaders_('ReturnItems');
  const ss=SpreadsheetApp.getActiveSpreadsheet(), rs=ss.getSheetByName('Returns');
  if(!rs||rs.getLastRow()<2) throw new Error('المرتجع غير موجود.');
  const rv=rs.getDataRange().getValues(), rh=rv[0].map(String), cNo=pv3Col_(rh,'ReturnNo');
  let rr=-1; for(let i=1;i<rv.length;i++){ if(String(rv[i][cNo]).trim()===k){ rr=i+1; break; } }
  if(rr<0) throw new Error('المرتجع غير موجود.');
  const get=n=>rv[rr-1][pv3Col_(rh,n)];
  const is=ss.getSheetByName('ReturnItems'), rows=[], qty={};
  if(is&&is.getLastRow()>1){
    const iv=is.getDataRange().getValues(), ih=iv[0].map(String), iNo=pv3Col_(ih,'ReturnNo'), iB=pv3Col_(ih,'Barcode'), iQ=pv3Col_(ih,'Qty');
    for(let i=1;i<iv.length;i++){ if(String(iv[i][iNo]).trim()===k){ rows.push(i+1); const b=String(iv[i][iB]).trim(); qty[b]=(qty[b]||0)+(Number(iv[i][iQ])||0); } }
  }
  return {k:k,rs:rs,is:is,rh:rh,row:rr,invoiceNo:String(get('InvoiceNo')),restocked:retTrue_(get('Restocked')),itemRows:rows,qty:qty,get:get};
}
function retStock_(){
  const ps=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Products'), pd=ps.getDataRange().getValues(), by={};
  for(let i=1;i<pd.length;i++) by[String(pd[i][1]).trim()]={row:i+1,qty:Number(pd[i][9])||0,svc:isSvcSafe_(pd[i][3]),name:String(pd[i][2]||'')};
  return {ps:ps,by:by};
}
/** يطبّق تغيير الكميات على المخزون، ويرفض لو هيخلي صنف بالسالب */
function retApply_(st,delta){
  Object.keys(delta).forEach(b=>{ const p=st.by[b]; if(p&&!p.svc&&delta[b]&&p.qty+delta[b]<0) throw new Error('لا يمكن إتمام العملية: القطع اللي رجعت للمخزون اتباعت بعد كده، والمخزون هيبقى بالسالب للصنف «'+p.name+'».'); });
  Object.keys(delta).forEach(b=>{ const p=st.by[b]; if(p&&!p.svc&&delta[b]) st.ps.getRange(p.row,10).setValue(q3_(p.qty+delta[b])); });
}
function getReturnV3(t,no){
  requirePerm_(t,'returns');
  const R=retLoad_(no), inv=getInvoice(t,R.invoiceNo), agg={}, order=[];
  inv.items.forEach(i=>{
    const b=String(i.Barcode).trim();
    if(!agg[b]){ agg[b]={Barcode:i.Barcode,ProductID:i.ProductID||'',Name:i.Name,Size:i.Size||'',Sold:0,All:0,UnitNet:i.UnitNet}; order.push(b); }
    agg[b].Sold+=Number(i.Qty)||0; agg[b].All+=Number(i.Returned)||0;
  });
  return {ok:true,ReturnNo:R.k,InvoiceNo:R.invoiceNo,RefundMethod:String(R.get('RefundMethod')||''),Reason:String(R.get('Reason')||''),Restocked:R.restocked,
    items:order.map(b=>{ const a=agg[b], cur=R.qty[b]||0, others=Math.max(0,a.All-cur);
      return {Barcode:a.Barcode,ProductID:a.ProductID,Name:a.Name,Size:a.Size,Sold:a.Sold,Others:others,Max:Math.max(0,a.Sold-others),Cur:cur,UnitNet:a.UnitNet}; })};
}
function deleteReturnV3(t,no){
  requirePerm_(t,'returns');
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const R=retLoad_(no);
    if(R.restocked){ const d={}; Object.keys(R.qty).forEach(b=>{ d[b]=-R.qty[b]; }); retApply_(retStock_(),d); }
    R.itemRows.sort((a,b)=>b-a).forEach(r=>R.is.deleteRow(r));
    R.rs.deleteRow(R.row);
    SpreadsheetApp.flush();
    return {ok:true,returnNo:R.k,restocked:R.restocked};
  } finally { lock.releaseLock(); }
}
function updateReturnV3(t,no,r){
  requirePerm_(t,'returns'); r=r||{};
  const list=(Array.isArray(r.items)?r.items:[]).filter(x=>Number(x.Qty)>0);
  if(!list.length) throw new Error('لازم تفضل كمية مرتجعة لصنف واحد على الأقل — لإلغاء المرتجع كله استخدم «حذف».');
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const R=retLoad_(no), cur=getReturnV3(t,no), by={};
    cur.items.forEach(i=>{ by[String(i.Barcode).trim()]=i; });
    const clean={}; list.forEach(x=>{ const b=String(x.Barcode).trim(); if(!by[b]) throw new Error('الصنف غير موجود في الفاتورة.'); clean[b]=(clean[b]||0)+(q3_(x.Qty)); });
    let total=0; const lines=[];
    Object.keys(clean).forEach(b=>{
      const it=by[b], q=clean[b];
      if(q>it.Max) throw new Error('الكمية أكبر من المتاح للصنف: '+it.Name+' (الحد '+it.Max+')');
      const line=Math.round(q*it.UnitNet*100)/100; total+=line; lines.push({it:it,q:q,line:line});
    });
    total=Math.round(total*100)/100;
    const restock=!!r.Restock, delta={};
    if(R.restocked) Object.keys(R.qty).forEach(b=>{ delta[b]=(delta[b]||0)-R.qty[b]; });
    if(restock) Object.keys(clean).forEach(b=>{ delta[b]=(delta[b]||0)+clean[b]; });
    retApply_(retStock_(),delta);
    const setH=(n,v)=>R.rs.getRange(R.row,pv3Col_(R.rh,n)+1).setValue(v);
    setH('Total',total); setH('RefundMethod',String(r.RefundMethod||'نقدي')); setH('Reason',String(r.Reason||'')); setH('Restocked',restock);
    R.itemRows.sort((a,b)=>b-a).forEach(rw=>R.is.deleteRow(rw));
    lines.forEach(c=>appendByHeaders_('ReturnItems',{ReturnNo:R.k,InvoiceNo:R.invoiceNo,Barcode:c.it.Barcode,ProductID:c.it.ProductID||'',Name:c.it.Name,Size:c.it.Size||'',Qty:c.q,UnitNet:c.it.UnitNet,LineTotal:c.line}));
    SpreadsheetApp.flush();
    return {ok:true,returnNo:R.k,total:total,restocked:restock};
  } finally { lock.releaseLock(); }
}

/** إصلاح شيتات المشتريات والمرتجعات القديمة */
function repairNewSheets_(){
  const msgs=[], ss=SpreadsheetApp.getActiveSpreadsheet();
  NEW_SHEETS_.forEach(n=>{ if(!ss.getSheetByName(n)) return; const r=fixHeaders_(n); if(r.renamed||r.added) msgs.push('شيت '+n+': اتصلّح عنوان '+r.renamed+' وأُضيف '+r.added+' عمود ناقص'); });
  const rs=ss.getSheetByName('Returns'), is=ss.getSheetByName('ReturnItems');
  if(!rs||rs.getLastRow()<2) return msgs;
  const rv=rs.getDataRange().getValues(), rh=rv[0].map(String), cNo=pv3Col_(rh,'ReturnNo'), cInv=pv3Col_(rh,'InvoiceNo'), cTot=pv3Col_(rh,'Total'), cDate=rh.indexOf('Date');
  const tz=Session.getScriptTimeZone()||'Africa/Cairo', used={};
  for(let i=1;i<rv.length;i++){ const n=String(rv[i][cNo]).trim(); if(n) used[n]=1; }
  let fresh=0;
  for(let i=1;i<rv.length;i++){
    if(String(rv[i][cNo]).trim()) continue;
    if(rv[i].every(v=>v===''||v===null)) continue;
    const d=(cDate>=0&&rv[i][cDate] instanceof Date)?rv[i][cDate]:new Date(); let n, k=0;
    do{ n='RET-'+Utilities.formatDate(d,tz,'yyyyMMdd-HHmmss')+'-'+(100+((i+k)%900)); k++; }while(used[n]);
    used[n]=1; rs.getRange(i+1,cNo+1).setValue(n); rv[i][cNo]=n; fresh++;
  }
  if(fresh) msgs.push('تم ترقيم '+fresh+' مرتجع قديم كان من غير رقم');
  if(!is||is.getLastRow()<2) return msgs;
  const iv=is.getDataRange().getValues(), ih=iv[0].map(String), iNo=pv3Col_(ih,'ReturnNo'), iInv=pv3Col_(ih,'InvoiceNo'), iLine=ih.indexOf('LineTotal');
  const linked={}, blank={}, cand={}; let left=0, done_=0;
  for(let i=1;i<iv.length;i++){ const n=String(iv[i][iNo]).trim(); if(n) linked[n]=1; else if(!iv[i].every(v=>v===''||v===null)){ const k=invKey_(iv[i][iInv]); (blank[k]=blank[k]||[]).push(i); } }
  for(let i=1;i<rv.length;i++){ const n=String(rv[i][cNo]).trim(); if(n&&!linked[n]){ const k=invKey_(rv[i][cInv]); (cand[k]=cand[k]||[]).push({n:n,total:Number(rv[i][cTot])||0}); } }
  Object.keys(blank).forEach(k=>{
    const rows=blank[k], rets=cand[k]||[];
    if(rets.length===1){ rows.forEach(i=>{ is.getRange(i+1,iNo+1).setValue(rets[0].n); done_++; }); }
    else if(rets.length>1 && iLine>=0){
      let p=0;
      rets.forEach(r=>{ let sum=0; const mine=[]; while(p<rows.length && sum<r.total-0.01){ sum+=Number(iv[rows[p]][iLine])||0; mine.push(rows[p]); p++; }
        if(Math.abs(sum-r.total)<=0.5) mine.forEach(i=>{ is.getRange(i+1,iNo+1).setValue(r.n); done_++; }); else left+=mine.length; });
      left+=rows.length-p;
    } else left+=rows.length;
  });
  if(done_) msgs.push('تم ربط '+done_+' سطر صنف قديم بمرتجعاتهم');
  if(left) msgs.push('تنبيه: '+left+' سطر صنف في المرتجعات القديمة مقدرتش أربطه بمرتجع معيّن (محتاج مراجعة يدوية في شيت ReturnItems).');
  return msgs;
}
/** تقرير صحة شيتات المرتجعات للفحص (من غير تعديل) */
function retHealth_(){
  const ss=SpreadsheetApp.getActiveSpreadsheet(), out={missing:[],noNo:0,itemsNoNo:0,sheets:true};
  ['Returns','ReturnItems'].forEach(n=>{
    const sh=ss.getSheetByName(n); if(!sh){ out.sheets=false; return; }
    if(sh.getLastRow()<1) return;
    const hdr=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getValues()[0].map(String), have={};
    hdr.forEach(h=>{ have[hdrCanon_(h,n)]=true; });
    HEADERS[n].forEach(c=>{ if(!have[c]) out.missing.push(n+'.'+c); });
    if(hdr.some(h=>HEADERS[n].indexOf(h)<0 && have[hdrCanon_(h,n)] )) out.missing.push(n+' (أسماء أعمدة قديمة)');
    if(sh.getLastRow()>1){ const ci=hdr.findIndex(h=>hdrCanon_(h,n)==='ReturnNo'); if(ci>=0){ const v=sh.getRange(2,ci+1,sh.getLastRow()-1,1).getValues(); const c=v.filter(r=>!String(r[0]).trim()).length; if(n==='Returns') out.noNo=c; else out.itemsNoNo=c; } }
  });
  return out;
}

/* =====================================================================
 *  الجرد (Stocktake)
 *  - بيبدأ بلقطة من كميات النظام، العميل بيدخل الكميات الفعلية،
 *    وبعدين يراجع الفروقات ويعتمد (التسوية بتتطبق كفرق على الكمية الحالية).
 * ===================================================================== */
function scSheet_(name){ return sheetOf_(name); }
function scAll_(name){ scSheet_(name); return rows_(name); }
function scOf_(id){ const l=scAll_('StockCounts').filter(c=>String(c.ID)===String(id)); if(!l.length) throw new Error('الجرد غير موجود.'); return l[0]; }
function scItems_(id){ return scAll_('StockCountItems').filter(i=>String(i.CountID)===String(id)); }
function scCanCost_(t){ return can_(auth_(t),'see_cost'); }
function scSetCell_(sh,hdr,row,col,val){ sh.getRange(row,hdr.indexOf(col)+1).setValue(val); }

function startStockCount(t,scope){
  const u=requirePerm_(t,'products_edit');
  const open=scAll_('StockCounts').filter(c=>String(c.Status)==='مفتوح');
  if(open.length) throw new Error('فيه جرد مفتوح بالفعل، كمّله أو الغيه الأول.');
  const cat=String(scope||'').trim();
  const prods=rows_('Products').filter(p=>!isSvcSafe_(p.Category) && (!cat || String(p.Category||'').trim()===cat));
  if(!prods.length) throw new Error('مفيش أصناف تتجرد في الاختيار ده.');
  const id='SC'+Date.now()+Math.floor(Math.random()*900+100);
  appendByHeaders_('StockCounts',{ID:id,StartedAt:new Date(),StartedBy:u.username,Scope:cat||'كل الأصناف',Status:'مفتوح',ItemsCount:prods.length});
  prods.forEach(p=>appendByHeaders_('StockCountItems',{CountID:id,ProductID:p.ID,Barcode:p.Barcode,Name:p.Name,Category:p.Category||'',Unit:p.Unit||'',SystemQty:q3_(p.Qty),CountedQty:'',Diff:'',Cost:Number(p.PurchasePrice)||0}));
  return id;
}

function getOpenStockCount(t){
  requirePerm_(t,'products_edit');
  const l=scAll_('StockCounts').filter(c=>String(c.Status)==='مفتوح');
  return l.length?getStockCount(t,l[0].ID):null;
}

function getStockCount(t,id){
  requireAny_(t,['products_edit','products_view','reports']);
  const cost=scCanCost_(t);
  const c=scOf_(id);
  const items=scItems_(id).map(i=>{ if(!cost) i.Cost=0; return i; });
  if(!cost) c.DiffValue=0;
  return {count:c,items:items};
}

function getStockCounts(t){
  requireAny_(t,['products_edit','products_view','reports']);
  const cost=scCanCost_(t);
  return scAll_('StockCounts').slice().reverse().map(c=>{ if(!cost) c.DiffValue=0; return c; });
}

/** entries: [{ProductID, Counted}]  — فاضي ('') معناه لسه ما اتعدّش */
function saveStockCountEntries(t,id,entries){
  requirePerm_(t,'products_edit');
  const c=scOf_(id); if(String(c.Status)!=='مفتوح') throw new Error('الجرد ده مقفول.');
  const sh=scSheet_('StockCountItems');
  const data=sh.getDataRange().getValues(), hdr=data[0].map(String);
  const cId=hdr.indexOf('CountID'), cP=hdr.indexOf('ProductID'), cS=hdr.indexOf('SystemQty');
  const map={}; (entries||[]).forEach(e=>{ map[String(e.ProductID)]=e.Counted; });
  let n=0;
  for(let i=1;i<data.length;i++){
    if(String(data[i][cId])!==String(id)) continue;
    const pid=String(data[i][cP]);
    if(!Object.prototype.hasOwnProperty.call(map,pid)) continue;
    const v=map[pid];
    if(v===''||v===null||v===undefined){
      scSetCell_(sh,hdr,i+1,'CountedQty',''); scSetCell_(sh,hdr,i+1,'Diff','');
    }else{
      const q=Number(v); if(isNaN(q)||q<0) throw new Error('كمية غير صحيحة في الصنف: '+data[i][hdr.indexOf('Name')]);
      scSetCell_(sh,hdr,i+1,'CountedQty',q3_(q)); scSetCell_(sh,hdr,i+1,'Diff',q3_(q-(Number(data[i][cS])||0)));
    }
    n++;
  }
  return n;
}

function cancelStockCount(t,id){
  requirePerm_(t,'products_edit');
  const c=scOf_(id); if(String(c.Status)!=='مفتوح') throw new Error('الجرد ده مقفول.');
  const sh=scSheet_('StockCounts'), data=sh.getDataRange().getValues(), hdr=data[0].map(String);
  for(let i=1;i<data.length;i++) if(String(data[i][0])===String(id)){ scSetCell_(sh,hdr,i+1,'Status','ملغي'); break; }
  return true;
}

/** اعتماد الجرد: الأصناف اللي اتعدّت بس بتتسوّى. fixDiff=false → يقفل بدون تعديل المخزون */
function approveStockCount(t,id,adjust){
  const u=requirePerm_(t,'products_edit');
  const c=scOf_(id); if(String(c.Status)!=='مفتوح') throw new Error('الجرد ده مقفول.');
  const items=scItems_(id).filter(i=>i.CountedQty!==''&&i.CountedQty!==null&&i.CountedQty!==undefined);
  if(!items.length) throw new Error('لسه ما دخلتش أي كمية فعلية.');
  const doAdj=(adjust!==false);
  const psh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Products');
  const pd=psh.getDataRange().getValues(), ph=pd[0].map(String), cQ=ph.indexOf('Qty'), cU=ph.indexOf('UpdatedAt');
  const rowOf={}; for(let i=1;i<pd.length;i++) rowOf[String(pd[i][0])]=i+1;
  let dc=0, dv=0;
  items.forEach(i=>{
    const diff=q3_((Number(i.CountedQty)||0)-(Number(i.SystemQty)||0));
    if(Math.abs(diff)<0.0005) return;
    dc++; dv+=diff*(Number(i.Cost)||0);
    if(doAdj){
      const r=rowOf[String(i.ProductID)];
      if(r){ const cur=Number(psh.getRange(r,cQ+1).getValue())||0; psh.getRange(r,cQ+1).setValue(q3_(cur+diff)); if(cU>=0) psh.getRange(r,cU+1).setValue(new Date()); }
    }
  });
  const sh=scSheet_('StockCounts'), data=sh.getDataRange().getValues(), hdr=data[0].map(String);
  for(let i=1;i<data.length;i++) if(String(data[i][0])===String(id)){
    const r=i+1;
    scSetCell_(sh,hdr,r,'Status',doAdj?'معتمد':'مقفول بدون تعديل');
    scSetCell_(sh,hdr,r,'ApprovedAt',new Date()); scSetCell_(sh,hdr,r,'ApprovedBy',u.username);
    scSetCell_(sh,hdr,r,'ItemsCount',items.length); scSetCell_(sh,hdr,r,'DiffCount',dc); scSetCell_(sh,hdr,r,'DiffValue',m2_(dv));
    break;
  }
  return {counted:items.length,diffCount:dc,diffValue:m2_(dv),adjusted:doAdj};
}

/* =====================================================================
 *  عروض الأسعار (Quotations) — مش بتحجز مخزون ولا بتأثر على المبيعات
 * ===================================================================== */
function quAll_(name){ sheetOf_(name); return rows_(name); }
function quDel_(name,no){
  const sh=sheetOf_(name), v=sh.getDataRange().getValues();
  for(let i=v.length-1;i>=1;i--) if(String(v[i][0])===String(no)) sh.deleteRow(i+1);
}
function saveQuote(t,q){
  const u=requirePerm_(t,'sale'); q=q||{};
  const list=(Array.isArray(q.items)?q.items:[]).filter(x=>Number(x.Qty)>0);
  if(!list.length) throw new Error('أضف صنفًا واحدًا على الأقل لعرض السعر.');
  if(!can_(u,'discount') && ((Number(q.Discount)||0)>0 || list.some(x=>(Number(x.Discount)||0)>0))) throw new Error('ليس لديك صلاحية منح خصم.');
  const prods={}; rows_('Products').forEach(p=>{ prods[String(p.Barcode).trim()]=p; });
  let sub=0; const clean=[];
  list.forEach(x=>{
    const qty=q3_(x.Qty), price=m2_(Math.max(0,Number(x.UnitPrice)||0)), disc=m2_(Math.min(Math.max(0,Number(x.Discount)||0),qty*price));
    const lt=m2_(qty*price-disc); sub=m2_(sub+lt);
    const p=prods[String(x.Barcode).trim()]||{};
    clean.push({Barcode:String(x.Barcode||''),ProductID:p.ID||x.ProductID||'',Name:String(x.Name||p.Name||''),Color:String(x.Color||p.Color||''),Size:String(x.Size||p.Size||''),Unit:String(x.Unit||p.Unit||''),Qty:qty,UnitPrice:price,Discount:disc,LineTotal:lt});
  });
  const discount=m2_(Math.min(Math.max(0,Number(q.Discount)||0),sub)), total=m2_(sub-discount);
  let no=String(q.QuoteNo||'').trim(), status='مفتوح', date=new Date(), invNo='';
  if(no){
    const old=quAll_('Quotes').filter(x=>String(x.QuoteNo)===no)[0];
    if(!old) throw new Error('عرض السعر غير موجود.');
    if(String(old.Status)!=='مفتوح') throw new Error('عرض السعر ده اتحوّل لفاتورة ومينفعش يتعدّل.');
    date=old.Date?new Date(old.Date):date; quDel_('Quotes',no); quDel_('QuoteItems',no);
  }else no=newNo_('Q');
  const days=Math.max(0,Math.min(365,Number(q.ValidDays)||0));
  const valid=days?new Date(Date.now()+days*86400000):'';
  appendByHeaders_('Quotes',{QuoteNo:no,Date:date,Customer:String(q.Customer||'').slice(0,120),Phone:String(q.Phone||'').slice(0,40),Notes:String(q.Notes||'').slice(0,500),ValidUntil:valid,Subtotal:sub,Discount:discount,Total:total,Status:status,User:u.username,InvoiceNo:invNo});
  clean.forEach(x=>appendByHeaders_('QuoteItems',Object.assign({QuoteNo:no},x)));
  return {no:no,total:total};
}
function getQuotes(t){ requireAny_(t,['sale','invoices_view']); return quAll_('Quotes').slice().reverse(); }
function getQuote(t,no){
  requireAny_(t,['sale','invoices_view']);
  const h=quAll_('Quotes').filter(x=>String(x.QuoteNo)===String(no))[0]; if(!h) throw new Error('عرض السعر غير موجود.');
  return {quote:h,items:quAll_('QuoteItems').filter(x=>String(x.QuoteNo)===String(no))};
}
function deleteQuote(t,no){
  requirePerm_(t,'sale');
  const h=quAll_('Quotes').filter(x=>String(x.QuoteNo)===String(no))[0]; if(!h) throw new Error('عرض السعر غير موجود.');
  quDel_('Quotes',no); quDel_('QuoteItems',no); return true;
}
function setQuoteStatus(t,no,status,invoiceNo){
  requirePerm_(t,'sale');
  const sh=sheetOf_('Quotes'), v=sh.getDataRange().getValues(), hdr=v[0].map(String);
  for(let i=1;i<v.length;i++) if(String(v[i][0])===String(no)){
    sh.getRange(i+1,hdr.indexOf('Status')+1).setValue(String(status||'مفتوح').slice(0,40));
    sh.getRange(i+1,hdr.indexOf('InvoiceNo')+1).setValue(String(invoiceNo||''));
    return true;
  }
  throw new Error('عرض السعر غير موجود.');
}
