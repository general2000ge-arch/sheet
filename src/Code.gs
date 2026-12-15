const DB_ID = "1otMiQvo4srmFuhLc-Yq_Vo9yKzNOMh2F";

const APP = {
  sheets: {
    Categories: ['id','name','image','active','created_at','updated_at'],
    Products: ['id','name','category','description','price','offer_price','is_offer','stock','images','active','created_at','updated_at'],
    Customers: ['phone','name','password_hash','salt','address','favorites','created_at','updated_at','debt','debt_currency'],
    Orders: ['order_id','date','customer_phone','customer_name','address','items_json','items_summary','subtotal','total','currency','status','admin_note','request_id'],
    Settings: ['key','value']
  },
  imageFolder: 'Store_Images_Assets',
  sessionTtl: 21600,
  passwordRounds: 1200
};

function doGet(e) {
  const page = e && e.parameter && e.parameter.page === 'admin' ? 'Admin' : 'Store';
  return HtmlService.createHtmlOutputFromFile(page)
    .setTitle(page === 'Admin' ? 'لوحة إدارة متجر النخبة' : 'متجر النخبة الإلكتروني')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function initDatabase() {
  const ss = getDB_();
  Object.keys(APP.sheets).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = APP.sheets[name];
    if (sh.getLastRow() === 0) sh.appendRow(headers);
    else {
      const current = sh.getRange(1,1,1,Math.max(sh.getLastColumn(),1)).getValues()[0].map(String);
      headers.forEach(h => { if (!current.includes(h)) { sh.getRange(1, sh.getLastColumn()+1).setValue(h); } });
    }
    sh.setFrozenRows(1);
  });
  const defaults = {
    store_name:'متجر النخبة', store_logo:'', hero_banner:'',
    admin_whatsapp:'963900000000', exchange_rate:'15000',
    currency_default:'USD', store_description:'تسوّق بثقة مع متجر النخبة', allow_unlimited_stock:'false',
    admin_salt:'', admin_password_hash:'', admin_email:'', admin_login_steps:'1', image_folder_id:''
  };
  const existing = getSettings_();
  Object.keys(defaults).forEach(k => { if (existing[k] === undefined) setSetting_(k, defaults[k]); });
  if (!getSetting_('admin_password_hash')) {
    const salt = Utilities.getUuid();
    setSetting_('admin_salt', salt);
    setSetting_('admin_password_hash', passwordHash_('admin123', salt));
  }
  let folderId = getSetting_('image_folder_id');
  if (!folderId || !folderExists_(folderId)) {
    const it = DriveApp.getFoldersByName(APP.imageFolder);
    const folder = it.hasNext() ? it.next() : DriveApp.createFolder(APP.imageFolder);
    folderId = folder.getId();
    setSetting_('image_folder_id', folderId);
  }
  return {ok:true, message:'تم إعداد قاعدة البيانات ومجلد الصور.'};
}

function getPublicStoreData() {
  ensureDb_();
  const s = getSettings_();
  const products = readObjects_('Products').filter(p => bool_(p.active)).map(p => ({
    id:String(p.id), name:String(p.name), category:String(p.category||''),
    description:String(p.description||''), price:num_(p.price), offer_price:num_(p.offer_price),
    is_offer:bool_(p.is_offer), stock:num_(p.stock), images:split_(p.images)
  }));
  const categories = readObjects_('Categories').filter(c => bool_(c.active)).map(c => ({
    id:String(c.id), name:String(c.name), image:String(c.image||'')
  }));
  return {
    categories,
    settings:{
      store_name:s.store_name||'متجر النخبة', store_logo:s.store_logo||'',
      hero_banner:s.hero_banner||'', store_description:s.store_description||'',
      admin_whatsapp:s.admin_whatsapp||'', exchange_rate:num_(s.exchange_rate)||15000,
      currency_default:s.currency_default==='SYP'?'SYP':'USD',
      allow_unlimited_stock:bool_(s.allow_unlimited_stock)
    },
    products
  };
}


function createInvoicePdf(payload) {
  if (!payload || !Array.isArray(payload.items) || payload.items.length > 100) {
    throw new Error('بيانات الفاتورة غير صالحة.');
  }
  const esc = value => String(value == null ? '' : value).replace(/[&<>"']/g, ch => ({
    '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;'
  }[ch]));
  const imageIdFromUrl = value => {
    const url = String(value || '');
    if (!/^https:\/\/(drive\.google\.com|lh3\.googleusercontent\.com)\//i.test(url)) return '';
    const queryId = url.match(/[?&]id=([A-Za-z0-9_-]+)/);
    const pathId = url.match(/\/d\/([A-Za-z0-9_-]+)/);
    return queryId ? queryId[1] : (pathId ? pathId[1] : '');
  };
  const rows = payload.items.map(item => {
    const name = esc(item.name).slice(0, 300);
    const category = esc(item.category).slice(0, 200);
    const quantity = Math.max(1, Math.min(999, Math.floor(Number(item.quantity) || 1)));
    const unitPrice = esc(item.unitPrice).slice(0, 80);
    const lineTotal = esc(item.lineTotal).slice(0, 80);
    const imageId = imageIdFromUrl(item.image);
    const imageUrl = imageId ? 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(imageId) + '&sz=w240' : '';
    const image = imageUrl
      ? '<img class="product-image" src="' + esc(imageUrl) + '" alt="' + name + '">'
      : '<span class="image-fallback">—</span>';
    return '<tr><td class="image-cell">' + image + '</td><td><strong>' + name + '</strong><small>' + category + '</small></td><td class="number">' + quantity + '</td><td class="number">' + unitPrice + '</td><td class="number total-cell">' + lineTotal + '</td></tr>';
  }).join('');
  const storeName = esc(payload.storeName || 'متجر النخبة').slice(0, 200);
  const totalText = esc(payload.totalText || '').slice(0, 80);
  const date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const html = '<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><style>' +
    '*{box-sizing:border-box}body{margin:0;background:#fff;color:#172033;font-family:Arial,Tahoma,sans-serif}.invoice{max-width:900px;margin:0 auto;background:#fff}.invoice-header{display:flex;justify-content:space-between;align-items:center;gap:20px;padding:28px 30px;background:#1e3a8a;color:#fff;border-bottom:5px solid #d97706}.eyebrow{font-size:12px;color:#fde68a;margin-bottom:8px}.invoice-header h1{font-size:26px;margin:0 0 7px}.invoice-header p{margin:0;color:#dbeafe;font-size:14px}.datebox{text-align:left;background:#ffffff18;border:1px solid #ffffff35;padding:12px 16px;border-radius:12px;min-width:145px}.datebox small{display:block;color:#bfdbfe;margin-bottom:6px}.content{padding:24px 30px}.intro{margin:0 0 16px;color:#64748b;font-size:14px}table{width:100%;border-collapse:collapse;border:1px solid #e2e8f0}thead{background:#f1f5f9}th{font-size:13px;color:#475569}td,th{padding:11px 9px;text-align:right;border-bottom:1px solid #e2e8f0}tbody tr{break-inside:avoid}.image-cell{width:78px}.product-image{display:block;width:60px;height:60px;border-radius:9px;object-fit:cover;background:#f1f5f9}.image-fallback{display:grid;width:60px;height:60px;border-radius:9px;background:#f1f5f9;color:#94a3b8;place-items:center}td strong{display:block;font-size:14px}td small{display:block;margin-top:5px;color:#64748b;font-size:12px}.number{text-align:center;white-space:nowrap}.total-cell{font-weight:bold;color:#1e3a8a}.summary{display:flex;justify-content:flex-end;margin-top:18px}.grand-total{min-width:260px;padding:15px 18px;background:#eff6ff;border:1px solid #bfdbfe;border-radius:11px;display:flex;justify-content:space-between;gap:18px}.grand-total strong{font-size:19px;color:#1e3a8a}.note{margin:18px 0 0;color:#64748b;font-size:12px;line-height:1.8}@page{size:A4;margin:12mm}thead{display:table-header-group}tr{break-inside:avoid}' +
    '</style></head><body><main class="invoice"><header class="invoice-header"><div><div class="eyebrow">متجر إلكتروني</div><h1>' + storeName + '</h1><p>فاتورة مبدئية</p></div><div class="datebox"><small>تاريخ الإصدار</small><strong>' + date + '</strong></div></header><section class="content"><p class="intro">تفاصيل المنتجات والكميات والأسعار</p><table><thead><tr><th>الصورة</th><th>المنتج</th><th class="number">الكمية</th><th class="number">سعر الوحدة</th><th class="number">الإجمالي</th></tr></thead><tbody>' +
    (rows || '<tr><td colspan="5" style="text-align:center;padding:24px">لا توجد منتجات في السلة.</td></tr>') +
    '</tbody></table><div class="summary"><div class="grand-total"><span>الإجمالي الكلي</span><strong>' + totalText + '</strong></div></div><p class="note">هذه فاتورة مبدئية قبل تأكيد الطلب. نشكركم لاختياركم ' + storeName + '.</p></section></main></body></html>';
  const fileName = 'invoice-' + date + '.pdf';
  const pdf = HtmlService.createHtmlOutput(html).setTitle('فاتورة ' + storeName).getAs(MimeType.PDF).setName(fileName);
  return {fileName, base64:Utilities.base64Encode(pdf.getBytes())};
}

function pdfResult_(html,title,fileName) {
  const name=String(fileName||'report.pdf').replace(/[\\/:*?"<>|]/g,'-').slice(0,140);
  const pdf=HtmlService.createHtmlOutput(String(html||'')).setTitle(String(title||'PDF')).getAs(MimeType.PDF).setName(name);
  return {fileName:name,base64:Utilities.base64Encode(pdf.getBytes())};
}

function createAdminReportPdf(token,html,fileName) {
  requireAdmin_(token);
  const content=String(html||'');
  if(content.length<100||content.length>1500000)throw new Error('حجم تقرير PDF غير مناسب. قلّص نتائج البحث ثم حاول مجدداً.');
  const safeName=String(fileName||'admin-report.pdf').replace(/[\\/:*?"<>|]/g,'-').slice(0,140);
  return pdfResult_(content,'تقرير المتجر',safeName);
}

function createMyOrderPdf(token,orderId) {
  const phone=requireCustomer_(token),id=clean_(orderId,100),order=find_('Orders','order_id',id);
  if(!order||!orderBelongsToPhone_(order.obj,phone))throw new Error('الطلب غير موجود في حسابك.');
  let items=[];try{items=JSON.parse(order.obj.items_json||'[]')}catch(e){throw new Error('تعذر قراءة تفاصيل الطلب.');}
  const products=readObjects_('Products'),currency=String(order.obj.currency||'USD').toUpperCase(),rate=num_(getSetting_('exchange_rate'))||15000,factor=currency==='SYP'?rate:1;
  const esc=value=>String(value==null?'':value).replace(/[&<>"']/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
  const imageUrl=value=>{const url=String(value||'').trim();if(!/^https:\/\/(drive\.google\.com|lh3\.googleusercontent\.com)\//i.test(url))return '';const match=url.match(/[?&]id=([A-Za-z0-9_-]+)/)||url.match(/\/d\/([A-Za-z0-9_-]+)/);return match?'https://drive.google.com/thumbnail?id='+encodeURIComponent(match[1])+'&sz=w240':'';};
  const amount=value=>num_(value).toLocaleString('en-US',{maximumFractionDigits:2});
  const rows=items.map(item=>{const product=products.find(p=>String(p.id)===String(item.id));const price=num_(item.unit_price||item.price)||(product?(bool_(product.is_offer)&&num_(product.offer_price)>0?num_(product.offer_price):num_(product.price)):0),qty=Math.max(1,Math.min(999,Math.floor(num_(item.qty)||1))),line=num_(item.line_total)||price*qty,img=product?imageUrl(split_(product.images)[0]):'',image=img?'<img class="product-image" src="'+esc(img)+'" alt="'+esc(item.name||'صورة المنتج')+'">':'<span class="image-fallback">—</span>';return '<tr><td class="image-cell">'+image+'</td><td><strong>'+esc(item.name||item.id)+'</strong><small>رقم المنتج: '+esc(item.id||'')+'</small></td><td class="number">'+qty+'</td><td class="number">'+amount(price*factor)+' '+esc(currency)+'</td><td class="number total-cell">'+amount(line*factor)+' '+esc(currency)+'</td></tr>';}).join('');
  const store=esc(getSetting_('store_name')||'متجر النخبة'),total=amount(order.obj.total)+' '+esc(currency),date=order.obj.date instanceof Date?Utilities.formatDate(order.obj.date,Session.getScriptTimeZone(),'yyyy-MM-dd HH:mm'):esc(order.obj.date||''),customerName=esc(order.obj.customer_name||''),address=esc(order.obj.address||''),status=esc(order.obj.status||'جديد');
  const html='<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><style>*{box-sizing:border-box}body{margin:0;color:#172033;font-family:Arial,Tahoma,sans-serif;font-size:12px}.page{max-width:900px;margin:0 auto}.head{display:flex;justify-content:space-between;align-items:center;background:#1e3a8a;color:#fff;padding:22px 26px;border-bottom:5px solid #d97706}.head h1{font-size:23px;margin:4px 0}.head small{color:#fde68a}.content{padding:22px 26px}.meta{display:grid;grid-template-columns:1fr 1fr;gap:5px 18px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:9px;padding:12px}.meta p{margin:4px 0;line-height:1.6}table{width:100%;border-collapse:collapse;margin:18px 0}thead{display:table-header-group;background:#f1f5f9}th,td{padding:9px;border:1px solid #dbe3ef;text-align:right;vertical-align:middle}tr{break-inside:avoid}.image-cell{width:65px}.product-image,.image-fallback{display:block;width:50px;height:50px;border-radius:7px;object-fit:contain;background:#f1f5f9}.image-fallback{display:grid;place-items:center;color:#64748b}.number{text-align:center;white-space:nowrap}.total-cell{font-weight:bold;color:#1e3a8a}td strong{display:block}td small{display:block;color:#64748b;font-size:10px;margin-top:4px}.grand-total{margin-right:auto;min-width:250px;display:flex;justify-content:space-between;gap:15px;padding:14px;background:#eff6ff;border:1px solid #bfdbfe;border-radius:9px;font-size:14px}.grand-total strong{color:#1e3a8a;font-size:18px}@page{size:A4;margin:12mm}</style></head><body><main class="page"><header class="head"><div><small>فاتورة الطلب</small><h1>'+store+'</h1></div><div><strong>رقم الطلب: '+esc(id)+'</strong><br>'+date+'</div></header><section class="content"><div class="meta"><p><b>اسم الزبون:</b> '+customerName+'</p><p><b>رقم الهاتف:</b> '+esc(order.obj.customer_phone||phone)+'</p><p><b>عنوان التوصيل:</b> '+address+'</p><p><b>حالة الطلب:</b> '+status+'</p></div><table><thead><tr><th>الصورة</th><th>المنتج</th><th>الكمية</th><th>سعر الوحدة</th><th>إجمالي الصنف</th></tr></thead><tbody>'+(rows||'<tr><td colspan="5" style="text-align:center">لا توجد تفاصيل متاحة.</td></tr>')+'</tbody></table><div class="grand-total"><span>الإجمالي الكلي</span><strong>'+total+'</strong></div></section></main></body></html>';
  return pdfResult_(html,'طلب '+id,'order-'+id+'.pdf');
}

function registerCustomer(payload) {
  ensureDb_();
  ensureColumn_('Customers','debt');
  ensureColumn_('Customers','debt_currency');
  const phone=clean_(payload.phone,25), name=clean_(payload.name,100);
  const password=String(payload.password||''), address=clean_(payload.address,350);
  if (!/^0\d{9}$/.test(phone)) throw new Error('رقم الهاتف يجب أن يتكون من 10 أرقام بالضبط ويبدأ بالرقم 0.');
  if (name.length<2) throw new Error('يرجى إدخال الاسم.');
  if (password.length<8) throw new Error('كلمة المرور يجب ألا تقل عن 8 أحرف.');
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try {
    if (find_('Customers','phone',phone)) throw new Error('رقم الهاتف مسجل مسبقاً.');
    const salt=Utilities.getUuid(), now=new Date();
    appendObject_('Customers',{phone,name,password_hash:passwordHash_(password,salt),salt,address,favorites:'',created_at:now,updated_at:now,debt:0,debt_currency:'USD'});
  } finally { lock.releaseLock(); }
  return loginCustomer({phone,password});
}

function loginCustomer(payload) {
  ensureDb_();
  const phone=clean_(payload.phone,25), password=String(payload.password||'');
  if (!/^0\d{9}$/.test(phone)) throw new Error('رقم الهاتف يجب أن يتكون من 10 أرقام بالضبط ويبدأ بالرقم 0.');
  const r=find_('Customers','phone',phone);
  if (!r) throw new Error('رقم الهاتف غير مسجل. تحقق من الرقم أو أنشئ حساباً جديداً.');
  if (passwordHash_(password,String(r.obj.salt))!==String(r.obj.password_hash))
    throw new Error('كلمة المرور خاطئة. حاول مجدداً.');
  const token=newToken_();
  CacheService.getScriptCache().put('customer:'+token,phone,APP.sessionTtl);
  return {token, customer:publicCustomer_(r.obj)};
}

function getMyAccount(token) {
  const phone=requireCustomer_(token), r=find_('Customers','phone',phone);
  if (!r) throw new Error('الحساب غير موجود.');
  return publicCustomer_(r.obj);
}

function updateMyAccount(token, payload) {
  const phone=requireCustomer_(token), r=find_('Customers','phone',phone);
  if (!r) throw new Error('الحساب غير موجود.');
  const name=clean_(payload.name,100), address=clean_(payload.address,350);
  if (name.length<2) throw new Error('الاسم مطلوب.');
  updateFields_('Customers',r.row,{name,address,updated_at:new Date()});
  return {ok:true};
}

function toggleFavorite(token, productId) {
  const phone=requireCustomer_(token), id=clean_(productId,100);
  if (!find_('Products','id',id)) throw new Error('المنتج غير موجود.');
  const r=find_('Customers','phone',phone);
  const list=split_(r.obj.favorites);
  const next=list.includes(id)?list.filter(x=>x!==id):list.concat(id);
  updateFields_('Customers',r.row,{favorites:next.join(','),updated_at:new Date()});
  return next;
}

function createOrder(token, payload) {
  payload=payload||{};
  const signedIn=!!token;
  const phone=signedIn?requireCustomer_(token):clean_(payload.customer_phone,25);
  const customerName=signedIn?'':clean_(payload.customer_name,100);
  if(!signedIn&&(!/^0\d{9}$/.test(phone)||customerName.length<2))throw new Error('للشراء كضيف أدخل الاسم ورقم هاتف صحيحًا من 10 أرقام يبدأ بـ 0.');
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const customer=signedIn?find_('Customers','phone',phone):null;
    if (signedIn&&!customer) throw new Error('الحساب غير موجود.');
    const orderCustomerName=signedIn?String(customer.obj.name):customerName;
    ensureColumn_('Orders','request_id');
    const requestId=normalizeRequestId_(payload.request_id);
    const previous=readObjects_('Orders').find(o=>hasRequestId_(o.request_id,requestId));
    if (previous) {
      if (String(previous.customer_phone)!==phone) throw new Error('رقم محاولة الطلب غير صالح.');
      return {ok:true,duplicate:true,order_id:String(previous.order_id),total:num_(previous.total),currency:String(previous.currency||'USD'),whatsapp:getSetting_('admin_whatsapp'),message:'تم تسجيل هذا الطلب مسبقاً.'};
    }
    const address=clean_(payload.address||(customer?customer.obj.address:''),350);
    if (!address) throw new Error('يرجى إدخال عنوان التوصيل.');
    const currency=payload.currency==='SYP'?'SYP':'USD';
    if (!Array.isArray(payload.items)||!payload.items.length) throw new Error('السلة فارغة.');
    const all=readObjects_('Products'), checked=[], summary=[],unlimitedStock=bool_(getSetting_('allow_unlimited_stock'));
    let subtotal=0;
    payload.items.forEach(item=>{
      const id=clean_(item.id,100), qty=Math.floor(num_(item.qty));
      if (qty<1||qty>999) throw new Error('كمية غير صحيحة.');
      const p=all.find(x=>String(x.id)===id&&bool_(x.active));
      if (!p) throw new Error('أحد المنتجات لم يعد متاحاً.');
      if (!unlimitedStock&&num_(p.stock)<qty) throw new Error('الكمية غير كافية للمنتج: '+p.name);
      const price=bool_(p.is_offer)&&num_(p.offer_price)>0?num_(p.offer_price):num_(p.price);
      checked.push({id,qty,price,name:String(p.name),category:String(p.category||'')});
      subtotal+=price*qty;
      summary.push(String(p.name)+' × '+qty);
    });
    if(!unlimitedStock)checked.forEach(c=>{
      const p=find_('Products','id',c.id);
      updateFields_('Products',p.row,{stock:num_(p.obj.stock)-c.qty,updated_at:new Date()});
    });
    const orderId='EL-'+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd')+'-'+Utilities.getUuid().slice(0,6).toUpperCase();
    const rate=num_(getSetting_('exchange_rate'))||15000;
    const total=currency==='SYP'?subtotal*rate:subtotal;
    const details=checked.map(c=>({id:c.id,name:c.name,qty:c.qty,unit_price:c.price,line_total:c.price*c.qty}));
    appendObject_('Orders',{order_id:orderId,date:new Date(),customer_phone:phone,customer_name:orderCustomerName,address,items_json:JSON.stringify(details),items_summary:summary.join(' | '),subtotal,total,currency,status:'جديد',admin_note:'',request_id:requestId});
    const storeName=getSetting_('store_name')||'متجر النخبة';
    const waMessage=[
      'طلب جديد — '+storeName,
      'رقم الطلب: '+orderId,
      'التاريخ: '+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd HH:mm'),
      '',
      'بيانات الزبون:',
      'الاسم: '+orderCustomerName,
      'رقم الهاتف: '+phone,
      'عنوان التوصيل: '+address,
      '',
      'تفاصيل السلة:',
      ...checked.map((item,index)=>[
        (index+1)+'. '+item.name,
        ...(item.category?['   التصنيف: '+item.category]:[]),
        '   الكمية: '+item.qty,
        '   سعر الوحدة: '+formatOrderAmount_(item.price,currency,rate),
        '   إجمالي الصنف: '+formatOrderAmount_(item.price*item.qty,currency,rate)
      ].join('\n')),
      '',
      'المجموع الفرعي: '+formatOrderAmount_(subtotal,currency,rate),
      'المجموع الكلي: '+formatOrderAmount_(total,currency,1)
    ].join('\n');
    return {ok:true,order_id:orderId,total,currency,whatsapp:getSetting_('admin_whatsapp'),message:waMessage};
  } finally { lock.releaseLock(); }
}

function formatOrderAmount_(amount,currency,rate) {
  const value=currency==='SYP'?amount*rate:amount;
  return value.toLocaleString('en-US',{maximumFractionDigits:2})+(currency==='SYP'?' ل.س':' $');
}

function normalizePhoneMatch_(value) {
  let digits=String(value==null?'':value).replace(/\D/g,'');
  if(digits.startsWith('00'))digits=digits.slice(2);
  if(digits.startsWith('963'))digits='0'+digits.slice(3);
  else if(digits.length===9&&digits.startsWith('9'))digits='0'+digits;
  return digits;
}

function orderBelongsToPhone_(order,phone) {
  const wanted=normalizePhoneMatch_(phone);
  return ['customer_phone','phone','mobile','customer_mobile'].some(key=>{
    const found=normalizePhoneMatch_(order[key]);
    return !!found&&found===wanted;
  });
}

function getMyOrders(token) {
  const phone=requireCustomer_(token);
  return readObjects_('Orders').filter(o=>orderBelongsToPhone_(o,phone)).map(o=>{
    let items=[];try{items=JSON.parse(o.items_json||'[]');}catch(e){}
    return cleanForClient_({order_id:String(o.order_id),date:o.date,address:String(o.address||''),items,items_summary:String(o.items_summary||''),subtotal:num_(o.subtotal),total:num_(o.total),currency:String(o.currency||'USD'),status:String(o.status||'جديد'),admin_note:String(o.admin_note||'')});
  }).reverse();
}

// اسم قديم تستخدمه بعض نسخ الواجهة المنشورة لعرض طلبات الزبون.
function getAdminOrders(token) { return getMyOrders(token); }

function updateMyOrder(token,orderId,payload) {
  const phone=requireCustomer_(token),id=clean_(orderId,100);payload=payload||{};
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try {
    const order=find_('Orders','order_id',id);
    if(!order||!orderBelongsToPhone_(order.obj,phone))throw new Error('الطلب غير موجود في حسابك.');
    if(String(order.obj.status||'جديد')!=='جديد')throw new Error('لا يمكن تعديل الطلب بعد بدء تجهيزه أو تسليمه.');
    const address=clean_(payload.address,350);
    if(!address)throw new Error('يرجى إدخال عنوان التوصيل.');
    if(!Array.isArray(payload.items)||!payload.items.length)throw new Error('يجب أن يحتوي الطلب على منتج واحد على الأقل.');
    let oldItems=[];try{oldItems=JSON.parse(order.obj.items_json||'[]');}catch(e){throw new Error('تعذر قراءة تفاصيل الطلب.');}
    const oldQty={};oldItems.forEach(x=>{const key=String(x.id);oldQty[key]=(oldQty[key]||0)+Math.max(0,Math.floor(num_(x.qty)));});
    const requested={};payload.items.forEach(item=>{const key=clean_(item.id,100),qty=Math.floor(num_(item.qty));if(!key||qty<1||qty>999)throw new Error('تحقق من كميات المنتجات.');requested[key]=(requested[key]||0)+qty;});
    const products=readObjects_('Products'),checked=[],unlimitedStock=bool_(getSetting_('allow_unlimited_stock'));let subtotal=0;
    Object.keys(requested).forEach(key=>{
      const p=products.find(x=>String(x.id)===key&&bool_(x.active));if(!p)throw new Error('أحد المنتجات لم يعد متاحاً.');
      if(!unlimitedStock&&num_(p.stock)+(oldQty[key]||0)<requested[key])throw new Error('الكمية غير كافية للمنتج: '+p.name);
      const price=bool_(p.is_offer)&&num_(p.offer_price)>0?num_(p.offer_price):num_(p.price);
      checked.push({id:key,name:String(p.name),qty:requested[key],unit_price:price,line_total:price*requested[key]});subtotal+=price*requested[key];
    });
    const allIds=new Set(Object.keys(oldQty).concat(Object.keys(requested)));
    if(!unlimitedStock)allIds.forEach(key=>{const p=find_('Products','id',key);if(p)updateFields_('Products',p.row,{stock:num_(p.obj.stock)+(oldQty[key]||0)-(requested[key]||0),updated_at:new Date()});});
    const currency=String(order.obj.currency||'USD'),rate=num_(getSetting_('exchange_rate'))||15000,total=currency==='SYP'?subtotal*rate:subtotal;
    const oldNames={};oldItems.forEach(x=>oldNames[String(x.id)]=String(x.name||x.id));
    const changes=[...allIds].map(key=>{
      const product=products.find(x=>String(x.id)===key),name=product?String(product.name):(oldNames[key]||key);
      return name+': قبل '+(oldQty[key]||0)+'، بعد '+(requested[key]||0);
    });
    const message=[
      'تم تعديل الطلب رقم '+id+'، والطلب الجديد هو:',
      'المتجر: '+(getSetting_('store_name')||'متجر النخبة'),
      'الزبون: '+String(order.obj.customer_name||''),
      'الهاتف: '+phone,
      'عنوان التوصيل السابق: '+String(order.obj.address||''),
      'عنوان التوصيل بعد التعديل: '+address,
      '',
      'تفاصيل الطلب الجديد:',
      ...checked.map((item,index)=>[
        (index+1)+'. '+item.name,
        '   الكمية: '+item.qty,
        '   سعر الوحدة: '+formatOrderAmount_(item.unit_price,currency,rate),
        '   إجمالي الصنف: '+formatOrderAmount_(item.line_total,currency,rate)
      ].join('\n')),
      '',
      'ملخص التعديلات على الكميات:',
      ...changes,
      '',
      'الإجمالي السابق: '+formatOrderAmount_(num_(order.obj.total),currency,1),
      'الإجمالي الجديد: '+formatOrderAmount_(total,currency,1),
      'الحالة: جديد'
    ].join('\n');
    updateFields_('Orders',order.row,{address,items_json:JSON.stringify(checked),items_summary:checked.map(x=>x.name+' × '+x.qty).join(' | '),subtotal,total,updated_at:new Date()});
    return {ok:true,order_id:id,whatsapp:getSetting_('admin_whatsapp'),message};
  } finally {lock.releaseLock();}
}

function deleteMyOrder(token,orderId) {
  const phone=requireCustomer_(token),id=clean_(orderId,100);
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try {
    const order=find_('Orders','order_id',id);
    if(!order||!orderBelongsToPhone_(order.obj,phone))throw new Error('الطلب غير موجود في حسابك.');
    if(String(order.obj.status||'جديد')!=='جديد')throw new Error('لا يمكن حذف الطلب بعد بدء تجهيزه أو تسليمه.');
    let items=[];try{items=JSON.parse(order.obj.items_json||'[]');}catch(e){throw new Error('تعذر قراءة تفاصيل الطلب.');}
    const message=[
      'تم حذف الطلب رقم: '+id,
      'معلومات الزبون:',
      'الاسم: '+String(order.obj.customer_name||''),
      'رقم الهاتف: '+String(order.obj.customer_phone||phone),
      'عنوان التوصيل: '+String(order.obj.address||''),
      '',
      'تفاصيل الطلب المحذوف:',
      ...items.map((item,index)=>(index+1)+'. '+String(item.name||item.id)+' × '+Math.max(0,Math.floor(num_(item.qty)))),
      'الإجمالي: '+formatOrderAmount_(num_(order.obj.total),String(order.obj.currency||'USD'),1)
    ].join('\n');
    if(!bool_(getSetting_('allow_unlimited_stock')))items.forEach(item=>{
      const product=find_('Products','id',String(item.id));
      if(product)updateFields_('Products',product.row,{stock:num_(product.obj.stock)+Math.max(0,Math.floor(num_(item.qty))),updated_at:new Date()});
    });
    sheet_('Orders').deleteRow(order.row);
    return {ok:true,order_id:id,whatsapp:getSetting_('admin_whatsapp'),message};
  } finally {lock.releaseLock();}
}

/* لوحة المدير */
function adminLogin(password,emailHint) {
  ensureDb_();
  const salt=getSetting_('admin_salt');
  if (passwordHash_(String(password||''),salt)!==getSetting_('admin_password_hash')) throw new Error('كلمة المرور غير صحيحة.');
  const loginSteps=String(getSetting_('admin_login_steps')||'1')==='1'?'1':'2';
  if(loginSteps==='1'){
    const token=newToken_();
    CacheService.getScriptCache().put('admin-v2:'+token,'1',APP.sessionTtl);
    return {token,steps:'1'};
  }
  const configured=String(getSetting_('admin_email')||'').trim().toLowerCase();
  let effective='';try{effective=String(Session.getEffectiveUser().getEmail()||'').trim().toLowerCase()}catch(e){}
  const recipient=configured||effective||String(emailHint||'').trim().toLowerCase();
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(recipient))throw new Error('تعذر تحديد بريد صالح لإرسال رمز الدخول. أدخل بريدك في حقل البريد أو أعد ضبطه في إعدادات المتجر.');
  const cache=CacheService.getScriptCache(),cooldownKey='admin-otp-cooldown:'+adminOtpDigest_('email',recipient);
  if(cache.get(cooldownKey))throw new Error('أُرسل رمز حديثًا إلى هذا البريد. انتظر دقيقة قبل طلب رمز جديد.');
  const challengeId=newToken_(),code=String(parseInt(Utilities.getUuid().replace(/-/g,'').slice(0,8),16)%1000000).padStart(6,'0');
  const keys=['admin:otp:'+challengeId,'admin:otp-email:'+challengeId,'admin:otp-save-email:'+challengeId,'admin:otp-attempts:'+challengeId];
  cache.put(keys[0],adminOtpDigest_(challengeId,code),600);
  cache.put(keys[1],recipient,600);
  cache.put(keys[2],(!configured&&!effective)?'1':'0',600);
  cache.put(keys[3],'0',600);
  try {
    MailApp.sendEmail(recipient,'رمز التحقق لدخول لوحة إدارة المتجر','رمز التحقق الخاص بك هو: '+code+'\n\nصالح لمدة 10 دقائق ويُستخدم مرة واحدة. إذا لم تطلب تسجيل الدخول، فتجاهل هذه الرسالة.');
  } catch(e) {
    keys.forEach(key=>cache.remove(key));
    throw new Error('تعذر إرسال رسالة التحقق. تحقق من تفويض البريد الإلكتروني في Apps Script ثم حاول مجددًا.');
  }
  cache.put(cooldownKey,'1',60);
  return {challengeId,maskedEmail:maskAdminEmail_(recipient),expiresInSeconds:600,steps:'2'};
}

function getAdminLoginMode() {
  ensureDb_();
  return {steps:String(getSetting_('admin_login_steps')||'1')==='1'?'1':'2'};
}

function verifyAdminLoginCode(challengeId,code) {
  const id=String(challengeId||'').trim();
  if(!/^[a-f0-9]{32,80}$/i.test(id))throw new Error('طلب التحقق غير صالح. ابدأ تسجيل الدخول من جديد.');
  const cache=CacheService.getScriptCache(),key='admin:otp:'+id,attemptKey='admin:otp-attempts:'+id,expected=cache.get(key);
  if(!expected)throw new Error('انتهت صلاحية رمز التحقق. ابدأ تسجيل الدخول من جديد.');
  const attempts=Number(cache.get(attemptKey)||0);
  if(attempts>=5){cache.remove(key);throw new Error('تم تجاوز عدد المحاولات. ابدأ تسجيل الدخول من جديد.');}
  const actual=String(code||'').trim();
  if(!/^\d{6}$/.test(actual)||adminOtpDigest_(id,actual)!==expected){cache.put(attemptKey,String(attempts+1),600);throw new Error('رمز التحقق غير صحيح.');}
  const recipient=cache.get('admin:otp-email:'+id),saveEmail=cache.get('admin:otp-save-email:'+id)==='1';
  if(!recipient)throw new Error('تعذر استعادة بريد التحقق. ابدأ تسجيل الدخول من جديد.');
  ['admin:otp:'+id,'admin:otp-email:'+id,'admin:otp-save-email:'+id,attemptKey].forEach(k=>cache.remove(k));
  if(saveEmail)setSetting_('admin_email',recipient);
  const token=newToken_();
  cache.put('admin-v2:'+token,'1',APP.sessionTtl);
  return {token};
}

function adminOtpDigest_(id,value) {
  const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(id)+'|'+String(value),Utilities.Charset.UTF_8);
  return bytes.map(b=>(b<0?b+256:b).toString(16).padStart(2,'0')).join('');
}

function maskAdminEmail_(email) {
  const parts=String(email||'').split('@'),local=parts[0]||'',domain=parts[1]||'';
  return (local.length<3?local.slice(0,1):local.slice(0,2))+'***@'+domain;
}

function getAdminDashboard(token) {
  requireAdmin_(token);
  ensureDb_();
  ensureColumn_('Customers','debt');
  ensureColumn_('Customers','debt_currency');

  const customers = readObjects_('Customers').map(c => ({
    phone: c.phone,
    name: c.name,
    address: c.address,
    debt: num_(c.debt),
    debt_currency: String(c.debt_currency||'USD'),
    created_at: c.created_at
  }));

  const result = {
    products: readObjects_('Products'),
    categories: readObjects_('Categories'),
    orders: readObjects_('Orders'),
    customers: customers,
    settings: getSettings_()
  };

  return cleanForClient_(result);
}

function cleanForClient_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'yyyy-MM-dd HH:mm:ss'
    );
  }

  if (Array.isArray(value)) {
    return value.map(cleanForClient_);
  }

  if (value && typeof value === 'object') {
    const result = {};

    Object.keys(value).forEach(key => {
      result[key] = cleanForClient_(value[key]);
    });

    return result;
  }

  return value === undefined ? null : value;
}

function saveProduct(token,p) {
  requireAdmin_(token);
  const id=clean_(p.id,100)||('PR-'+Utilities.getUuid().slice(0,8).toUpperCase());
  const name=clean_(p.name,180);
  if (!name) throw new Error('اسم المنتج مطلوب.');
  const values={
    id,name,category:clean_(p.category,100),description:clean_(p.description,1500),
    price:Math.max(0,num_(p.price)),offer_price:Math.max(0,num_(p.offer_price)),
    is_offer:!!p.is_offer,stock:Math.max(0,Math.floor(num_(p.stock))),
    images:Array.isArray(p.images)?p.images.join(','):String(p.images||''),
    active:p.active!==false,updated_at:new Date()
  };
  const r=find_('Products','id',id);
  if (r) updateFields_('Products',r.row,values);
  else append_('Products',[id,values.name,values.category,values.description,values.price,values.offer_price,values.is_offer,values.stock,values.images,values.active,new Date(),new Date()]);
  return {ok:true,id};
}
function deleteProduct(token,id) {
  requireAdmin_(token);
  const r=find_('Products','id',clean_(id,100));
  if (r) sheet_('Products').deleteRow(r.row);
  return {ok:true};
}
function setOrderStatus(token,id,status,note) {
  requireAdmin_(token);
  const allowed=['جديد','قيد التجهيز','مكتمل','ملغي'];
  if (!allowed.includes(status)) throw new Error('حالة الطلب غير صالحة.');
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const r=find_('Orders','order_id',clean_(id,100));
    if (!r) throw new Error('الطلب غير موجود.');
    const unlimitedStock=bool_(getSetting_('allow_unlimited_stock'));
    const old=String(r.obj.status||'');
    if (!unlimitedStock&&status==='ملغي'&&old!=='ملغي') {
      let items=[]; try {items=JSON.parse(r.obj.items_json||'[]');} catch(e){}
      items.forEach(item=>{
        const p=find_('Products','id',item.id);
        if (p) updateFields_('Products',p.row,{stock:num_(p.obj.stock)+num_(item.qty),updated_at:new Date()});
      });
    }
    if (old==='ملغي'&&status!=='ملغي') throw new Error('لا يمكن إعادة تفعيل طلب ملغي تلقائياً؛ أنشئ طلباً جديداً لتجنب خصم مخزون غير متاح.');
    updateFields_('Orders',r.row,{status,admin_note:clean_(note,500)});
    return {ok:true};
  } finally {lock.releaseLock();}
}

function saveCategory(token,c) {
  requireAdmin_(token);
  const id=clean_(c.id,100)||('CAT-'+Utilities.getUuid().slice(0,8).toUpperCase());
  const name=clean_(c.name,120);
  if(!name) throw new Error('اسم التصنيف مطلوب.');
  const values={id,name,image:clean_(c.image,1000),active:c.active!==false,updated_at:new Date()};
  const r=find_('Categories','id',id);
  if(r) updateFields_('Categories',r.row,values);
  else append_('Categories',[id,name,values.image,values.active,new Date(),new Date()]);
  return {ok:true,id};
}
function deleteCategory(token,id) {
  requireAdmin_(token);
  const key=clean_(id,100);
  const used=readObjects_('Products').some(p=>String(p.category)===key);
  if(used) throw new Error('لا يمكن حذف تصنيف مرتبط بمنتجات. غيّر تصنيف المنتجات أولاً.');
  const r=find_('Categories','id',key);
  if(r) sheet_('Categories').deleteRow(r.row);
  return {ok:true};
}
function saveCustomerByAdmin(token,c) {
  requireAdmin_(token);
  ensureDb_();
  ensureColumn_('Customers','debt');
  ensureColumn_('Customers','debt_currency');
  const phone=clean_(c.phone,25), name=clean_(c.name,100), address=clean_(c.address,350);
  if(!/^0\d{9}$/.test(phone)) throw new Error('رقم الهاتف يجب أن يتكون من 10 أرقام بالضبط ويبدأ بالرقم 0.');
  if(name.length<2) throw new Error('اسم الزبون مطلوب.');
  const r=find_('Customers','phone',phone);
  if(r) {
    const fields={name,address,updated_at:new Date()};
    if(c.debt!==undefined)fields.debt=Math.max(0,num_(c.debt));
    if(c.debt_currency!==undefined)fields.debt_currency=c.debt_currency==='SYP'?'SYP':'USD';
    if(c.password) {
      if(String(c.password).length<8) throw new Error('كلمة المرور يجب ألا تقل عن 8 أحرف.');
      const salt=Utilities.getUuid(); fields.salt=salt; fields.password_hash=passwordHash_(String(c.password),salt);
    }
    updateFields_('Customers',r.row,fields);
  } else {
    if(String(c.password||'').length<8) throw new Error('كلمة مرور الزبون مطلوبة (8 أحرف على الأقل).');
    const salt=Utilities.getUuid();
    appendObject_('Customers',{phone,name,password_hash:passwordHash_(String(c.password),salt),salt,address,favorites:'',created_at:new Date(),updated_at:new Date(),debt:Math.max(0,num_(c.debt)),debt_currency:c.debt_currency==='SYP'?'SYP':'USD'});
  }
  return {ok:true};
}
function deleteCustomer(token,phone) {
  requireAdmin_(token);
  const r=find_('Customers','phone',clean_(phone,25));
  if(r) sheet_('Customers').deleteRow(r.row);
  return {ok:true};
}
function saveOrderByAdmin(token,o) {
  requireAdmin_(token);
  const id=clean_(o.order_id,100)||('EL-ADM-'+Utilities.getUuid().slice(0,8).toUpperCase());
  const phone=clean_(o.customer_phone,25), name=clean_(o.customer_name,100);
  const address=clean_(o.address,350), total=num_(o.total);
  const status=clean_(o.status,40)||'جديد';
  if(!name||!phone||!address) throw new Error('اسم الزبون والهاتف والعنوان مطلوبة.');
  if(!/^0\d{9}$/.test(phone)) throw new Error('رقم الهاتف يجب أن يتكون من 10 أرقام بالضبط ويبدأ بالرقم 0.');
  if(!['جديد','قيد التجهيز','مكتمل','ملغي'].includes(status)) throw new Error('حالة الطلب غير صالحة.');
  const fields={order_id:id,customer_phone:phone,customer_name:name,address,total,currency:o.currency==='SYP'?'SYP':'USD',status,admin_note:clean_(o.admin_note,500)};
  const r=find_('Orders','order_id',id);
  if(r) {
    const oldStatus=String(r.obj.status||'');
    if(oldStatus==='ملغي' && status!=='ملغي') throw new Error('لا يمكن إعادة تفعيل طلب ملغي تلقائياً؛ أنشئ طلباً جديداً.');
    if(!bool_(getSetting_('allow_unlimited_stock'))&&status==='ملغي' && oldStatus!=='ملغي') {
      let items=[]; try { items=JSON.parse(r.obj.items_json||'[]'); } catch(e) {}
      items.forEach(item=>{
        const product=find_('Products','id',item.id);
        if(product) updateFields_('Products',product.row,{stock:num_(product.obj.stock)+num_(item.qty),updated_at:new Date()});
      });
    }
    updateFields_('Orders',r.row,fields);
  } else {
    append_('Orders',[id,new Date(),phone,name,address,'[]','طلب مضاف من لوحة الإدارة',total,total,fields.currency,status,fields.admin_note]);
  }
  return {ok:true,id};
}
function deleteOrder(token,id) {
  requireAdmin_(token);
  const r=find_('Orders','order_id',clean_(id,100));
  if(r) sheet_('Orders').deleteRow(r.row);
  return {ok:true};
}

function saveStoreSettings(token,s) {
  requireAdmin_(token);
  const currentSteps=String(getSetting_('admin_login_steps')||'1');
  const loginSteps=s.admin_login_steps===undefined?currentSteps:String(s.admin_login_steps);
  if(!['1','2'].includes(loginSteps))throw new Error('اختر طريقة دخول صحيحة.');
  if(s.admin_login_steps!==undefined)s.admin_login_steps=loginSteps;
  if(s.admin_email!==undefined){s.admin_email=String(s.admin_email||'').trim().toLowerCase();if(s.admin_email&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s.admin_email))throw new Error('أدخل بريدًا إلكترونيًا صالحًا.');}
  const emailForTwoStep=String(s.admin_email!==undefined?s.admin_email:getSetting_('admin_email')||'').trim().toLowerCase();
  if(loginSteps==='2'&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(emailForTwoStep))throw new Error('للدخول بخطوتين أدخل بريدًا إلكترونيًا صالحًا في الإعدادات.');
  if (s.new_admin_password && String(s.new_admin_password).length<10) throw new Error('كلمة مرور المدير يجب ألا تقل عن 10 أحرف.');
  ['store_name','store_logo','hero_banner','admin_whatsapp','admin_email','admin_login_steps','exchange_rate','store_description','currency_default','allow_unlimited_stock'].forEach(k=>{
    if (s[k]!==undefined) setSetting_(k,String(s[k]));
  });
  if (s.new_admin_password) {
    const salt=Utilities.getUuid();
    setSetting_('admin_salt',salt);
    setSetting_('admin_password_hash',passwordHash_(String(s.new_admin_password),salt));
  }
  return {ok:true};
}
function adminResetCustomerPassword(token,phone,newPassword) {
  requireAdmin_(token);
  if (String(newPassword||'').length<8) throw new Error('كلمة المرور يجب ألا تقل عن 8 أحرف.');
  const r=find_('Customers','phone',clean_(phone,25));
  if (!r) throw new Error('الزبون غير موجود.');
  const salt=Utilities.getUuid();
  updateFields_('Customers',r.row,{salt,password_hash:passwordHash_(String(newPassword),salt),updated_at:new Date()});
  return {ok:true};
}
function uploadProductImage(token,dataUrl,mime,name) {
  requireAdmin_(token);
  if (!/^image\/(jpeg|png|webp)$/.test(mime)) throw new Error('يسمح بصور JPG وPNG وWEBP فقط.');
  const base64=String(dataUrl||'').split(',').pop();
  const bytes=Utilities.base64Decode(base64);
  if (bytes.length>5*1024*1024) throw new Error('حجم الصورة أكبر من 5 ميغابايت.');
  const folder=DriveApp.getFolderById(getSetting_('image_folder_id'));
  const file=folder.createFile(Utilities.newBlob(bytes,mime,clean_(name,100)||'product-image'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
  return {url:'https://drive.google.com/uc?export=view&id='+file.getId()};
}

/* أدوات داخلية */
function getDB_(){return SpreadsheetApp.openById(DB_ID);}
function ensureDb_(){const ss=getDB_();if(!ss.getSheetByName('Products'))initDatabase();}
function sheet_(name){const s=getDB_().getSheetByName(name);if(!s)throw new Error('قاعدة البيانات غير مهيأة. شغّل initDatabase.');return s;}
function ensureColumn_(name,column){const s=sheet_(name),last=Math.max(s.getLastColumn(),1),headers=s.getRange(1,1,1,last).getValues()[0].map(String);if(!headers.includes(column))s.getRange(1,last+1).setValue(column);}
function readObjects_(name){const s=sheet_(name),v=s.getDataRange().getValues();if(v.length<2)return [];const h=v[0].map(String);return v.slice(1).filter(r=>r.some(x=>x!==''&&x!==null)).map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i]);return o;});}
function find_(name,key,value){const s=sheet_(name),v=s.getDataRange().getValues();if(!v.length)return null;const i=v[0].indexOf(key);if(i<0)return null;for(let n=1;n<v.length;n++)if(String(v[n][i])===String(value))return {row:n+1,obj:Object.fromEntries(v[0].map((k,j)=>[k,v[n][j]]))};return null;}
function append_(name,row){sheet_(name).appendRow(row);}
function appendObject_(name,obj){const s=sheet_(name),headers=s.getRange(1,1,1,s.getLastColumn()).getValues()[0].map(String);s.appendRow(headers.map(key=>Object.prototype.hasOwnProperty.call(obj,key)?obj[key]:''));}
function normalizeRequestId_(value){const id=clean_(value,120);if(!/^[A-Za-z0-9_-]{8,120}$/.test(id))throw new Error('تعذر التحقق من الطلب؛ أعد المحاولة.');return id;}
function hasRequestId_(stored,value){return String(stored||'').split(',').map(x=>x.trim()).includes(String(value||''));}
function updateFields_(name,row,fields){const s=sheet_(name),h=s.getRange(1,1,1,s.getLastColumn()).getValues()[0];Object.keys(fields).forEach(k=>{const i=h.indexOf(k);if(i>=0)s.getRange(row,i+1).setValue(fields[k]);});}
function getSettings_(){const out={};readObjects_('Settings').forEach(r=>out[String(r.key)]=String(r.value));return out;}
function getSetting_(k){const r=find_('Settings','key',k);return r?String(r.obj.value):'';}
function setSetting_(k,v){const r=find_('Settings','key',k);if(r)sheet_('Settings').getRange(r.row,2).setValue(v);else append_('Settings',[k,v]);}
function passwordHash_(password,salt){let bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(salt)+'|'+String(password),Utilities.Charset.UTF_8);for(let i=1;i<APP.passwordRounds;i++)bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,bytes.concat(Utilities.newBlob(String(salt)+i).getBytes()));return bytes.map(b=>(b<0?b+256:b).toString(16).padStart(2,'0')).join('');}
function newToken_(){return Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');}
function requireCustomer_(t){const p=CacheService.getScriptCache().get('customer:'+String(t||''));if(!p)throw new Error('انتهت الجلسة؛ سجل الدخول مجدداً.');return p;}
function requireAdmin_(t){if(CacheService.getScriptCache().get('admin-v2:'+String(t||''))!=='1')throw new Error('انتهت جلسة المدير؛ سجل الدخول مجدداً.');}
function publicCustomer_(c){return {phone:String(c.phone),name:String(c.name),address:String(c.address||''),favorites:split_(c.favorites)};}
function clean_(v,n){return String(v==null?'':v).trim().replace(/[<>]/g,'').slice(0,n);}
function num_(v){const n=Number(v);return Number.isFinite(n)?n:0;}
function bool_(v){return v===true||String(v).toLowerCase()==='true'||String(v)==='1';}

function split_(v) {
  if (!v) return [];

  if (Array.isArray(v)) {
    return v.map(x => String(x).trim()).filter(Boolean);
  }

  const text = String(v).trim();
  if (!text) return [];

  // دعم الصور المحفوظة بصيغة JSON
  if (text.startsWith('[')) {
    try {
      const parsed = JSON.parse(text);
      if (Array.isArray(parsed)) {
        return parsed.map(x => String(x).trim()).filter(Boolean);
      }
    } catch (e) {}
  }

  // دعم الروابط المفصولة بفواصل أو أسطر
  return text.split(/[\n\r,]+/)
    .map(x => x.trim())
    .filter(Boolean);
}

function folderExists_(id){try{DriveApp.getFolderById(id).getName();return true;}catch(e){return false;}}

function uploadAdminImage(token,dataUrl,mime,name) {
  return uploadProductImage(token,dataUrl,mime,name);
}
function testDatabaseConnection() {
  const db = SpreadsheetApp.openById(DB_ID);

  Logger.log("اسم قاعدة البيانات: " + db.getName());

  db.getSheets().forEach(sheet => {
    Logger.log("اسم الورقة: " + sheet.getName());
  });
}
function inspectDatabase() {
  const db = SpreadsheetApp.openById(DB_ID);

  db.getSheets().forEach(sheet => {
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    Logger.log("===== " + sheet.getName() + " =====");
    Logger.log(headers.join(" | "));
  });
}
function testAdminDataRead() {
  const ss = SpreadsheetApp.openById(DB_ID);

  const products = readObjects_('Products');
  const categories = readObjects_('Categories');

  Logger.log('اسم قاعدة البيانات: ' + ss.getName());

  Logger.log('عدد المنتجات المقروءة: ' + products.length);
  Logger.log('عدد التصنيفات المقروءة: ' + categories.length);

  Logger.log('أسماء المنتجات: ' +
    products.map(p => p.name).join(' | '));

  Logger.log('أسماء التصنيفات: ' +
    categories.map(c => c.name).join(' | '));

  Logger.log('أعمدة المنتجات: ' +
    Object.keys(products[0] || {}).join(' | '));

  Logger.log('أعمدة التصنيفات: ' +
    Object.keys(categories[0] || {}).join(' | '));
}
function testDashboardData(token) {
  requireAdmin_(token);
  const result = {
    products: readObjects_('Products'),
    categories: readObjects_('Categories'),
    orders: readObjects_('Orders'),
    customers: readObjects_('Customers'),
    settings: getSettings_()
  };

  Logger.log(JSON.stringify({
    productsCount: result.products.length,
    categoriesCount: result.categories.length,
    productNames: result.products.map(p => p.name),
    categoryNames: result.categories.map(c => c.name)
  }));

  return result;
}
function testDashboardFunction() {
  const products = readObjects_('Products');
  const categories = readObjects_('Categories');

  const result = {
    productsCount: products.length,
    categoriesCount: categories.length,
    productNames: products.map(p => p.name),
    categoryNames: categories.map(c => c.name),
    dashboardFunctionExists: typeof getAdminDashboard === 'function'
  };

  Logger.log(JSON.stringify(result));
  return result;
}
function debugAdminDashboard() {
  const products = readObjects_('Products');
  const categories = readObjects_('Categories');

  Logger.log(JSON.stringify({
    success: true,
    productsCount: products.length,
    categoriesCount: categories.length,
    products: products.map(p => p.name),
    categories: categories.map(c => c.name)
  }));
}
function diagnoseAdminDashboard(token) {
  try {
    requireAdmin_(token);

    const products = readObjects_('Products');
    const categories = readObjects_('Categories');

    return {
      ok: true,
      productsCount: products.length,
      categoriesCount: categories.length,
      productNames: products.map(p => p.name),
      categoryNames: categories.map(c => c.name)
    };

  } catch (e) {
    return {
      ok: false,
      error: String(e.message || e)
    };
  }
}

function diagnoseOriginalDashboard(token) {
  try {
    const result = getAdminDashboard(token);

    return {
      success: true,
      isNull: result === null,
      isUndefined: result === undefined,
      keys: result ? Object.keys(result) : [],
      productsCount: result?.products?.length ?? -1,
      categoriesCount: result?.categories?.length ?? -1
    };

  } catch (e) {
    return {
      success: false,
      error: String(e.message || e)
    };
  }
}
function testStoreImages() {
  const products = readObjects_('Products');
  const categories = readObjects_('Categories');

  Logger.log(JSON.stringify({
    productImageRaw: products[0]?.images || '',
    productImagesParsed: split_(products[0]?.images),
    categoryImageRaw: categories[0]?.image || ''
  }));
}
