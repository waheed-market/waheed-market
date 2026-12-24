// وحيد ماركت - Backend API (Google Apps Script)
// Database: Google Sheet "وحيد ماركت - قاعدة البيانات"
// Client calls: POST JSON with Content-Type: text/plain (simple request, no preflight)
// Body: {action, token, ...params}  ->  {ok:true, ...} or {ok:false, error:"..."}
// Version 10 (2026-12-24): سواقين الدليفري — تبويب Drivers + أعمدة driver_id/driver_name/driver_phone/out_at
// في نهاية Orders، حالة out_for_delivery، أكشنات getDrivers/addDriver/updateDriver/deleteDriver/
// setDriverActive/assignDriver (للمالك بس)، وأكشن عام آمن getMyOrderStatus (رقم الطلب + تليفون العميل؛
// اسم/رقم السواق يظهر فقط أثناء out_for_delivery). v9 كان loyalty_free في placeOrder.

var SPREADSHEET_ID = '1C18HwwZRLJeYhsIznHmz76ChhhpodXfjtVYO1-idjnI';

function ss_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }
function sheet_(name) { return ss_().getSheetByName(name); }

function rows_(name) {
  var sh = sheet_(name);
  if (!sh) return [];
  var vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
  var headers = vals[0];
  var out = [];
  for (var i = 1; i < vals.length; i++) {
    var r = {};
    for (var j = 0; j < headers.length; j++) r[headers[j]] = vals[i][j];
    r._row = i + 1;
    out.push(r);
  }
  return out;
}

function sha256_(s) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8);
  var hex = '';
  for (var i = 0; i < bytes.length; i++) {
    var v = bytes[i] & 0xFF;
    hex += ('0' + v.toString(16)).slice(-2);
  }
  return hex;
}

function tokenFor_(username, hash) { return sha256_(username + ':' + hash); }

function findAdmin_(username) {
  var admins = rows_('Admins');
  for (var i = 0; i < admins.length; i++) {
    if (String(admins[i].username) === String(username)) return admins[i];
  }
  return null;
}

function auth_(token) {
  if (!token) return null;
  var admins = rows_('Admins');
  for (var i = 0; i < admins.length; i++) {
    var a = admins[i];
    if (String(a.is_active).toUpperCase() !== 'TRUE') continue;
    if (!a.password_hash) continue;
    if (tokenFor_(a.username, a.password_hash) === token) {
      return { username: String(a.username), role: String(a.role), row: a._row };
    }
  }
  return null;
}

function num_(v, d) { var n = Number(v); return isNaN(n) ? (d === undefined ? 0 : d) : n; }
function bool_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
function now_() { return new Date().toISOString(); }

// ---- OneSignal push: إشعار طلب جديد لصاحب المحل (2026-11-29) ----
// الإعدادات في Script Properties (مش في الكود): ONESIGNAL_APP_ID + ONESIGNAL_REST_API_KEY.
// بيتبعت للمشتركين اللي عليهم تاج role=owner بس (صاحب المحل بيتعمله التاج من التطبيق لما يدخل المدير).
// أي فشل هنا مبيأثرش على تسجيل الطلب أبداً — الدالة مبتطلعش خطأ لبرّه.
function logPush_(orderId, code, recips, note) {
  try {
    var ss = ss_();
    var sh = ss.getSheetByName('PushLog');
    if (!sh) {
      sh = ss.insertSheet('PushLog');
      sh.appendRow(['time', 'order_id', 'http_code', 'recipients', 'note']);
    }
    sh.appendRow([new Date(), orderId, code, recips, String(note || '').slice(0, 500)]);
  } catch (e) {}
}

function notifyOwnerNewOrder_(orderId, total, itemCount, customerName, phone) {
  try {
    var props = PropertiesService.getScriptProperties();
    var appId = props.getProperty('ONESIGNAL_APP_ID') || '';
    var apiKey = props.getProperty('ONESIGNAL_REST_API_KEY') || '';
    if (!appId || !apiKey) { logPush_(orderId, 'NO_KEY', '', 'missing ONESIGNAL_APP_ID or ONESIGNAL_REST_API_KEY'); return; }
    var msg = 'طلب جديد #' + orderId + ' — ' + itemCount + ' صنف، الإجمالي ' + total + ' جنيه'
      + (customerName ? ' — ' + customerName : '') + (phone ? ' (' + phone + ')' : '');
    var payload = {
      app_id: appId,
      headings: { en: 'وحيد ماركت — طلب جديد 🛒', ar: 'وحيد ماركت — طلب جديد 🛒' },
      contents: { en: msg, ar: msg },
      filters: [{ field: 'tag', key: 'role', relation: '=', value: 'owner' }],
      url: 'https://waheed-market.vercel.app/'
    };
    var resp = UrlFetchApp.fetch('https://api.onesignal.com/notifications', {
      method: 'post', contentType: 'application/json',
      headers: { Authorization: 'Basic ' + apiKey },
      payload: JSON.stringify(payload), muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    var body = resp.getContentText();
    var recips = '';
    try {
      var r = JSON.parse(body);
      recips = (r && r.recipients != null ? r.recipients : '');
      if (r && r.errors) Logger.log('OneSignal push errors for order #' + orderId + ': ' + JSON.stringify(r.errors));
    } catch (e2) {}
    logPush_(orderId, code, recips, body);
  } catch (e) { Logger.log('notifyOwnerNewOrder_ failed: ' + e); try { logPush_(orderId, 'EXC', '', String(e)); } catch (e3) {} }
}

function productView_(p) {
  return {
    id: num_(p.id), name: String(p.name || ''), category: String(p.category || ''),
    subcategory: String(p.subcategory || ''),
    price: num_(p.price), old_price: (p.old_price === '' || p.old_price == null) ? null : num_(p.old_price),
    unit: String(p.unit || ''), emoji: String(p.emoji || '🛒'),
    available: bool_(p.available), image_url: p.image_url ? String(p.image_url) : null
  };
}
function categoryView_(c) {
  return { id: num_(c.id), name: String(c.name || ''), emoji: String(c.emoji || '🛒'), image_url: c.image_url ? String(c.image_url) : null };
}
function settingsMap_() {
  var m = {};
  rows_('Settings').forEach(function (r) { m[String(r.key)] = r.value; });
  return {
    store_name: m.store_name || 'وحيد ماركت',
    whatsapp: String(m.whatsapp || ''),
    delivery_fee: num_(m.delivery_fee, 30),
    free_delivery_threshold: num_(m.free_delivery_threshold, 1000),
    vodafone_cash_number: String(m.vodafone_cash_number || ''),
    instapay_number: String(m.instapay_number || '')
  };
}
function getCatalog_() {
  var cats = rows_('Categories').map(categoryView_);
  var prods = rows_('Products').map(productView_);
  cats.forEach(function (c) { c.product_count = prods.filter(function (p) { return p.category === c.name; }).length; });
  return { categories: cats, products: prods, settings: settingsMap_() };
}
function nextId_(name) {
  var max = 0;
  rows_(name).forEach(function (r) { max = Math.max(max, num_(r.id)); });
  return max + 1;
}
function lock_() { var l = LockService.getScriptLock(); l.tryLock(15000); return l; }

// ---------- سواقين الدليفري (2026-12-24) ----------
// تبويب Drivers: id,name,phone,is_active,created_at — أي عدد، المالك بس يديرهم.
// الطلب بيحتفظ بنسخة من اسم/رقم السواق (snapshot) عشان التسوية تفضل صح حتى لو السواق اتعدل/اتحذف بعدين.
function ensureDriversSheet_() {
  var sh = sheet_('Drivers');
  if (!sh) {
    sh = ss_().insertSheet('Drivers');
    sh.appendRow(['id', 'name', 'phone', 'is_active', 'created_at']);
  }
  return sh;
}
function ensureOrderDriverCols_() {
  var sh = sheet_('Orders');
  var head = sh.getRange(1, 13, 1, 4).getValues()[0];
  var want = ['driver_id', 'driver_name', 'driver_phone', 'out_at'];
  var missing = false;
  for (var i = 0; i < 4; i++) if (String(head[i] || '') !== want[i]) missing = true;
  if (missing) sh.getRange(1, 13, 1, 4).setValues([want]);
  return sh;
}
// تطبيع رقم مصري: 01xxxxxxxxx (الشيت ممكن يخزن الرقم من غير الصفر الأول)
function normPhone_(v) {
  var d = String(v == null ? '' : v).replace(/[^0-9]/g, '');
  if (d.length === 12 && d.indexOf('20') === 0) d = d.slice(2);
  if (d.length === 10 && d.charAt(0) === '1') d = '0' + d;
  return d;
}
function validDriverPhone_(v) { return /^01[0-9]{9}$/.test(normPhone_(v)); }
function driverView_(d) {
  return { id: num_(d.id), name: String(d.name || ''), phone: normPhone_(d.phone), is_active: bool_(d.is_active), created_at: d.created_at || '' };
}

// ---------- catalog mutations (applied directly, owner only) ----------
function applyAddProduct_(d) {
  var id = nextId_('Products');
  sheet_('Products').appendRow([id, d.name, d.category, num_(d.price), d.old_price == null ? '' : num_(d.old_price), d.unit || '', d.emoji || '🛒', d.available === false ? false : true, d.image_url || '', d.subcategory || '']);
  return id;
}
function findRowById_(name, id) {
  var list = rows_(name);
  for (var i = 0; i < list.length; i++) if (num_(list[i].id) === num_(id)) return list[i];
  return null;
}
function applyUpdateProduct_(d) {
  var r = findRowById_('Products', d.id);
  if (!r) throw new Error('المنتج مش موجود');
  /* لو التعديل جاي من نسخة قديمة من التطبيق من غير subcategory، نحافظ على القيمة المخزنة بدل ما نمسحها */
  var sub = (d.subcategory === undefined || d.subcategory === null) ? String(r.subcategory || '') : String(d.subcategory);
  sheet_('Products').getRange(r._row, 1, 1, 10).setValues([[num_(d.id), d.name, d.category, num_(d.price), d.old_price == null ? '' : num_(d.old_price), d.unit || '', d.emoji || '🛒', d.available === false ? false : true, d.image_url || '', sub]]);
  return num_(d.id);
}
function applyDeleteProduct_(id) {
  var r = findRowById_('Products', id);
  if (!r) throw new Error('المنتج مش موجود');
  sheet_('Products').deleteRow(r._row);
  return true;
}
function applyAddCategory_(d) {
  var id = nextId_('Categories');
  sheet_('Categories').appendRow([id, d.name, d.emoji || '🛒', d.image_url || '']);
  return id;
}
function applyUpdateCategory_(d) {
  var r = findRowById_('Categories', d.id);
  if (!r) throw new Error('القسم مش موجود');
  var oldName = String(r.name);
  sheet_('Categories').getRange(r._row, 1, 1, 4).setValues([[num_(d.id), d.name, d.emoji || '🛒', d.image_url || '']]);
  if (d.name !== oldName) {
    rows_('Products').forEach(function (p) {
      if (String(p.category) === oldName) sheet_('Products').getRange(p._row, 3).setValue(d.name);
    });
  }
  return num_(d.id);
}
function applyDeleteCategory_(id) {
  var r = findRowById_('Categories', id);
  if (!r) throw new Error('القسم مش موجود');
  var used = rows_('Products').some(function (p) { return String(p.category) === String(r.name); });
  if (used) throw new Error('القسم ده لسه فيه منتجات، احذف منتجاته الأول');
  sheet_('Categories').deleteRow(r._row);
  return true;
}
function applyChange_(kind, data) {
  if (kind === 'add_product') return applyAddProduct_(data);
  if (kind === 'update_product') return applyUpdateProduct_(data);
  if (kind === 'delete_product') return applyDeleteProduct_(data.id);
  if (kind === 'add_category') return applyAddCategory_(data);
  if (kind === 'update_category') return applyUpdateCategory_(data);
  if (kind === 'delete_category') return applyDeleteCategory_(data.id);
  throw new Error('نوع تعديل مش معروف: ' + kind);
}

function pendingSummary_(kind, data) {
  var map = {
    add_product: 'إضافة منتج', update_product: 'تعديل منتج', delete_product: 'حذف منتج',
    add_category: 'إضافة قسم', update_category: 'تعديل قسم', delete_category: 'حذف قسم'
  };
  var name = data.name || data.category || ('#' + (data.id || ''));
  var extra = '';
  if (data.price != null) extra += ' • السعر: ' + data.price + ' جنيه';
  if (data.category) extra += ' • القسم: ' + data.category;
  if (data.subcategory) extra += ' • قسم فرعي: ' + data.subcategory;
  if (data.available === false) extra += ' • غير متوفر';
  if (data.available === true) extra += ' • متوفر';
  return (map[kind] || kind) + ': ' + name + extra;
}

// ---------- HTTP ----------
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function doGet(e) {
  try {
    return json_({ ok: true, action: 'getCatalog', data: getCatalog_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}
function doPost(e) {
  var lock = null;
  try {
    var body = {};
    try { body = JSON.parse(e.postData.contents); } catch (err2) { body = e.parameter || {}; }
    var action = body.action;
    if (!action) return json_({ ok: false, error: 'مفيش action' });

    // ---- public: login / setup / catalog / order ----
    if (action === 'login') {
      var admin = findAdmin_(body.username);
      if (!admin) return json_({ ok: false, error: 'اسم الدخول أو كلمة السر غلط' });
      if (String(admin.is_active).toUpperCase() !== 'TRUE') return json_({ ok: false, error: 'الحساب ده موقوف، كلّم صاحب المحل' });
      if (!admin.password_hash) return json_({ ok: false, error: 'SETUP_REQUIRED' });
      if (sha256_(String(body.password || '')) !== String(admin.password_hash)) return json_({ ok: false, error: 'اسم الدخول أو كلمة السر غلط' });
      return json_({ ok: true, token: tokenFor_(admin.username, admin.password_hash), role: String(admin.role), username: String(admin.username) });
    }
    if (action === 'setupOwnerPassword') {
      var adm = findAdmin_(body.username);
      if (!adm || String(adm.role) !== 'owner') return json_({ ok: false, error: 'مش مسموح' });
      if (adm.password_hash) return json_({ ok: false, error: 'كلمة السر متسجلة أصلاً' });
      if (!body.password || String(body.password).length < 4) return json_({ ok: false, error: 'كلمة السر لازم تبقى 4 حروف على الأقل' });
      lock = lock_();
      sheet_('Admins').getRange(adm._row, 2).setValue(sha256_(String(body.password)));
      return json_({ ok: true, token: tokenFor_(adm.username, sha256_(String(body.password))), role: 'owner', username: String(adm.username) });
    }
    if (action === 'getCatalog') {
      return json_({ ok: true, data: getCatalog_() });
    }
    if (action === 'placeOrder') {
      var settings = settingsMap_();
      var catalog = rows_('Products');
      var byId = {};
      catalog.forEach(function (p) { byId[num_(p.id)] = p; });
      if (!body.customer_name || !body.phone || !body.address) return json_({ ok: false, error: 'الاسم والتليفون والعنوان مطلوبين' });
      var items = body.items || [];
      if (!items.length) return json_({ ok: false, error: 'السلة فاضية' });
      var subtotal = 0, cleanItems = [];
      for (var i = 0; i < items.length; i++) {
        var p = byId[num_(items[i].id)];
        if (!p) return json_({ ok: false, error: 'منتج مش موجود' });
        var qty = Math.max(1, Math.floor(num_(items[i].qty, 1)));
        subtotal += num_(p.price) * qty;
        cleanItems.push({ id: num_(p.id), name: String(p.name), price: num_(p.price), qty: qty, preorder: !bool_(p.available) });
      }
      var delivery = (subtotal >= settings.free_delivery_threshold || body.loyalty_free) ? 0 : settings.delivery_fee; // loyalty_free: مكافأة عميل متكرر من التطبيق (2026-12-18)
      var total = subtotal + delivery;
      var source = (body.source === 'whatsapp') ? 'whatsapp' : 'app';
      var clientKey = String(body.client_order_id || '');
      lock = lock_();
      // منع التكرار: نفس مفتاح العميل لا يسجّل طلبين (إعادة إرسال / ضغطة مزدوجة)
      if (clientKey) {
        var dup = rows_('Orders').filter(function (o) { return String(o.client_order_id || '') === clientKey; })[0];
        if (dup) {
          var dupSub = 0;
          try { JSON.parse(dup.items || '[]').forEach(function (it) { dupSub += num_(it.price) * num_(it.qty, 1); }); } catch (e2) {}
          return json_({ ok: true, order_id: num_(dup.id), total: num_(dup.total), delivery: num_(dup.total) - dupSub, duplicate: true });
        }
      }
      var orderId = nextId_('Orders');
      ensureOrderDriverCols_();
      sheet_('Orders').appendRow([orderId, body.customer_name, String(body.phone), body.address, body.notes || '', body.payment_method || 'cash', JSON.stringify(cleanItems), total, 'new', now_(), source, clientKey, '', '', '', '']);
      notifyOwnerNewOrder_(orderId, total, cleanItems.length, body.customer_name, String(body.phone));
      return json_({ ok: true, order_id: orderId, total: total, delivery: delivery });
    }
    // ---- public: اقتراحات وشكاوى (ترقيم مسلسل من السيرفر، زي أرقام الطلبات) ----
    if (action === 'submitFeedback') {
      var kindRaw = String(body.kind || '').trim();
      var kind = (kindRaw === 'suggestion' || kindRaw === 'اقتراح') ? 'اقتراح'
        : (kindRaw === 'complaint' || kindRaw === 'شكوى') ? 'شكوى' : '';
      if (!kind) return json_({ ok: false, error: 'نوع الرسالة مش صحيح' });
      var fbMsg = String(body.message || '').trim();
      if (!fbMsg) return json_({ ok: false, error: 'اكتب الرسالة الأول' });
      if (fbMsg.length > 2000) fbMsg = fbMsg.slice(0, 2000);
      var fbCats = ['التطبيق', 'التوصيل', 'صنف ناقص في طلب', 'أخرى'];
      var fbCat = String(body.category || '').trim();
      if (kind === 'شكوى' && fbCats.indexOf(fbCat) === -1) return json_({ ok: false, error: 'اختار نوع الشكوى' });
      if (kind === 'اقتراح' && fbCat && fbCats.indexOf(fbCat) === -1) return json_({ ok: false, error: 'نوع الشكوى مش صحيح' });
      var fbOrder = String(body.order_id || '').trim();
      if (fbOrder && !/^\d+$/.test(fbOrder)) return json_({ ok: false, error: 'رقم الطلب لازم يكون أرقام بس' });
      if (kind === 'شكوى' && fbCat === 'صنف ناقص في طلب' && !fbOrder) return json_({ ok: false, error: 'اكتب رقم الطلب' });
      lock = lock_();
      var fsh = sheet_('Feedback');
      if (!fsh) {
        fsh = ss_().insertSheet('Feedback');
        fsh.appendRow(['id', 'kind', 'category', 'order_id', 'name', 'phone', 'message', 'created_at', 'status']);
      }
      var fid = nextId_('Feedback');
      fsh.appendRow([fid, kind, fbCat, fbOrder ? num_(fbOrder) : '', String(body.name || '').trim().slice(0, 100), String(body.phone || '').trim().slice(0, 30), fbMsg, now_(), 'new']);
      return json_({ ok: true, feedback_id: fid });
    }

    // ---- public: حالة طلب العميل (بطاقة آخر طلب) ----
    // تحقق برقم الطلب + رقم تليفون العميل معًا. يرجع الحالة فقط، واسم/رقم السواق
    // فقط لو الطلب خرج للتوصيل فعلاً — لا عنوان ولا أصناف ولا مبلغ. رقم غلط = رفض عام
    // من غير ما نكشف الطلب موجود ولا لأ.
    if (action === 'getMyOrderStatus') {
      var myId = String(body.order_id == null ? '' : body.order_id).trim();
      var myPhone = normPhone_(body.phone);
      if (!/^\d+$/.test(myId) || !/^01[0-9]{9}$/.test(myPhone)) {
        return json_({ ok: false, error: 'رقم الطلب أو التليفون مش صح' });
      }
      var myOrd = findRowById_('Orders', num_(myId));
      if (!myOrd || normPhone_(myOrd.phone) !== myPhone) {
        return json_({ ok: false, error: 'رقم الطلب أو التليفون مش صح' });
      }
      var myStatus = String(myOrd.status || 'new');
      var myData = { order_id: num_(myOrd.id), status: myStatus, driver_name: null, driver_phone: null };
      if (myStatus === 'out_for_delivery' && myOrd.driver_name) {
        myData.driver_name = String(myOrd.driver_name);
        myData.driver_phone = normPhone_(myOrd.driver_phone);
      }
      return json_({ ok: true, data: myData });
    }

    // ---- authed actions ----
    var me = auth_(body.token);
    if (!me) return json_({ ok: false, error: 'انتهت الجلسة، ادخل تاني' });
    var isOwner = me.role === 'owner';

    if (action === 'getOrders') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var orders = rows_('Orders').map(function (o) {
        return { id: num_(o.id), customer_name: o.customer_name, phone: o.phone, address: o.address, notes: o.notes, payment_method: o.payment_method, source: o.source || 'app', items: o.items, total: num_(o.total), status: o.status, created_at: o.created_at,
          driver_id: (o.driver_id === '' || o.driver_id == null) ? null : num_(o.driver_id),
          driver_name: o.driver_name ? String(o.driver_name) : '', driver_phone: o.driver_phone ? normPhone_(o.driver_phone) : '',
          out_at: o.out_at || '' };
      }).reverse();
      return json_({ ok: true, data: orders });
    }
    if (action === 'setOrderStatus') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var ord = findRowById_('Orders', body.id);
      if (!ord) return json_({ ok: false, error: 'الطلب مش موجود' });
      var allowedSt = ['new', 'preparing', 'out_for_delivery', 'delivered', 'cancelled'];
      if (allowedSt.indexOf(String(body.status)) === -1) return json_({ ok: false, error: 'حالة طلب مش صح' });
      if (body.status === 'out_for_delivery' && !ord.driver_name) {
        return json_({ ok: false, error: 'عيّن سواق للطلب الأول قبل ما يخرج للتوصيل' });
      }
      lock = lock_();
      ensureOrderDriverCols_();
      sheet_('Orders').getRange(ord._row, 9).setValue(body.status);
      if (body.status === 'out_for_delivery') sheet_('Orders').getRange(ord._row, 16).setValue(now_());
      return json_({ ok: true });
    }
    // ---- سواقين الدليفري: المالك بس، الأدمن المساعد لا يشوفهم ولا الطلبات ----
    if (action === 'getDrivers') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      ensureDriversSheet_();
      return json_({ ok: true, data: rows_('Drivers').map(driverView_) });
    }
    if (action === 'addDriver' || action === 'updateDriver') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var drvName = String(body.name || '').trim().slice(0, 80);
      var drvPhone = normPhone_(body.phone);
      if (!drvName) return json_({ ok: false, error: 'اكتب اسم السواق' });
      if (!validDriverPhone_(drvPhone)) return json_({ ok: false, error: 'رقم تليفون السواق لازم يكون 11 رقم ويبدأ بـ 01' });
      lock = lock_();
      ensureDriversSheet_();
      var dupDrv = rows_('Drivers').filter(function (d) {
        return normPhone_(d.phone) === drvPhone && (action === 'addDriver' || num_(d.id) !== num_(body.id));
      })[0];
      if (dupDrv) return json_({ ok: false, error: 'الرقم ده متسجل لسواق تاني: ' + String(dupDrv.name || '') });
      if (action === 'addDriver') {
        var newDrvId = nextId_('Drivers');
        sheet_('Drivers').appendRow([newDrvId, drvName, drvPhone, true, now_()]);
        return json_({ ok: true, data: { id: newDrvId, name: drvName, phone: drvPhone, is_active: true } });
      }
      var drvRow = findRowById_('Drivers', body.id);
      if (!drvRow) return json_({ ok: false, error: 'السواق مش موجود' });
      sheet_('Drivers').getRange(drvRow._row, 2, 1, 2).setValues([[drvName, drvPhone]]);
      return json_({ ok: true, data: { id: num_(body.id), name: drvName, phone: drvPhone, is_active: bool_(drvRow.is_active) } });
    }
    if (action === 'setDriverActive') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var drvRow2 = findRowById_('Drivers', body.id);
      if (!drvRow2) return json_({ ok: false, error: 'السواق مش موجود' });
      lock = lock_();
      sheet_('Drivers').getRange(drvRow2._row, 4).setValue(body.is_active ? true : false);
      return json_({ ok: true });
    }
    if (action === 'deleteDriver') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var drvRow3 = findRowById_('Drivers', body.id);
      if (!drvRow3) return json_({ ok: false, error: 'السواق مش موجود' });
      var busy = rows_('Orders').some(function (o) {
        return num_(o.driver_id) === num_(body.id) && String(o.status) === 'out_for_delivery';
      });
      if (busy) return json_({ ok: false, error: 'السواق ده معاه طلب خارج للتوصيل دلوقتي، استنى لما يسلّم أو وقّفه بدل الحذف' });
      lock = lock_();
      sheet_('Drivers').deleteRow(drvRow3._row);
      return json_({ ok: true });
    }
    if (action === 'assignDriver') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var ordA = findRowById_('Orders', body.id);
      if (!ordA) return json_({ ok: false, error: 'الطلب مش موجود' });
      if (['delivered', 'cancelled'].indexOf(String(ordA.status)) !== -1) {
        return json_({ ok: false, error: 'الطلب ده خلص خلاص، مينفعش تعيّن له سواق' });
      }
      lock = lock_();
      ensureOrderDriverCols_();
      if (!body.driver_id) {
        if (String(ordA.status) === 'out_for_delivery') return json_({ ok: false, error: 'الطلب خرج للتوصيل خلاص، مينفعش تشيل السواق' });
        sheet_('Orders').getRange(ordA._row, 13, 1, 3).setValues([['', '', '']]);
        return json_({ ok: true, data: null });
      }
      ensureDriversSheet_();
      var drvA = findRowById_('Drivers', body.driver_id);
      if (!drvA) return json_({ ok: false, error: 'السواق مش موجود' });
      if (!bool_(drvA.is_active)) return json_({ ok: false, error: 'السواق ده موقوف، فعّله الأول أو اختار سواق تاني' });
      sheet_('Orders').getRange(ordA._row, 13, 1, 3).setValues([[num_(drvA.id), String(drvA.name), normPhone_(drvA.phone)]]);
      return json_({ ok: true, data: driverView_(drvA) });
    }
    if (action === 'getFeedback') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var fb = rows_('Feedback').map(function (f) {
        return { id: num_(f.id), kind: String(f.kind || ''), category: String(f.category || ''), order_id: (f.order_id === '' || f.order_id == null) ? null : num_(f.order_id), name: String(f.name || ''), phone: String(f.phone || ''), message: String(f.message || ''), created_at: f.created_at, status: String(f.status || 'new') };
      }).reverse();
      return json_({ ok: true, data: fb });
    }
    if (action === 'setFeedbackStatus') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var fbRow = findRowById_('Feedback', body.id);
      if (!fbRow) return json_({ ok: false, error: 'الرسالة مش موجودة' });
      lock = lock_();
      sheet_('Feedback').getRange(fbRow._row, 9).setValue(body.status === 'done' ? 'done' : 'new');
      return json_({ ok: true });
    }
    if (action === 'updateSettings') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      lock = lock_();
      var s = body.settings || {};
      var keys = ['store_name', 'whatsapp', 'delivery_fee', 'free_delivery_threshold', 'vodafone_cash_number', 'instapay_number'];
      var existing = rows_('Settings');
      keys.forEach(function (k) {
        if (s[k] === undefined) return;
        var found = null;
        existing.forEach(function (r) { if (String(r.key) === k) found = r; });
        if (found) sheet_('Settings').getRange(found._row, 2).setValue(String(s[k]));
        else sheet_('Settings').appendRow([k, String(s[k])]);
      });
      return json_({ ok: true, data: settingsMap_() });
    }
    // ---- assistants: multiple allowed, keyed by username (owner only) ----
    function assistantRow_(username) {
      var list = rows_('Admins');
      for (var i = 0; i < list.length; i++) {
        if (String(list[i].role) === 'assistant' && String(list[i].username) === String(username)) return list[i];
      }
      return null;
    }
    if (action === 'listAssistants') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var asstList = rows_('Admins').filter(function (a) { return String(a.role) === 'assistant'; }).map(function (a) {
        return { username: String(a.username), is_active: bool_(a.is_active), created_at: a.created_at || '' };
      });
      return json_({ ok: true, data: asstList });
    }
    if (action === 'getAssistant') {
      // backward compat: first assistant (old single-assistant UI)
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var asst = rows_('Admins').filter(function (a) { return String(a.role) === 'assistant'; })[0];
      if (!asst) return json_({ ok: true, data: null });
      return json_({ ok: true, data: { username: String(asst.username), is_active: bool_(asst.is_active) } });
    }
    if (action === 'setAssistant') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var uname = String(body.username || '').trim();
      if (!uname || !body.password || String(body.password).length < 4) return json_({ ok: false, error: 'اكتب اسم دخول وكلمة سر (4 حروف على الأقل)' });
      var ownerRow = findAdmin_(uname);
      if (ownerRow && String(ownerRow.role) === 'owner') return json_({ ok: false, error: 'الاسم ده مستخدم لصاحب المحل، اختار اسم تاني' });
      lock = lock_();
      var cur = assistantRow_(uname);
      if (cur) {
        // same username: update password + reactivate
        sheet_('Admins').getRange(cur._row, 2, 1, 3).setValues([[sha256_(String(body.password)), 'assistant', true]]);
      } else {
        sheet_('Admins').appendRow([uname, sha256_(String(body.password)), 'assistant', true, now_()]);
      }
      return json_({ ok: true });
    }
    if (action === 'setAssistantActive') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      lock = lock_();
      var cur2 = body.username ? assistantRow_(body.username) : rows_('Admins').filter(function (a) { return String(a.role) === 'assistant'; })[0];
      if (!cur2) return json_({ ok: false, error: 'مفيش أدمن مساعد بالاسم ده' });
      sheet_('Admins').getRange(cur2._row, 4).setValue(body.is_active ? true : false);
      return json_({ ok: true });
    }
    if (action === 'setAssistantPassword') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      if (!body.password || String(body.password).length < 4) return json_({ ok: false, error: 'كلمة السر لازم تبقى 4 حروف على الأقل' });
      lock = lock_();
      var cur3 = body.username ? assistantRow_(body.username) : rows_('Admins').filter(function (a) { return String(a.role) === 'assistant'; })[0];
      if (!cur3) return json_({ ok: false, error: 'مفيش أدمن مساعد بالاسم ده' });
      sheet_('Admins').getRange(cur3._row, 2).setValue(sha256_(String(body.password)));
      return json_({ ok: true });
    }
    if (action === 'deleteAssistant') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      lock = lock_();
      var cur4 = assistantRow_(body.username);
      if (!cur4) return json_({ ok: false, error: 'مفيش أدمن مساعد بالاسم ده' });
      sheet_('Admins').deleteRow(cur4._row);
      return json_({ ok: true });
    }

    // ---- catalog edits: owner applies now, assistant queues pending ----
    var editActions = ['add_product', 'update_product', 'delete_product', 'add_category', 'update_category', 'delete_category'];
    if (editActions.indexOf(action) !== -1) {
      var data = body.data || {};
      lock = lock_();
      if (isOwner) {
        var res = applyChange_(action, data);
        return json_({ ok: true, applied: true, result: res });
      }
      var pid = nextId_('PendingChanges');
      sheet_('PendingChanges').appendRow([pid, action, JSON.stringify(data), 'pending', me.username, now_()]);
      return json_({ ok: true, applied: false, pending: true, pending_id: pid, message: 'التعديل اتبعت للاعتماد ومش هيظهر في الكتالوج قبل ما صاحب المحل يعتمده' });
    }
    if (action === 'listPendingChanges') {
      var all = rows_('PendingChanges').map(function (r) {
        var payload = {};
        try { payload = JSON.parse(r.payload || '{}'); } catch (e2) {}
        return { id: num_(r.id), type: r.type, payload: payload, summary: pendingSummary_(r.type, payload), status: r.status, created_by: r.created_by, created_at: r.created_at };
      }).reverse();
      if (!isOwner) all = all.filter(function (r) { return r.created_by === me.username; });
      return json_({ ok: true, data: all });
    }
    if (action === 'approvePendingChange') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var ch = findRowById_('PendingChanges', body.id);
      if (!ch) return json_({ ok: false, error: 'التعديل مش موجود' });
      if (String(ch.status) !== 'pending') return json_({ ok: false, error: 'التعديل ده اتراجع أصلاً' });
      var payload = JSON.parse(ch.payload || '{}');
      lock = lock_();
      try {
        applyChange_(String(ch.type), payload);
      } catch (err3) {
        return json_({ ok: false, error: String(err3.message || err3) });
      }
      sheet_('PendingChanges').getRange(ch._row, 4).setValue('approved');
      return json_({ ok: true });
    }
    if (action === 'rejectPendingChange') {
      if (!isOwner) return json_({ ok: false, error: 'للمالك بس' });
      var ch2 = findRowById_('PendingChanges', body.id);
      if (!ch2) return json_({ ok: false, error: 'التعديل مش موجود' });
      lock = lock_();
      sheet_('PendingChanges').getRange(ch2._row, 4).setValue('rejected');
      return json_({ ok: true });
    }

    return json_({ ok: false, error: 'action مش معروف: ' + action });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e3) {} }
  }
}
