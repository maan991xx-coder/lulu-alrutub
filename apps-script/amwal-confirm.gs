/**
 * تأكيد التبرعات من الخادم بدل المتصفح.
 *
 * قبل هذا التعديل كان المتصفح يرسل التبرع للجدول بحالة "completed" بنفسه،
 * فكان أي شخص يستطيع تسجيل تبرع وهمي. الآن:
 *   1) عند التوقيع (action=sign) يُسجَّل رقم الطلب والمبلغ في ورقة AmwalOrders.
 *   2) بعد الدفع يرسل المتصفح للخادم رقم الطلب، وبيانات المتبرع، وردّ أموال كما
 *      وصل في completeCallback (action=confirm).
 *   3) الخادم لا يصدّق المتصفح، بل يتحقق بإحدى الطرق التالية، وكلها تحتاج المفتاح السري:
 *      أ) التوقيع secureHashValue الذي تضعه أموال في ردّها (لا يحتاج أي تفعيل من أموال).
 *      ب) إشعار أموال السحابي (Merchant Cloud Notification) إن ضبطت رابطه في بوابة أموال.
 *      ج) الاستعلام GetByMerchantReference — فقط إذا فعّلته أموال ووضعت AMWAL_API_ENABLED=true.
 *      ولا يُسجَّل التبرع إلا إذا كانت العملية مقبولة، وبنفس المبلغ الموقَّع، ومرة واحدة فقط.
 *   4) أي طلب لم يُثبت بعد يبقى "awaiting" في AmwalOrders (لا يُحسب في التقدّم)
 *      حتى يُثبت بإحدى الطرق أعلاه، أو تراجعه يدوياً مع لوحة أموال.
 *
 * الإعداد (بدون إيقاف الموقع — انظر وصف الـ PR للترتيب):
 *  - Script properties (موجودة من قبل): AMWAL_SECRET_KEY, AMWAL_MID, AMWAL_TID
 *    واختياري: SHEET_ID (إن لم يكن المشروع مرتبطاً بالجدول مباشرة)،
 *    AMWAL_API_ENABLED=true و AMWAL_API_BASE (فقط بعد أن تفعّل أموال الاستعلام).
 *  - في doPost(e) أضف في أوله:
 *        var body = JSON.parse(e.postData.contents || '{}');
 *        var routed = amwalRoutePost_(body);
 *        if (routed) return routed;
 *    ثم انقل كتابة صف التبرع إلى amwalWriteDonation_ أدناه (أو اجعلها تستدعي دالتك الحالية).
 *    amwalRoutePost_ يحوّل أي طلب قديم (من الصفحة الحالية قبل الدمج) إلى ورقة
 *    UnverifiedDonations حتى لا يضيع شيء أثناء الانتقال، ولا يُحسب في التقدّم.
 *  - شغّل installAmwalReconcileTrigger() مرة واحدة من المحرر (مفيد عند تفعيل ج).
 *  - انشر نسخة جديدة من نفس الـ Deployment (الرابط لا يتغيّر).
 */

var AMWAL_ORDERS_SHEET = 'AmwalOrders';
var AMWAL_ORDER_COLS = ['merchantReference', 'amount', 'createdAt', 'status', 'updatedAt',
                        'transactionId', 'donorJson', 'verifiedBy', 'note'];
var AMWAL_APPROVED_CODES = { '0': true, '00': true };
var AMWAL_RECONCILE_HOURS = 24;

// حقول ردّ أموال المشمولة في التوقيع (حسب صفحة Secure Hash Calculation)
var AMWAL_CALLBACK_FIELDS = ['amount', 'currencyId', 'customerId', 'customerTokenId', 'merchantId',
                             'merchantReference', 'responseCode', 'terminalId', 'transactionId', 'transactionTime'];
// حقول الإشعار السحابي
var AMWAL_NOTIFY_FIELDS = ['Amount', 'AuthorizationDateTime', 'CurrencyId', 'DateTimeLocalTrxn', 'MerchantId',
                           'MerchantReference', 'Message', 'PaidThrough', 'ResponseCode', 'SystemReference',
                           'TerminalId', 'TxnType'];

// ─────────────────────────────────────────────────────────────
// يكتب صف التبرع المؤكد في جدول التبرعات.
// عدّل هذه الدالة لتطابق أعمدة جدولك الحالي (أو استدعِ دالتك القديمة من هنا).
// كل النصوص هنا مُنظَّفة مسبقاً من الصيغ، والمبلغ يأتي من الطلب الموقَّع لا من المتصفح.
// ─────────────────────────────────────────────────────────────
function amwalWriteDonation_(d) {
  var sheet = amwalSheet_('Donations', ['التاريخ', 'رقم الطلب', 'رقم العملية', 'المشروع', 'الباقة', 'المبلغ',
    'الكمية', 'الاسم', 'الهاتف', 'فاعل خير', 'طالب جامعة', 'الموافقة', 'الحالة']);
  sheet.appendRow([new Date(), d.orderId, d.txRef, d.project, d.package, d.amount, d.qty,
                   d.name, d.phone, d.anonymous, d.isUniversityStudent, d.consent, 'completed']);
}

// ─────────────────────────────────────────────────────────────
// توجيه طلبات POST — يُستدعى من أول doPost
// ─────────────────────────────────────────────────────────────
function amwalRoutePost_(body) {
  if (!body || typeof body !== 'object') return null;
  if (body.action === 'confirm') return handleAmwalConfirm_(body);
  if (body.SecureHash && body.SystemReference) return handleAmwalNotification_(body);
  if (body.status === 'completed' && body.orderId) return amwalStoreLegacy_(body);
  return null;
}

// ─────────────────────────────────────────────────────────────
// يُستدعى من handleAmwalSign_ بعد إنشاء التوقيع
// ─────────────────────────────────────────────────────────────
function amwalRecordSignedOrder_(merchantReference, amountStr) {
  amwalOrdersSheet_().appendRow([merchantReference, amountStr, new Date(), 'signed', '', '', '', '', '']);
}

// ─────────────────────────────────────────────────────────────
// action=confirm — من المتصفح بعد completeCallback
// ─────────────────────────────────────────────────────────────
function handleAmwalConfirm_(body) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return amwalJson_({ ok: false, error: 'busy' });
  try {
    var orderId = String(body.orderId || '').trim();
    if (!/^ORD[0-9A-Za-z\-]{6,60}$/.test(orderId)) return amwalJson_({ ok: false, error: 'bad order' });

    var row = amwalFindOrder_(orderId);
    if (!row) return amwalJson_({ ok: false, error: 'unknown order' });
    var donor = amwalCleanDonor_(body.donor || {});
    if (row.status === 'confirmed') {
      // ثُبت قبل ذلك (مثلاً بالإشعار السحابي) — نكمل بيانات المتبرع إن لم تكن وصلت
      return amwalJson_({ ok: true, status: 'confirmed', duplicate: true });
    }

    // أ) توقيع أموال على الرد
    var cb = amwalVerifyCallback_(body.gateway, orderId, row.amount);
    if (cb.state === 'approved') {
      amwalConfirmRow_(row, cb.transactionId, donor, 'callback-hash');
      return amwalJson_({ ok: true, status: 'confirmed' });
    }
    if (cb.state === 'rejected') {
      amwalUpdateRow_(row.index, { status: 'failed', updatedAt: new Date(), note: cb.note });
      return amwalJson_({ ok: false, status: 'failed' });
    }

    // ج) الاستعلام من أموال إن كان مفعّلاً
    if (amwalApiEnabled_()) {
      var q = amwalVerifyWithRetry_(orderId, row.amount, 3);
      if (q.state === 'approved') {
        amwalConfirmRow_(row, q.transactionId, donor, 'api');
        return amwalJson_({ ok: true, status: 'confirmed' });
      }
      if (q.state === 'rejected') {
        amwalUpdateRow_(row.index, { status: 'failed', updatedAt: new Date(), note: 'api rejected' });
        return amwalJson_({ ok: false, status: 'failed' });
      }
    }

    // لم يُثبت بعد — نحفظ بيانات المتبرع؛ يكتمل عند وصول الإشعار أو الاستعلام أو المراجعة اليدوية
    amwalUpdateRow_(row.index, { status: 'awaiting', updatedAt: new Date(),
                                 donorJson: JSON.stringify(donor), note: cb.note });
    return amwalJson_({ ok: true, status: 'awaiting' });
  } catch (err) {
    return amwalJson_({ ok: false, error: 'server error' });
  } finally {
    lock.releaseLock();
  }
}

// ─────────────────────────────────────────────────────────────
// أ) التحقق من توقيع ردّ أموال (completeCallback)
// state: approved | rejected | unknown
// ─────────────────────────────────────────────────────────────
function amwalVerifyCallback_(gw, orderId, amountStr) {
  var d = amwalFindSignedObject_(gw, 'secureHashValue');
  if (!d) return { state: 'unknown', note: 'no gateway hash' };

  var secret = PropertiesService.getScriptProperties().getProperty('AMWAL_SECRET_KEY');
  if (!amwalHashMatches_(d, AMWAL_CALLBACK_FIELDS, d.secureHashValue, secret)) {
    return { state: 'unknown', note: 'hash mismatch' };   // لا نثق به، ولا نعتبره فشلاً للدفع
  }
  // التوقيع صحيح: البيانات من أموال فعلاً
  var checks = amwalCheckFields_(d.merchantReference, d.merchantId, d.amount, d.currencyId, orderId, amountStr);
  if (checks) return { state: 'unknown', note: checks };
  if (AMWAL_APPROVED_CODES[String(d.responseCode)] !== true) return { state: 'rejected', note: 'code ' + d.responseCode };
  return { state: 'approved', transactionId: String(d.transactionId || '') };
}

// ─────────────────────────────────────────────────────────────
// ب) الإشعار السحابي من أموال (يُضبط رابطه في بوابة أموال إلى رابط /exec نفسه)
// ─────────────────────────────────────────────────────────────
function handleAmwalNotification_(n) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return amwalJson_({ success: false, message: 'busy' });
  try {
    var secret = PropertiesService.getScriptProperties().getProperty('AMWAL_SECRET_KEY');
    if (!amwalHashMatches_(n, AMWAL_NOTIFY_FIELDS, n.SecureHash, secret)) {
      return amwalJson_({ success: false, message: 'invalid hash' });
    }
    var ref = String(n.MerchantReference || '');
    var row = ref ? amwalFindOrder_(ref) : null;
    if (!row) return amwalJson_({ success: true, message: 'ignored' });
    if (row.status === 'confirmed') return amwalJson_({ success: true, message: 'success' });

    var checks = amwalCheckFields_(n.MerchantReference, n.MerchantId, n.Amount, n.CurrencyId, ref, row.amount);
    if (checks) {
      amwalUpdateRow_(row.index, { note: 'notify: ' + checks, updatedAt: new Date() });
      return amwalJson_({ success: true, message: 'success' });
    }
    if (AMWAL_APPROVED_CODES[String(n.ResponseCode)] !== true) {
      amwalUpdateRow_(row.index, { status: 'failed', updatedAt: new Date(), note: 'notify code ' + n.ResponseCode });
      return amwalJson_({ success: true, message: 'success' });
    }
    var donor = {};
    try { donor = JSON.parse(row.donorJson || '{}'); } catch (e) {}
    amwalConfirmRow_(row, String(n.SystemReference || ''), donor, 'notification');
    return amwalJson_({ success: true, message: 'success' });
  } catch (err) {
    return amwalJson_({ success: false, message: 'error' });
  } finally {
    lock.releaseLock();
  }
}

// طلبات الصفحة القديمة أثناء الانتقال: تُحفظ للمراجعة فقط ولا تُحسب في التقدّم
function amwalStoreLegacy_(body) {
  var d = amwalCleanDonor_(body);
  amwalSheet_('UnverifiedDonations', ['التاريخ', 'رقم الطلب (من المتصفح)', 'المبلغ (من المتصفح)', 'المشروع',
    'الباقة', 'الكمية', 'الاسم', 'الهاتف', 'فاعل خير', 'طالب جامعة', 'الموافقة'])
    .appendRow([new Date(), amwalSafeText_(body.orderId), amwalSafeText_(body.amount), d.project, d.package,
                d.qty, d.name, d.phone, d.anonymous, d.isUniversityStudent, d.consent]);
  return amwalJson_({ ok: true, status: 'unverified' });
}

// ─────────────────────────────────────────────────────────────
// مشغّل زمني: يعيد الاستعلام عن الطلبات المعلّقة (فقط إذا فعّلت أموال الاستعلام)
// ─────────────────────────────────────────────────────────────
function amwalReconcile() {
  if (!amwalApiEnabled_()) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    var values = amwalOrdersSheet_().getDataRange().getValues();
    var cutoff = Date.now() - AMWAL_RECONCILE_HOURS * 3600 * 1000;
    for (var i = 1; i < values.length; i++) {
      var row = amwalRowObject_(values[i], i + 1);
      if (row.status !== 'awaiting') continue;
      var created = row.createdAt instanceof Date ? row.createdAt.getTime() : 0;
      if (created < cutoff) continue;   // تبقى awaiting للمراجعة اليدوية
      var result = amwalVerify_(row.merchantReference, row.amount);
      if (result.state === 'approved') {
        var donor = {};
        try { donor = JSON.parse(row.donorJson || '{}'); } catch (e) {}
        amwalConfirmRow_(row, result.transactionId, donor, 'api');
      } else if (result.state === 'rejected') {
        amwalUpdateRow_(row.index, { status: 'failed', updatedAt: new Date(), note: 'api rejected' });
      }
    }
  } finally {
    lock.releaseLock();
  }
}

function installAmwalReconcileTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'amwalReconcile') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('amwalReconcile').timeBased().everyMinutes(10).create();
}

// ─────────────────────────────────────────────────────────────
// ج) الاستعلام من أموال (GetByMerchantReference) — اختياري
// ─────────────────────────────────────────────────────────────
function amwalApiEnabled_() {
  return PropertiesService.getScriptProperties().getProperty('AMWAL_API_ENABLED') === 'true';
}

function amwalVerifyWithRetry_(ref, amountStr, tries) {
  var result = { state: 'unknown' };
  for (var i = 0; i < tries; i++) {
    result = amwalVerify_(ref, amountStr);
    if (result.state !== 'unknown') return result;
    if (i < tries - 1) Utilities.sleep(2000);
  }
  return result;
}

function amwalVerify_(ref, amountStr) {
  var res;
  try { res = amwalQueryByReference_(ref); } catch (e) { return { state: 'unknown' }; }
  if (!res || res.success !== true || !res.data) return { state: 'unknown' };
  var items = Array.isArray(res.data) ? res.data : [res.data];
  var sawRejected = false;
  for (var i = 0; i < items.length; i++) {
    var t = items[i] || {};
    if (amwalCheckFields_(t.merchantReference, t.merchantId, t.amount, t.currencyId || '512', ref, amountStr)) continue;
    if (AMWAL_APPROVED_CODES[String(t.responseCode)] === true && t.isRefunded !== true) {
      return { state: 'approved', transactionId: String(t.id || t.gatewayTransactionReference || '') };
    }
    sawRejected = true;
  }
  return { state: sawRejected ? 'rejected' : 'unknown' };
}

function amwalQueryByReference_(ref) {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('AMWAL_SECRET_KEY');
  var mid = props.getProperty('AMWAL_MID');
  var base = props.getProperty('AMWAL_API_BASE') || 'https://webhook.amwalpg.com';
  var requestDateTime = Utilities.formatDate(new Date(), 'UTC', 'yyyyMMddHHmmss');
  var dataString = 'merchantId=' + mid + '&merchantReference=' + ref + '&requestDateTime=' + requestDateTime;
  var resp = UrlFetchApp.fetch(base + '/Transaction/GetByMerchantReference', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ merchantId: Number(mid), merchantReference: ref, requestDateTime: requestDateTime,
                              secureHashValue: amwalHmacHex_(dataString, secret) }),
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) return null;
  return JSON.parse(resp.getContentText());
}

// ─────────────────────────────────────────────────────────────
// أدوات التوقيع والتحقق
// ─────────────────────────────────────────────────────────────

// يقارن التوقيع بطريقتين لتمثيل القيم الفارغة (key= أو حذف الحقل)، لأن الوثائق لا تحدد.
// الطريقتان تحتاجان المفتاح السري، فلا تضعفان الحماية.
function amwalHashMatches_(obj, fields, received, secretHex) {
  if (!received || !secretHex) return false;
  var want = String(received).toUpperCase();
  var sorted = fields.slice().sort();
  var withEmpty = sorted.map(function (k) { return k + '=' + amwalHashValue_(obj[k]); }).join('&');
  var present = sorted.filter(function (k) { return obj[k] !== undefined && obj[k] !== null && obj[k] !== ''; })
                      .map(function (k) { return k + '=' + amwalHashValue_(obj[k]); }).join('&');
  return amwalSafeEqual_(amwalHmacHex_(withEmpty, secretHex), want) ||
         amwalSafeEqual_(amwalHmacHex_(present, secretHex), want);
}

function amwalHashValue_(v) {
  return (v === undefined || v === null) ? '' : String(v);
}

function amwalSafeEqual_(a, b) {
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

// يرجع نص المشكلة، أو '' إذا كان كل شيء مطابقاً
function amwalCheckFields_(ref, mid, amount, currencyId, expectedRef, expectedAmountStr) {
  var myMid = String(PropertiesService.getScriptProperties().getProperty('AMWAL_MID'));
  if (String(ref) !== String(expectedRef)) return 'reference mismatch';
  if (mid !== undefined && mid !== null && String(mid) !== myMid) return 'merchant mismatch';
  if (Number(amount).toFixed(3) !== Number(expectedAmountStr).toFixed(3)) return 'amount mismatch';
  if (currencyId !== undefined && currencyId !== null && String(currencyId) !== '512') return 'currency mismatch';
  return '';
}

// يبحث عن كائن الرد الذي فيه التوقيع (قد يكون في الأعلى أو داخل data)
function amwalFindSignedObject_(gw, hashKey) {
  var depth = 0;
  while (gw && typeof gw === 'object' && depth < 3) {
    if (gw[hashKey]) return gw;
    gw = gw.data;
    depth++;
  }
  return null;
}

// ─────────────────────────────────────────────────────────────
// أدوات الورقة
// ─────────────────────────────────────────────────────────────
function amwalConfirmRow_(row, transactionId, donor, verifiedBy) {
  amwalUpdateRow_(row.index, { status: 'confirmed', updatedAt: new Date(), transactionId: transactionId,
                               donorJson: '', verifiedBy: verifiedBy });
  var d = amwalCleanDonor_(donor || {});
  d.orderId = row.merchantReference;
  d.txRef = amwalSafeText_(transactionId);
  d.amount = Number(row.amount);   // المبلغ من الطلب الموقَّع، لا من المتصفح
  d.status = 'completed';
  amwalWriteDonation_(d);
}

// إن كان مشروع Apps Script منفصلاً عن الجدول، ضع معرّف الجدول في الخاصية SHEET_ID
function amwalSpreadsheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function amwalSheet_(name, header) {
  var ss = amwalSpreadsheet_();
  var sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) sheet.appendRow(header);
  return sheet;
}

function amwalOrdersSheet_() {
  return amwalSheet_(AMWAL_ORDERS_SHEET, AMWAL_ORDER_COLS);
}

function amwalFindOrder_(ref) {
  var sheet = amwalOrdersSheet_();
  var found = sheet.getRange('A:A').createTextFinder(ref).matchEntireCell(true).findNext();
  if (!found) return null;
  var r = found.getRow();
  return amwalRowObject_(sheet.getRange(r, 1, 1, AMWAL_ORDER_COLS.length).getValues()[0], r);
}

function amwalRowObject_(v, index) {
  var o = { index: index };
  AMWAL_ORDER_COLS.forEach(function (k, i) { o[k] = v[i]; });
  o.merchantReference = String(o.merchantReference);
  o.amount = String(o.amount);
  o.status = String(o.status);
  return o;
}

function amwalUpdateRow_(index, fields) {
  var sheet = amwalOrdersSheet_();
  Object.keys(fields).forEach(function (k) {
    var col = AMWAL_ORDER_COLS.indexOf(k);
    if (col >= 0) sheet.getRange(index, col + 1).setValue(k === 'note' ? amwalSafeText_(fields[k]) : fields[k]);
  });
}

// ينظّف بيانات المتبرع: نصوص قصيرة فقط، ويمنع حقن الصيغ في Google Sheets
function amwalCleanDonor_(d) {
  var keys = ['name', 'phone', 'anonymous', 'isUniversityStudent', 'consent', 'project', 'package', 'qty'];
  var out = {};
  keys.forEach(function (k) { out[k] = amwalSafeText_(d[k]); });
  return out;
}

function amwalSafeText_(v) {
  if (v === undefined || v === null) return '';
  var s = String(v).replace(/[\u0000-\u001F]/g, ' ').trim().slice(0, 120);
  return /^[=+\-@\t]/.test(s) ? "'" + s : s;
}
