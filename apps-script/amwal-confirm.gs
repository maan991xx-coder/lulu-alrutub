/**
 * تأكيد التبرعات من الخادم بدل المتصفح.
 *
 * قبل هذا التعديل كان المتصفح يرسل التبرع للجدول بحالة "completed" بنفسه،
 * فكان أي شخص يستطيع تسجيل تبرع وهمي. الآن:
 *   1) عند التوقيع (action=sign) يُسجَّل رقم الطلب والمبلغ في ورقة AmwalOrders.
 *   2) بعد الدفع يرسل المتصفح رقم الطلب وبيانات المتبرع فقط (action=confirm).
 *   3) الخادم يسأل أموال عن العملية برقم الطلب (GetByMerchantReference)،
 *      ولا يسجّل التبرع إلا إذا كانت مقبولة وبنفس المبلغ الموقَّع، ومرة واحدة فقط.
 *   4) إن لم تظهر العملية عند أموال بعد، يُحفظ الطلب "awaiting" وتعيد دالة
 *      amwalReconcile (مشغّل كل 10 دقائق) المحاولة لمدة 24 ساعة.
 *
 * الإعداد:
 *  - Script properties (موجودة من قبل): AMWAL_SECRET_KEY, AMWAL_MID, AMWAL_TID
 *    واختياري: SHEET_ID (إن لم يكن المشروع مرتبطاً بالجدول مباشرة)،
 *    و AMWAL_API_BASE (الافتراضي الإنتاج https://webhook.amwalpg.com
 *    وللاختبار https://test.amwalpg.com:14443).
 *  - يجب أن تفعّل أموال واجهة Transaction/GetByMerchantReference لحسابك
 *    (حسب وثائقهم: تُفعَّل من طرفهم للتاجر). جرّبها أولاً بـ amwalSelfTest().
 *  - في doPost(e) أضف في أوله:
 *        var body = JSON.parse(e.postData.contents || '{}');
 *        if (body.action === 'confirm') return handleAmwalConfirm_(body);
 *    واحذف/أوقف الكود القديم الذي يكتب أي تبرع يصله مباشرة، وانقل كتابة الصف
 *    إلى الدالة amwalWriteDonation_ أدناه (أو اجعلها تستدعي دالتك الحالية).
 *  - شغّل installAmwalReconcileTrigger() مرة واحدة من المحرر.
 *  - انشر نسخة جديدة من نفس الـ Deployment.
 */

var AMWAL_ORDERS_SHEET = 'AmwalOrders';
var AMWAL_ORDER_COLS = ['merchantReference', 'amount', 'createdAt', 'status', 'updatedAt', 'transactionId', 'donorJson'];
var AMWAL_APPROVED_CODES = { '0': true, '00': true };
var AMWAL_RECONCILE_HOURS = 24;

// ─────────────────────────────────────────────────────────────
// يكتب صف التبرع المؤكد في جدول التبرعات.
// عدّل هذه الدالة لتطابق أعمدة جدولك الحالي (أو استدعِ دالتك القديمة من هنا).
// كل النصوص هنا مُنظَّفة مسبقاً من الصيغ، والمبلغ يأتي من الخادم لا من المتصفح.
// ─────────────────────────────────────────────────────────────
function amwalWriteDonation_(d) {
  var ss = amwalSpreadsheet_();
  var sheet = ss.getSheetByName('Donations') || ss.insertSheet('Donations');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['التاريخ', 'رقم الطلب', 'رقم العملية', 'المشروع', 'الباقة', 'المبلغ', 'الكمية',
                     'الاسم', 'الهاتف', 'فاعل خير', 'طالب جامعة', 'الموافقة', 'الحالة']);
  }
  sheet.appendRow([new Date(), d.orderId, d.txRef, d.project, d.package, d.amount, d.qty,
                   d.name, d.phone, d.anonymous, d.isUniversityStudent, d.consent, 'completed']);
}

// ─────────────────────────────────────────────────────────────
// يُستدعى من handleAmwalSign_ بعد إنشاء التوقيع
// ─────────────────────────────────────────────────────────────
function amwalRecordSignedOrder_(merchantReference, amountStr) {
  var sheet = amwalOrdersSheet_();
  sheet.appendRow([merchantReference, amountStr, new Date(), 'signed', '', '', '']);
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
    if (row.status === 'confirmed') return amwalJson_({ ok: true, status: 'confirmed', duplicate: true });

    var donor = amwalCleanDonor_(body.donor || {});
    var result = amwalVerifyWithRetry_(orderId, row.amount, 3);

    if (result.state === 'approved') {
      amwalConfirmRow_(row, result.transactionId, donor);
      return amwalJson_({ ok: true, status: 'confirmed' });
    }
    if (result.state === 'rejected') {
      amwalUpdateRow_(row.index, { status: 'failed', updatedAt: new Date(), donorJson: JSON.stringify(donor) });
      return amwalJson_({ ok: false, status: 'failed' });
    }
    // لم تظهر بعد عند أموال (أو تعذّر الاتصال) — نحفظها ويعيد المشغّل المحاولة
    amwalUpdateRow_(row.index, { status: 'awaiting', updatedAt: new Date(), donorJson: JSON.stringify(donor) });
    return amwalJson_({ ok: true, status: 'awaiting' });
  } catch (err) {
    return amwalJson_({ ok: false, error: 'server error' });
  } finally {
    lock.releaseLock();
  }
}

// ─────────────────────────────────────────────────────────────
// مشغّل زمني: يعيد التحقق من الطلبات المعلّقة
// ─────────────────────────────────────────────────────────────
function amwalReconcile() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    var sheet = amwalOrdersSheet_();
    var values = sheet.getDataRange().getValues();
    var cutoff = Date.now() - AMWAL_RECONCILE_HOURS * 3600 * 1000;
    for (var i = 1; i < values.length; i++) {
      var row = amwalRowObject_(values[i], i + 1);
      if (row.status !== 'awaiting') continue;
      var created = row.createdAt instanceof Date ? row.createdAt.getTime() : 0;
      if (created < cutoff) { amwalUpdateRow_(row.index, { status: 'expired', updatedAt: new Date() }); continue; }
      var result = amwalVerify_(row.merchantReference, row.amount);
      if (result.state === 'approved') {
        var donor = {};
        try { donor = JSON.parse(row.donorJson || '{}'); } catch (e) {}
        amwalConfirmRow_(row, result.transactionId, donor);
      } else if (result.state === 'rejected') {
        amwalUpdateRow_(row.index, { status: 'failed', updatedAt: new Date() });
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

// للتجربة من المحرر: يستعلم عن رقم طلب حقيقي ويطبع النتيجة في السجل (لا يكتب شيئاً)
function amwalSelfTest() {
  var ref = 'ضع_رقم_طلب_حقيقي_هنا';
  Logger.log(JSON.stringify(amwalQueryByReference_(ref), null, 2));
}

// ─────────────────────────────────────────────────────────────
// الاستعلام من أموال
// ─────────────────────────────────────────────────────────────
function amwalVerifyWithRetry_(ref, amountStr, tries) {
  var result = { state: 'unknown' };
  for (var i = 0; i < tries; i++) {
    result = amwalVerify_(ref, amountStr);
    if (result.state !== 'unknown') return result;
    if (i < tries - 1) Utilities.sleep(2000);
  }
  return result;
}

// state: approved | rejected | unknown
function amwalVerify_(ref, amountStr) {
  var res;
  try { res = amwalQueryByReference_(ref); } catch (e) { return { state: 'unknown' }; }
  if (!res || res.success !== true || !res.data) return { state: 'unknown' };

  var mid = String(PropertiesService.getScriptProperties().getProperty('AMWAL_MID'));
  var expected = Number(amountStr).toFixed(3);
  var items = Array.isArray(res.data) ? res.data : [res.data];
  if (items.length === 0) return { state: 'unknown' };

  var sawRejected = false;
  for (var i = 0; i < items.length; i++) {
    var t = items[i] || {};
    if (String(t.merchantReference) !== ref) continue;
    if (t.merchantId !== undefined && String(t.merchantId) !== mid) continue;
    var approved = AMWAL_APPROVED_CODES[String(t.responseCode)] === true;
    var sameAmount = Number(t.amount).toFixed(3) === expected;
    if (approved && sameAmount && t.isRefunded !== true && String(t.currencyId || '512') === '512') {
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
  var payload = {
    merchantId: Number(mid),
    merchantReference: ref,
    requestDateTime: requestDateTime,
    secureHashValue: amwalHmacHex_(dataString, secret)
  };
  var resp = UrlFetchApp.fetch(base + '/Transaction/GetByMerchantReference', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) return null;
  return JSON.parse(resp.getContentText());
}

// ─────────────────────────────────────────────────────────────
// أدوات الورقة
// ─────────────────────────────────────────────────────────────
function amwalConfirmRow_(row, transactionId, donor) {
  amwalUpdateRow_(row.index, { status: 'confirmed', updatedAt: new Date(), transactionId: transactionId, donorJson: '' });
  donor.orderId = row.merchantReference;
  donor.txRef = transactionId;
  donor.amount = Number(row.amount);   // المبلغ من الطلب الموقَّع، لا من المتصفح
  donor.status = 'completed';
  amwalWriteDonation_(donor);
}

// إن كان مشروع Apps Script منفصلاً عن الجدول، ضع معرّف الجدول في الخاصية SHEET_ID
function amwalSpreadsheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function amwalOrdersSheet_() {
  var ss = amwalSpreadsheet_();
  var sheet = ss.getSheetByName(AMWAL_ORDERS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(AMWAL_ORDERS_SHEET);
    sheet.appendRow(AMWAL_ORDER_COLS);
  }
  return sheet;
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
    if (col >= 0) sheet.getRange(index, col + 1).setValue(fields[k]);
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
