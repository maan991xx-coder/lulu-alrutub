/**
 * توقيع طلبات الدفع لبوابة أموال (AmwalPG SmartBox) على الخادم.
 *
 * الإعداد (مرة واحدة):
 * 1) افتح مشروع Apps Script المرتبط بجدول التبرعات، وأضف هذا الملف كما هو.
 * 2) من «إعدادات المشروع» ← «خصائص النص البرمجي» (Script properties) أضف:
 *      AMWAL_SECRET_KEY = المفتاح السري (Hex) من لوحة أموال
 *      AMWAL_MID        = 121966
 *      AMWAL_TID        = 530669
 * 3) في دالة doGet(e) الموجودة عندك أضف هذا السطر في أولها:
 *      if (e && e.parameter && e.parameter.action === 'sign') return handleAmwalSign_(e);
 * 4) انشر نسخة جديدة من نفس الـ Deployment (Manage deployments ← Edit ← New version)
 *    حتى يبقى رابط /exec نفسه.
 *
 * مطلوب أيضاً الملف amwal-confirm.gs في نفس المشروع (يسجّل الطلب ويؤكد الدفع).
 *
 * الرد: { ok, merchantReference, requestDateTime, amount, secureHash }
 */

var AMWAL_CURRENCY_ID = '512'; // OMR
var AMWAL_MIN_AMOUNT = 1;
var AMWAL_MAX_AMOUNT = 10000;

function handleAmwalSign_(e) {
  try {
    var props = PropertiesService.getScriptProperties();
    var secret = props.getProperty('AMWAL_SECRET_KEY');
    var mid = props.getProperty('AMWAL_MID');
    var tid = props.getProperty('AMWAL_TID');
    if (!secret || !mid || !tid) return amwalJson_({ ok: false, error: 'not configured' });

    var amount = parseFloat(e.parameter.amount);
    if (!isFinite(amount) || amount < AMWAL_MIN_AMOUNT || amount > AMWAL_MAX_AMOUNT) {
      return amwalJson_({ ok: false, error: 'invalid amount' });
    }
    var amountStr = amount.toFixed(3);

    var now = new Date();
    var requestDateTime = Utilities.formatDate(now, 'Asia/Muscat', 'yyyy-MM-dd HH:mm:ss');
    // رقم طلب يصعب تخمينه أو تكراره (أرقام فقط بعد ORD)
    var merchantReference = 'ORD' + now.getTime() + String(Math.floor(Math.random() * 1e6) + 1e6).slice(1);

    // الحقول السبعة مرتبة أبجدياً كما في وثائق أموال
    var fields = {
      Amount: amountStr,
      CurrencyId: AMWAL_CURRENCY_ID,
      MerchantId: String(mid),
      MerchantReference: merchantReference,
      RequestDateTime: requestDateTime,
      SessionToken: '',
      TerminalId: String(tid)
    };
    var dataString = Object.keys(fields).sort().map(function (k) {
      return k + '=' + fields[k];
    }).join('&');

    var secureHash = amwalHmacHex_(dataString, secret);

    // يُسجَّل الطلب والمبلغ الموقَّع حتى يتحقق منه الخادم بعد الدفع (amwal-confirm.gs)
    amwalRecordSignedOrder_(merchantReference, amountStr);

    return amwalJson_({
      ok: true,
      merchantReference: merchantReference,
      requestDateTime: requestDateTime,
      amount: amountStr,
      secureHash: secureHash
    });
  } catch (err) {
    return amwalJson_({ ok: false, error: 'server error' });
  }
}

// HMAC-SHA256 بمفتاح Hex (يُحوَّل إلى بايتات) والناتج Hex بحروف كبيرة
function amwalHmacHex_(message, hexKey) {
  var keyBytes = [];
  for (var i = 0; i < hexKey.length; i += 2) {
    var b = parseInt(hexKey.substr(i, 2), 16);
    keyBytes.push(b > 127 ? b - 256 : b);
  }
  var msgBytes = Utilities.newBlob(message).getBytes(); // UTF-8
  var sig = Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, msgBytes, keyBytes);
  return sig.map(function (x) {
    var v = (x + 256) % 256;
    return (v < 16 ? '0' : '') + v.toString(16);
  }).join('').toUpperCase();
}

function amwalJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
