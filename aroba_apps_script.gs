/**
 * سكريبت ربط فورم عملاء "أروبة" مع Google Sheet وتطبيق الأندرويد "اوردرات أروبة"
 *
 * خطوات التثبيت (مرة واحدة فقط - مجاني 100%):
 * 1. افتح Google Sheet جديد: https://sheets.new  وسمّيه: "طلبات عملاء أروبة"
 * 2. من القائمة العلوية: Extensions (الإضافات) -> Apps Script
 * 3. امسح أي كود موجود والصق هذا الكود بالكامل، ثم غيّر قيمة SECRET_KEY برمز سري خاص بك
 * 4. اضغط Save (حفظ) ثم Deploy (نشر) -> New deployment (نشر جديد)
 *    - Type: Web app (تطبيق ويب)
 *    - Execute as: Me (أنا)
 *    - Who has access: Anyone (أي شخص)
 * 5. انسخ رابط الـ Web App الذي ينتهي بـ /exec وضعه داخل تطبيق "اوردرات أروبة"
 *    (في إعدادات: المناطق والإشعارات -> مزامنة Google Sheet) + نفس الـ SECRET_KEY.
 */

// ⚠️ غيّر هذا الرمز السري برقم/كلمة سر خاصة بك وضع نفس القيمة في التطبيق:
const SECRET_KEY = 'CHANGE_ME_AROBA_2026';

// اختياري: ضع بريدك الإلكتروني لو تحب يوصلك إيميل عند كل طلب جديد (أو سيبه فاضي '')
const NOTIFY_EMAIL = '';

const SHEET_NAME = 'طلبات أروبة';

const HEADERS = [
  'رقم الطلب',
  'وقت الإرسال',
  'الاسم',
  'التليفون',
  'المنطقة',
  'العنوان',
  'اللوكيشن (GPS)',
  'تاريخ التسليم',
  'الأصناف',
  'تفاصيل الأوردر',
  'الحالة'
];

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#EA1C24')
      .setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
    sheet.setRightToLeft(true);
  }
  return sheet;
}

/** منع حقن المعادلات في Google Sheet (أمان مهم جداً) */
function safeCell_(val) {
  let s = String(val === undefined || val === null ? '' : val).trim();
  if (/^[=+\-@\t\r]/.test(s)) {
    s = "'" + s;
  }
  return s;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** استقبال طلب أوردر جديد من صفحة العملاء (مفتوح للإضافة فقط — لا يكشف أي بيانات) */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const name = safeCell_(data.name).substring(0, 120);
    const phone = safeCell_(data.phone).substring(0, 40);
    const region = safeCell_(data.region).substring(0, 80);
    const address = safeCell_(data.address).substring(0, 300);
    const location = safeCell_(data.location).substring(0, 300);
    const deliveryDate = safeCell_(data.deliveryDate).substring(0, 20);
    const categories = safeCell_(data.categories).substring(0, 200);
    const details = safeCell_(data.details).substring(0, 1500);

    if (!name || !phone || !details) {
      return jsonOut_({ ok: false, error: 'missing_required_fields' });
    }

    const sheet = getOrCreateSheet_();
    const orderId = 'ARO-' + Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyMMdd-HHmmss')
      + '-' + Math.floor(100 + Math.random() * 900);
    const submittedAt = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd HH:mm');

    sheet.appendRow([
      orderId,
      submittedAt,
      name,
      phone,
      region,
      address,
      location,
      deliveryDate,
      categories,
      details,
      'جديد'
    ]);

    if (NOTIFY_EMAIL && NOTIFY_EMAIL.indexOf('@') > 0) {
      try {
        MailApp.sendEmail({
          to: NOTIFY_EMAIL,
          subject: '🎂 أوردر جديد من فورم أروبة: ' + name + ' (' + orderId + ')',
          body:
            'الاسم: ' + name + '\n' +
            'التليفون: ' + phone + '\n' +
            'المنطقة: ' + region + '\n' +
            'العنوان: ' + address + '\n' +
            (location ? 'اللوكيشن: ' + location + '\n' : '') +
            'تاريخ التسليم: ' + deliveryDate + '\n' +
            'الأصناف: ' + categories + '\n' +
            'التفاصيل:\n' + details + '\n\n' +
            'افتح تطبيق "اوردرات أروبة" لاستلامه تلقائياً وإكمال التسعير.'
        });
      } catch (_) {}
    }

    return jsonOut_({ ok: true, id: orderId });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

/** قراءة الطلبات الجديدة أو تعليمها كـ "تم الاستيراد" — محمي بـ SECRET_KEY فقط */
function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const action = String(params.action || '');
  const key = String(params.key || '');

  if (!SECRET_KEY || key !== SECRET_KEY) {
    return jsonOut_({ ok: false, error: 'unauthorized' });
  }

  const sheet = getOrCreateSheet_();
  const rows = sheet.getDataRange().getValues();

  if (action === 'ping') {
    return jsonOut_({ ok: true, totalRows: Math.max(0, rows.length - 1) });
  }

  if (action === 'pending') {
    const orders = [];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      const status = String(r[10] || '').trim();
      if (status === '' || status === 'جديد') {
        orders.push({
          id: String(r[0] || ''),
          submittedAt: String(r[1] || ''),
          name: String(r[2] || ''),
          phone: String(r[3] || ''),
          region: String(r[4] || ''),
          address: String(r[5] || ''),
          location: String(r[6] || ''),
          deliveryDate: formatDateCell_(r[7]),
          categories: String(r[8] || ''),
          details: String(r[9] || '')
        });
      }
    }
    return jsonOut_({ ok: true, orders: orders });
  }

  if (action === 'mark_imported') {
    const targetId = String(params.id || '').trim();
    if (!targetId) return jsonOut_({ ok: false, error: 'missing_id' });

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === targetId) {
        sheet.getRange(i + 1, 11).setValue('تم الاستيراد ✓');
        return jsonOut_({ ok: true, id: targetId });
      }
    }
    return jsonOut_({ ok: false, error: 'not_found' });
  }

  return jsonOut_({ ok: false, error: 'unknown_action' });
}

function formatDateCell_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Africa/Cairo', 'yyyy-MM-dd');
  }
  return String(val).trim();
}
