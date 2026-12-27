/**
 * سكريبت ربط فورم عملاء "أروبة" مع Google Sheet وتطبيق الأندرويد "اوردرات أروبة"
 * الإصدار المحدّث: يدعم الأصناف المتعددة (اسم المنتج + العدد + الوصف + صورة مرجعية لكل صنف)
 */

const SECRET_KEY = 'aroba2026';
const NOTIFY_EMAIL = '';
const SHEET_NAME = 'طلبات أروبة';
const IMAGES_FOLDER_NAME = 'صور أوردرات أروبة';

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
  'الحالة',
  'بيانات الأصناف والصور (JSON)'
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
  } else if (sheet.getLastColumn() < HEADERS.length) {
    sheet.getRange(1, 12).setValue(HEADERS[11])
      .setFontWeight('bold')
      .setBackground('#EA1C24')
      .setFontColor('#FFFFFF');
  }
  return sheet;
}

function getOrCreateImagesFolder_() {
  const folders = DriveApp.getFoldersByName(IMAGES_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(IMAGES_FOLDER_NAME);
}

function saveBase64Image_(dataUrl, fileName) {
  try {
    if (!dataUrl || typeof dataUrl !== 'string') return '';
    const match = dataUrl.match(/^data:(image\/[a-zA-Z0-9+.\-]+);base64,(.+)$/);
    if (!match) return '';
    const mime = match[1];
    const b64 = match[2];
    const bytes = Utilities.base64Decode(b64);
    if (bytes.length > 3 * 1024 * 1024) return ''; // حد أقصى 3 ميجا للصورة الواحدة
    const blob = Utilities.newBlob(bytes, mime, fileName);
    const folder = getOrCreateImagesFolder_();
    const file = folder.createFile(blob);
    // ملاحظة: الصورة محفوظة في مجلد Google Drive الخاص بك فقط؛ لفتحها داخل التطبيق مباشرة يمكنك جعل الملف viewable بالرابط أو فتحه من Drive.
    return 'https://drive.google.com/uc?export=view&id=' + file.getId();
  } catch (_) {
    return '';
  }
}

function safeCell_(val) {
  let s = String(val === undefined || val === null ? '' : val).trim();
  if (/^[=+\-@\t\r]/.test(s)) s = "'" + s;
  return s;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    const name = safeCell_(data.name).substring(0, 120);
    const phone = safeCell_(data.phone).substring(0, 40);
    const region = safeCell_(data.region).substring(0, 80);
    const address = safeCell_(data.address).substring(0, 300);
    const location = safeCell_(data.location).substring(0, 300);
    const deliveryDate = safeCell_(data.deliveryDate).substring(0, 20);
    const categories = safeCell_(data.categories).substring(0, 250);
    let details = safeCell_(data.details).substring(0, 2000);

    const orderId = 'ARO-' + Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyMMdd-HHmmss')
      + '-' + Math.floor(100 + Math.random() * 900);
    const submittedAt = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd HH:mm');

    // معالجة الأصناف المتعددة + حفظ أي صور مرجعية داخل Google Drive
    const savedItems = [];
    if (Array.isArray(data.items)) {
      for (let i = 0; i < Math.min(data.items.length, 20); i++) {
        const raw = data.items[i] || {};
        const itemName = safeCell_(raw.name).substring(0, 120);
        const itemQty = safeCell_(raw.quantity || '1').substring(0, 30);
        const itemDesc = safeCell_(raw.description).substring(0, 600);
        let imageUrl = '';
        if (raw.imageData) {
          imageUrl = saveBase64Image_(raw.imageData, orderId + '_item' + (i + 1) + '.jpg');
        }
        if (itemName || itemDesc || imageUrl) {
          savedItems.push({
            name: itemName,
            quantity: itemQty || '1',
            description: itemDesc,
            imageUrl: imageUrl
          });
        }
      }
    }

    if (!details && savedItems.length > 0) {
      details = savedItems.map((it, idx) =>
        (idx + 1) + ') ' + it.name + ' (العدد: ' + it.quantity + ')' +
        (it.description ? ' — ' + it.description : '') +
        (it.imageUrl ? ' [صورة مرجعية]' : '')
      ).join('\n');
    }

    if (!name || !phone || (!details && savedItems.length === 0)) {
      return jsonOut_({ ok: false, error: 'missing_required_fields' });
    }

    const sheet = getOrCreateSheet_();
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
      'جديد',
      savedItems.length > 0 ? JSON.stringify(savedItems) : ''
    ]);

    if (NOTIFY_EMAIL && NOTIFY_EMAIL.indexOf('@') > 0) {
      try {
        MailApp.sendEmail({
          to: NOTIFY_EMAIL,
          subject: '🎂 أوردر جديد من فورم أروبة: ' + name + ' (' + orderId + ')',
          body: 'الاسم: ' + name + '\nالتليفون: ' + phone + '\nالمنطقة: ' + region +
                '\nالعنوان: ' + address + (location ? '\nاللوكيشن: ' + location : '') +
                '\nتاريخ التسليم: ' + deliveryDate +
                '\nالأصناف:\n' + details
        });
      } catch (_) {}
    }

    return jsonOut_({ ok: true, id: orderId });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  if (!SECRET_KEY || String(params.key || '') !== SECRET_KEY) {
    return jsonOut_({ ok: false, error: 'unauthorized' });
  }
  const sheet = getOrCreateSheet_();
  const rows = sheet.getDataRange().getValues();
  const action = String(params.action || '');

  if (action === 'ping') return jsonOut_({ ok: true, totalRows: Math.max(0, rows.length - 1) });

  if (action === 'pending') {
    const orders = [];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      const status = String(r[10] || '').trim();
      if (status === '' || status === 'جديد') {
        const d = r[7] instanceof Date
          ? Utilities.formatDate(r[7], 'Africa/Cairo', 'yyyy-MM-dd')
          : String(r[7] || '').trim();
        let items = [];
        const rawItemsJson = String(r[11] || '').trim();
        if (rawItemsJson.startsWith('[')) {
          try { items = JSON.parse(rawItemsJson); } catch (_) {}
        }
        orders.push({
          id: String(r[0] || ''), submittedAt: String(r[1] || ''),
          name: String(r[2] || ''), phone: String(r[3] || ''),
          region: String(r[4] || ''), address: String(r[5] || ''),
          location: String(r[6] || ''), deliveryDate: d,
          categories: String(r[8] || ''), details: String(r[9] || ''),
          items: items
        });
      }
    }
    return jsonOut_({ ok: true, orders: orders });
  }

  if (action === 'mark_imported') {
    const targetId = String(params.id || '').trim();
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
