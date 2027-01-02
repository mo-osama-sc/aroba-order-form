/**
 * سكريبت ربط فورم عملاء "أروبة" مع Google Sheet وتطبيق الأندرويد "اوردرات أروبة"
 * الإصدار المحدّث: يدعم الأصناف المتعددة + حفظ الصور المرجعية في Google Drive
 * وتحميلها بشكل خاص وآمن داخل التطبيق عبر SECRET_KEY (بدون مشاركة الصور للعامة!)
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
  'بيانات الأصناف والصور (JSON)',
  'روابط الصور المرجعية'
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
  } else {
    for (let col = 12; col <= HEADERS.length; col++) {
      if (!String(sheet.getRange(1, col).getValue() || '').trim()) {
        sheet.getRange(1, col).setValue(HEADERS[col - 1])
          .setFontWeight('bold')
          .setBackground('#EA1C24')
          .setFontColor('#FFFFFF');
      }
    }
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
    if (!dataUrl || typeof dataUrl !== 'string') return { error: 'empty_data' };
    const match = dataUrl.match(/^data:(image\/[a-zA-Z0-9+.\-]+);base64,(.+)$/);
    if (!match) return { error: 'invalid_data_url' };
    const mime = match[1];
    const b64 = match[2];
    const bytes = Utilities.base64Decode(b64);
    if (bytes.length > 3 * 1024 * 1024) return { error: 'image_too_large' };
    const blob = Utilities.newBlob(bytes, mime, fileName);
    const folder = getOrCreateImagesFolder_();
    const file = folder.createFile(blob);
    const fileId = file.getId();
    return {
      fileId: fileId,
      viewUrl: 'https://drive.google.com/file/d/' + fileId + '/view',
      directUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1200'
    };
  } catch (err) {
    return { error: String(err) };
  }
}

/** شغّل الدالة دي مرة واحدة فقط من زر Run في Apps Script لتفعيل صلاحية Google Drive وتجهيز الشيت */
function testDrivePermission() {
  getOrCreateSheet_();
  const folder = getOrCreateImagesFolder_();
  Logger.log('OK - Images folder ready: ' + folder.getName() + ' (' + folder.getUrl() + ')');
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

function extractDriveFileId_(input) {
  if (!input) return '';
  const s = String(input).trim();
  if (/^[a-zA-Z0-9_\-]{20,}$/.test(s)) return s;
  const m1 = s.match(/[?&]id=([a-zA-Z0-9_\-]+)/);
  if (m1) return m1[1];
  const m2 = s.match(/\/d\/([a-zA-Z0-9_\-]+)/);
  if (m2) return m2[1];
  return '';
}

/** توليد رقم أوردر بسيط ومتسلسل مثل: AROBA-0001, AROBA-0002 ... */
function nextOrderId_(sheet) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const props = PropertiesService.getScriptProperties();
    let last = Number(props.getProperty('LAST_ORDER_SEQ') || '0');
    if (isNaN(last) || last < 0) last = 0;

    // تأكد أن الرقم الجديد لا يكرر أي رقم AROBA- موجود مسبقاً في الشيت
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        const m = String(ids[i][0] || '').trim().match(/^AROBA\s*-\s*(\d+)$/i);
        if (m) {
          const n = parseInt(m[1], 10);
          if (!isNaN(n) && n > last) last = n;
        }
      }
    }

    const next = last + 1;
    props.setProperty('LAST_ORDER_SEQ', String(next));
    return 'AROBA - ' + String(next).padStart(3, '0');
  } finally {
    lock.releaseLock();
  }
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

    const sheet = getOrCreateSheet_();
    const orderId = nextOrderId_(sheet);
    const submittedAt = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd HH:mm');

    const savedItems = [];
    const viewLinks = [];
    const imageErrors = [];
    if (Array.isArray(data.items)) {
      for (let i = 0; i < Math.min(data.items.length, 20); i++) {
        const raw = data.items[i] || {};
        const itemName = safeCell_(raw.name).substring(0, 120);
        const itemQty = safeCell_(raw.quantity || '1').substring(0, 30);
        const itemDesc = safeCell_(raw.description).substring(0, 600);
        let imageUrl = '';
        let imageId = '';
        if (raw.imageData) {
          const saved = saveBase64Image_(raw.imageData, orderId + '_item' + (i + 1) + '.jpg');
          if (saved && saved.fileId) {
            imageId = saved.fileId;
            imageUrl = saved.viewUrl;
            viewLinks.push('صنف ' + (i + 1) + ': ' + saved.viewUrl);
          } else if (saved && saved.error) {
            imageErrors.push('صنف ' + (i + 1) + ': ' + saved.error);
          }
        }
        if (itemName || itemDesc || imageUrl) {
          savedItems.push({
            name: itemName,
            quantity: itemQty || '1',
            description: itemDesc,
            imageId: imageId,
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
      savedItems.length > 0 ? JSON.stringify(savedItems) : '',
      viewLinks.length > 0 ? viewLinks.join('\n') : (imageErrors.length > 0 ? 'خطأ حفظ الصورة: ' + imageErrors.join(' | ') : '')
    ]);

    // إرسال إشعار Push فوري (خلال ثانية واحدة) لتطبيق اوردرات أروبة حتى لو الموبايل مقفول
    try {
      UrlFetchApp.fetch('https://aroba-push-relay-922756609373.europe-west1.run.app/notify', {
        method: 'post',
        contentType: 'application/json',
        muteHttpExceptions: true,
        payload: JSON.stringify({
          secret: SECRET_KEY,
          externalId: orderId,
          name: name,
          region: region,
          deliveryDate: deliveryDate
        })
      });
    } catch (_) {}

    if (NOTIFY_EMAIL && NOTIFY_EMAIL.indexOf('@') > 0) {
      try {
        MailApp.sendEmail({
          to: NOTIFY_EMAIL,
          subject: '🎂 أوردر جديد من فورم أروبة: ' + name + ' (' + orderId + ')',
          body: 'الاسم: ' + name + '\nالتليفون: ' + phone + '\nالمنطقة: ' + region +
                '\nالعنوان: ' + address + (location ? '\nاللوكيشن: ' + location : '') +
                '\nتاريخ التسليم: ' + deliveryDate +
                '\nالأصناف:\n' + details +
                (viewLinks.length > 0 ? '\n\nالصور المرجعية:\n' + viewLinks.join('\n') : '')
        });
      } catch (_) {}
    }

    return jsonOut_({ ok: true, id: orderId, imagesSaved: viewLinks.length, imageErrors: imageErrors });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  if (!SECRET_KEY || String(params.key || '') !== SECRET_KEY) {
    return jsonOut_({ ok: false, error: 'unauthorized' });
  }
  const action = String(params.action || '');

  // جلب صورة مرجعية بشكل خاص وآمن داخل التطبيق باستخدام SECRET_KEY
  if (action === 'image') {
    try {
      const fileId = extractDriveFileId_(params.id || params.url || '');
      if (!fileId) return jsonOut_({ ok: false, error: 'missing_file_id' });
      const file = DriveApp.getFileById(fileId);
      const blob = file.getBlob();
      const b64 = Utilities.base64Encode(blob.getBytes());
      return jsonOut_({
        ok: true,
        mimeType: blob.getContentType() || 'image/jpeg',
        base64: b64
      });
    } catch (err) {
      return jsonOut_({ ok: false, error: String(err) });
    }
  }

  const sheet = getOrCreateSheet_();
  const rows = sheet.getDataRange().getValues();

  if (action === 'ping') {
    return jsonOut_({ ok: true, totalRows: Math.max(0, rows.length - 1), supportsImages: true });
  }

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
          try {
            items = JSON.parse(rawItemsJson).map(it => {
              const id = it.imageId || extractDriveFileId_(it.imageUrl || '');
              return {
                name: it.name || '',
                quantity: it.quantity || '1',
                description: it.description || '',
                imageId: id,
                imageUrl: it.imageUrl || (id ? 'https://drive.google.com/file/d/' + id + '/view' : '')
              };
            });
          } catch (_) {}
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
