import{H as e,V as t,x as n}from"./index-15tGkkZ0.js";function r(e){let t=e.trim();if(!t)return null;let n=t.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);return n&&n[1]?n[1]:/^[a-zA-Z0-9-_]{20,128}$/.test(t)?t:null}function i(e){return`https://docs.google.com/spreadsheets/d/${e}/edit`}var a=[`رقم التتبع`,`تاريخ الطلب`,`حالة الطلب`,`اسم العميل`,`رقم الهاتف`,`المحافظة`,`العنوان`,`رابط اللوكيشن`,`عدد القطع`,`ملخص المنتجات`,`رسالة كارت الإهداء`,`صور مرفقة`,`طريقة الدفع`,`حالة الدفع`,`الإجمالي (ج.م)`,`آخر تحديث / ملاحظة الورشة`];function o(e){let t=e.createdAt?.seconds;if(!t)return`الآن`;try{return new Date(t*1e3).toLocaleString(`ar-EG`,{year:`numeric`,month:`2-digit`,day:`2-digit`,hour:`2-digit`,minute:`2-digit`})}catch{return``}}function s(e){return e===`paid`?`مدفوع`:e===`refunded`?`مسترد`:`عند الاستلام`}function c(n,r){return n.map(n=>{let i=r[n.id]||[],a=i.filter(e=>e.giftWrap).map(e=>e.giftCardMessage?.trim()?`${e.productTitle}: ${e.giftCardMessage.trim()}`:`${e.productTitle}: تغليف هدية`).join(` | `),c=i.some(e=>e.hasUploadedPhoto)?i.filter(e=>e.hasUploadedPhoto).map(e=>e.photoFileName||`صورة مرفوعة`).join(`، `):i.length>0?`بدون صورة`:`راجع لوحة الطلبات`;return[n.trackingCode,o(n),t[n.status]?.label||n.status,n.customerName,n.customerPhone,n.city,n.shippingAddress,n.locationUrl||`—`,String(n.itemsCount),n.productSummary,a||`—`,c,e[n.paymentMethod]||n.paymentMethod,s(n.paymentStatus),String(n.total),n.workshopNote||``]})}function l(n,r=[]){let i=r.filter(e=>e.giftWrap).map(e=>e.giftCardMessage?.trim()?`${e.productTitle}: ${e.giftCardMessage.trim()}`:`${e.productTitle}: تغليف هدية`).join(` | `),a=r.some(e=>e.hasUploadedPhoto)?r.filter(e=>e.hasUploadedPhoto).map(e=>e.photoFileName||`صورة مرفوعة`).join(`، `):r.length>0?`بدون صورة`:`—`;return{trackingCode:n.trackingCode,createdAt:o(n),statusCode:n.status,statusLabel:t[n.status]?.label||n.status,customerName:n.customerName,customerPhone:n.customerPhone,city:n.city,shippingAddress:n.shippingAddress,locationUrl:n.locationUrl||`—`,itemsCount:n.itemsCount,productSummary:n.productSummary,giftNotes:i||`—`,photoSummary:a,paymentMethod:n.paymentMethodLabel||e[n.paymentMethod]||n.paymentMethod,paymentStatus:s(n.paymentStatus),total:n.total,workshopNote:n.workshopNote||``}}async function u(e){try{let{data:t,error:r}=await n.functions.invoke(`sheets-sync`,{body:e});return r?{ok:!1,error:r.message||`فشل التحديث التلقائي للشيت`}:t||{ok:!0}}catch(e){return console.warn(`Auto sheet sync skipped:`,e),{ok:!1,error:`تعذّر الاتصال بخدمة المزامنة التلقائية`}}}var d=`const HEADERS = [
  'رقم التتبع', 'تاريخ الطلب', 'حالة الطلب', 'اسم العميل', 'رقم الهاتف',
  'المحافظة', 'العنوان', 'رابط اللوكيشن', 'عدد القطع', 'ملخص المنتجات',
  'رسالة كارت الإهداء', 'صور مرفقة', 'طريقة الدفع', 'حالة الدفع',
  'الإجمالي (ج.م)', 'آخر تحديث / ملاحظة الورشة'
];

// اضغط Run على هذه الدالة فقط لتجهيز عناوين الشيت ومنح الصلاحيات أول مرة
function setupSheet() {
  const sheet = ensureSheet();
  Logger.log('تم تجهيز شيت الطلبيات بنجاح: ' + sheet.getName());
  return 'OK';
}

function doGet() {
  return ContentService.createTextOutput(
    JSON.stringify({ ok: true, service: 'Customize Orders Auto-Sync Webhook' })
  ).setMimeType(ContentService.MimeType.JSON);
}

function toRow(order) {
  const o = order || {};
  return [
    o.trackingCode || '', o.createdAt || '', o.statusLabel || '',
    o.customerName || '', o.customerPhone || '', o.city || '',
    o.shippingAddress || '', o.locationUrl || '—', o.itemsCount || 1,
    o.productSummary || '', o.giftNotes || '—', o.photoSummary || '—',
    o.paymentMethod || '', o.paymentStatus || '', o.total || 0,
    o.workshopNote || ''
  ];
}

function ensureSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets()[0];
  sheet.setRightToLeft(true);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = ensureSheet();
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);

    if (body.action === 'sync_all' && Array.isArray(body.orders)) {
      sheet.clearContents();
      const rows = [HEADERS].concat(body.orders.map(toRow));
      sheet.getRange(1, 1, rows.length, HEADERS.length).setValues(rows);
      sheet.setFrozenRows(1);
      return ContentService.createTextOutput(JSON.stringify({ ok: true, count: body.orders.length }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (body.action === 'delete_order' && body.trackingCode) {
      const data = sheet.getDataRange().getValues();
      for (let i = data.length - 1; i >= 1; i--) {
        if (String(data[i][0]).trim() === String(body.trackingCode).trim()) {
          sheet.deleteRow(i + 1);
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ ok: true, deleted: body.trackingCode }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (body.action === 'upsert_order' && body.order) {
      const rowValues = toRow(body.order);
      const data = sheet.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === String(body.order.trackingCode).trim()) {
          foundRow = i + 1;
          break;
        }
      }
      if (foundRow > 0) {
        sheet.getRange(foundRow, 1, 1, HEADERS.length).setValues([rowValues]);
      } else {
        sheet.appendRow(rowValues);
      }
      return ContentService.createTextOutput(JSON.stringify({ ok: true, trackingCode: body.order.trackingCode }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}`;export{i as a,c as i,a as n,r as o,l as r,u as s,d as t};