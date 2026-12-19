/**
 * Tahadi booth status — Google Apps Script web app.
 * Deploy: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone.
 * The first call creates a Google Sheet "تهادي - حالة الأجنحة" in your Drive.
 * Sheet "الأجنحة": change the status column to متاح / محجوز مبدئياً / محجوز by hand.
 * Sheet "الطلبات": every booking request, with its time, in arrival order.
 */
const BOOTHS = ['م1','م2','م3','م4','م5','م6','م7','ع1','ع2','ع3','ع4','ح1','ح2','ح3','ح4'];
const S_OK = 'متاح', S_HOLD = 'محجوز مبدئياً', S_BOOKED = 'محجوز';

function book_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID'), ss;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('تهادي - حالة الأجنحة');
    props.setProperty('SHEET_ID', ss.getId());
    const sh = ss.getSheets()[0];
    sh.setName('الأجنحة');
    sh.setRightToLeft(true);
    sh.appendRow(['الجناح', 'الحالة', 'الاسم', 'الجوال', 'وقت الطلب']);
    BOOTHS.forEach(b => sh.appendRow([b, S_OK, '', '', '']));
    const rule = SpreadsheetApp.newDataValidation().requireValueInList([S_OK, S_HOLD, S_BOOKED], true).build();
    sh.getRange(2, 2, BOOTHS.length, 1).setDataValidation(rule);
    sh.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#EFE5D5');
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, 5, 140);
    const log = ss.insertSheet('الطلبات');
    log.setRightToLeft(true);
    log.appendRow(['الوقت', 'الجناح', 'الاسم', 'الجوال', 'الإنستغرام أو الموقع', 'النتيجة']);
    log.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#EFE5D5');
    log.setFrozenRows(1);
    log.setColumnWidths(1, 6, 150);
  }
  return ss;
}

function normId_(s) {
  s = String(s || '').trim()
    .replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d))
    .replace(/^[Jj]/, 'م').replace(/^[Pp]/, 'ع').replace(/^[Cc]/, 'ح');
  return s;
}

function statusJson_() {
  const v = book_().getSheetByName('الأجنحة').getDataRange().getValues(), out = {};
  for (let r = 1; r < v.length; r++) {
    const s = String(v[r][1]).trim();
    out[normId_(v[r][0])] = s === S_BOOKED ? 'booked' : s === S_HOLD ? 'hold' : 'ok';
  }
  return out;
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() { return json_(statusJson_()); }

function doPost(e) {
  let d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false }); }
  const id = normId_(d.booth);
  if (BOOTHS.indexOf(id) < 0) return json_({ ok: false });
  const clip = x => String(x || '').slice(0, 120);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let result;
  try {
    const ss = book_(), sh = ss.getSheetByName('الأجنحة'), v = sh.getDataRange().getValues();
    const now = new Date();
    result = 'الجناح غير موجود';
    for (let r = 1; r < v.length; r++) {
      if (normId_(v[r][0]) !== id) continue;
      const cur = String(v[r][1]).trim();
      if (cur === S_OK || cur === '') {
        sh.getRange(r + 1, 2, 1, 4).setValues([[S_HOLD, clip(d.name), clip(d.phone), now]]);
        result = 'أول طلب: صار محجوز مبدئياً';
      } else {
        result = 'وصل بعد غيره: الجناح كان ' + cur;
      }
      break;
    }
    ss.getSheetByName('الطلبات').appendRow([now, id, clip(d.name), clip(d.phone), clip(d.insta), result]);
  } finally { lock.releaseLock(); }
  return json_({ ok: true, status: statusJson_() });
}

/** Run this once from the editor (▶ Run) to allow access and create the sheet. */
function setup() { const ss = book_(); Logger.log(ss.getUrl()); }
