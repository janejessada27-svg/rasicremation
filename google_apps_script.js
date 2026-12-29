/**
 * Google Apps Script Web App สำหรับเก็บฐานข้อมูลของระบบบริหารเงินฌาปนกิจ
 * วิธีใช้:
 * 1. สร้าง Google Sheets ใหม่ 1 ไฟล์
 * 2. ไปที่ Extensions -> Apps Script แล้ววางโค้ดนี้ลงไป
 * 3. กด Deploy -> New deployment -> Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. คัดลอก Web App URL ไปใส่ในเมนู 10. สำรองและกู้คืนข้อมูล ของหน้าเว็บ
 */

const SHEET_NAME = 'DatabaseStore';

function getStoreSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['syncKey', 'updatedAt', 'payloadJson']);
  }
  return sheet;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const syncKey = (e && e.parameter && e.parameter.syncKey) ? String(e.parameter.syncKey) : 'rasi_club_main';
    const sheet = getStoreSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return jsonResponse_({ ok: true, data: null });
    }

    const rows = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][0]) === syncKey) {
        const parsed = rows[i][2] ? JSON.parse(String(rows[i][2])) : null;
        return jsonResponse_({ ok: true, updatedAt: rows[i][1], data: parsed });
      }
    }
    return jsonResponse_({ ok: true, data: null });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const syncKey = String(body.syncKey || 'rasi_club_main');
    const updatedAt = String(body.updatedAt || new Date().toISOString());
    const payloadJson = JSON.stringify(body.data || {});

    const sheet = getStoreSheet_();
    const lastRow = sheet.getLastRow();
    let targetRow = -1;

    if (lastRow >= 2) {
      const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < keys.length; i++) {
        if (String(keys[i][0]) === syncKey) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (targetRow > 0) {
      sheet.getRange(targetRow, 1, 1, 3).setValues([[syncKey, updatedAt, payloadJson]]);
    } else {
      sheet.appendRow([syncKey, updatedAt, payloadJson]);
    }

    return jsonResponse_({ ok: true, updatedAt: updatedAt });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}