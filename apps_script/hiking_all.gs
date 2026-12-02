// ======================================================
// 登山記錄 Apps Script
// 功能一：登山記錄 → Google 日曆 自動同步
// 功能二：裝備清單 → 登山記錄 Sheets 同步
//
// 使用方式：
//   1. 開啟登山記錄的 Google Sheets
//   2. 擴充功能 → Apps Script
//   3. 把原本所有檔案的內容全部刪掉，只保留這一個檔案
//   4. 貼上此程式碼，儲存
//   5. 執行 setupTrigger 完成日曆授權
//   6. 部署 → 新增部署 → 類型選「網頁應用程式」
//      執行身分：我自己；誰可以存取：所有人
//   7. 複製網頁應用程式網址，貼到 checklist.html 的 GEAR_SYNC_URL
// ======================================================

// ── 共用設定 ──────────────────────────────────────────
const SPREADSHEET_ID = '1A1zDSd9sfMoSenckMK7fw7fFb_pCuTEnoAQyLlBsPPs';
const SHEET_NAME     = '總表';

// ── 欄位對應 ──────────────────────────────────────────
const COL_DATE     = 1;  // A：日期
const COL_ROUTE    = 2;  // B：路線
const COL_NOTE     = 6;  // F：備註
const COL_GEAR     = 9;  // I：裝備
const COL_EVENT_ID = 10; // J：日曆事件 ID

// ── 網站密碼與待爬清單分頁 ─────────────────────────────
const SITE_PASSWORD     = '0918465721aA@';
const API_VERSION       = 'hiking-20261201-2';
const WISHLIST_SHEET_ID = 1520679199; // 待爬清單分頁的 gid

// ── 日曆設定 ──────────────────────────────────────────
const CALENDAR_NAME = '戶外';


// ======================================================
// 功能一：日曆同步
// ======================================================

/**
 * 建立觸發器：每次編輯 Sheets 時自動執行 onEditSync
 * 只需執行一次
 */
function setupTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (const t of triggers) {
    if (t.getHandlerFunction() === 'onEditSync') {
      ScriptApp.deleteTrigger(t);
    }
  }
  ScriptApp.newTrigger('onEditSync')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();
  SpreadsheetApp.getUi().alert('✅ 觸發器設定完成！之後每次編輯都會自動同步到日曆。');
}

/**
 * 每次編輯時觸發
 */
function onEditSync(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) return;
  const row = e.range.getRow();
  if (row <= 1) return;
  syncRow(sheet, row);
}

/**
 * 同步單列資料到日曆
 */
function syncRow(sheet, row) {
  const dateRaw = sheet.getRange(row, COL_DATE).getValue();
  const route   = sheet.getRange(row, COL_ROUTE).getValue().toString().trim();
  const note    = sheet.getRange(row, COL_NOTE).getValue().toString().trim();
  const eventId = sheet.getRange(row, COL_EVENT_ID).getValue().toString().trim();

  if (!dateRaw || !route) return;

  const dates = parseDate(dateRaw);
  if (!dates) {
    Logger.log(`第 ${row} 列日期格式無法解析：${dateRaw}`);
    return;
  }

  const calendar = getCalendar();
  if (!calendar) {
    Logger.log(`找不到日曆「${CALENDAR_NAME}」`);
    return;
  }

  if (eventId) {
    try {
      const existing = calendar.getEventById(eventId);
      if (existing) {
        existing.setTitle(route);
        existing.setAllDayDates(dates.start, dates.end);
        existing.setDescription(note);
        Logger.log(`第 ${row} 列已更新：${route}`);
        return;
      }
    } catch (err) {}
  }

  const event = calendar.createAllDayEvent(route, dates.start, dates.end, { description: note });
  sheet.getRange(row, COL_EVENT_ID).setValue(event.getId());
  Logger.log(`第 ${row} 列已新增：${route}`);
}

/**
 * 手動全量同步
 */
function syncAll() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  let count = 0;
  for (let row = 2; row <= lastRow; row++) {
    try { syncRow(sheet, row); count++; } catch (err) { Logger.log(`第 ${row} 列錯誤：${err}`); }
  }
  SpreadsheetApp.getUi().alert(`✅ 全量同步完成，共處理 ${count} 筆記錄。`);
}

/**
 * 解析日期
 */
function parseDate(raw) {
  if (raw instanceof Date) {
    const start = new Date(raw.getFullYear(), raw.getMonth(), raw.getDate());
    const end   = new Date(raw.getFullYear(), raw.getMonth(), raw.getDate() + 1);
    return { start, end };
  }
  const str = raw.toString().replace(/\./g, '/').trim();
  const single = str.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);
  if (single) {
    return {
      start: new Date(+single[1], +single[2] - 1, +single[3]),
      end:   new Date(+single[1], +single[2] - 1, +single[3] + 1)
    };
  }
  const sameMonth = str.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})-(\d{1,2})$/);
  if (sameMonth) {
    return {
      start: new Date(+sameMonth[1], +sameMonth[2] - 1, +sameMonth[3]),
      end:   new Date(+sameMonth[1], +sameMonth[2] - 1, +sameMonth[4] + 1)
    };
  }
  const crossMonth = str.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})-(\d{1,2})\/(\d{1,2})$/);
  if (crossMonth) {
    return {
      start: new Date(+crossMonth[1], +crossMonth[2] - 1, +crossMonth[3]),
      end:   new Date(+crossMonth[1], +crossMonth[4] - 1, +crossMonth[5] + 1)
    };
  }
  return null;
}

/**
 * 取得日曆
 */
function getCalendar() {
  const calendars = CalendarApp.getCalendarsByName(CALENDAR_NAME);
  return calendars.length > 0 ? calendars[0] : null;
}


// ======================================================
// 功能二：裝備清單同步
// ======================================================

function doGet(e) {
  e = e || { parameter: {} };
  // 可用來確認前端連到的是否為本次部署，不回傳密碼或試算表內容
  if (e.parameter.action === 'health') {
    return jsonResponse({ ok: true, version: API_VERSION });
  }
  // 讀取資料（需密碼）
  if (e.parameter.action === 'data') {
    return handleData(e);
  }
  try {
    const tripName = decodeURIComponent(e.parameter.tripName || '').trim();
    const gearText = decodeURIComponent(e.parameter.gearText || '').trim();
    const callback = e.parameter.callback || '';

    if (!tripName || !gearText) {
      return jsonpResponse({ ok: false, message: '行程名稱或裝備內容為空' }, callback);
    }

    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    if (!sheet) {
      return jsonpResponse({ ok: false, message: `找不到工作表「${SHEET_NAME}」` }, callback);
    }

    const lastRow = sheet.getLastRow();
    let targetRow = -1;

    // 比對時忽略全半形空格差異
    const normalize = s => s.replace(/\s+/g, ' ').trim();

    for (let row = 2; row <= lastRow; row++) {
      const route = sheet.getRange(row, COL_ROUTE).getValue().toString();
      if (normalize(route) === normalize(tripName)) {
        targetRow = row;
        break;
      }
    }

    if (targetRow === -1) {
      // 回傳收到的名稱方便除錯
      return jsonpResponse({ ok: false, message: `找不到行程「${tripName}」（收到的名稱長度：${tripName.length}）` }, callback);
    }

    sheet.getRange(targetRow, COL_GEAR).setValue(gearText);
    return jsonpResponse({ ok: true, message: `已成功寫入第 ${targetRow} 列（${tripName}）` }, callback);

  } catch (err) {
    return jsonpResponse({ ok: false, message: '伺服器錯誤：' + err.toString() }, e.parameter.callback || '');
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const tripName = (payload.tripName || '').trim();
    const gearText = (payload.gearText || '').trim();

    if (!tripName || !gearText) {
      return jsonResponse({ ok: false, message: '行程名稱或裝備內容為空' });
    }

    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    if (!sheet) {
      return jsonResponse({ ok: false, message: `找不到工作表「${SHEET_NAME}」` });
    }

    const lastRow = sheet.getLastRow();
    let targetRow = -1;

    for (let row = 2; row <= lastRow; row++) {
      const route = sheet.getRange(row, COL_ROUTE).getValue().toString().trim();
      if (route === tripName) {
        targetRow = row;
        break;
      }
    }

    if (targetRow === -1) {
      return jsonResponse({ ok: false, message: `找不到行程「${tripName}」，請確認名稱與登山記錄一致` });
    }

    sheet.getRange(targetRow, COL_GEAR).setValue(gearText);
    return jsonResponse({ ok: true, message: `已成功寫入第 ${targetRow} 列（${tripName}）` });

  } catch (err) {
    return jsonResponse({ ok: false, message: '伺服器錯誤：' + err.toString() });
  }
}

function handleData(e) {
  // 每個回應均附上版本，避免把「舊部署」誤判成「密碼錯誤」。
  if (String((e.parameter || {}).pw || '') !== SITE_PASSWORD) {
    return jsonResponse({ ok: false, code: 'INVALID_PASSWORD', message: '密碼不正確', version: API_VERSION });
  }
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      return jsonResponse({ ok: false, code: 'SHEET_NOT_FOUND', message: '找不到總表工作表', version: API_VERSION });
    }
    const main = sheet.getDataRange().getDisplayValues();
    let wishlist = [];
    const ws = ss.getSheets().find(sh => sh.getSheetId() === WISHLIST_SHEET_ID);
    if (ws) wishlist = ws.getDataRange().getDisplayValues();
    const notEmpty = row => row.some(c => String(c).trim() !== '');
    return jsonResponse({ ok: true, version: API_VERSION,
      main: main.filter(notEmpty), wishlist: wishlist.filter(notEmpty) });
  } catch (err) {
    console.error('handleData failed', err);
    return jsonResponse({ ok: false, code: 'DATA_ERROR',
      message: '試算表讀取失敗，請檢查 Apps Script 執行紀錄與授權', version: API_VERSION });
  }
}

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function jsonpResponse(data, callback) {
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + JSON.stringify(data) + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return jsonResponse(data);
}