/**
 * 善行日誌・每日打卡與統計 — Google Apps Script 後端 API（v1.0）
 *
 * 功能：
 * 1. 自動維護 `Config_Deeds`（固定善行設定）與 `Daily_Records`（每日打卡＋隨喜筆記）兩張資料工作表。
 * 2. 支援網站端按下「產生本月 Google Sheet 表格」自動建立／更新格式化的月報表（如 `2026年12月`），
 *    完全參考「2021善行記錄」月表格結構（分類合併表頭、深藍月份格、總和列公式、週末柔橘底、藍底每日總數）。
 * 3. 支援網站端按下「產生年度 Google Sheet 表格」自動建立／更新格式化的年報表（如 `2026年度總和`），
 *    包含黃底年度總和公式（=SUM）與一月至十二月各善行彙整。
 *
 * 部署步驟：
 * 1. 開啟您的 Google 試算表 →「擴充功能」→「Apps Script」。
 * 2. 全選貼入本檔案內容並儲存（Ctrl+S）。
 * 3. 點右上角「部署」→「新增部署作業」→ 選「網路應用程式」：
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 4. 複製產生的「部署作業 ID」（或完整的 /exec 網址）貼至網站「善行與設定 → GAS 設定」即可！
 */

const SHEET_DEEDS = 'Config_Deeds';
const SHEET_RECORDS = 'Daily_Records';

const DEED_HEADERS = [
  'id', 'name', 'category', 'mode', 'unit',
  'quick_steps_json', 'placeholder', 'active', 'sort_order', 'updated_at'
];

const RECORD_HEADERS = [
  'date', 'entries_json', 'journal', 'done_count', 'updated_at'
];

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrInitSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#CFE2F3')
      .setFontWeight('bold');
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function colToLetter_(colNum) {
  let letter = '';
  let n = colNum;
  while (n > 0) {
    const rem = (n - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    n = Math.floor((n - 1) / 26);
  }
  return letter;
}

function formatDateKey_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(val || '').trim().slice(0, 10);
}

/**
 * GET ?action=pull : 讀取雲端善行設定與所有每日紀錄
 */
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const deedsSheet = getOrInitSheet_(SHEET_DEEDS, DEED_HEADERS);
    const recordsSheet = getOrInitSheet_(SHEET_RECORDS, RECORD_HEADERS);

    const deeds = readDeeds_(deedsSheet);
    const records = readRecords_(recordsSheet);

    return jsonResponse_({
      ok: true,
      version: '1.0',
      spreadsheetName: ss.getName(),
      spreadsheetUrl: ss.getUrl(),
      deeds,
      records
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

/**
 * POST :
 * - action = 'sync' / 'full_sync'      : 同步善行設定與每日打卡紀錄
 * - action = 'generate_monthly_sheet'  : 產生／更新指定月份的格式化 Google Sheet 報表
 * - action = 'generate_annual_sheet'   : 產生／更新指定年份的「年度總和」格式化報表
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = payload.action || 'sync';

    if (action === 'generate_monthly_sheet') {
      return handleGenerateMonthlySheet_(payload);
    }

    if (action === 'generate_annual_sheet') {
      return handleGenerateAnnualSheet_(payload);
    }

    // 同步善行設定與每日打卡紀錄
    const deedsSheet = getOrInitSheet_(SHEET_DEEDS, DEED_HEADERS);
    const recordsSheet = getOrInitSheet_(SHEET_RECORDS, RECORD_HEADERS);

    if (Array.isArray(payload.deeds)) {
      replaceAllDeeds_(deedsSheet, payload.deeds);
    }

    if (Array.isArray(payload.records) && payload.records.length > 0) {
      upsertRecords_(recordsSheet, payload.records);
    }

    return jsonResponse_({
      ok: true,
      syncedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

// ==================== 資料讀寫輔助 ====================
function readDeeds_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, DEED_HEADERS.length).getValues();
  const list = [];
  values.forEach((row, idx) => {
    const id = String(row[0] || '').trim();
    if (!id) return;
    let quickSteps = [];
    try {
      const parsed = JSON.parse(row[5] || '[]');
      if (Array.isArray(parsed)) quickSteps = parsed;
    } catch (_) {}
    list.push({
      id,
      name: String(row[1] || ''),
      category: String(row[2] || ''),
      mode: String(row[3] || 'boolean'),
      unit: String(row[4] || ''),
      quickSteps,
      placeholder: String(row[6] || ''),
      active: row[7] !== false && String(row[7]).toUpperCase() !== 'FALSE',
      sortOrder: Number(row[8]) || idx + 1
    });
  });
  return list;
}

function readRecords_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, RECORD_HEADERS.length).getValues();
  const list = [];
  values.forEach((row) => {
    const dateKey = formatDateKey_(row[0]);
    if (!dateKey) return;
    let entries = {};
    try {
      const parsed = JSON.parse(row[1] || '{}');
      if (parsed && typeof parsed === 'object') entries = parsed;
    } catch (_) {}
    list.push({
      date: dateKey,
      entries,
      journal: String(row[2] || ''),
      done_count: Number(row[3]) || 0,
      updated_at: String(row[4] || '')
    });
  });
  return list;
}

function replaceAllDeeds_(sheet, deeds) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, DEED_HEADERS.length).clearContent();
  }
  if (!deeds || deeds.length === 0) return;

  const nowIso = new Date().toISOString();
  const rows = deeds.map((d, idx) => [
    String(d.id || ''),
    String(d.name || ''),
    String(d.category || ''),
    String(d.mode || 'boolean'),
    String(d.unit || ''),
    JSON.stringify(Array.isArray(d.quickSteps) ? d.quickSteps : []),
    String(d.placeholder || ''),
    d.active !== false,
    Number(d.sortOrder) || idx + 1,
    nowIso
  ]);
  sheet.getRange(2, 1, rows.length, DEED_HEADERS.length).setValues(rows);
}

function upsertRecords_(sheet, records) {
  const lastRow = sheet.getLastRow();
  const dateToRow = {};

  if (lastRow > 1) {
    const existingDates = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    existingDates.forEach((r, idx) => {
      const key = formatDateKey_(r[0]);
      if (key) dateToRow[key] = idx + 2;
    });
  }

  const newRows = [];
  records.forEach((rec) => {
    const dateKey = formatDateKey_(rec.date);
    if (!dateKey) return;
    const rowArr = [
      dateKey,
      JSON.stringify(rec.entries || {}),
      String(rec.journal || ''),
      Number(rec.done_count) || 0,
      String(rec.updated_at || new Date().toISOString())
    ];
    const rowNum = dateToRow[dateKey];
    if (rowNum) {
      const rng = sheet.getRange(rowNum, 1, 1, RECORD_HEADERS.length);
      sheet.getRange(rowNum, 1).setNumberFormat('@');
      rng.setValues([rowArr]);
    } else {
      newRows.push(rowArr);
      dateToRow[dateKey] = lastRow + newRows.length;
    }
  });

  if (newRows.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, newRows.length, 1).setNumberFormat('@');
    sheet.getRange(startRow, 1, newRows.length, RECORD_HEADERS.length).setValues(newRows);
  }
}

// ==================== 產生月報表（參考 2021善行記錄「7」工作表） ====================
function handleGenerateMonthlySheet_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const year = Number(payload.year);
  const month = Number(payload.month);
  const deeds = Array.isArray(payload.deeds) ? payload.deeds : [];
  const days = Array.isArray(payload.days) ? payload.days : [];

  if (!year || !month || deeds.length === 0) {
    return jsonResponse_({ ok: false, error: '缺少月份或固定善行設定資料' });
  }

  const sheetName = year + '年' + month + '月';
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName, 0);
  } else {
    sheet.getRange(1, 1, Math.max(1, sheet.getMaxRows()), Math.max(1, sheet.getMaxColumns())).breakApart();
    sheet.clear();
  }

  const deedStartCol = 4; // D欄起
  const deedCount = deeds.length;
  const lastDeedCol = deedStartCol + deedCount - 1;
  const journalCol = lastDeedCol + 1;
  const totalCols = journalCol;
  const firstDataRow = 4;
  const lastDataRow = firstDataRow + days.length - 1;
  const totalRows = lastDataRow;

  // 先將文字模式欄與筆記欄設為純文字，避免如 "3-1" 被試算表轉成日期
  deeds.forEach((d, idx) => {
    if (d.mode === 'text') {
      sheet.getRange(firstDataRow, deedStartCol + idx, days.length, 1).setNumberFormat('@');
    }
  });
  sheet.getRange(firstDataRow, journalCol, days.length, 1).setNumberFormat('@');

  // 第 1 列：分類群組表頭
  const row1 = new Array(totalCols).fill('');
  row1[0] = '月份';
  row1[journalCol - 1] = '筆記';

  // 計算連續相同分類以供合併儲存格
  const mergeRanges = [];
  let spanStart = 0;
  for (let i = 0; i < deedCount; i += 1) {
    const cat = String(deeds[i].category || '').trim();
    const nextCat = i + 1 < deedCount ? String(deeds[i + 1].category || '').trim() : null;
    if (i === spanStart) {
      row1[deedStartCol - 1 + i] = cat;
    }
    if (cat !== nextCat) {
      if (cat && i > spanStart) {
        mergeRanges.push([1, deedStartCol + spanStart, 1, i - spanStart + 1]);
      }
      spanStart = i + 1;
    }
  }

  // 第 2 列：月份數字 + 各善行名稱
  const row2 = new Array(totalCols).fill('');
  row2[0] = month;
  row2[1] = '星期';
  row2[2] = '當日';
  deeds.forEach((d, idx) => {
    row2[deedStartCol - 1 + idx] = d.name;
  });
  row2[journalCol - 1] = '心情／善行筆記';

  // 第 3 列：各項總和公式
  const row3 = new Array(totalCols).fill('');
  row3[2] = '總和';
  deeds.forEach((d, idx) => {
    const colLetter = colToLetter_(deedStartCol + idx);
    if (d.mode === 'text') {
      // 文字模式：有資料即算有做 -> COUNTA
      row3[deedStartCol - 1 + idx] = '=COUNTA(' + colLetter + firstDataRow + ':' + colLetter + lastDataRow + ')';
    } else {
      // 有做/沒做(1) 與 做了幾次(數值) -> SUM
      row3[deedStartCol - 1 + idx] = '=SUM(' + colLetter + firstDataRow + ':' + colLetter + lastDataRow + ')';
    }
  });
  const journalColLetter = colToLetter_(journalCol);
  row3[journalCol - 1] = '=COUNTA(' + journalColLetter + firstDataRow + ':' + journalColLetter + lastDataRow + ')';

  // 第 4 列起：每日打卡資料
  const firstDeedLetter = colToLetter_(deedStartCol);
  const lastDeedLetter = colToLetter_(lastDeedCol);
  const dataRows = days.map((d, idx) => {
    const rowNum = firstDataRow + idx;
    const row = new Array(totalCols).fill('');
    row[0] = new Date(year, month - 1, d.day);
    row[1] = d.weekday || '';
    row[2] = '=COUNTA(' + firstDeedLetter + rowNum + ':' + lastDeedLetter + rowNum + ')';
    deeds.forEach((deed, dIdx) => {
      const v = d.values ? d.values[deed.id] : '';
      row[deedStartCol - 1 + dIdx] = (v === undefined || v === null) ? '' : v;
    });
    row[journalCol - 1] = d.journal || '';
    return row;
  });

  // 一次寫入整張表
  const allRows = [row1, row2, row3].concat(dataRows);
  sheet.getRange(1, 1, allRows.length, totalCols).setValues(allRows);

  // 合併分類群組表頭
  mergeRanges.forEach((m) => {
    sheet.getRange(m[0], m[1], m[2], m[3]).merge();
  });

  // ===== 視覺樣式（完全對齊參考試算表） =====
  const fullRange = sheet.getRange(1, 1, totalRows, totalCols);
  fullRange
    .setFontFamily('Noto Sans TC')
    .setFontSize(10)
    .setVerticalAlignment('middle')
    .setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true, '#B7B7B7', SpreadsheetApp.BorderStyle.SOLID);

  // 前 3 列表頭底色（淺藍 #CFE2F3）
  sheet.getRange(1, 1, 3, totalCols)
    .setBackground('#CFE2F3')
    .setFontWeight('bold')
    .setWrap(true);

  // A2 月份格（深藍 #3D85C6＋白字）
  sheet.getRange(2, 1)
    .setBackground('#3D85C6')
    .setFontColor('#FFFFFF')
    .setFontSize(13)
    .setFontWeight('bold');

  // 日期格式 M/d
  sheet.getRange(firstDataRow, 1, days.length, 1).setNumberFormat('M"/"d');

  // 每日背景色（平日白底＋C欄淺藍；週末全列柔橘底 #FCE5CD）
  const bgMatrix = days.map((d) => {
    if (d.isWeekend) {
      return new Array(totalCols).fill('#FCE5CD');
    }
    const rowBg = new Array(totalCols).fill('#FFFFFF');
    rowBg[2] = '#CFE2F3'; // C欄當日項數
    return rowBg;
  });
  sheet.getRange(firstDataRow, 1, days.length, totalCols).setBackgrounds(bgMatrix);

  // C 欄粗體
  sheet.getRange(firstDataRow, 3, days.length, 1).setFontWeight('bold');

  // 筆記欄靠左並自動換行
  sheet.getRange(firstDataRow, journalCol, days.length, 1)
    .setHorizontalAlignment('left')
    .setWrap(true);

  // 凍結前 3 列與前 3 欄
  sheet.setFrozenRows(3);
  sheet.setFrozenColumns(3);

  // 欄寬與列高微調
  sheet.setColumnWidth(1, 58);
  sheet.setColumnWidth(2, 54);
  sheet.setColumnWidth(3, 56);
  deeds.forEach((d, idx) => {
    sheet.setColumnWidth(deedStartCol + idx, d.mode === 'text' ? 92 : 70);
  });
  sheet.setColumnWidth(journalCol, 280);
  sheet.setRowHeight(1, 26);
  sheet.setRowHeight(2, 42);
  sheet.setRowHeight(3, 28);

  const sheetUrl = ss.getUrl() + '#gid=' + sheet.getSheetId();
  return jsonResponse_({
    ok: true,
    sheetName,
    sheetId: sheet.getSheetId(),
    sheetUrl
  });
}

// ==================== 產生年報表（參考 2021善行記錄「年度總和」工作表） ====================
function handleGenerateAnnualSheet_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const year = Number(payload.year);
  const deeds = Array.isArray(payload.deeds) ? payload.deeds : [];
  const months = Array.isArray(payload.months) ? payload.months : [];

  if (!year || deeds.length === 0) {
    return jsonResponse_({ ok: false, error: '缺少年份或固定善行設定資料' });
  }

  const sheetName = year + '年度總和';
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName, 0);
  } else {
    sheet.getRange(1, 1, Math.max(1, sheet.getMaxRows()), Math.max(1, sheet.getMaxColumns())).breakApart();
    sheet.clear();
  }

  const totalCols = deeds.length + 2; // A:月份, B..:各善行, 最後欄:當月打卡天數
  const totalRows = 14; // Row 1:標題, Row 2:年度總和, Row 3..14: 一月~十二月

  const row1 = [year + '年度'].concat(deeds.map((d) => d.name)).concat(['當月打卡天數']);

  const row2 = ['年度總和'];
  for (let c = 2; c <= totalCols; c += 1) {
    const colLetter = colToLetter_(c);
    row2.push('=SUM(' + colLetter + '3:' + colLetter + '14)');
  }

  const monthLabels = ['一月', '二月', '三月', '四月', '五月', '六月', '七月', '八月', '九月', '十月', '十一月', '十二月'];
  const monthRows = monthLabels.map((label, idx) => {
    const mData = months[idx] || { values: {}, checkedInDays: 0 };
    const row = [label];
    deeds.forEach((d) => {
      const val = mData.values ? mData.values[d.id] : 0;
      row.push(val ? val : '');
    });
    row.push(mData.checkedInDays ? mData.checkedInDays : '');
    return row;
  });

  const allRows = [row1, row2].concat(monthRows);
  sheet.getRange(1, 1, totalRows, totalCols).setValues(allRows);

  // ===== 視覺樣式（完全對齊參考試算表「年度總和」） =====
  const fullRange = sheet.getRange(1, 1, totalRows, totalCols);
  fullRange
    .setFontFamily('Noto Sans TC')
    .setFontSize(10.5)
    .setVerticalAlignment('middle')
    .setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true, '#B7B7B7', SpreadsheetApp.BorderStyle.SOLID);

  // 第 1 列（淺藍 #CFE2F3）
  sheet.getRange(1, 1, 1, totalCols)
    .setBackground('#CFE2F3')
    .setFontWeight('bold')
    .setWrap(true);

  // A 欄月份標籤（淺藍 #CFE2F3）
  sheet.getRange(2, 1, 13, 1)
    .setBackground('#CFE2F3')
    .setFontWeight('bold');

  // 第 2 列年度加總（暖黃 #FFF2CC）
  sheet.getRange(2, 2, 1, totalCols - 1)
    .setBackground('#FFF2CC')
    .setFontWeight('bold')
    .setFontSize(11);

  // 資料區白底
  sheet.getRange(3, 2, 12, totalCols - 1).setBackground('#FFFFFF');

  // 凍結前 2 列與第 1 欄
  sheet.setFrozenRows(2);
  sheet.setFrozenColumns(1);

  sheet.setColumnWidth(1, 86);
  for (let c = 2; c <= totalCols; c += 1) {
    sheet.setColumnWidth(c, 82);
  }
  sheet.setRowHeight(1, 42);
  sheet.setRowHeight(2, 30);

  const sheetUrl = ss.getUrl() + '#gid=' + sheet.getSheetId();
  return jsonResponse_({
    ok: true,
    sheetName,
    sheetId: sheet.getSheetId(),
    sheetUrl
  });
}
