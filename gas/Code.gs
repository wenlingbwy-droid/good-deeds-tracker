/**
 * 善行日誌・每日打卡與統計 — Google Apps Script 後端 API（v1.1）
 *
 * 功能：
 * 1. 自動維護 `Config_Deeds`（固定善行設定）與 `Daily_Records`（每日打卡＋隨喜筆記）兩張資料工作表。
 * 2. 支援網站端按下「產生本月 Google Sheet 表格」自動建立／更新格式化的月報表（如 `2026年12月`）。
 * 3. 支援網站端按下「產生年度 Google Sheet 表格」自動建立／更新格式化的年報表（如 `2026年度總和`）。
 * 4. 【v1.1 新增】跨模組連動自動打卡 API（`action: "external_checkin"` / `"checkin"`）：
 *    方便其他系統（如「背書打卡工具」、其他 GAS 專案、網頁或 iOS 捷徑）在完成指定任務時，
 *    自動幫善行系統對應項目打卡（支援依善行名稱 `deed_name` 或 `deed_id` 對應，且內建去重與防誤覆蓋機制）。
 *
 * 部署／更新步驟：
 * 1. 開啟您的 Google 試算表 →「擴充功能」→「Apps Script」。
 * 2. 全選貼入本檔案內容並儲存（Ctrl+S）。
 * 3. 若首次部署：點右上角「部署」→「新增部署作業」→ 選「網路應用程式」（執行身分：我；誰可以存取：所有人）。
 *    若更新程式：點「部署」→「管理部署作業」→ 點鉛筆「編輯」→ 版本改選「建立新版本」→「部署」（原 GAS ID 不變）。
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

function getTodayDateKey_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function isEntryDone_(deed, value) {
  if (value === undefined || value === null || value === '') return false;
  if (deed.mode === 'boolean') {
    return value === true || value === 1 || value === '1' || value === 'true';
  }
  if (deed.mode === 'count') {
    const n = Number(value);
    return !isNaN(n) && n > 0;
  }
  if (deed.mode === 'text') {
    return String(value).trim().length > 0;
  }
  return false;
}

function countDoneDeeds_(deeds, entries) {
  let count = 0;
  deeds.forEach((d) => {
    if (d.active === false) return;
    if (isEntryDone_(d, entries[d.id])) count += 1;
  });
  return count;
}

/**
 * 驗證選用 API Token：
 * 若使用者未在 GAS「專案設定 → 指令碼屬性」設定 EXTERNAL_API_TOKEN，則不驗證（開箱即用）；
 * 若有設定 EXTERNAL_API_TOKEN，外部呼叫必須帶相符的 token 參數。
 */
function verifyExternalToken_(providedToken) {
  const expected = PropertiesService.getScriptProperties().getProperty('EXTERNAL_API_TOKEN');
  if (!expected) return true;
  return String(providedToken || '') === String(expected);
}

/**
 * GET:
 * - ?action=pull (預設)           : 讀取雲端善行設定與所有每日紀錄
 * - ?action=list_deeds            : 僅讀取固定善行清單（供其他模組查詢可用名稱與 ID）
 * - ?action=external_checkin      : 簡易 GET 跨模組打卡（也接受 action=checkin）
 *     參數：deed_name 或 deed_id、value（選填）、date（選填，預設今天）、
 *           merge_mode（選填：append/replace/add/set/max/keep）、source（選填）、
 *           journal_append（選填）、token（選填）
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || 'pull').trim();

    // 簡易 GET 跨模組打卡（適合 iOS 捷徑、簡易 Webhook 或其他系統直接呼叫）
    if (action === 'external_checkin' || action === 'checkin') {
      const lock = LockService.getScriptLock();
      lock.waitLock(25000);
      try {
        return handleExternalCheckin_({
          token: params.token,
          source: params.source || 'external-get',
          date: params.date,
          deed_id: params.deed_id,
          deed_name: params.deed_name,
          value: params.value,
          delta: params.delta,
          merge_mode: params.merge_mode,
          auto_create: params.auto_create === 'true' || params.auto_create === '1',
          mode: params.mode,
          category: params.category,
          journal_append: params.journal_append
        });
      } finally {
        lock.releaseLock();
      }
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const deedsSheet = getOrInitSheet_(SHEET_DEEDS, DEED_HEADERS);
    const deeds = readDeeds_(deedsSheet);

    if (action === 'list_deeds') {
      return jsonResponse_({
        ok: true,
        version: '1.1',
        deeds: deeds.map((d) => ({
          id: d.id,
          name: d.name,
          category: d.category,
          mode: d.mode,
          unit: d.unit,
          active: d.active
        }))
      });
    }

    const recordsSheet = getOrInitSheet_(SHEET_RECORDS, RECORD_HEADERS);
    const records = readRecords_(recordsSheet);

    return jsonResponse_({
      ok: true,
      version: '1.1',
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
 * - action = 'external_checkin'        : 【跨模組連動】由其他系統（如背書工具）自動幫指定善行打卡
 * - action = 'checkin'                 : external_checkin 別名
 * - action = 'generate_monthly_sheet'  : 產生／更新指定月份的格式化 Google Sheet 報表
 * - action = 'generate_annual_sheet'   : 產生／更新指定年份的「年度總和」格式化報表
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(payload.action || 'sync').trim();

    if (action === 'external_checkin' || action === 'checkin') {
      return handleExternalCheckin_(payload);
    }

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
      version: '1.1',
      syncedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

// ==================== 跨模組連動自動打卡核心程式 ====================
/**
 * 供其他模組（例如：背書會考打卡工具）呼叫的自動打卡處理函式
 *
 * 呼叫範例（單項簡寫）：
 * {
 *   "action": "external_checkin",
 *   "source": "recite-tracker",       // 來源模組名稱（選填）
 *   "date": "2026-12-29",             // 日期 YYYY-MM-DD（選填，預設為試算表時區之今天）
 *   "deed_name": "背書",              // 以善行名稱或 deed_id 指定要打卡的項目
 *   "value": "廣論 3-1",              // 文字項填進度文字；次數項填數字；有做/沒做可省略（預設 true）
 *   "merge_mode": "append",           // 選填：
 *                                     //   - text 模式預設 "append"（自動去重附加），也可選 "replace" / "keep"
 *                                     //   - count 模式預設 "add"（累加），也可選 "set" / "max"
 *                                     //   - boolean 模式預設設為 true（傳 value: false 可取消）
 *   "journal_append": ""              // 選填：附加一段文字至當日隨喜筆記（自動去重）
 * }
 *
 * 呼叫範例（一次打卡多項）：
 * {
 *   "action": "external_checkin",
 *   "source": "recite-tracker",
 *   "date": "2026-12-29",
 *   "items": [
 *     { "deed_name": "背書", "value": "廣論 3-1", "merge_mode": "append" },
 *     { "deed_name": "心經", "value": 1, "merge_mode": "add" }
 *   ]
 * }
 */
function handleExternalCheckin_(payload) {
  if (!verifyExternalToken_(payload.token)) {
    return jsonResponse_({ ok: false, error: 'Token 驗證失敗' });
  }

  const deedsSheet = getOrInitSheet_(SHEET_DEEDS, DEED_HEADERS);
  const recordsSheet = getOrInitSheet_(SHEET_RECORDS, RECORD_HEADERS);

  let deeds = readDeeds_(deedsSheet);
  const source = String(payload.source || 'external').trim();
  const dateKey = payload.date ? formatDateKey_(payload.date) : getTodayDateKey_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) {
    return jsonResponse_({ ok: false, error: '日期格式需為 YYYY-MM-DD' });
  }

  // 整理要打卡的項目陣列（相容單項簡寫與 items 批次陣列）
  let items = [];
  if (Array.isArray(payload.items) && payload.items.length > 0) {
    items = payload.items;
  } else if (payload.deed_id || payload.deed_name) {
    items = [{
      deed_id: payload.deed_id,
      deed_name: payload.deed_name,
      value: payload.value,
      delta: payload.delta,
      merge_mode: payload.merge_mode,
      auto_create: payload.auto_create,
      mode: payload.mode,
      category: payload.category
    }];
  }

  if (items.length === 0 && !payload.journal_append) {
    return jsonResponse_({ ok: false, error: '請提供 deed_name、deed_id、items 或 journal_append' });
  }

  // 讀取當日既有紀錄
  const existingRec = findRecordByDate_(recordsSheet, dateKey) || {
    date: dateKey,
    entries: {},
    journal: '',
    done_count: 0,
    updated_at: ''
  };
  const entries = Object.assign({}, existingRec.entries || {});
  let journal = String(existingRec.journal || '');

  const updated = [];
  const skipped = [];
  let deedsModified = false;

  items.forEach((item) => {
    const reqId = String(item.deed_id || '').trim();
    const reqName = String(item.deed_name || '').trim();
    let deed = null;

    if (reqId) {
      deed = deeds.find((d) => d.id === reqId) || null;
    }
    if (!deed && reqName) {
      deed = deeds.find((d) => String(d.name || '').trim() === reqName) || null;
    }

    // 若找不到且明確要求 auto_create，則自動新增至 Config_Deeds
    if (!deed && item.auto_create && reqName) {
      const mode = ['boolean', 'count', 'text'].indexOf(item.mode) >= 0 ? item.mode : 'boolean';
      deed = {
        id: reqId || ('deed_' + Date.now() + '_' + Math.floor(Math.random() * 1000)),
        name: reqName,
        category: String(item.category || '').trim(),
        mode,
        unit: '',
        quickSteps: [],
        placeholder: '',
        active: true,
        sortOrder: deeds.length + 1
      };
      deeds.push(deed);
      deedsModified = true;
    }

    if (!deed) {
      skipped.push({
        deed_id: reqId,
        deed_name: reqName,
        reason: '在 Config_Deeds 找不到對應的善行項目'
      });
      return;
    }

    const prevVal = entries[deed.id];
    const mergeMode = String(item.merge_mode || '').toLowerCase();
    let nextVal;

    if (deed.mode === 'boolean') {
      const isFalse = item.value === false || item.value === 'false' || item.value === 0 || item.value === '0';
      if (isFalse) {
        delete entries[deed.id];
        nextVal = false;
      } else {
        entries[deed.id] = true;
        nextVal = true;
      }
    } else if (deed.mode === 'count') {
      const prevNum = Number(prevVal) || 0;
      const incoming = item.delta !== undefined && item.delta !== ''
        ? Number(item.delta)
        : (item.value !== undefined && item.value !== '' ? Number(item.value) : 1);
      const safeNum = isNaN(incoming) ? 1 : incoming;

      if (mergeMode === 'set' || mergeMode === 'replace') {
        nextVal = Math.max(0, safeNum);
      } else if (mergeMode === 'max') {
        nextVal = Math.max(prevNum, Math.max(0, safeNum));
      } else {
        // 預設 add（累加次數）
        nextVal = Math.max(0, prevNum + safeNum);
      }

      if (nextVal > 0) entries[deed.id] = nextVal;
      else delete entries[deed.id];
    } else {
      // text 模式：有資料即算有做
      const prevText = String(prevVal || '').trim();
      const incomingText = String(item.value !== undefined && item.value !== null ? item.value : '').trim()
        || (source !== 'external' ? source + ' 已打卡' : '已打卡');

      if (mergeMode === 'replace' || mergeMode === 'set') {
        nextVal = incomingText;
      } else if (mergeMode === 'keep') {
        nextVal = prevText || incomingText;
      } else {
        // 預設 append（以頓號「、」串接並自動去重，重複觸發不會重複寫入）
        if (!prevText) {
          nextVal = incomingText;
        } else {
          const parts = prevText.split(/[、,\n]+/).map((s) => s.trim()).filter(Boolean);
          if (parts.indexOf(incomingText) < 0) {
            parts.push(incomingText);
          }
          nextVal = parts.join('、');
        }
      }

      if (nextVal) entries[deed.id] = nextVal;
      else delete entries[deed.id];
    }

    updated.push({
      deed_id: deed.id,
      deed_name: deed.name,
      mode: deed.mode,
      previous_value: prevVal === undefined ? '' : prevVal,
      new_value: nextVal
    });
  });

  // 選填：附加文字到當日隨喜筆記（若已包含該段文字則略過，避免重複）
  const journalAppend = String(payload.journal_append || '').trim();
  if (journalAppend) {
    const existingLines = journal.split(/\r?\n/).map((l) => l.trim());
    if (existingLines.indexOf(journalAppend) < 0) {
      journal = journal ? (journal + '\n' + journalAppend) : journalAppend;
    }
  }

  if (deedsModified) {
    replaceAllDeeds_(deedsSheet, deeds);
  }

  const doneCount = countDoneDeeds_(deeds, entries);
  const nowIso = new Date().toISOString();

  if (updated.length > 0 || journalAppend) {
    upsertRecords_(recordsSheet, [{
      date: dateKey,
      entries,
      journal,
      done_count: doneCount,
      updated_at: nowIso
    }]);
  }

  return jsonResponse_({
    ok: updated.length > 0 || Boolean(journalAppend),
    version: '1.1',
    source,
    date: dateKey,
    done_count: doneCount,
    updated,
    skipped,
    updated_at: nowIso
  });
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

function findRecordByDate_(sheet, targetDateKey) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;
  const dates = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < dates.length; i += 1) {
    if (formatDateKey_(dates[i][0]) === targetDateKey) {
      const row = sheet.getRange(i + 2, 1, 1, RECORD_HEADERS.length).getValues()[0];
      let entries = {};
      try {
        const parsed = JSON.parse(row[1] || '{}');
        if (parsed && typeof parsed === 'object') entries = parsed;
      } catch (_) {}
      return {
        date: targetDateKey,
        entries,
        journal: String(row[2] || ''),
        done_count: Number(row[3]) || 0,
        updated_at: String(row[4] || '')
      };
    }
  }
  return null;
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
      row3[deedStartCol - 1 + idx] = '=COUNTA(' + colLetter + firstDataRow + ':' + colLetter + lastDataRow + ')';
    } else {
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

  const allRows = [row1, row2, row3].concat(dataRows);
  sheet.getRange(1, 1, allRows.length, totalCols).setValues(allRows);

  mergeRanges.forEach((m) => {
    sheet.getRange(m[0], m[1], m[2], m[3]).merge();
  });

  // 視覺樣式
  const fullRange = sheet.getRange(1, 1, totalRows, totalCols);
  fullRange
    .setFontFamily('Noto Sans TC')
    .setFontSize(10)
    .setVerticalAlignment('middle')
    .setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true, '#B7B7B7', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange(1, 1, 3, totalCols)
    .setBackground('#CFE2F3')
    .setFontWeight('bold')
    .setWrap(true);

  sheet.getRange(2, 1)
    .setBackground('#3D85C6')
    .setFontColor('#FFFFFF')
    .setFontSize(13)
    .setFontWeight('bold');

  sheet.getRange(firstDataRow, 1, days.length, 1).setNumberFormat('M"/"d');

  const bgMatrix = days.map((d) => {
    if (d.isWeekend) {
      return new Array(totalCols).fill('#FCE5CD');
    }
    const rowBg = new Array(totalCols).fill('#FFFFFF');
    rowBg[2] = '#CFE2F3';
    return rowBg;
  });
  sheet.getRange(firstDataRow, 1, days.length, totalCols).setBackgrounds(bgMatrix);
  sheet.getRange(firstDataRow, 3, days.length, 1).setFontWeight('bold');
  sheet.getRange(firstDataRow, journalCol, days.length, 1)
    .setHorizontalAlignment('left')
    .setWrap(true);

  sheet.setFrozenRows(3);
  sheet.setFrozenColumns(3);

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

  const totalCols = deeds.length + 2;
  const totalRows = 14;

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

  const fullRange = sheet.getRange(1, 1, totalRows, totalCols);
  fullRange
    .setFontFamily('Noto Sans TC')
    .setFontSize(10.5)
    .setVerticalAlignment('middle')
    .setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true, '#B7B7B7', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange(1, 1, 1, totalCols)
    .setBackground('#CFE2F3')
    .setFontWeight('bold')
    .setWrap(true);

  sheet.getRange(2, 1, 13, 1)
    .setBackground('#CFE2F3')
    .setFontWeight('bold');

  sheet.getRange(2, 2, 1, totalCols - 1)
    .setBackground('#FFF2CC')
    .setFontWeight('bold')
    .setFontSize(11);

  sheet.getRange(3, 2, 12, totalCols - 1).setBackground('#FFFFFF');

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
