/**
 * 善行日誌・每日打卡與統計 — Google Apps Script 後端 API（v1.4）
 *
 * 更新內容（v1.4）：
 * 1. 【善行開始統計日期】`Config_Deeds` 新增 `start_date` 欄位（YYYY-MM-DD），
 *    新建立善行自動記錄開始日期，避免影響建立前的歷史完成率與過往報表。
 * 2. 保留 v1.3 獨立「心情筆記」工作表、純淨月報表、多裝置欄位級防覆蓋合併同步、善行封存快照與跨模組 API。
 *
 * 更新既有部署步驟（原 GAS ID 不變）：
 * 1. 開啟 Google 試算表 →「擴充功能」→「Apps Script」。
 * 2. 全選覆蓋貼入本檔案內容並按 Ctrl+S 儲存。
 * 3. 點右上角「部署」→「管理部署作業」→ 點目前部署右側鉛筆「編輯」→ 版本改選「建立新版本」→「部署」。
 */

const GAS_VERSION = '1.4';
const SHEET_DEEDS = 'Config_Deeds';
const SHEET_RECORDS = 'Daily_Records';
const SHEET_JOURNALS = '心情筆記';

const DEED_HEADERS = [
  'id', 'name', 'category', 'mode', 'unit',
  'quick_steps_json', 'placeholder', 'active', 'sort_order', 'updated_at',
  'archived', 'archived_at', 'start_date'
];

// 保留欄位位置相容既有 Daily_Records（第 3 欄 legacy journal 留空，新筆記統一寫入「心情筆記」工作表）
const RECORD_HEADERS = [
  'date', 'entries_json', 'journal', 'done_count', 'updated_at',
  'readable_summary', 'deed_snapshot_json'
];

const JOURNAL_HEADERS = [
  '日期', '星期', '心情／善行筆記', '更新時間'
];

const WEEKDAYS_ZH_GAS = ['週日', '週一', '週二', '週三', '週四', '週五', '週六'];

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
  } else {
    const curCols = sheet.getLastColumn();
    if (curCols < headers.length) {
      const newHdrs = headers.slice(curCols);
      sheet.getRange(1, curCols + 1, 1, newHdrs.length)
        .setValues([newHdrs])
        .setBackground('#CFE2F3')
        .setFontWeight('bold');
    }
  }
  return sheet;
}

/**
 * 取得或初始化專用的「心情筆記」工作表（方便閱讀的排版與欄寬）
 */
function getOrInitJournalsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_JOURNALS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_JOURNALS);
    sheet.appendRow(JOURNAL_HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, JOURNAL_HEADERS.length)
      .setBackground('#E5F0E8')
      .setFontFamily('Noto Sans TC')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sheet.setRowHeight(1, 30);
    sheet.setColumnWidth(1, 108); // 日期
    sheet.setColumnWidth(2, 64);  // 星期
    sheet.setColumnWidth(3, 560); // 心情／善行筆記
    sheet.setColumnWidth(4, 148); // 更新時間
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(JOURNAL_HEADERS);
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

function getWeekdayLabel_(dateKey) {
  const parts = String(dateKey || '').split('-').map(Number);
  if (parts.length !== 3 || !parts[0] || !parts[1] || !parts[2]) return '';
  const dt = new Date(parts[0], parts[1] - 1, parts[2]);
  return WEEKDAYS_ZH_GAS[dt.getDay()] || '';
}

function formatReadableTimestamp_(dateObj) {
  return Utilities.formatDate(dateObj || new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
}

function isEntryDone_(deed, value) {
  if (value === undefined || value === null || value === '') return false;
  const mode = deed ? deed.mode : '';
  if (mode === 'boolean') {
    return value === true || value === 1 || value === '1' || value === 'true';
  }
  if (mode === 'count') {
    const n = Number(value);
    return !isNaN(n) && n > 0;
  }
  if (mode === 'text') {
    return String(value).trim().length > 0;
  }
  if (value === false || value === 0 || value === '0' || value === 'false') return false;
  return String(value).trim().length > 0;
}

function countDoneDeeds_(deeds, entries, snapshot) {
  const deedMap = {};
  deeds.forEach((d) => { deedMap[d.id] = d; });
  let count = 0;
  Object.keys(entries || {}).forEach((deedId) => {
    const meta = deedMap[deedId] || (snapshot && snapshot[deedId]) || null;
    if (isEntryDone_(meta, entries[deedId])) {
      count += 1;
    }
  });
  return count;
}

function buildReadableSummary_(deeds, entries, snapshot) {
  const deedMap = {};
  deeds.forEach((d) => { deedMap[d.id] = d; });
  const orderedIds = [];
  deeds.forEach((d) => {
    if (entries && Object.prototype.hasOwnProperty.call(entries, d.id)) {
      orderedIds.push(d.id);
    }
  });
  Object.keys(entries || {}).forEach((id) => {
    if (orderedIds.indexOf(id) < 0) orderedIds.push(id);
  });

  const parts = [];
  orderedIds.forEach((id) => {
    const val = entries[id];
    const meta = deedMap[id] || (snapshot && snapshot[id]) || { name: id, mode: 'text', unit: '' };
    if (!isEntryDone_(meta, val)) return;
    const label = meta.name || id;
    if (meta.mode === 'boolean') {
      parts.push(label + ':✓');
    } else if (meta.mode === 'count') {
      parts.push(label + ':' + val + (meta.unit || ''));
    } else {
      parts.push(label + ':' + String(val).trim());
    }
  });
  return parts.join(' | ');
}

function enrichDeedSnapshot_(deeds, entries, existingSnapshot, incomingSnapshot) {
  const snap = Object.assign({}, existingSnapshot || {}, incomingSnapshot || {});
  const deedMap = {};
  deeds.forEach((d) => { deedMap[d.id] = d; });

  Object.keys(entries || {}).forEach((id) => {
    const d = deedMap[id];
    if (d) {
      snap[id] = {
        name: d.name,
        category: d.category || '',
        mode: d.mode || 'boolean',
        unit: d.unit || ''
      };
    }
  });
  return snap;
}

function mergeJournalText_(existingJournal, baseJournal, newJournal) {
  const cur = String(existingJournal || '');
  const next = String(newJournal || '');
  if (baseJournal === undefined || baseJournal === null) {
    return next;
  }
  const base = String(baseJournal || '');
  if (!cur || cur === base || cur === next) {
    return next;
  }
  if (!next.trim()) {
    return cur;
  }
  const curLines = cur.split(/\r?\n/);
  const nextLines = next.split(/\r?\n/);
  const merged = curLines.slice();
  nextLines.forEach((line) => {
    const trimmed = line.trim();
    if (!trimmed) return;
    const exists = merged.some((m) => m.trim() === trimmed);
    if (!exists) merged.push(line);
  });
  return merged.join('\n');
}

function verifyExternalToken_(providedToken) {
  const expected = PropertiesService.getScriptProperties().getProperty('EXTERNAL_API_TOKEN');
  if (!expected) return true;
  return String(providedToken || '') === String(expected);
}

/**
 * GET:
 * - ?action=pull (預設)           : 讀取善行設定、每日打卡（Daily_Records）與獨立筆記（心情筆記）
 * - ?action=list_deeds            : 僅讀取固定善行清單（供其他模組查詢）
 * - ?action=external_checkin      : 簡易 GET 跨模組打卡（也接受 action=checkin）
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || 'pull').trim();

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
        version: GAS_VERSION,
        deeds: deeds.map((d) => ({
          id: d.id,
          name: d.name,
          category: d.category,
          mode: d.mode,
          unit: d.unit,
          active: d.active,
          archived: d.archived
        }))
      });
    }

    const recordsSheet = getOrInitSheet_(SHEET_RECORDS, RECORD_HEADERS);
    const journalsSheet = getOrInitJournalsSheet_();

    const records = readRecords_(recordsSheet);
    const journalsMap = readJournalsMap_(journalsSheet);

    // 將獨立「心情筆記」工作表的筆記對應合併回 records 回傳給網站（打卡頁底部筆記方塊使用）
    const recordsByDate = {};
    records.forEach((r) => {
      if (journalsMap[r.date] !== undefined) {
        r.journal = journalsMap[r.date].journal;
      }
      recordsByDate[r.date] = r;
    });

    // 若某天只有寫筆記而未打任何卡，也一併回傳給前端顯示
    Object.keys(journalsMap).forEach((dateKey) => {
      if (!recordsByDate[dateKey]) {
        records.push({
          date: dateKey,
          entries: {},
          journal: journalsMap[dateKey].journal,
          done_count: 0,
          updated_at: journalsMap[dateKey].updated_at || '',
          readable_summary: '',
          deed_snapshot: {}
        });
      }
    });

    return jsonResponse_({
      ok: true,
      version: GAS_VERSION,
      spreadsheetName: ss.getName(),
      spreadsheetUrl: ss.getUrl(),
      deeds,
      records
    });
  } catch (err) {
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: err.message });
  }
}

/**
 * POST :
 * - action = 'sync' / 'full_sync'      : 欄位級防呆合併同步（打卡寫入 Daily_Records，筆記獨立寫入「心情筆記」）
 * - action = 'external_checkin'        : 跨模組連動自動打卡
 * - action = 'generate_monthly_sheet'  : 產生／更新指定月份的純淨月報表（不含筆記欄）
 * - action = 'generate_annual_sheet'   : 產生／更新指定年份的「年度總和」報表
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

    const deedsSheet = getOrInitSheet_(SHEET_DEEDS, DEED_HEADERS);
    const recordsSheet = getOrInitSheet_(SHEET_RECORDS, RECORD_HEADERS);
    const journalsSheet = getOrInitJournalsSheet_();

    if (Array.isArray(payload.deeds)) {
      replaceAllDeeds_(deedsSheet, payload.deeds);
    }

    const latestDeeds = readDeeds_(deedsSheet);
    let mergedRecords = [];

    if (Array.isArray(payload.records) && payload.records.length > 0) {
      mergedRecords = mergeUpsertRecords_(
        recordsSheet,
        journalsSheet,
        latestDeeds,
        payload.records,
        action === 'full_sync'
      );
    }

    return jsonResponse_({
      ok: true,
      version: GAS_VERSION,
      syncedAt: new Date().toISOString(),
      mergedRecords
    });
  } catch (err) {
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

// ==================== 跨模組連動自動打卡核心程式 ====================
function handleExternalCheckin_(payload) {
  if (!verifyExternalToken_(payload.token)) {
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: 'Token 驗證失敗' });
  }

  const deedsSheet = getOrInitSheet_(SHEET_DEEDS, DEED_HEADERS);
  const recordsSheet = getOrInitSheet_(SHEET_RECORDS, RECORD_HEADERS);
  const journalsSheet = getOrInitJournalsSheet_();

  const deeds = readDeeds_(deedsSheet);
  const source = String(payload.source || 'external').trim();
  const dateKey = payload.date ? formatDateKey_(payload.date) : getTodayDateKey_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) {
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: '日期格式需為 YYYY-MM-DD' });
  }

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
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: '請提供 deed_name、deed_id、items 或 journal_append' });
  }

  const existingRec = findRecordByDate_(recordsSheet, dateKey) || {
    date: dateKey,
    entries: {},
    journal: '',
    done_count: 0,
    updated_at: '',
    deed_snapshot: {}
  };
  const entries = Object.assign({}, existingRec.entries || {});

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
      deed = deeds.find((d) => !d.archived && String(d.name || '').trim() === reqName)
        || deeds.find((d) => String(d.name || '').trim() === reqName)
        || null;
    }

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
        archived: false,
        archivedAt: '',
        startDate: dateKey,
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
        nextVal = Math.max(0, prevNum + safeNum);
      }

      if (nextVal > 0) entries[deed.id] = nextVal;
      else delete entries[deed.id];
    } else {
      const prevText = String(prevVal || '').trim();
      const incomingText = String(item.value !== undefined && item.value !== null ? item.value : '').trim()
        || (source !== 'external' ? source + ' 已打卡' : '已打卡');

      if (mergeMode === 'replace' || mergeMode === 'set') {
        nextVal = incomingText;
      } else if (mergeMode === 'keep') {
        nextVal = prevText || incomingText;
      } else {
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

  if (deedsModified) {
    replaceAllDeeds_(deedsSheet, deeds);
  }

  const now = new Date();
  const nowIso = now.toISOString();

  // 筆記獨立寫入「心情筆記」工作表
  const journalAppend = String(payload.journal_append || '').trim();
  if (journalAppend) {
    const journalsMap = readJournalsMap_(journalsSheet);
    let journal = journalsMap[dateKey] ? journalsMap[dateKey].journal : String(existingRec.journal || '');
    const existingLines = journal.split(/\r?\n/).map((l) => l.trim());
    if (existingLines.indexOf(journalAppend) < 0) {
      journal = journal ? (journal + '\n' + journalAppend) : journalAppend;
    }
    upsertJournalRow_(journalsSheet, dateKey, journal, now);
  }

  const snapshot = enrichDeedSnapshot_(deeds, entries, existingRec.deed_snapshot, null);
  const doneCount = countDoneDeeds_(deeds, entries, snapshot);
  const readableSummary = buildReadableSummary_(deeds, entries, snapshot);

  if (updated.length > 0) {
    writeRecordRow_(recordsSheet, {
      date: dateKey,
      entries,
      done_count: doneCount,
      updated_at: nowIso,
      readable_summary: readableSummary,
      deed_snapshot: snapshot
    });
  }

  return jsonResponse_({
    ok: updated.length > 0 || Boolean(journalAppend),
    version: GAS_VERSION,
    source,
    date: dateKey,
    done_count: doneCount,
    readable_summary: readableSummary,
    updated,
    skipped,
    updated_at: nowIso
  });
}

// ==================== 獨立「心情筆記」工作表讀寫 ====================
function readJournalsMap_(sheet) {
  const map = {};
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return map;
  const values = sheet.getRange(2, 1, lastRow - 1, JOURNAL_HEADERS.length).getValues();
  values.forEach((row, idx) => {
    const dateKey = formatDateKey_(row[0]);
    if (!dateKey) return;
    map[dateKey] = {
      rowNum: idx + 2,
      date: dateKey,
      journal: String(row[2] || ''),
      updated_at: String(row[3] || '')
    };
  });
  return map;
}

function upsertJournalRow_(sheet, dateKey, journalText, nowDate) {
  const map = readJournalsMap_(sheet);
  const existing = map[dateKey];
  const trimmed = String(journalText || '').trim();

  if (!trimmed) {
    // 若使用者清空該日筆記，刪除空白列讓「心情筆記」維持乾淨易讀
    if (existing && existing.rowNum) {
      sheet.deleteRow(existing.rowNum);
    }
    return;
  }

  const rowArr = [
    dateKey,
    getWeekdayLabel_(dateKey),
    String(journalText),
    formatReadableTimestamp_(nowDate)
  ];

  let targetRow;
  if (existing && existing.rowNum) {
    targetRow = existing.rowNum;
    sheet.getRange(targetRow, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 1, 1, JOURNAL_HEADERS.length).setValues([rowArr]);
  } else {
    targetRow = sheet.getLastRow() + 1;
    sheet.getRange(targetRow, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 1, 1, JOURNAL_HEADERS.length).setValues([rowArr]);
  }

  // 套用舒適的閱讀樣式（靠上對齊、筆記欄自動換行）
  sheet.getRange(targetRow, 1, 1, JOURNAL_HEADERS.length)
    .setFontFamily('Noto Sans TC')
    .setFontSize(10.5)
    .setVerticalAlignment('top')
    .setBorder(true, true, true, true, true, true, '#D9D9D9', SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange(targetRow, 1, 1, 2).setHorizontalAlignment('center');
  sheet.getRange(targetRow, 3).setHorizontalAlignment('left').setWrap(true);
  sheet.getRange(targetRow, 4).setHorizontalAlignment('center').setFontColor('#666666').setFontSize(9.5);
}

// ==================== 善行與打卡資料讀寫輔助 ====================
function readDeeds_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const colCount = Math.max(sheet.getLastColumn(), DEED_HEADERS.length);
  const values = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
  const list = [];
  values.forEach((row, idx) => {
    const id = String(row[0] || '').trim();
    if (!id) return;
    let quickSteps = [];
    try {
      const parsed = JSON.parse(row[5] || '[]');
      if (Array.isArray(parsed)) quickSteps = parsed;
    } catch (_) {}
    const archived = row[10] === true || String(row[10] || '').toUpperCase() === 'TRUE';
    const rawStart = row[12] ? formatDateKey_(row[12]) : '';
    list.push({
      id,
      name: String(row[1] || ''),
      category: String(row[2] || ''),
      mode: String(row[3] || 'boolean'),
      unit: String(row[4] || ''),
      quickSteps,
      placeholder: String(row[6] || ''),
      active: !archived && row[7] !== false && String(row[7]).toUpperCase() !== 'FALSE',
      sortOrder: Number(row[8]) || idx + 1,
      archived,
      archivedAt: String(row[11] || ''),
      startDate: /^\d{4}-\d{2}-\d{2}$/.test(rawStart) ? rawStart : ''
    });
  });
  return list;
}

function readRecords_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const colCount = Math.max(sheet.getLastColumn(), RECORD_HEADERS.length);
  const values = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
  const list = [];
  values.forEach((row) => {
    const dateKey = formatDateKey_(row[0]);
    if (!dateKey) return;
    let entries = {};
    try {
      const parsed = JSON.parse(row[1] || '{}');
      if (parsed && typeof parsed === 'object') entries = parsed;
    } catch (_) {}
    let deedSnapshot = {};
    try {
      const parsedSnap = JSON.parse(row[6] || '{}');
      if (parsedSnap && typeof parsedSnap === 'object') deedSnapshot = parsedSnap;
    } catch (_) {}
    list.push({
      date: dateKey,
      entries,
      journal: String(row[2] || ''), // 相容舊資料，若有新「心情筆記」工作表會以該表為準
      done_count: Number(row[3]) || 0,
      updated_at: String(row[4] || ''),
      readable_summary: String(row[5] || ''),
      deed_snapshot: deedSnapshot
    });
  });
  return list;
}

function findRecordByDate_(sheet, targetDateKey) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;
  const dates = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const colCount = Math.max(sheet.getLastColumn(), RECORD_HEADERS.length);
  for (let i = 0; i < dates.length; i += 1) {
    if (formatDateKey_(dates[i][0]) === targetDateKey) {
      const row = sheet.getRange(i + 2, 1, 1, colCount).getValues()[0];
      let entries = {};
      try {
        const parsed = JSON.parse(row[1] || '{}');
        if (parsed && typeof parsed === 'object') entries = parsed;
      } catch (_) {}
      let deedSnapshot = {};
      try {
        const parsedSnap = JSON.parse(row[6] || '{}');
        if (parsedSnap && typeof parsedSnap === 'object') deedSnapshot = parsedSnap;
      } catch (_) {}
      return {
        rowNum: i + 2,
        date: targetDateKey,
        entries,
        journal: String(row[2] || ''),
        done_count: Number(row[3]) || 0,
        updated_at: String(row[4] || ''),
        readable_summary: String(row[5] || ''),
        deed_snapshot: deedSnapshot
      };
    }
  }
  return null;
}

function replaceAllDeeds_(sheet, deeds) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), DEED_HEADERS.length)).clearContent();
  }
  if (!deeds || deeds.length === 0) return;

  const nowIso = new Date().toISOString();
  const rows = deeds.map((d, idx) => {
    const archived = Boolean(d.archived);
    const startDate = d.startDate ? formatDateKey_(d.startDate) : '';
    return [
      String(d.id || ''),
      String(d.name || ''),
      String(d.category || ''),
      String(d.mode || 'boolean'),
      String(d.unit || ''),
      JSON.stringify(Array.isArray(d.quickSteps) ? d.quickSteps : []),
      String(d.placeholder || ''),
      !archived && d.active !== false,
      Number(d.sortOrder) || idx + 1,
      nowIso,
      archived,
      archived ? String(d.archivedAt || nowIso) : '',
      /^\d{4}-\d{2}-\d{2}$/.test(startDate) ? startDate : ''
    ];
  });
  sheet.getRange(2, 13, rows.length, 1).setNumberFormat('@');
  sheet.getRange(2, 1, rows.length, DEED_HEADERS.length).setValues(rows);
}

function writeRecordRow_(sheet, rec) {
  const existing = findRecordByDate_(sheet, rec.date);
  // Daily_Records 不再寫入 journal（第 3 欄保持空白，筆記統一收在「心情筆記」工作表）
  const rowArr = [
    rec.date,
    JSON.stringify(rec.entries || {}),
    '',
    Number(rec.done_count) || 0,
    String(rec.updated_at || new Date().toISOString()),
    String(rec.readable_summary || ''),
    JSON.stringify(rec.deed_snapshot || {})
  ];
  if (existing && existing.rowNum) {
    sheet.getRange(existing.rowNum, 1).setNumberFormat('@');
    sheet.getRange(existing.rowNum, 1, 1, RECORD_HEADERS.length).setValues([rowArr]);
  } else {
    const targetRow = sheet.getLastRow() + 1;
    sheet.getRange(targetRow, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 1, 1, RECORD_HEADERS.length).setValues([rowArr]);
  }
}

/**
 * 欄位級安全合併寫入：
 * - 打卡項目寫入 Daily_Records（絕不覆蓋其他裝置已打的卡）
 * - 筆記與心情紀錄獨立寫入「心情筆記」工作表（同樣支援防覆蓋合併）
 */
function mergeUpsertRecords_(recordsSheet, journalsSheet, deeds, incomingRecords, isFullSync) {
  const lastRow = recordsSheet.getLastRow();
  const colCount = Math.max(recordsSheet.getLastColumn(), RECORD_HEADERS.length);
  const existingByDate = {};

  if (lastRow > 1) {
    const allValues = recordsSheet.getRange(2, 1, lastRow - 1, colCount).getValues();
    allValues.forEach((row, idx) => {
      const key = formatDateKey_(row[0]);
      if (!key) return;
      let entries = {};
      try {
        const parsed = JSON.parse(row[1] || '{}');
        if (parsed && typeof parsed === 'object') entries = parsed;
      } catch (_) {}
      let snap = {};
      try {
        const parsedSnap = JSON.parse(row[6] || '{}');
        if (parsedSnap && typeof parsedSnap === 'object') snap = parsedSnap;
      } catch (_) {}
      existingByDate[key] = {
        rowNum: idx + 2,
        date: key,
        entries,
        journal: String(row[2] || ''),
        done_count: Number(row[3]) || 0,
        updated_at: String(row[4] || ''),
        readable_summary: String(row[5] || ''),
        deed_snapshot: snap
      };
    });
  }

  const journalsMap = readJournalsMap_(journalsSheet);
  const now = new Date();
  const nowIso = now.toISOString();
  const newRows = [];
  const mergedResults = [];

  incomingRecords.forEach((rec) => {
    const dateKey = formatDateKey_(rec.date);
    if (!dateKey) return;

    const existing = existingByDate[dateKey] || null;
    const mergedEntries = Object.assign({}, existing ? existing.entries : {});
    let hasEntryChange = false;

    if (rec.entries_patch && typeof rec.entries_patch === 'object' && Object.keys(rec.entries_patch).length > 0) {
      hasEntryChange = true;
      Object.keys(rec.entries_patch).forEach((deedId) => {
        const val = rec.entries_patch[deedId];
        if (val === null || val === undefined || val === false || val === '' || val === 0) {
          delete mergedEntries[deedId];
        } else {
          mergedEntries[deedId] = val;
        }
      });
    } else if (rec.entries && typeof rec.entries === 'object') {
      const keys = Object.keys(rec.entries);
      if (keys.length > 0) hasEntryChange = true;
      keys.forEach((deedId) => {
        const val = rec.entries[deedId];
        if (val !== null && val !== undefined && val !== false && val !== '' && val !== 0) {
          mergedEntries[deedId] = val;
        } else if (!isFullSync) {
          delete mergedEntries[deedId];
        }
      });
    }

    // 處理獨立筆記工作表「心情筆記」
    const existingJournal = journalsMap[dateKey]
      ? journalsMap[dateKey].journal
      : (existing ? existing.journal : '');
    let mergedJournal = existingJournal;
    let shouldWriteJournal = false;

    if (rec.journal_changed === true) {
      mergedJournal = mergeJournalText_(existingJournal, rec.base_journal, rec.journal);
      shouldWriteJournal = true;
    } else if (isFullSync && rec.journal && !existingJournal) {
      mergedJournal = String(rec.journal);
      shouldWriteJournal = true;
    }

    if (shouldWriteJournal) {
      upsertJournalRow_(journalsSheet, dateKey, mergedJournal, now);
      journalsMap[dateKey] = { date: dateKey, journal: mergedJournal, updated_at: formatReadableTimestamp_(now) };
    }

    const mergedSnapshot = enrichDeedSnapshot_(
      deeds,
      mergedEntries,
      existing ? existing.deed_snapshot : null,
      rec.deed_snapshot || null
    );
    const doneCount = countDoneDeeds_(deeds, mergedEntries, mergedSnapshot);
    const readableSummary = buildReadableSummary_(deeds, mergedEntries, mergedSnapshot);

    // 只有當該日有打卡資料或原本已存在 Daily_Records 列時才寫入 Daily_Records（純寫筆記不產生空打卡列）
    if (hasEntryChange || existing || Object.keys(mergedEntries).length > 0) {
      const rowArr = [
        dateKey,
        JSON.stringify(mergedEntries),
        '', // Daily_Records 不存放筆記
        doneCount,
        nowIso,
        readableSummary,
        JSON.stringify(mergedSnapshot)
      ];

      if (existing && existing.rowNum) {
        recordsSheet.getRange(existing.rowNum, 1).setNumberFormat('@');
        recordsSheet.getRange(existing.rowNum, 1, 1, RECORD_HEADERS.length).setValues([rowArr]);
        existing.entries = mergedEntries;
        existing.journal = '';
        existing.deed_snapshot = mergedSnapshot;
      } else {
        newRows.push(rowArr);
        existingByDate[dateKey] = {
          rowNum: lastRow + newRows.length,
          date: dateKey,
          entries: mergedEntries,
          journal: '',
          deed_snapshot: mergedSnapshot
        };
      }
    }

    mergedResults.push({
      date: dateKey,
      entries: mergedEntries,
      journal: mergedJournal,
      done_count: doneCount,
      updated_at: nowIso,
      readable_summary: readableSummary,
      deed_snapshot: mergedSnapshot
    });
  });

  if (newRows.length > 0) {
    const startRow = recordsSheet.getLastRow() + 1;
    recordsSheet.getRange(startRow, 1, newRows.length, 1).setNumberFormat('@');
    recordsSheet.getRange(startRow, 1, newRows.length, RECORD_HEADERS.length).setValues(newRows);
  }

  return mergedResults;
}

// ==================== 產生純淨月報表（不含筆記欄，完全對應 2021善行記錄「7」工作表） ====================
function handleGenerateMonthlySheet_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const year = Number(payload.year);
  const month = Number(payload.month);
  const deeds = Array.isArray(payload.deeds) ? payload.deeds : [];
  const days = Array.isArray(payload.days) ? payload.days : [];

  if (!year || !month || deeds.length === 0) {
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: '缺少月份或固定善行設定資料' });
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
  const totalCols = lastDeedCol; // 純善行報表，不含筆記欄
  const firstDataRow = 4;
  const lastDataRow = firstDataRow + days.length - 1;
  const totalRows = lastDataRow;

  deeds.forEach((d, idx) => {
    if (d.mode === 'text') {
      sheet.getRange(firstDataRow, deedStartCol + idx, days.length, 1).setNumberFormat('@');
    }
  });

  const row1 = new Array(totalCols).fill('');
  row1[0] = '月份';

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

  const row2 = new Array(totalCols).fill('');
  row2[0] = month;
  row2[1] = '星期';
  row2[2] = '當日';
  deeds.forEach((d, idx) => {
    row2[deedStartCol - 1 + idx] = d.name;
  });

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
    return row;
  });

  const allRows = [row1, row2, row3].concat(dataRows);
  sheet.getRange(1, 1, allRows.length, totalCols).setValues(allRows);

  mergeRanges.forEach((m) => {
    sheet.getRange(m[0], m[1], m[2], m[3]).merge();
  });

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

  sheet.setFrozenRows(3);
  sheet.setFrozenColumns(3);

  sheet.setColumnWidth(1, 58);
  sheet.setColumnWidth(2, 54);
  sheet.setColumnWidth(3, 56);
  deeds.forEach((d, idx) => {
    sheet.setColumnWidth(deedStartCol + idx, d.mode === 'text' ? 92 : 70);
  });
  sheet.setRowHeight(1, 26);
  sheet.setRowHeight(2, 42);
  sheet.setRowHeight(3, 28);

  const sheetUrl = ss.getUrl() + '#gid=' + sheet.getSheetId();
  return jsonResponse_({
    ok: true,
    version: GAS_VERSION,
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
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: '缺少年份或固定善行設定資料' });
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
    version: GAS_VERSION,
    sheetName,
    sheetId: sheet.getSheetId(),
    sheetUrl
  });
}
