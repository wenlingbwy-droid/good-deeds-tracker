/**
 * 善行日誌・每日打卡與統計 — Google Apps Script 後端 API（v1.5 安全強化版）
 *
 * 更新內容（v1.5）：
 * 1. 【全端點存取密碼驗證】全面改為 POST 存取，並強制驗證 GAS「專案設定 → 指令碼屬性」中的 `API_SECRET`
 *    （相容舊鍵名 `EXTERNAL_API_TOKEN`），防止未授權者讀取個人心情筆記或篡改打卡資料。
 * 2. 【關閉 GET 讀寫端點】移除 `doGet` 資料讀取與外部打卡（防 CSRF 與 URL 紀錄外洩金鑰）。
 * 3. 【防公式注入與邊界驗證】寫入儲存格的自由文字自動跳脫 `= + - @` 開頭字元；驗證年份／月份／筆數上限，
 *    並禁止空陣列意外清空 `Config_Deeds`。
 *
 * 初次升級 v1.5 必要步驟（原 GAS ID 不變）：
 * 1. 開啟 Google 試算表 →「擴充功能」→「Apps Script」。
 * 2. 全選覆蓋貼入本檔案內容並按 Ctrl+S 儲存。
 * 3. 點左側齒輪「專案設定」→ 拉到最下方「指令碼屬性」→「新增指令碼屬性」：
 *    - 屬性：`API_SECRET`
 *    - 值：自訂一組您的專屬存取密碼（建議 12 字以上英數混合）→ 儲存。
 * 4. 點右上角「部署」→「管理部署作業」→ 鉛筆「編輯」→ 版本選「建立新版本」→「部署」。
 */

const GAS_VERSION = '1.5.1';
const SHEET_DEEDS = 'Config_Deeds';
const SHEET_RECORDS = 'Daily_Records';
const SHEET_JOURNALS = '心情筆記';

const MONTHLY_TAB_COLOR = '#3D85C6'; // 月報表分頁標籤色（沉穩藍）
const ANNUAL_TAB_COLOR = '#F1C232';  // 年度總和分頁標籤色（暖金黃）

const MAX_DEEDS = 200;
const MAX_RECORDS_PER_SYNC = 400;
const MAX_JOURNAL_LENGTH = 20000;
const MAX_SHORT_TEXT = 120;
const MAX_ENTRY_TEXT = 500;

const DEED_HEADERS = [
  'id', 'name', 'category', 'mode', 'unit',
  'quick_steps_json', 'placeholder', 'active', 'sort_order', 'updated_at',
  'archived', 'archived_at', 'start_date'
];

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

/**
 * 強制驗證存取密碼（所有讀寫 API 皆須通過）
 */
function checkApiSecret_(providedToken) {
  const props = PropertiesService.getScriptProperties();
  const expected = String(props.getProperty('API_SECRET') || props.getProperty('EXTERNAL_API_TOKEN') || '').trim();
  if (!expected) {
    return {
      ok: false,
      error: '尚未在 GAS 指令碼屬性設定 API_SECRET，請先至 Apps Script「專案設定 → 指令碼屬性」新增 API_SECRET 密碼'
    };
  }
  const actual = String(providedToken || '').trim();
  if (!actual || actual !== expected) {
    return {
      ok: false,
      error: '存取密碼錯誤，請確認設定頁的存取密碼是否與 GAS 指令碼屬性 API_SECRET 一致'
    };
  }
  return { ok: true };
}

/**
 * 防試算表公式注入：若文字開頭為 = + - @（忽略前導空白），自動前綴單引號強制純文字
 */
function sanitizeCellText_(raw, maxLen) {
  let s = String(raw === undefined || raw === null ? '' : raw);
  if (maxLen && s.length > maxLen) s = s.slice(0, maxLen);
  if (/^\s*[=+\-@\t\r]/.test(s)) {
    return "'" + s;
  }
  return s;
}

/**
 * 讀回儲存格時還原防注入前綴（不影響顯示）
 */
function unsanitizeLeadingQuote_(raw) {
  const s = String(raw === undefined || raw === null ? '' : raw);
  return s;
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
    sheet.setColumnWidth(1, 108);
    sheet.setColumnWidth(2, 64);
    sheet.setColumnWidth(3, 560);
    sheet.setColumnWidth(4, 148);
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

/**
 * 計算善行項目欄寬：
 * - 2 字或 4 字：固定 37px（2 字單行、4 字剛好 2x2 換行）
 * - 其他字數：依全半形視覺字寬動態調整
 */
function calcDeedColWidth_(name) {
  const s = String(name || '').trim();
  const charCount = s.length;
  if (charCount === 2 || charCount === 4) {
    return 37;
  }
  let visualPx = 0;
  for (let i = 0; i < s.length; i += 1) {
    visualPx += s.charCodeAt(i) > 255 ? 14 : 8;
  }
  if (charCount >= 6) {
    return Math.max(52, Math.min(110, Math.ceil(visualPx / 2) + 16));
  }
  return Math.max(37, Math.min(96, Math.ceil(visualPx) + 12));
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

/**
 * GET 已關閉資料讀寫（防止 URL 外洩金鑰與 CSRF 跨站觸發）
 * 所有讀寫操作一律改由 POST JSON Body 並攜帶 token
 */
function doGet() {
  return jsonResponse_({
    ok: false,
    version: GAS_VERSION,
    error: '為保護個人資料，v1.5 起已停用 GET 讀寫，請改用 POST 並攜帶存取密碼（token）呼叫'
  });
}

/**
 * POST（所有端點強制驗證 token === API_SECRET）：
 * - action = 'pull'                    : 讀取善行設定、每日打卡與獨立「心情筆記」
 * - action = 'list_deeds'              : 僅讀取固定善行清單
 * - action = 'sync' / 'full_sync'      : 欄位級防呆合併同步
 * - action = 'external_checkin'        : 跨模組連動自動打卡（含 iOS 捷徑與背書工具）
 * - action = 'generate_monthly_sheet'  : 產生／更新指定月份純淨月報表
 * - action = 'generate_annual_sheet'   : 產生／更新指定年份「年度總和」報表
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const rawBody = (e && e.postData && e.postData.contents) || '{}';
    if (rawBody.length > 2000000) {
      return jsonResponse_({ ok: false, version: GAS_VERSION, error: '請求資料過大' });
    }
    const payload = JSON.parse(rawBody);

    // 1. 全端點強制驗證存取密碼
    const auth = checkApiSecret_(payload.token);
    if (!auth.ok) {
      return jsonResponse_({ ok: false, version: GAS_VERSION, error: auth.error });
    }

    const action = String(payload.action || 'sync').trim();

    if (action === 'pull') {
      return handlePull_();
    }

    if (action === 'list_deeds') {
      const deedsSheet = getOrInitSheet_(SHEET_DEEDS, DEED_HEADERS);
      const deeds = readDeeds_(deedsSheet);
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
          archived: d.archived,
          startDate: d.startDate
        }))
      });
    }

    if (action === 'external_checkin' || action === 'checkin') {
      return handleExternalCheckin_(payload);
    }

    if (action === 'generate_monthly_sheet') {
      return handleGenerateMonthlySheet_(payload);
    }

    if (action === 'generate_annual_sheet') {
      return handleGenerateAnnualSheet_(payload);
    }

    // sync / full_sync
    const deedsSheet = getOrInitSheet_(SHEET_DEEDS, DEED_HEADERS);
    const recordsSheet = getOrInitSheet_(SHEET_RECORDS, RECORD_HEADERS);
    const journalsSheet = getOrInitJournalsSheet_();

    if (Array.isArray(payload.deeds)) {
      if (payload.deeds.length > MAX_DEEDS) {
        return jsonResponse_({ ok: false, version: GAS_VERSION, error: '善行項目超過上限（最多 ' + MAX_DEEDS + ' 項）' });
      }
      // 防誤清空保護：若現有試算表有善行設定，不允許未明確確認的空陣列直接清空
      const existingCount = Math.max(0, deedsSheet.getLastRow() - 1);
      if (payload.deeds.length === 0 && existingCount > 0 && payload.allow_empty_deeds !== true) {
        return jsonResponse_({ ok: false, version: GAS_VERSION, error: '安全防呆：已攔截空善行清單覆蓋既有設定' });
      }
      replaceAllDeeds_(deedsSheet, payload.deeds);
    }

    const latestDeeds = readDeeds_(deedsSheet);
    let mergedRecords = [];

    if (Array.isArray(payload.records) && payload.records.length > 0) {
      if (payload.records.length > MAX_RECORDS_PER_SYNC) {
        return jsonResponse_({ ok: false, version: GAS_VERSION, error: '單次同步筆數超過上限' });
      }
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
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: '處理請求時發生錯誤：' + err.message });
  } finally {
    lock.releaseLock();
  }
}

// ==================== POST action=pull ====================
function handlePull_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const deedsSheet = getOrInitSheet_(SHEET_DEEDS, DEED_HEADERS);
  const recordsSheet = getOrInitSheet_(SHEET_RECORDS, RECORD_HEADERS);
  const journalsSheet = getOrInitJournalsSheet_();

  const deeds = readDeeds_(deedsSheet);
  const records = readRecords_(recordsSheet);
  const journalsMap = readJournalsMap_(journalsSheet);

  const recordsByDate = {};
  records.forEach((r) => {
    if (journalsMap[r.date] !== undefined) {
      r.journal = journalsMap[r.date].journal;
    }
    recordsByDate[r.date] = r;
  });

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
    deeds,
    records
  });
}

// ==================== 跨模組連動自動打卡核心程式 ====================
function handleExternalCheckin_(payload) {
  const deedsSheet = getOrInitSheet_(SHEET_DEEDS, DEED_HEADERS);
  const recordsSheet = getOrInitSheet_(SHEET_RECORDS, RECORD_HEADERS);
  const journalsSheet = getOrInitJournalsSheet_();

  const deeds = readDeeds_(deedsSheet);
  const source = String(payload.source || 'external').trim().slice(0, 60);
  const dateKey = payload.date ? formatDateKey_(payload.date) : getTodayDateKey_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) {
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: '日期格式需為 YYYY-MM-DD' });
  }

  let items = [];
  if (Array.isArray(payload.items) && payload.items.length > 0) {
    items = payload.items.slice(0, 50);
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
    const reqName = String(item.deed_name || '').trim().slice(0, MAX_SHORT_TEXT);
    let deed = null;

    if (reqId) {
      deed = deeds.find((d) => d.id === reqId) || null;
    }
    if (!deed && reqName) {
      deed = deeds.find((d) => !d.archived && String(d.name || '').trim() === reqName)
        || deeds.find((d) => String(d.name || '').trim() === reqName)
        || null;
    }

    if (!deed && item.auto_create && reqName && deeds.length < MAX_DEEDS) {
      const mode = ['boolean', 'count', 'text'].indexOf(item.mode) >= 0 ? item.mode : 'boolean';
      deed = {
        id: reqId || ('deed_' + Date.now() + '_' + Math.floor(Math.random() * 1000)),
        name: reqName,
        category: String(item.category || '').trim().slice(0, 40),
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
      const incomingText = String(item.value !== undefined && item.value !== null ? item.value : '').trim().slice(0, MAX_ENTRY_TEXT)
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

  const journalAppend = String(payload.journal_append || '').trim().slice(0, MAX_JOURNAL_LENGTH);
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
      journal: unsanitizeLeadingQuote_(row[2]),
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
    if (existing && existing.rowNum) {
      sheet.deleteRow(existing.rowNum);
    }
    return;
  }

  const safeJournal = sanitizeCellText_(String(journalText), MAX_JOURNAL_LENGTH);
  const rowArr = [
    dateKey,
    getWeekdayLabel_(dateKey),
    safeJournal,
    formatReadableTimestamp_(nowDate)
  ];

  let targetRow;
  if (existing && existing.rowNum) {
    targetRow = existing.rowNum;
    sheet.getRange(targetRow, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 3).setNumberFormat('@');
    sheet.getRange(targetRow, 1, 1, JOURNAL_HEADERS.length).setValues([rowArr]);
  } else {
    targetRow = sheet.getLastRow() + 1;
    sheet.getRange(targetRow, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 3).setNumberFormat('@');
    sheet.getRange(targetRow, 1, 1, JOURNAL_HEADERS.length).setValues([rowArr]);
  }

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
      journal: String(row[2] || ''),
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
    const mode = ['boolean', 'count', 'text'].indexOf(d.mode) >= 0 ? d.mode : 'boolean';
    return [
      sanitizeCellText_(d.id || '', 80),
      sanitizeCellText_(d.name || '', MAX_SHORT_TEXT),
      sanitizeCellText_(d.category || '', 40),
      mode,
      sanitizeCellText_(d.unit || '', 16),
      JSON.stringify(Array.isArray(d.quickSteps) ? d.quickSteps.slice(0, 10) : []),
      sanitizeCellText_(d.placeholder || '', MAX_SHORT_TEXT),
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
  const rowArr = [
    rec.date,
    JSON.stringify(rec.entries || {}),
    '',
    Number(rec.done_count) || 0,
    String(rec.updated_at || new Date().toISOString()),
    sanitizeCellText_(rec.readable_summary || '', 2000),
    JSON.stringify(rec.deed_snapshot || {})
  ];
  if (existing && existing.rowNum) {
    sheet.getRange(existing.rowNum, 1).setNumberFormat('@');
    sheet.getRange(existing.rowNum, 6).setNumberFormat('@');
    sheet.getRange(existing.rowNum, 1, 1, RECORD_HEADERS.length).setValues([rowArr]);
  } else {
    const targetRow = sheet.getLastRow() + 1;
    sheet.getRange(targetRow, 1).setNumberFormat('@');
    sheet.getRange(targetRow, 6).setNumberFormat('@');
    sheet.getRange(targetRow, 1, 1, RECORD_HEADERS.length).setValues([rowArr]);
  }
}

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
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) return;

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
          mergedEntries[deedId] = typeof val === 'string' ? val.slice(0, MAX_ENTRY_TEXT) : val;
        }
      });
    } else if (rec.entries && typeof rec.entries === 'object') {
      const keys = Object.keys(rec.entries);
      if (keys.length > 0) hasEntryChange = true;
      keys.forEach((deedId) => {
        const val = rec.entries[deedId];
        if (val !== null && val !== undefined && val !== false && val !== '' && val !== 0) {
          mergedEntries[deedId] = typeof val === 'string' ? val.slice(0, MAX_ENTRY_TEXT) : val;
        } else if (!isFullSync) {
          delete mergedEntries[deedId];
        }
      });
    }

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

    if (hasEntryChange || existing || Object.keys(mergedEntries).length > 0) {
      const rowArr = [
        dateKey,
        JSON.stringify(mergedEntries),
        '',
        doneCount,
        nowIso,
        sanitizeCellText_(readableSummary, 2000),
        JSON.stringify(mergedSnapshot)
      ];

      if (existing && existing.rowNum) {
        recordsSheet.getRange(existing.rowNum, 1).setNumberFormat('@');
        recordsSheet.getRange(existing.rowNum, 6).setNumberFormat('@');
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
    recordsSheet.getRange(startRow, 6, newRows.length, 1).setNumberFormat('@');
    recordsSheet.getRange(startRow, 1, newRows.length, RECORD_HEADERS.length).setValues(newRows);
  }

  return mergedResults;
}

// ==================== 產生純淨月報表 ====================
function handleGenerateMonthlySheet_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const year = Math.floor(Number(payload.year));
  const month = Math.floor(Number(payload.month));
  const deeds = Array.isArray(payload.deeds) ? payload.deeds : [];
  const days = Array.isArray(payload.days) ? payload.days : [];

  if (!year || year < 2000 || year > 2100 || !month || month < 1 || month > 12) {
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: '年份或月份超出合法範圍' });
  }
  if (deeds.length === 0 || deeds.length > MAX_DEEDS) {
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: '善行項目數量不合法' });
  }
  if (days.length === 0 || days.length > 31) {
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: '月份天數資料不合法' });
  }

  const sheetName = year + '年' + month + '月';
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    // 新增的報表工作表一律放在最後面
    sheet = ss.insertSheet(sheetName, ss.getSheets().length);
  } else {
    sheet.getRange(1, 1, Math.max(1, sheet.getMaxRows()), Math.max(1, sheet.getMaxColumns())).breakApart();
    sheet.clear();
  }
  sheet.setTabColor(MONTHLY_TAB_COLOR);

  const deedStartCol = 4;
  const deedCount = deeds.length;
  const lastDeedCol = deedStartCol + deedCount - 1;
  const totalCols = lastDeedCol;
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
    const cat = sanitizeCellText_(String(deeds[i].category || '').trim(), 40);
    const nextCat = i + 1 < deedCount ? sanitizeCellText_(String(deeds[i + 1].category || '').trim(), 40) : null;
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
    row2[deedStartCol - 1 + idx] = sanitizeCellText_(d.name, MAX_SHORT_TEXT);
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
      if (v === undefined || v === null || v === '') {
        row[deedStartCol - 1 + dIdx] = '';
      } else if (deed.mode === 'text') {
        row[deedStartCol - 1 + dIdx] = sanitizeCellText_(v, MAX_ENTRY_TEXT);
      } else {
        row[deedStartCol - 1 + dIdx] = v;
      }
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
    sheet.setColumnWidth(deedStartCol + idx, calcDeedColWidth_(d.name));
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

// ==================== 產生年報表 ====================
function handleGenerateAnnualSheet_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const year = Math.floor(Number(payload.year));
  const deeds = Array.isArray(payload.deeds) ? payload.deeds : [];
  const months = Array.isArray(payload.months) ? payload.months : [];

  if (!year || year < 2000 || year > 2100) {
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: '年份超出合法範圍' });
  }
  if (deeds.length === 0 || deeds.length > MAX_DEEDS) {
    return jsonResponse_({ ok: false, version: GAS_VERSION, error: '善行項目數量不合法' });
  }

  const sheetName = year + '年度總和';
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    // 新增的年度總和工作表一律放在最後面
    sheet = ss.insertSheet(sheetName, ss.getSheets().length);
  } else {
    sheet.getRange(1, 1, Math.max(1, sheet.getMaxRows()), Math.max(1, sheet.getMaxColumns())).breakApart();
    sheet.clear();
  }
  sheet.setTabColor(ANNUAL_TAB_COLOR);

  const totalCols = deeds.length + 2;
  const totalRows = 14;

  const row1 = [year + '年度'].concat(deeds.map((d) => sanitizeCellText_(d.name, MAX_SHORT_TEXT))).concat(['當月打卡天數']);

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
      const val = mData.values ? Number(mData.values[d.id]) || 0 : 0;
      row.push(val ? val : '');
    });
    const days = Number(mData.checkedInDays) || 0;
    row.push(days ? days : '');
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
  deeds.forEach((d, idx) => {
    sheet.setColumnWidth(2 + idx, calcDeedColWidth_(d.name));
  });
  sheet.setColumnWidth(totalCols, 68);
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
