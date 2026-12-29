/**
 * 善行日誌・每日打卡與統計 — Google Apps Script 後端 API（v1.2）
 *
 * 更新內容（v1.2）：
 * 1. 【多裝置防呆合併同步】`action: "sync"` 改採「欄位級差異合併（entries_patch）」：
 *    當手機與電腦同時開啟且未重新整理就各自打卡時，GAS 會在 LockService 鎖定內讀取試算表最新資料，
 *    僅合併本次有異動的善行欄位，絕不覆蓋其他裝置已打的卡，並立即回傳合併後最新紀錄給前端！
 * 2. 【善行封存與歷史名稱快照】
 *    - `Config_Deeds` 新增 `archived`、`archived_at` 欄位，封存後的善行不再出現於每日打卡，但保留原名稱與模式供歷史統計。
 *    - `Daily_Records` 新增 `readable_summary`（人類可讀摘要，如「晨起緣念:✓ | 拜佛:50 | 背書:3-1」）與
 *      `deed_snapshot_json`（當日打卡善行的名稱／模式快照），即使原善行遭封存或刪除，歷史紀錄仍完全可辨識！
 * 3. 【版本回報】所有 API 回應皆附帶 `version: "1.2"`，方便網站端確認前後端版本一致。
 *
 * 更新既有部署步驟（原 GAS ID 不變）：
 * 1. 開啟 Google 試算表 →「擴充功能」→「Apps Script」。
 * 2. 全選覆蓋貼入本檔案內容並按 Ctrl+S 儲存。
 * 3. 點右上角「部署」→「管理部署作業」→ 點目前部署右側鉛筆「編輯」→ 版本改選「建立新版本」→「部署」。
 */

const GAS_VERSION = '1.2';
const SHEET_DEEDS = 'Config_Deeds';
const SHEET_RECORDS = 'Daily_Records';

const DEED_HEADERS = [
  'id', 'name', 'category', 'mode', 'unit',
  'quick_steps_json', 'placeholder', 'active', 'sort_order', 'updated_at',
  'archived', 'archived_at'
];

const RECORD_HEADERS = [
  'date', 'entries_json', 'journal', 'done_count', 'updated_at',
  'readable_summary', 'deed_snapshot_json'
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
  } else {
    // 若試算表為舊版欄位數，自動往右補齊新版標題欄，不影響既有資料
    const curCols = sheet.getLastColumn();
    if (curCols < headers.length) {
      const existingHdrs = sheet.getRange(1, 1, 1, curCols).getValues()[0];
      const newHdrs = headers.slice(curCols);
      sheet.getRange(1, curCols + 1, 1, newHdrs.length)
        .setValues([newHdrs])
        .setBackground('#CFE2F3')
        .setFontWeight('bold');
      // 保留原標題不動
      void existingHdrs;
    }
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
  // 若找不到 deed 定義，有非空非 false 非 0 值即視為有做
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

/**
 * 產生當日人類可讀打卡摘要（方便直接在 Google Sheet 查看 Daily_Records）
 * 例：晨起緣念:✓ | 拜佛:50拜 | 背書:3-1
 */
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

/**
 * 為所有已打卡的 deedId 補齊名稱／分類／模式快照，確保未來刪除或封存仍可對應
 */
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

/**
 * 合併兩個裝置對同一天筆記的編輯（防呆：不互相覆蓋）
 */
function mergeJournalText_(existingJournal, baseJournal, newJournal) {
  const cur = String(existingJournal || '');
  const next = String(newJournal || '');
  if (baseJournal === undefined || baseJournal === null) {
    return next;
  }
  const base = String(baseJournal || '');
  // 若雲端內容與本次編輯前的基準一致（或雲端原本為空），可直接套用新內容
  if (!cur || cur === base || cur === next) {
    return next;
  }
  // 雲端已被另一裝置修改過：若本次清空則保留雲端，否則合併兩邊不重複的行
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
 * - ?action=pull (預設)           : 讀取雲端善行設定與所有每日紀錄
 * - ?action=list_deeds            : 僅讀取固定善行清單（供其他模組查詢可用名稱與 ID）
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
    const records = readRecords_(recordsSheet);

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
 * - action = 'sync' / 'full_sync'      : 欄位級防呆合併同步（不覆蓋其他裝置的打卡紀錄）
 * - action = 'external_checkin'        : 跨模組連動自動打卡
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

    const deedsSheet = getOrInitSheet_(SHEET_DEEDS, DEED_HEADERS);
    const recordsSheet = getOrInitSheet_(SHEET_RECORDS, RECORD_HEADERS);

    if (Array.isArray(payload.deeds)) {
      replaceAllDeeds_(deedsSheet, payload.deeds);
    }

    const latestDeeds = readDeeds_(deedsSheet);
    let mergedRecords = [];

    if (Array.isArray(payload.records) && payload.records.length > 0) {
      mergedRecords = mergeUpsertRecords_(recordsSheet, latestDeeds, payload.records, action === 'full_sync');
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
      // 優先匹配未封存的善行，其次匹配全部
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

  const snapshot = enrichDeedSnapshot_(deeds, entries, existingRec.deed_snapshot, null);
  const doneCount = countDoneDeeds_(deeds, entries, snapshot);
  const readableSummary = buildReadableSummary_(deeds, entries, snapshot);
  const nowIso = new Date().toISOString();

  if (updated.length > 0 || journalAppend) {
    writeRecordRow_(recordsSheet, {
      date: dateKey,
      entries,
      journal,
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

// ==================== 資料讀寫輔助 ====================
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
      archivedAt: String(row[11] || '')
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
      archived ? String(d.archivedAt || nowIso) : ''
    ];
  });
  sheet.getRange(2, 1, rows.length, DEED_HEADERS.length).setValues(rows);
}

function writeRecordRow_(sheet, rec) {
  const existing = findRecordByDate_(sheet, rec.date);
  const rowArr = [
    rec.date,
    JSON.stringify(rec.entries || {}),
    String(rec.journal || ''),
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
 * 欄位級安全合併寫入（核心防呆機制）：
 * - 若收到 `entries_patch`：只更新本次有變動的 deedId，絕不覆蓋其他裝置在試算表上已打的卡！
 * - 若收到 `full_sync` 且無 `entries_patch`：對現有試算表紀錄做安全聯集合併（保留雲端獨有打卡項），避免全量推送蓋掉另一裝置資料。
 */
function mergeUpsertRecords_(sheet, deeds, incomingRecords, isFullSync) {
  const lastRow = sheet.getLastRow();
  const colCount = Math.max(sheet.getLastColumn(), RECORD_HEADERS.length);
  const existingByDate = {};

  if (lastRow > 1) {
    const allValues = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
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

  const nowIso = new Date().toISOString();
  const newRows = [];
  const mergedResults = [];

  incomingRecords.forEach((rec) => {
    const dateKey = formatDateKey_(rec.date);
    if (!dateKey) return;

    const existing = existingByDate[dateKey] || null;
    const mergedEntries = Object.assign({}, existing ? existing.entries : {});
    let mergedJournal = existing ? existing.journal : '';

    if (rec.entries_patch && typeof rec.entries_patch === 'object') {
      // 欄位級增量合併：只套用有異動的 deedId，其餘保留雲端原值！
      Object.keys(rec.entries_patch).forEach((deedId) => {
        const val = rec.entries_patch[deedId];
        if (val === null || val === undefined || val === false || val === '' || val === 0) {
          delete mergedEntries[deedId];
        } else {
          mergedEntries[deedId] = val;
        }
      });
    } else if (rec.entries && typeof rec.entries === 'object') {
      // 相容舊版前端或全量推送：與雲端做聯集合併，不清空其他裝置獨有的打卡項
      Object.keys(rec.entries).forEach((deedId) => {
        const val = rec.entries[deedId];
        if (val !== null && val !== undefined && val !== false && val !== '' && val !== 0) {
          mergedEntries[deedId] = val;
        } else if (!isFullSync) {
          delete mergedEntries[deedId];
        }
      });
    }

    if (rec.journal_changed === true) {
      mergedJournal = mergeJournalText_(mergedJournal, rec.base_journal, rec.journal);
    } else if (!existing && rec.journal) {
      mergedJournal = String(rec.journal);
    } else if (isFullSync && rec.journal && !mergedJournal) {
      mergedJournal = String(rec.journal);
    }

    const mergedSnapshot = enrichDeedSnapshot_(
      deeds,
      mergedEntries,
      existing ? existing.deed_snapshot : null,
      rec.deed_snapshot || null
    );
    const doneCount = countDoneDeeds_(deeds, mergedEntries, mergedSnapshot);
    const readableSummary = buildReadableSummary_(deeds, mergedEntries, mergedSnapshot);

    const rowArr = [
      dateKey,
      JSON.stringify(mergedEntries),
      mergedJournal,
      doneCount,
      nowIso,
      readableSummary,
      JSON.stringify(mergedSnapshot)
    ];

    if (existing && existing.rowNum) {
      sheet.getRange(existing.rowNum, 1).setNumberFormat('@');
      sheet.getRange(existing.rowNum, 1, 1, RECORD_HEADERS.length).setValues([rowArr]);
      existing.entries = mergedEntries;
      existing.journal = mergedJournal;
      existing.deed_snapshot = mergedSnapshot;
    } else {
      newRows.push(rowArr);
      existingByDate[dateKey] = {
        rowNum: lastRow + newRows.length,
        date: dateKey,
        entries: mergedEntries,
        journal: mergedJournal,
        deed_snapshot: mergedSnapshot
      };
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
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, newRows.length, 1).setNumberFormat('@');
    sheet.getRange(startRow, 1, newRows.length, RECORD_HEADERS.length).setValues(newRows);
  }

  return mergedResults;
}

// ==================== 產生月報表（參考 2021善行記錄「7」工作表） ====================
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
  const journalCol = lastDeedCol + 1;
  const totalCols = journalCol;
  const firstDataRow = 4;
  const lastDataRow = firstDataRow + days.length - 1;
  const totalRows = lastDataRow;

  deeds.forEach((d, idx) => {
    if (d.mode === 'text') {
      sheet.getRange(firstDataRow, deedStartCol + idx, days.length, 1).setNumberFormat('@');
    }
  });
  sheet.getRange(firstDataRow, journalCol, days.length, 1).setNumberFormat('@');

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

  const row2 = new Array(totalCols).fill('');
  row2[0] = month;
  row2[1] = '星期';
  row2[2] = '當日';
  deeds.forEach((d, idx) => {
    row2[deedStartCol - 1 + idx] = d.name;
  });
  row2[journalCol - 1] = '心情／善行筆記';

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
