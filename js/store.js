/**
 * 善行日誌 — 資料狀態管理、LocalStorage 持久化、欄位級防呆合併同步、善行封存與歷史快照
 */
window.GoodDeedsStore = (() => {
  const APP_VERSION = 'v1.5.1';
  const STORAGE_KEY = 'good_deeds_tracker_v1';
  const PENDING_KEY = 'good_deeds_pending_patches_v1';
  const SYNC_DEBOUNCE_MS = 1600;
  const GAS_ID_REGEX = /^[A-Za-z0-9_-]{20,120}$/;
  const FORMULA_PREFIX_REGEX = /^\s*[=+\-@\t\r]/;

  const WEEKDAYS_ZH = ['週日', '週一', '週二', '週三', '週四', '週五', '週六'];
  const MONTHS_ZH = ['一月', '二月', '三月', '四月', '五月', '六月', '七月', '八月', '九月', '十月', '十一月', '十二月'];

  let syncTimer = null;
  let isSyncing = false;
  let lastPullAt = 0;
  let cloudGasVersion = '';
  let onSyncStateChange = () => {};
  let onRemoteDataMerged = () => {};

  function getLocalDateStr(d = new Date()) {
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function parseDateStr(dateStr) {
    const [y, m, d] = dateStr.split('-').map(Number);
    return new Date(y, m - 1, d);
  }

  function shiftDateStr(dateStr, offsetDays) {
    const d = parseDateStr(dateStr);
    d.setDate(d.getDate() + offsetDays);
    return getLocalDateStr(d);
  }

  function daysBetweenInclusive(startStr, endStr) {
    if (!startStr || !endStr || startStr > endStr) return 0;
    const s = parseDateStr(startStr);
    const e = parseDateStr(endStr);
    return Math.round((e - s) / 86400000) + 1;
  }

  function cleanDateStr(raw) {
    const s = String(raw || '').trim().slice(0, 10);
    return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
  }

  function formatTimeHHMM(d = new Date()) {
    return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
  }

  function isValidGasId(raw) {
    return GAS_ID_REGEX.test(String(raw || '').trim());
  }

  /**
   * 僅允許合法的 GAS 部署作業 ID（禁止輸入任意外部網址，防止資料誤傳）
   */
  function normalizeGasUrl(raw) {
    const val = String(raw || '').trim();
    if (!val) return '';
    if (!GAS_ID_REGEX.test(val)) return '';
    return `https://script.google.com/macros/s/${val}/exec`;
  }

  function hasDangerousFormulaPrefix(str) {
    return FORMULA_PREFIX_REGEX.test(String(str ?? ''));
  }

  function stripDangerousFormulaPrefix(str) {
    let s = String(str ?? '');
    while (FORMULA_PREFIX_REGEX.test(s)) {
      s = s.replace(/^(\s*)[=+\-@\t\r]+/, '$1');
    }
    return s;
  }

  function isSafeSpreadsheetUrl(url) {
    return /^https:\/\/docs\.google\.com\/spreadsheets\//i.test(String(url || '').trim());
  }

  function createDefaultState() {
    return {
      version: 2,
      deeds: [], // 初始為空白，由使用者自行新增或透過 GAS ID 從 Google Sheet 同步載入
      records: {}, // 'YYYY-MM-DD' -> { entries, journal, updatedAt, deedSnapshot }
      settings: {
        gasId: '',
        apiToken: '',
        theme: 'light',
        layout: 'auto'
      }
    };
  }

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return createDefaultState();
      const parsed = JSON.parse(raw);
      const base = createDefaultState();
      return {
        ...base,
        ...parsed,
        deeds: Array.isArray(parsed.deeds)
          ? parsed.deeds.map((d) => ({
              ...d,
              archived: Boolean(d.archived),
              archivedAt: d.archivedAt || '',
              startDate: cleanDateStr(d.startDate)
            }))
          : [],
        records: parsed.records && typeof parsed.records === 'object' ? parsed.records : {},
        settings: { ...base.settings, ...(parsed.settings || {}) }
      };
    } catch (err) {
      console.error('載入本機資料失敗：', err);
      return createDefaultState();
    }
  }

  /**
   * 欄位級待同步佇列（持久化至 localStorage，防呆避免多裝置互相覆蓋）
   * 結構：{ deedsDirty: boolean, dates: { [dateStr]: { entries: { [deedId]: val | null }, journalChanged: boolean, baseJournal?: string } } }
   */
  function loadPending() {
    try {
      const raw = localStorage.getItem(PENDING_KEY);
      if (!raw) return { deedsDirty: false, dates: {} };
      const parsed = JSON.parse(raw);
      return {
        deedsDirty: Boolean(parsed.deedsDirty),
        dates: parsed.dates && typeof parsed.dates === 'object' ? parsed.dates : {}
      };
    } catch (_) {
      return { deedsDirty: false, dates: {} };
    }
  }

  let state = loadState();
  let pending = loadPending();

  function saveLocal() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (err) {
      console.error('儲存本機資料失敗：', err);
    }
  }

  function savePending() {
    try {
      localStorage.setItem(PENDING_KEY, JSON.stringify(pending));
    } catch (_) {}
  }

  function hasPendingChanges() {
    return pending.deedsDirty || Object.keys(pending.dates).length > 0;
  }

  function emitSync(status, text) {
    onSyncStateChange({ status, text, gasVersion: cloudGasVersion });
  }

  function setSyncListener(fn) {
    onSyncStateChange = typeof fn === 'function' ? fn : () => {};
    const url = getGasUrl();
    if (url) {
      emitSync('synced', '已設定雲端');
    } else {
      emitSync('offline', '離線本機');
    }
  }

  function setRemoteMergeListener(fn) {
    onRemoteDataMerged = typeof fn === 'function' ? fn : () => {};
  }

  function getGasUrl() {
    return normalizeGasUrl(state.settings.gasId);
  }

  function getApiToken() {
    return String(state.settings.apiToken || '').trim();
  }

  function clearAllLocalData() {
    try {
      localStorage.removeItem(STORAGE_KEY);
      localStorage.removeItem(PENDING_KEY);
    } catch (_) {}
    state = createDefaultState();
    pending = { deedsDirty: false, dates: {} };
    cloudGasVersion = '';
    emitSync('offline', '離線本機');
  }

  function getCloudGasVersion() {
    return cloudGasVersion;
  }

  function getSettings() {
    return { ...state.settings };
  }

  function updateSettings(partial) {
    state.settings = { ...state.settings, ...partial };
    saveLocal();
    if (!getGasUrl()) {
      cloudGasVersion = '';
      emitSync('offline', '離線本機');
    }
  }

  // ==================== 善行定義與封存管理 ====================
  function getDeeds({ onlyActive = false, includeArchived = false } = {}) {
    const list = [...state.deeds].sort((a, b) => (a.sortOrder || 0) - (b.sortOrder || 0));
    if (onlyActive) {
      return list.filter((d) => !d.archived && d.active !== false);
    }
    if (!includeArchived) {
      return list.filter((d) => !d.archived);
    }
    return list;
  }

  function getArchivedDeeds() {
    return [...state.deeds]
      .filter((d) => Boolean(d.archived))
      .sort((a, b) => String(b.archivedAt || '').localeCompare(String(a.archivedAt || '')));
  }

  /**
   * 動態取得所有已設定的善行分類（來自 Google Sheet / 本機善行，不寫死）
   */
  function getCategories({ includeArchived = false } = {}) {
    const list = getDeeds({ onlyActive: false, includeArchived });
    const seen = new Set();
    const categories = [];
    list.forEach((d) => {
      const c = String(d.category || '').trim();
      if (c && !seen.has(c)) {
        seen.add(c);
        categories.push(c);
      }
    });
    return categories;
  }

  function getDeedById(id) {
    return state.deeds.find((d) => d.id === id) || null;
  }

  function normalizeOrder() {
    state.deeds
      .sort((a, b) => (a.sortOrder || 0) - (b.sortOrder || 0))
      .forEach((d, idx) => {
        d.sortOrder = idx + 1;
      });
  }

  function addDeed(data) {
    const id = `deed_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    const mode = ['boolean', 'count', 'text'].includes(data.mode) ? data.mode : 'boolean';
    const quickSteps = Array.isArray(data.quickSteps)
      ? data.quickSteps.map(Number).filter((n) => Number.isFinite(n) && n > 0)
      : [];
    // 新建立善行預設以「今日」為開始統計日期，避免影響過去的完成率；若明確傳空字串則不限起始日
    const startDate = data.startDate !== undefined
      ? cleanDateStr(data.startDate)
      : getLocalDateStr();
    const newDeed = {
      id,
      name: String(data.name || '').trim(),
      category: String(data.category || '').trim(),
      mode,
      unit: mode === 'count' ? String(data.unit || '').trim() : '',
      quickSteps: mode === 'count' ? quickSteps : [],
      placeholder: mode === 'text' ? String(data.placeholder || '').trim() : '',
      active: true,
      archived: false,
      archivedAt: '',
      startDate,
      sortOrder: state.deeds.length + 1
    };
    state.deeds.push(newDeed);
    normalizeOrder();
    saveLocal();
    markDeedsDirty();
    return newDeed;
  }

  function updateDeed(id, data) {
    const idx = state.deeds.findIndex((d) => d.id === id);
    if (idx < 0) return null;
    const prev = state.deeds[idx];
    const mode = ['boolean', 'count', 'text'].includes(data.mode) ? data.mode : prev.mode;
    const quickSteps = data.quickSteps !== undefined
      ? (Array.isArray(data.quickSteps) ? data.quickSteps.map(Number).filter((n) => Number.isFinite(n) && n > 0) : [])
      : prev.quickSteps;

    state.deeds[idx] = {
      ...prev,
      name: data.name !== undefined ? String(data.name).trim() : prev.name,
      category: data.category !== undefined ? String(data.category).trim() : prev.category,
      mode,
      unit: mode === 'count' ? (data.unit !== undefined ? String(data.unit).trim() : prev.unit) : '',
      quickSteps: mode === 'count' ? quickSteps : [],
      placeholder: mode === 'text' ? (data.placeholder !== undefined ? String(data.placeholder).trim() : prev.placeholder) : '',
      active: data.active !== undefined ? Boolean(data.active) : prev.active,
      startDate: data.startDate !== undefined ? cleanDateStr(data.startDate) : cleanDateStr(prev.startDate)
    };
    saveLocal();
    markDeedsDirty();
    return state.deeds[idx];
  }

  function moveDeed(id, direction) {
    // 僅在未封存善行間調整順序
    const visible = getDeeds({ onlyActive: false, includeArchived: false });
    const idx = visible.findIndex((d) => d.id === id);
    const target = idx + direction;
    if (idx < 0 || target < 0 || target >= visible.length) return;
    const tmpOrder = visible[idx].sortOrder;
    visible[idx].sortOrder = visible[target].sortOrder;
    visible[target].sortOrder = tmpOrder;
    normalizeOrder();
    saveLocal();
    markDeedsDirty();
  }

  /**
   * 依拖曳後的新 ID 順序重新排列未封存善行
   */
  function reorderDeeds(orderedIds) {
    if (!Array.isArray(orderedIds) || orderedIds.length === 0) return;
    const orderMap = new Map();
    orderedIds.forEach((id, idx) => {
      orderMap.set(id, idx + 1);
    });
    let fallback = orderedIds.length + 1;
    state.deeds.forEach((d) => {
      if (orderMap.has(d.id)) {
        d.sortOrder = orderMap.get(d.id);
      } else {
        d.sortOrder = fallback;
        fallback += 1;
      }
    });
    normalizeOrder();
    saveLocal();
    markDeedsDirty();
  }

  /**
   * 封存善行（取代直接硬刪除）：
   * - 不再顯示於每日打卡與啟用清單
   * - 完整保留名稱、分類與模式，歷史月／年統計及試算表對應完全不遺失
   */
  function archiveDeed(id) {
    const deed = getDeedById(id);
    if (!deed) return;
    deed.archived = true;
    deed.active = false;
    deed.archivedAt = new Date().toISOString();
    saveLocal();
    markDeedsDirty();
  }

  function restoreDeed(id) {
    const deed = getDeedById(id);
    if (!deed) return;
    deed.archived = false;
    deed.active = true;
    deed.archivedAt = '';
    saveLocal();
    markDeedsDirty();
  }

  function countDeedUsageDays(id) {
    let days = 0;
    const deed = getDeedById(id);
    Object.values(state.records || {}).forEach((rec) => {
      if (!rec || !rec.entries) return;
      const meta = deed || rec.deedSnapshot?.[id];
      if (isEntryDone(meta, rec.entries[id])) days += 1;
    });
    return days;
  }

  /**
   * 徹底刪除（刪除前會確保歷史紀錄中皆已寫入該善行的名稱快照，確保歷史對應永不遺失）
   */
  function deleteDeedPermanently(id) {
    const deed = getDeedById(id);
    if (deed) {
      Object.keys(state.records || {}).forEach((dateStr) => {
        const rec = state.records[dateStr];
        if (rec && rec.entries && Object.prototype.hasOwnProperty.call(rec.entries, id)) {
          if (!rec.deedSnapshot) rec.deedSnapshot = {};
          if (!rec.deedSnapshot[id]) {
            rec.deedSnapshot[id] = {
              name: deed.name,
              category: deed.category || '',
              mode: deed.mode || 'boolean',
              unit: deed.unit || ''
            };
          }
        }
      });
    }
    state.deeds = state.deeds.filter((d) => d.id !== id);
    normalizeOrder();
    saveLocal();
    markDeedsDirty();
  }

  // ==================== 每日打卡紀錄 ====================
  function getDayRecord(dateStr) {
    const rec = state.records[dateStr];
    if (!rec) return { entries: {}, journal: '', updatedAt: '', deedSnapshot: {} };
    return {
      entries: { ...(rec.entries || {}) },
      journal: String(rec.journal || ''),
      updatedAt: rec.updatedAt || '',
      deedSnapshot: { ...(rec.deedSnapshot || {}) }
    };
  }

  function isEntryDone(deed, value) {
    if (value === undefined || value === null || value === '') return false;
    const mode = deed ? deed.mode : '';
    if (mode === 'boolean') {
      return value === true || value === 1 || value === '1' || value === 'true';
    }
    if (mode === 'count') {
      const n = Number(value);
      return Number.isFinite(n) && n > 0;
    }
    if (mode === 'text') {
      return String(value).trim().length > 0;
    }
    if (value === false || value === 0 || value === '0' || value === 'false') return false;
    return String(value).trim().length > 0;
  }

  function ensureDatePending(dateStr) {
    if (!pending.dates[dateStr]) {
      pending.dates[dateStr] = { entries: {}, journalChanged: false };
    }
    return pending.dates[dateStr];
  }

  function setEntryValue(dateStr, deedId, rawValue) {
    const deed = getDeedById(deedId);
    if (!deed) return;
    if (!state.records[dateStr]) {
      state.records[dateStr] = { entries: {}, journal: '', updatedAt: '', deedSnapshot: {} };
    }
    if (!state.records[dateStr].deedSnapshot) {
      state.records[dateStr].deedSnapshot = {};
    }
    const entries = state.records[dateStr].entries;
    const pDate = ensureDatePending(dateStr);

    let patchVal = null;
    if (deed.mode === 'boolean') {
      if (rawValue) {
        entries[deedId] = true;
        patchVal = true;
      } else {
        delete entries[deedId];
        patchVal = null;
      }
    } else if (deed.mode === 'count') {
      const num = Math.max(0, Number(rawValue) || 0);
      if (num > 0) {
        entries[deedId] = num;
        patchVal = num;
      } else {
        delete entries[deedId];
        patchVal = null;
      }
    } else if (deed.mode === 'text') {
      const txt = String(rawValue ?? '');
      if (txt.trim().length > 0) {
        entries[deedId] = txt;
        patchVal = txt;
      } else {
        delete entries[deedId];
        patchVal = null;
      }
    }

    // 寫入當日善行名稱快照，避免未來刪除後歷史資料找不到對應項目
    if (patchVal !== null) {
      state.records[dateStr].deedSnapshot[deedId] = {
        name: deed.name,
        category: deed.category || '',
        mode: deed.mode,
        unit: deed.unit || ''
      };
    }

    pDate.entries[deedId] = patchVal;
    state.records[dateStr].updatedAt = new Date().toISOString();
    saveLocal();
    savePending();
    scheduleSync();
  }

  function setJournal(dateStr, text) {
    if (!state.records[dateStr]) {
      state.records[dateStr] = { entries: {}, journal: '', updatedAt: '', deedSnapshot: {} };
    }
    const pDate = ensureDatePending(dateStr);
    if (!pDate.journalChanged) {
      // 記錄編輯前基準文字，讓 GAS 可偵測多裝置併發編輯並合併不覆蓋
      pDate.baseJournal = String(state.records[dateStr].journal || '');
      pDate.journalChanged = true;
    }
    state.records[dateStr].journal = String(text ?? '');
    state.records[dateStr].updatedAt = new Date().toISOString();
    saveLocal();
    savePending();
    scheduleSync();
  }

  function getDayDoneCount(dateStr, deedsList = null) {
    const rec = getDayRecord(dateStr);
    if (deedsList) {
      let done = 0;
      deedsList.forEach((d) => {
        if (isEntryDone(d, rec.entries[d.id])) done += 1;
      });
      return done;
    }
    // 計算當日所有有效打卡項（含已封存／歷史快照項）
    let done = 0;
    Object.keys(rec.entries).forEach((id) => {
      const meta = getDeedById(id) || rec.deedSnapshot?.[id];
      if (isEntryDone(meta, rec.entries[id])) done += 1;
    });
    return done;
  }

  function getRecentTextValue(deedId, beforeDateStr) {
    for (let i = 1; i <= 14; i += 1) {
      const d = shiftDateStr(beforeDateStr, -i);
      const val = state.records[d]?.entries?.[deedId];
      if (val && String(val).trim()) {
        return { date: d, value: String(val).trim() };
      }
    }
    return null;
  }

  function getCurrentStreak(refDateStr = getLocalDateStr()) {
    let streak = 0;
    let cursor = refDateStr;
    if (getDayDoneCount(cursor) === 0) {
      cursor = shiftDateStr(cursor, -1);
    }
    while (getDayDoneCount(cursor) > 0) {
      streak += 1;
      cursor = shiftDateStr(cursor, -1);
      if (streak > 3650) break;
    }
    return streak;
  }

  /**
   * 取得指定日期應顯示與納入分母的善行清單：
   * - 排除 startDate 晚於該日期、且該日期並無打卡紀錄的新增善行，避免回看過去日期時拉低當日完成率
   */
  function getDeedsForDate(dateStr) {
    const rec = getDayRecord(dateStr);
    return getDeeds({ onlyActive: true }).filter((d) => {
      if (!d.startDate || d.startDate <= dateStr) return true;
      return isEntryDone(d, rec.entries[d.id]);
    });
  }

  // ==================== 歷史統計善行解析（依開始統計日期與封存日期精準過濾） ====================
  function resolveDeedsForPeriod(dateStrList) {
    const periodStart = dateStrList[0] || '';
    const periodEnd = dateStrList[dateStrList.length - 1] || '';

    // 1. 掃描該期間所有有打卡紀錄的 deedId
    const recordedIds = new Set();
    dateStrList.forEach((dateStr) => {
      const rec = state.records[dateStr];
      if (!rec || !rec.entries) return;
      Object.keys(rec.entries).forEach((deedId) => {
        const known = getDeedById(deedId);
        const snap = rec.deedSnapshot?.[deedId];
        const meta = known || snap || { name: deedId, category: '歷史封存', mode: 'text', unit: '' };
        if (isEntryDone(meta, rec.entries[deedId])) {
          recordedIds.add(deedId);
        }
      });
    });

    // 2. 啟用中的善行：只納入「開始統計日期 <= 該期間結束日」或「該期間確實有打卡紀錄」的善行
    //    避免新建善行出現在建立之前的歷史月份／年度，拉低過往完成率
    const activeDeeds = getDeeds({ onlyActive: true }).filter((d) => {
      if (recordedIds.has(d.id)) return true;
      if (d.startDate && periodEnd && d.startDate > periodEnd) return false;
      return true;
    });
    const includedIds = new Set(activeDeeds.map((d) => d.id));
    const historicalExtras = [];

    // 3. 補上該期間有紀錄、但目前已暫停／封存／刪除的善行
    const foundExtraIds = new Map();
    dateStrList.forEach((dateStr) => {
      const rec = state.records[dateStr];
      if (!rec || !rec.entries) return;
      Object.keys(rec.entries).forEach((deedId) => {
        if (includedIds.has(deedId) || !recordedIds.has(deedId)) return;
        if (foundExtraIds.has(deedId)) return;
        const known = getDeedById(deedId);
        const snap = rec.deedSnapshot?.[deedId];
        foundExtraIds.set(deedId, known ? { ...known, isHistorical: true } : {
          id: deedId,
          name: snap?.name || `已移除善行(${deedId.slice(-4)})`,
          category: snap?.category || '歷史善行',
          mode: snap?.mode || (typeof rec.entries[deedId] === 'number' ? 'count' : rec.entries[deedId] === true ? 'boolean' : 'text'),
          unit: snap?.unit || '',
          active: false,
          archived: true,
          archivedAt: '',
          startDate: periodStart,
          isHistorical: true,
          sortOrder: 9999
        });
      });
    });

    foundExtraIds.forEach((deedObj) => historicalExtras.push(deedObj));
    historicalExtras.sort((a, b) => (a.sortOrder || 9999) - (b.sortOrder || 9999));

    return [...activeDeeds, ...historicalExtras];
  }

  /**
   * 計算某善行在指定月份的「應打卡天數（eligibleDays）」：
   * - 若於月中才建立（startDate 落在該月中），僅從 startDate 起算（若使用者有提前補登則自動涵蓋）
   * - 若於月中封存（archivedAt 落在該月中），僅算至封存當日（若有更晚紀錄則自動涵蓋）
   */
  function computeDeedMonthWindow(deed, monthStart, monthEnd, recordedDateList) {
    let effStart = monthStart;
    if (deed.startDate && deed.startDate > monthStart) {
      effStart = deed.startDate > monthEnd ? monthEnd : deed.startDate;
    }

    let effEnd = monthEnd;
    const archDate = deed.archived && deed.archivedAt ? cleanDateStr(deed.archivedAt) : '';
    if (archDate && archDate < monthEnd) {
      effEnd = archDate < monthStart ? monthStart : archDate;
    }

    // 若使用者有在起訖區間外補登資料，自動擴展計算區間確保完成率精準且不超過 100%
    if (recordedDateList && recordedDateList.length > 0) {
      const earliest = recordedDateList[0];
      const latest = recordedDateList[recordedDateList.length - 1];
      if (earliest < effStart) effStart = earliest;
      if (latest > effEnd) effEnd = latest;
    }

    if (effStart > effEnd) {
      return { effStart, effEnd, eligibleDays: recordedDateList ? recordedDateList.length : 0 };
    }
    return {
      effStart,
      effEnd,
      eligibleDays: daysBetweenInclusive(effStart, effEnd)
    };
  }

  // ==================== 月／年統計計算 ====================
  function computeMonthlyStats(year, month) {
    const daysInMonth = new Date(year, month, 0).getDate();
    const dateStrList = [];
    for (let day = 1; day <= daysInMonth; day += 1) {
      dateStrList.push(`${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`);
    }
    const monthStart = dateStrList[0];
    const monthEnd = dateStrList[dateStrList.length - 1];

    const deeds = resolveDeedsForPeriod(dateStrList);
    const days = [];
    const deedStats = deeds.map((deed) => ({
      deed,
      doneDays: 0,
      eligibleDays: daysInMonth,
      effStart: monthStart,
      effEnd: monthEnd,
      completionRate: 0,
      totalValue: 0,
      textItems: [],
      recordedDates: []
    }));

    let checkedInDays = 0;
    let totalChecks = 0;
    const journals = [];

    for (let day = 1; day <= daysInMonth; day += 1) {
      const dateStr = dateStrList[day - 1];
      const dt = new Date(year, month - 1, day);
      const dow = dt.getDay();
      const isWeekend = dow === 0 || dow === 6;
      const rec = getDayRecord(dateStr);

      let dayDoneCount = 0;
      const values = {};

      deedStats.forEach((ds) => {
        const raw = rec.entries[ds.deed.id];
        const done = isEntryDone(ds.deed, raw);
        if (done) {
          dayDoneCount += 1;
          ds.doneDays += 1;
          ds.recordedDates.push(dateStr);
          if (ds.deed.mode === 'count') {
            const num = Number(raw) || 0;
            ds.totalValue += num;
            values[ds.deed.id] = num;
          } else if (ds.deed.mode === 'boolean') {
            ds.totalValue += 1;
            values[ds.deed.id] = 1;
          } else {
            const txt = String(raw).trim();
            ds.totalValue += 1;
            ds.textItems.push({ date: `${month}/${day}`, text: txt });
            values[ds.deed.id] = txt;
          }
        } else {
          values[ds.deed.id] = '';
        }
      });

      if (dayDoneCount > 0) {
        checkedInDays += 1;
        totalChecks += dayDoneCount;
      }

      if (rec.journal && rec.journal.trim()) {
        journals.push({
          dateStr,
          label: `${month}/${day}（${WEEKDAYS_ZH[dow]}）`,
          text: rec.journal.trim()
        });
      }

      days.push({
        day,
        dateStr,
        shortDate: `${month}/${day}`,
        weekday: WEEKDAYS_ZH[dow],
        isWeekend,
        doneCount: dayDoneCount,
        values,
        journal: rec.journal || ''
      });
    }

    // 依每項善行的有效期間（startDate～archivedAt）精準計算完成率
    let totalEligibleSlots = 0;
    deedStats.forEach((ds) => {
      const win = computeDeedMonthWindow(ds.deed, monthStart, monthEnd, ds.recordedDates);
      ds.effStart = win.effStart;
      ds.effEnd = win.effEnd;
      ds.eligibleDays = Math.max(ds.doneDays, win.eligibleDays);
      ds.completionRate = ds.eligibleDays > 0 ? Math.round((ds.doneDays / ds.eligibleDays) * 100) : 0;
      totalEligibleSlots += ds.eligibleDays;
    });

    const overallCompletionRate = totalEligibleSlots > 0
      ? Math.round((totalChecks / totalEligibleSlots) * 100)
      : 0;
    const avgPerActiveDay = checkedInDays > 0 ? (totalChecks / checkedInDays).toFixed(1) : '0.0';
    const topDeed = [...deedStats].sort((a, b) => b.doneDays - a.doneDays || b.completionRate - a.completionRate)[0] || null;

    return {
      year,
      month,
      daysInMonth,
      deeds,
      days,
      deedStats,
      checkedInDays,
      totalChecks,
      totalEligibleSlots,
      overallCompletionRate,
      avgPerActiveDay,
      topDeed: topDeed && topDeed.doneDays > 0 ? topDeed : null,
      journals
    };
  }

  function computeAnnualStats(year) {
    // 收集全年日期以解析所有該年有紀錄的善行（含已封存項目）
    const allYearDates = [];
    for (let m = 1; m <= 12; m += 1) {
      const dim = new Date(year, m, 0).getDate();
      for (let d = 1; d <= dim; d += 1) {
        allYearDates.push(`${year}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`);
      }
    }
    const deeds = resolveDeedsForPeriod(allYearDates);
    const months = [];
    const annualTotals = deeds.map((deed) => ({
      deed,
      totalValue: 0,
      doneDays: 0
    }));

    let totalCheckedDays = 0;
    let totalChecks = 0;

    for (let m = 1; m <= 12; m += 1) {
      const ms = computeMonthlyStats(year, m);
      totalCheckedDays += ms.checkedInDays;
      totalChecks += ms.totalChecks;

      const msById = new Map(ms.deedStats.map((ds) => [ds.deed.id, ds]));
      const monthValues = {};
      deeds.forEach((deed, idx) => {
        const ds = msById.get(deed.id);
        const val = ds ? ds.totalValue : 0;
        const dDays = ds ? ds.doneDays : 0;
        monthValues[deed.id] = val;
        annualTotals[idx].totalValue += val;
        annualTotals[idx].doneDays += dDays;
      });

      months.push({
        month: m,
        label: MONTHS_ZH[m - 1],
        checkedInDays: ms.checkedInDays,
        totalChecks: ms.totalChecks,
        values: monthValues
      });
    }

    const topDeed = [...annualTotals].sort((a, b) => b.doneDays - a.doneDays)[0] || null;
    const bestMonth = [...months].sort((a, b) => b.totalChecks - a.totalChecks)[0] || null;

    return {
      year,
      deeds,
      months,
      annualTotals,
      totalCheckedDays,
      totalChecks,
      topDeed: topDeed && topDeed.doneDays > 0 ? topDeed : null,
      bestMonth: bestMonth && bestMonth.totalChecks > 0 ? bestMonth : null
    };
  }

  // ==================== 欄位級安全雲端同步（GAS） ====================
  function markDeedsDirty() {
    pending.deedsDirty = true;
    savePending();
    scheduleSync();
  }

  function scheduleSync() {
    const url = getGasUrl();
    if (!url) {
      emitSync('offline', '離線本機');
      return;
    }
    emitSync('syncing', '待同步…');
    if (syncTimer) clearTimeout(syncTimer);
    syncTimer = setTimeout(() => {
      flushPendingSync();
    }, SYNC_DEBOUNCE_MS);
  }

  /**
   * 將雲端回傳的單日紀錄安全合併回本機，同時保留「傳送期間剛輸入、尚未送出的本機欄位」
   */
  function applyRemoteRecordSafely(remoteRec) {
    if (!remoteRec || !remoteRec.date) return false;
    const dateStr = String(remoteRec.date).slice(0, 10);
    const localRec = state.records[dateStr];
    const localPending = pending.dates[dateStr];

    const remoteEntries = remoteRec.entries && typeof remoteRec.entries === 'object' ? { ...remoteRec.entries } : {};
    const mergedEntries = { ...remoteEntries };

    // 若本機仍有未送出的欄位異動，優先覆蓋保留本機未送出欄位
    if (localPending && localPending.entries) {
      Object.keys(localPending.entries).forEach((deedId) => {
        const val = localPending.entries[deedId];
        if (val === null) delete mergedEntries[deedId];
        else mergedEntries[deedId] = val;
      });
    }

    const remoteJournal = String(remoteRec.journal || '');
    const mergedJournal = (localPending && localPending.journalChanged && localRec)
      ? localRec.journal
      : remoteJournal;

    const mergedSnapshot = {
      ...(localRec?.deedSnapshot || {}),
      ...(remoteRec.deed_snapshot || {})
    };

    const prevJson = localRec ? JSON.stringify({ e: localRec.entries, j: localRec.journal }) : '';
    const nextJson = JSON.stringify({ e: mergedEntries, j: mergedJournal });

    state.records[dateStr] = {
      entries: mergedEntries,
      journal: mergedJournal,
      updatedAt: remoteRec.updated_at || new Date().toISOString(),
      deedSnapshot: mergedSnapshot
    };

    return prevJson !== nextJson;
  }

  async function flushPendingSync() {
    const url = getGasUrl();
    if (!url) {
      emitSync('offline', '離線本機');
      return { ok: false, error: '尚未設定 GAS ID' };
    }
    if (syncTimer) {
      clearTimeout(syncTimer);
      syncTimer = null;
    }
    if (isSyncing) {
      scheduleSync();
      return { ok: true, deferred: true };
    }

    const sendDeeds = pending.deedsDirty;
    const datesSnapshot = {};
    Object.keys(pending.dates).forEach((dateStr) => {
      const p = pending.dates[dateStr];
      datesSnapshot[dateStr] = {
        entries: { ...(p.entries || {}) },
        journalChanged: Boolean(p.journalChanged),
        baseJournal: p.baseJournal
      };
    });

    const dateKeys = Object.keys(datesSnapshot);
    if (!sendDeeds && dateKeys.length === 0) {
      emitSync('synced', `已同步 ${formatTimeHHMM()}`);
      return { ok: true };
    }

    // 先從 pending 移除本次即將送出的快照（若傳送期間使用者繼續操作，會累積成下一批）
    pending.deedsDirty = false;
    pending.dates = {};
    savePending();

    const recordsPayload = dateKeys.map((dateStr) => {
      const rec = getDayRecord(dateStr);
      const patch = datesSnapshot[dateStr];
      const item = {
        date: dateStr,
        entries_patch: patch.entries,
        journal_changed: patch.journalChanged,
        deed_snapshot: rec.deedSnapshot || {},
        updated_at: rec.updatedAt || new Date().toISOString()
      };
      if (patch.journalChanged) {
        item.journal = rec.journal;
        item.base_journal = patch.baseJournal;
      }
      return item;
    });

    isSyncing = true;
    emitSync('syncing', '安全合併同步中…');
    try {
      const body = {
        action: 'sync',
        token: getApiToken(),
        deeds: sendDeeds ? getDeeds({ includeArchived: true }) : null,
        records: recordsPayload
      };
      const res = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(body)
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const json = await res.json();
      if (!json.ok) throw new Error(json.error || '同步失敗');

      if (json.version) cloudGasVersion = String(json.version);

      // 套用 GAS 回傳的「合併後最新紀錄」（立即帶入手機或其他裝置的打卡！）
      let mergedAnyRemoteDiff = false;
      if (Array.isArray(json.mergedRecords)) {
        json.mergedRecords.forEach((mRec) => {
          if (applyRemoteRecordSafely(mRec)) mergedAnyRemoteDiff = true;
        });
        saveLocal();
      }

      emitSync('synced', `已同步 ${formatTimeHHMM()}`);
      if (mergedAnyRemoteDiff) {
        onRemoteDataMerged({ reason: 'sync-merge' });
      }
      return { ok: true, data: json, mergedRemote: mergedAnyRemoteDiff };
    } catch (err) {
      // 失敗時將本次未送出內容還原回 pending（不覆蓋傳送期間的新修改）
      if (sendDeeds) pending.deedsDirty = true;
      dateKeys.forEach((dateStr) => {
        const oldP = datesSnapshot[dateStr];
        const curP = ensureDatePending(dateStr);
        curP.entries = { ...oldP.entries, ...curP.entries };
        if (oldP.journalChanged && !curP.journalChanged) {
          curP.journalChanged = true;
          curP.baseJournal = oldP.baseJournal;
        }
      });
      savePending();
      emitSync('error', '同步待重試');
      return { ok: false, error: err.message };
    } finally {
      isSyncing = false;
      if (hasPendingChanges()) scheduleSync();
    }
  }

  async function pushAllToCloud() {
    const url = getGasUrl();
    if (!url) return { ok: false, error: '請先設定 GAS ID' };
    emitSync('syncing', '上傳全部紀錄中…');
    try {
      const allDates = Object.keys(state.records);
      const recordsPayload = allDates.map((dateStr) => {
        const rec = getDayRecord(dateStr);
        return {
          date: dateStr,
          entries: rec.entries,
          journal: rec.journal,
          journal_changed: Boolean(rec.journal),
          base_journal: '',
          deed_snapshot: rec.deedSnapshot || {},
          updated_at: rec.updatedAt || new Date().toISOString()
        };
      });
      const body = {
        action: 'full_sync',
        token: getApiToken(),
        deeds: getDeeds({ includeArchived: true }),
        records: recordsPayload
      };
      const res = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(body)
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const json = await res.json();
      if (!json.ok) throw new Error(json.error || '雲端寫入失敗');

      if (json.version) cloudGasVersion = String(json.version);
      pending = { deedsDirty: false, dates: {} };
      savePending();

      if (Array.isArray(json.mergedRecords)) {
        json.mergedRecords.forEach((mRec) => applyRemoteRecordSafely(mRec));
        saveLocal();
      }

      emitSync('synced', `已同步 ${formatTimeHHMM()}`);
      return { ok: true, data: json };
    } catch (err) {
      emitSync('error', '推送失敗');
      return { ok: false, error: err.message };
    }
  }

  async function pullFromCloud({ silent = false } = {}) {
    const url = getGasUrl();
    if (!url) return { ok: false, error: '請先設定正確的 GAS 部署 ID' };
    if (!silent) emitSync('syncing', '讀取雲端中…');
    try {
      // v1.5 起一律使用 POST 並在 Body 傳遞存取密碼，避免金鑰留在 URL 紀錄
      const res = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          action: 'pull',
          token: getApiToken()
        })
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const json = await res.json();
      if (!json.ok) throw new Error(json.error || '讀取雲端失敗');

      if (json.version) cloudGasVersion = String(json.version);
      lastPullAt = Date.now();

      if (Array.isArray(json.deeds) && !pending.deedsDirty) {
        state.deeds = json.deeds.map((d, idx) => ({
          id: String(d.id),
          name: String(d.name || ''),
          category: String(d.category || ''),
          mode: ['boolean', 'count', 'text'].includes(d.mode) ? d.mode : 'boolean',
          unit: String(d.unit || ''),
          quickSteps: Array.isArray(d.quickSteps) ? d.quickSteps : [],
          placeholder: String(d.placeholder || ''),
          archived: Boolean(d.archived),
          archivedAt: String(d.archivedAt || ''),
          startDate: cleanDateStr(d.startDate),
          active: !d.archived && d.active !== false && d.active !== 'false' && d.active !== 'FALSE',
          sortOrder: Number(d.sortOrder) || idx + 1
        }));
      }

      let changedCount = 0;
      if (Array.isArray(json.records)) {
        json.records.forEach((r) => {
          if (applyRemoteRecordSafely(r)) changedCount += 1;
        });
      }

      saveLocal();
      emitSync('synced', `已同步 ${formatTimeHHMM()}`);
      if (changedCount > 0) {
        onRemoteDataMerged({ reason: 'pull', changedCount });
      }
      return { ok: true, data: json, changedCount };
    } catch (err) {
      if (!silent) emitSync('error', '連線失敗');
      return { ok: false, error: err.message };
    }
  }

  async function pullIfStale(minIntervalMs = 15000) {
    if (!getGasUrl()) return { ok: false, skipped: true };
    if (Date.now() - lastPullAt < minIntervalMs) return { ok: false, skipped: true };
    return pullFromCloud({ silent: true });
  }

  // ==================== 版本檢查（防讀舊快取） ====================
  async function checkAppUpdate() {
    try {
      const res = await fetch(`./version.json?t=${Date.now()}`, { cache: 'no-store' });
      if (!res.ok) return { ok: false };
      const json = await res.json();
      const latest = String(json.version || '').trim();
      return {
        ok: true,
        current: APP_VERSION,
        latest,
        hasUpdate: Boolean(latest && latest !== APP_VERSION)
      };
    } catch (_) {
      return { ok: false };
    }
  }

  // ==================== 產生 Google Sheet 月／年表格 ====================
  async function generateMonthlySheet(year, month) {
    const url = getGasUrl();
    if (!url) return { ok: false, error: '請先到「善行與設定」填寫 GAS ID，即可在 Google Sheet 產生報表！' };

    const stats = computeMonthlyStats(year, month);
    emitSync('syncing', '正在產生月報表…');
    try {
      const payload = {
        action: 'generate_monthly_sheet',
        token: getApiToken(),
        year,
        month,
        deeds: stats.deeds.map((d) => ({
          id: d.id,
          name: d.name,
          category: d.category || '',
          mode: d.mode
        })),
        days: stats.days.map((d) => ({
          day: d.day,
          dateStr: d.dateStr,
          shortDate: d.shortDate,
          weekday: d.weekday,
          isWeekend: d.isWeekend,
          values: d.values
        }))
      };
      const res = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(payload)
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const json = await res.json();
      if (!json.ok) throw new Error(json.error || '產生月報表失敗');

      if (json.version) cloudGasVersion = String(json.version);
      emitSync('synced', `已產生 ${formatTimeHHMM()}`);
      return { ok: true, data: json };
    } catch (err) {
      emitSync('error', '產生表格失敗');
      return { ok: false, error: err.message };
    }
  }

  async function generateAnnualSheet(year) {
    const url = getGasUrl();
    if (!url) return { ok: false, error: '請先到「善行與設定」填寫 GAS ID，即可在 Google Sheet 產生報表！' };

    const stats = computeAnnualStats(year);
    emitSync('syncing', '正在產生年報表…');
    try {
      const payload = {
        action: 'generate_annual_sheet',
        token: getApiToken(),
        year,
        deeds: stats.deeds.map((d) => ({
          id: d.id,
          name: d.name,
          category: d.category || '',
          mode: d.mode
        })),
        months: stats.months.map((m) => ({
          month: m.month,
          label: m.label,
          checkedInDays: m.checkedInDays,
          values: m.values
        }))
      };
      const res = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(payload)
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const json = await res.json();
      if (!json.ok) throw new Error(json.error || '產生年報表失敗');

      if (json.version) cloudGasVersion = String(json.version);
      emitSync('synced', `已產生 ${formatTimeHHMM()}`);
      return { ok: true, data: json };
    } catch (err) {
      emitSync('error', '產生表格失敗');
      return { ok: false, error: err.message };
    }
  }

  // ==================== 備份 / 匯出 ====================
  function exportBackupJson() {
    return JSON.stringify(state, null, 2);
  }

  function importBackupJson(jsonStr) {
    const parsed = JSON.parse(jsonStr);
    if (!parsed || !Array.isArray(parsed.deeds) || typeof parsed.records !== 'object') {
      throw new Error('備份檔格式不正確');
    }
    const base = createDefaultState();
    state = {
      ...base,
      ...parsed,
      settings: { ...base.settings, ...(parsed.settings || {}) }
    };
    saveLocal();
    markDeedsDirty();
  }

  function exportStatsCsv(mode, year, month) {
    const escapeCsv = (val) => {
      let s = String(val ?? '');
      if (FORMULA_PREFIX_REGEX.test(s)) s = "'" + s;
      return /[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
    };

    const rows = [];
    if (mode === 'month') {
      const stats = computeMonthlyStats(year, month);
      rows.push(['日期', '星期', '當日完成項數', ...stats.deeds.map((d) => d.name)]);
      rows.push(['', '', '總和', ...stats.deedStats.map((ds) => ds.totalValue)]);
      stats.days.forEach((d) => {
        rows.push([
          d.shortDate,
          d.weekday,
          d.doneCount,
          ...stats.deeds.map((deed) => d.values[deed.id] ?? '')
        ]);
      });
    } else {
      const stats = computeAnnualStats(year);
      rows.push([`${year}年度`, ...stats.deeds.map((d) => d.name), '當月打卡天數']);
      rows.push(['年度總和', ...stats.annualTotals.map((t) => t.totalValue), stats.totalCheckedDays]);
      stats.months.forEach((m) => {
        rows.push([
          m.label,
          ...stats.deeds.map((deed) => m.values[deed.id] || ''),
          m.checkedInDays || ''
        ]);
      });
    }

    return '\uFEFF' + rows.map((r) => r.map(escapeCsv).join(',')).join('\r\n');
  }

  return {
    APP_VERSION,
    WEEKDAYS_ZH,
    MONTHS_ZH,
    getLocalDateStr,
    parseDateStr,
    shiftDateStr,
    isValidGasId,
    normalizeGasUrl,
    hasDangerousFormulaPrefix,
    stripDangerousFormulaPrefix,
    isSafeSpreadsheetUrl,
    clearAllLocalData,
    setSyncListener,
    setRemoteMergeListener,
    getGasUrl,
    getApiToken,
    getCloudGasVersion,
    getSettings,
    updateSettings,
    getDeeds,
    getDeedsForDate,
    getArchivedDeeds,
    getCategories,
    getDeedById,
    addDeed,
    updateDeed,
    moveDeed,
    reorderDeeds,
    archiveDeed,
    restoreDeed,
    countDeedUsageDays,
    deleteDeedPermanently,
    getDayRecord,
    isEntryDone,
    setEntryValue,
    setJournal,
    getDayDoneCount,
    getRecentTextValue,
    getCurrentStreak,
    computeMonthlyStats,
    computeAnnualStats,
    flushPendingSync,
    pushAllToCloud,
    pullFromCloud,
    pullIfStale,
    checkAppUpdate,
    generateMonthlySheet,
    generateAnnualSheet,
    exportBackupJson,
    importBackupJson,
    exportStatsCsv
  };
})();
