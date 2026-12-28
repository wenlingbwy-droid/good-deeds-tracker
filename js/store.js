/**
 * 善行日誌 — 資料狀態管理、LocalStorage 持久化、GAS 雲端同步與統計計算
 */
window.GoodDeedsStore = (() => {
  const STORAGE_KEY = 'good_deeds_tracker_v1';
  const SYNC_DEBOUNCE_MS = 1800;

  const DEFAULT_DEEDS = [
    { id: 'deed_morning', name: '晨起緣念', category: '定課', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 1 },
    { id: 'deed_heart_sutra', name: '心經', category: '定課', mode: 'count', unit: '遍', quickSteps: [1, 3, 7], placeholder: '', active: true, sortOrder: 2 },
    { id: 'deed_quanguang', name: '全廣', category: '聽聞', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 3 },
    { id: 'deed_guanglun', name: '廣論', category: '聽聞', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 4 },
    { id: 'deed_beilan', name: '備覽', category: '聽聞', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 5 },
    { id: 'deed_zhiguan', name: '止觀', category: '聽聞', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 6 },
    { id: 'deed_prajna', name: '般若經', category: '修行善行', mode: 'text', unit: '', quickSteps: [], placeholder: '例：卷438', active: true, sortOrder: 7 },
    { id: 'deed_mijim', name: '密集嘛', category: '修行善行', mode: 'count', unit: '遍', quickSteps: [7, 21, 108], placeholder: '', active: true, sortOrder: 8 },
    { id: 'deed_recite', name: '背書', category: '修行善行', mode: 'text', unit: '', quickSteps: [], placeholder: '例：3-1', active: true, sortOrder: 9 },
    { id: 'deed_prostrate', name: '拜佛', category: '修行善行', mode: 'count', unit: '拜', quickSteps: [10, 50, 100], placeholder: '', active: true, sortOrder: 10 },
    { id: 'deed_35buddhas', name: '誦35佛', category: '修行善行', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 11 },
    { id: 'deed_faith', name: '修信念恩', category: '修行善行', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 12 },
    { id: 'deed_gratitude', name: '觀功念恩', category: '修行善行', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 13 },
    { id: 'deed_praise', name: '讚頌', category: '修行善行', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 14 },
    { id: 'deed_lamp', name: '供燈', category: '修行善行', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 15 },
    { id: 'deed_reading', name: '閱讀', category: '生活管理', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 16 },
    { id: 'deed_english', name: '英文', category: '生活管理', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 17 },
    { id: 'deed_chores', name: '整理家務', category: '生活管理', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 18 },
    { id: 'deed_read_aloud', name: '朗讀', category: '生活管理', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 19 },
    { id: 'deed_planning', name: '學習規劃', category: '生活管理', mode: 'boolean', unit: '', quickSteps: [], placeholder: '', active: true, sortOrder: 20 }
  ];

  const WEEKDAYS_ZH = ['週日', '週一', '週二', '週三', '週四', '週五', '週六'];
  const MONTHS_ZH = ['一月', '二月', '三月', '四月', '五月', '六月', '七月', '八月', '九月', '十月', '十一月', '十二月'];

  let syncTimer = null;
  let pendingDates = new Set();
  let pendingDeedsDirty = false;
  let onSyncStateChange = () => {};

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

  function formatTimeHHMM(d = new Date()) {
    return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
  }

  function normalizeGasUrl(raw) {
    const val = String(raw || '').trim();
    if (!val) return '';
    if (/^https?:\/\//i.test(val)) return val;
    const cleanId = val.replace(/^\/+|\/+$/g, '');
    return `https://script.google.com/macros/s/${cleanId}/exec`;
  }

  function createDefaultState() {
    return {
      version: 1,
      deeds: DEFAULT_DEEDS.map((d) => ({ ...d, quickSteps: [...d.quickSteps] })),
      records: {}, // 'YYYY-MM-DD' -> { entries: { [deedId]: true | number | string }, journal: string, updatedAt: string }
      settings: {
        gasId: '',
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
        deeds: Array.isArray(parsed.deeds) && parsed.deeds.length > 0 ? parsed.deeds : base.deeds,
        records: parsed.records && typeof parsed.records === 'object' ? parsed.records : {},
        settings: { ...base.settings, ...(parsed.settings || {}) }
      };
    } catch (err) {
      console.error('載入本機資料失敗：', err);
      return createDefaultState();
    }
  }

  let state = loadState();

  function saveLocal() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (err) {
      console.error('儲存本機資料失敗：', err);
    }
  }

  function emitSync(status, text) {
    onSyncStateChange({ status, text });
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

  function getGasUrl() {
    return normalizeGasUrl(state.settings.gasId);
  }

  function getSettings() {
    return { ...state.settings };
  }

  function updateSettings(partial) {
    state.settings = { ...state.settings, ...partial };
    saveLocal();
    if (!getGasUrl()) {
      emitSync('offline', '離線本機');
    }
  }

  // ==================== 善行定義管理 ====================
  function getDeeds({ onlyActive = false } = {}) {
    const list = [...state.deeds].sort((a, b) => (a.sortOrder || 0) - (b.sortOrder || 0));
    return onlyActive ? list.filter((d) => d.active !== false) : list;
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
    const newDeed = {
      id,
      name: String(data.name || '').trim(),
      category: String(data.category || '').trim(),
      mode,
      unit: mode === 'count' ? String(data.unit || '').trim() : '',
      quickSteps: mode === 'count' ? quickSteps : [],
      placeholder: mode === 'text' ? String(data.placeholder || '').trim() : '',
      active: true,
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
      active: data.active !== undefined ? Boolean(data.active) : prev.active
    };
    saveLocal();
    markDeedsDirty();
    return state.deeds[idx];
  }

  function moveDeed(id, direction) {
    normalizeOrder();
    const idx = state.deeds.findIndex((d) => d.id === id);
    const target = idx + direction;
    if (idx < 0 || target < 0 || target >= state.deeds.length) return;
    const temp = state.deeds[idx];
    state.deeds[idx] = state.deeds[target];
    state.deeds[target] = temp;
    state.deeds.forEach((d, i) => { d.sortOrder = i + 1; });
    saveLocal();
    markDeedsDirty();
  }

  function deleteDeed(id) {
    state.deeds = state.deeds.filter((d) => d.id !== id);
    normalizeOrder();
    saveLocal();
    markDeedsDirty();
  }

  function resetDefaultDeeds() {
    state.deeds = DEFAULT_DEEDS.map((d) => ({ ...d, quickSteps: [...d.quickSteps] }));
    saveLocal();
    markDeedsDirty();
  }

  // ==================== 每日打卡紀錄 ====================
  function getDayRecord(dateStr) {
    const rec = state.records[dateStr];
    if (!rec) return { entries: {}, journal: '', updatedAt: '' };
    return {
      entries: { ...(rec.entries || {}) },
      journal: String(rec.journal || ''),
      updatedAt: rec.updatedAt || ''
    };
  }

  function isEntryDone(deed, value) {
    if (value === undefined || value === null || value === '') return false;
    if (deed.mode === 'boolean') {
      return value === true || value === 1 || value === '1' || value === 'true';
    }
    if (deed.mode === 'count') {
      const n = Number(value);
      return Number.isFinite(n) && n > 0;
    }
    if (deed.mode === 'text') {
      return String(value).trim().length > 0;
    }
    return false;
  }

  function formatEntryForDisplay(deed, value) {
    if (!isEntryDone(deed, value)) return '';
    if (deed.mode === 'boolean') return '1';
    if (deed.mode === 'count') return String(Number(value));
    return String(value).trim();
  }

  function setEntryValue(dateStr, deedId, rawValue) {
    const deed = getDeedById(deedId);
    if (!deed) return;
    if (!state.records[dateStr]) {
      state.records[dateStr] = { entries: {}, journal: '', updatedAt: '' };
    }
    const entries = state.records[dateStr].entries;

    if (deed.mode === 'boolean') {
      if (rawValue) entries[deedId] = true;
      else delete entries[deedId];
    } else if (deed.mode === 'count') {
      const num = Math.max(0, Number(rawValue) || 0);
      if (num > 0) entries[deedId] = num;
      else delete entries[deedId];
    } else if (deed.mode === 'text') {
      const txt = String(rawValue ?? '');
      if (txt.trim().length > 0) entries[deedId] = txt;
      else delete entries[deedId];
    }

    state.records[dateStr].updatedAt = new Date().toISOString();
    saveLocal();
    markDateDirty(dateStr);
  }

  function setJournal(dateStr, text) {
    if (!state.records[dateStr]) {
      state.records[dateStr] = { entries: {}, journal: '', updatedAt: '' };
    }
    state.records[dateStr].journal = String(text ?? '');
    state.records[dateStr].updatedAt = new Date().toISOString();
    saveLocal();
    markDateDirty(dateStr);
  }

  function getDayDoneCount(dateStr, deedsList = getDeeds({ onlyActive: true })) {
    const rec = getDayRecord(dateStr);
    let done = 0;
    deedsList.forEach((d) => {
      if (isEntryDone(d, rec.entries[d.id])) done += 1;
    });
    return done;
  }

  function getRecentTextValue(deedId, beforeDateStr) {
    // 往前找最近 14 天內該文字善行的紀錄作為提示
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
    const activeDeeds = getDeeds({ onlyActive: true });
    let streak = 0;
    let cursor = refDateStr;
    // 若今天還沒打卡，從昨天算起是否持續連勝
    if (getDayDoneCount(cursor, activeDeeds) === 0) {
      cursor = shiftDateStr(cursor, -1);
    }
    while (getDayDoneCount(cursor, activeDeeds) > 0) {
      streak += 1;
      cursor = shiftDateStr(cursor, -1);
      if (streak > 3650) break;
    }
    return streak;
  }

  // ==================== 月／年統計計算 ====================
  function computeMonthlyStats(year, month) {
    const deeds = getDeeds({ onlyActive: true });
    const daysInMonth = new Date(year, month, 0).getDate();
    const days = [];
    const deedStats = deeds.map((deed) => ({
      deed,
      doneDays: 0,
      totalValue: 0,
      textItems: []
    }));

    let checkedInDays = 0;
    let totalChecks = 0;
    const journals = [];

    for (let day = 1; day <= daysInMonth; day += 1) {
      const dateStr = `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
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

    const avgPerActiveDay = checkedInDays > 0 ? (totalChecks / checkedInDays).toFixed(1) : '0.0';
    const topDeed = [...deedStats].sort((a, b) => b.doneDays - a.doneDays)[0] || null;

    return {
      year,
      month,
      daysInMonth,
      deeds,
      days,
      deedStats,
      checkedInDays,
      totalChecks,
      avgPerActiveDay,
      topDeed: topDeed && topDeed.doneDays > 0 ? topDeed : null,
      journals
    };
  }

  function computeAnnualStats(year) {
    const deeds = getDeeds({ onlyActive: true });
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

      const monthValues = {};
      ms.deedStats.forEach((ds, idx) => {
        monthValues[ds.deed.id] = ds.totalValue;
        annualTotals[idx].totalValue += ds.totalValue;
        annualTotals[idx].doneDays += ds.doneDays;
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

  // ==================== 雲端同步（GAS） ====================
  function markDateDirty(dateStr) {
    pendingDates.add(dateStr);
    scheduleSync();
  }

  function markDeedsDirty() {
    pendingDeedsDirty = true;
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

  function buildRecordPayloadRow(dateStr) {
    const rec = getDayRecord(dateStr);
    const activeDeeds = getDeeds({ onlyActive: true });
    return {
      date: dateStr,
      entries: rec.entries,
      journal: rec.journal,
      done_count: getDayDoneCount(dateStr, activeDeeds),
      updated_at: rec.updatedAt || new Date().toISOString()
    };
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

    const datesToSend = Array.from(pendingDates);
    const sendDeeds = pendingDeedsDirty;
    pendingDates.clear();
    pendingDeedsDirty = false;

    if (datesToSend.length === 0 && !sendDeeds) {
      emitSync('synced', `已同步 ${formatTimeHHMM()}`);
      return { ok: true };
    }

    emitSync('syncing', '同步中…');
    try {
      const body = {
        action: 'sync',
        deeds: sendDeeds ? getDeeds() : null,
        records: datesToSend.map(buildRecordPayloadRow)
      };
      const res = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(body)
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const json = await res.json();
      if (!json.ok) throw new Error(json.error || '同步失敗');

      emitSync('synced', `已同步 ${formatTimeHHMM()}`);
      return { ok: true, data: json };
    } catch (err) {
      datesToSend.forEach((d) => pendingDates.add(d));
      if (sendDeeds) pendingDeedsDirty = true;
      emitSync('error', '同步待重試');
      return { ok: false, error: err.message };
    }
  }

  async function pushAllToCloud() {
    const url = getGasUrl();
    if (!url) return { ok: false, error: '請先設定 GAS ID' };
    emitSync('syncing', '全量推送中…');
    try {
      const allDates = Object.keys(state.records);
      const body = {
        action: 'full_sync',
        deeds: getDeeds(),
        records: allDates.map(buildRecordPayloadRow)
      };
      const res = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(body)
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const json = await res.json();
      if (!json.ok) throw new Error(json.error || '雲端寫入失敗');
      pendingDates.clear();
      pendingDeedsDirty = false;
      emitSync('synced', `已同步 ${formatTimeHHMM()}`);
      return { ok: true, data: json };
    } catch (err) {
      emitSync('error', '推送失敗');
      return { ok: false, error: err.message };
    }
  }

  async function pullFromCloud() {
    const url = getGasUrl();
    if (!url) return { ok: false, error: '請先設定 GAS ID' };
    emitSync('syncing', '讀取雲端中…');
    try {
      const sep = url.includes('?') ? '&' : '?';
      const res = await fetch(`${url}${sep}action=pull&t=${Date.now()}`);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const json = await res.json();
      if (!json.ok) throw new Error(json.error || '讀取雲端失敗');

      if (Array.isArray(json.deeds) && json.deeds.length > 0) {
        state.deeds = json.deeds.map((d, idx) => ({
          id: String(d.id),
          name: String(d.name || ''),
          category: String(d.category || ''),
          mode: ['boolean', 'count', 'text'].includes(d.mode) ? d.mode : 'boolean',
          unit: String(d.unit || ''),
          quickSteps: Array.isArray(d.quickSteps) ? d.quickSteps : [],
          placeholder: String(d.placeholder || ''),
          active: d.active !== false && d.active !== 'false' && d.active !== 'FALSE',
          sortOrder: Number(d.sortOrder) || idx + 1
        }));
      }

      if (Array.isArray(json.records)) {
        json.records.forEach((r) => {
          if (!r || !r.date) return;
          const dateStr = String(r.date).slice(0, 10);
          const localRec = state.records[dateStr];
          const cloudTime = r.updated_at ? Date.parse(r.updated_at) : 0;
          const localTime = localRec && localRec.updatedAt ? Date.parse(localRec.updatedAt) : 0;
          if (!localRec || cloudTime >= localTime) {
            state.records[dateStr] = {
              entries: r.entries && typeof r.entries === 'object' ? r.entries : {},
              journal: String(r.journal || ''),
              updatedAt: r.updated_at || new Date().toISOString()
            };
          }
        });
      }

      saveLocal();
      emitSync('synced', `已連線 ${formatTimeHHMM()}`);
      return { ok: true, data: json };
    } catch (err) {
      emitSync('error', '連線失敗');
      return { ok: false, error: err.message };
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
          values: d.values,
          journal: d.journal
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
    Object.keys(state.records).forEach((d) => pendingDates.add(d));
  }

  function exportStatsCsv(mode, year, month) {
    const escapeCsv = (val) => {
      const s = String(val ?? '');
      return /[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
    };

    const rows = [];
    if (mode === 'month') {
      const stats = computeMonthlyStats(year, month);
      rows.push(['日期', '星期', '當日完成項數', ...stats.deeds.map((d) => d.name), '心情／善行筆記']);
      rows.push(['', '', '總和', ...stats.deedStats.map((ds) => ds.totalValue), '']);
      stats.days.forEach((d) => {
        rows.push([
          d.shortDate,
          d.weekday,
          d.doneCount,
          ...stats.deeds.map((deed) => d.values[deed.id] ?? ''),
          d.journal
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
    WEEKDAYS_ZH,
    MONTHS_ZH,
    getLocalDateStr,
    parseDateStr,
    shiftDateStr,
    normalizeGasUrl,
    setSyncListener,
    getGasUrl,
    getSettings,
    updateSettings,
    getDeeds,
    getDeedById,
    addDeed,
    updateDeed,
    moveDeed,
    deleteDeed,
    resetDefaultDeeds,
    getDayRecord,
    isEntryDone,
    formatEntryForDisplay,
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
    generateMonthlySheet,
    generateAnnualSheet,
    exportBackupJson,
    importBackupJson,
    exportStatsCsv
  };
})();
