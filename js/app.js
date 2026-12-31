/**
 * 善行日誌 — 主介面互動邏輯（支援網站介面與手機介面）
 */
(() => {
  const Store = window.GoodDeedsStore;

  const ui = {
    activeTab: 'checkin', // 每次開啟網站初始頁面必為「每日打卡」
    selectedDate: Store.getLocalDateStr(),
    selectedCategory: '全部',
    statsMode: 'month', // 'month' | 'year'
    statsYear: new Date().getFullYear(),
    statsMonth: new Date().getMonth() + 1
  };

  // ==================== DOM 參照 ====================
  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => Array.from(document.querySelectorAll(sel));

  const els = {
    body: document.body,
    // Sidebar / Mobile header
    mobileHeaderSub: $('#mobileHeaderSub'),
    sidebarTodayRatio: $('#sidebarTodayRatio'),
    sidebarTodayBar: $('#sidebarTodayBar'),
    sidebarStreak: $('#sidebarStreak'),
    sidebarMonthDays: $('#sidebarMonthDays'),
    desktopSyncPill: $('#desktopSyncPill'),
    mobileSyncPill: $('#mobileSyncPill'),
    desktopLayoutBtn: $('#desktopLayoutBtn'),
    desktopLayoutLabel: $('#desktopLayoutLabel'),
    desktopVersionBadge: $('#desktopVersionBadge'),
    mobileVersionBadge: $('#mobileVersionBadge'),
    appUpdateBanner: $('#appUpdateBanner'),
    appUpdateBannerText: $('#appUpdateBannerText'),
    reloadAppBtn: $('#reloadAppBtn'),

    // Check-in view
    prevDayBtn: $('#prevDayBtn'),
    nextDayBtn: $('#nextDayBtn'),
    checkinDateDisplay: $('#checkinDateDisplay'),
    checkinWeekday: $('#checkinWeekday'),
    checkinDatePicker: $('#checkinDatePicker'),
    jumpTodayBtn: $('#jumpTodayBtn'),
    checkinDoneCount: $('#checkinDoneCount'),
    checkinTotalCount: $('#checkinTotalCount'),
    checkinStreakChip: $('#checkinStreakChip'),
    checkinProgressBar: $('#checkinProgressBar'),
    checkinCategoryBar: $('#checkinCategoryBar'),
    deedsCheckinContainer: $('#deedsCheckinContainer'),
    dailyJournalInput: $('#dailyJournalInput'),
    journalSaveStatus: $('#journalSaveStatus'),
    journalCharCount: $('#journalCharCount'),
    copyJournalBtn: $('#copyJournalBtn'),
    manualSaveDayBtn: $('#manualSaveDayBtn'),

    // Stats view
    statsYearSelect: $('#statsYearSelect'),
    statsMonthSelect: $('#statsMonthSelect'),
    statsPrevPeriodBtn: $('#statsPrevPeriodBtn'),
    statsNextPeriodBtn: $('#statsNextPeriodBtn'),
    exportCsvBtn: $('#exportCsvBtn'),
    generateSheetBtn: $('#generateSheetBtn'),
    generateSheetBtnLabel: $('#generateSheetBtnLabel'),
    sheetResultBanner: $('#sheetResultBanner'),
    sheetResultText: $('#sheetResultText'),
    sheetResultLink: $('#sheetResultLink'),
    statsKpiGrid: $('#statsKpiGrid'),
    statsChartTitle: $('#statsChartTitle'),
    statsChartHint: $('#statsChartHint'),
    statsBarsContainer: $('#statsBarsContainer'),
    statsTableTitle: $('#statsTableTitle'),
    statsTableDesc: $('#statsTableDesc'),
    statsPreviewTable: $('#statsPreviewTable'),

    // Settings view
    openAddDeedBtn: $('#openAddDeedBtn'),
    settingsDeedsList: $('#settingsDeedsList'),
    archivedDeedsBox: $('#archivedDeedsBox'),
    archivedDeedsCount: $('#archivedDeedsCount'),
    archivedDeedsList: $('#archivedDeedsList'),
    gasIdInput: $('#gasIdInput'),
    gasTokenInput: $('#gasTokenInput'),
    gasUrlPreview: $('#gasUrlPreview'),
    saveGasBtn: $('#saveGasBtn'),
    pullCloudBtn: $('#pullCloudBtn'),
    pushAllCloudBtn: $('#pushAllCloudBtn'),
    cloudStatusBox: $('#cloudStatusBox'),
    cloudStatusText: $('#cloudStatusText'),
    settingsAppVersion: $('#settingsAppVersion'),
    settingsGasVersion: $('#settingsGasVersion'),
    gasVersionWarn: $('#gasVersionWarn'),
    checkUpdateBtn: $('#checkUpdateBtn'),
    exportJsonBtn: $('#exportJsonBtn'),
    importJsonInput: $('#importJsonInput'),
    clearLocalDataBtn: $('#clearLocalDataBtn'),

    // Modal
    deedModalBackdrop: $('#deedModalBackdrop'),
    deedModalTitle: $('#deedModalTitle'),
    closeDeedModalBtn: $('#closeDeedModalBtn'),
    cancelDeedModalBtn: $('#cancelDeedModalBtn'),
    deedForm: $('#deedForm'),
    deedEditId: $('#deedEditId'),
    deedNameInput: $('#deedNameInput'),
    deedCategorySelect: $('#deedCategorySelect'),
    deedNewCategoryInput: $('#deedNewCategoryInput'),
    deedStartDateInput: $('#deedStartDateInput'),
    deedCountOptions: $('#deedCountOptions'),
    deedUnitInput: $('#deedUnitInput'),
    deedQuickStepsInput: $('#deedQuickStepsInput'),
    deedTextOptions: $('#deedTextOptions'),
    deedPlaceholderInput: $('#deedPlaceholderInput'),

    toastContainer: $('#toastContainer')
  };

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function showToast(message, type = 'default', duration = 2600) {
    const el = document.createElement('div');
    el.className = `toast ${type}`;
    el.textContent = message;
    els.toastContainer.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transition = 'opacity 0.25s ease';
      setTimeout(() => el.remove(), 260);
    }, duration);
  }

  // ==================== 主題與網站／手機介面模式 ====================
  function applyThemeAndLayout() {
    const s = Store.getSettings();
    const theme = s.theme === 'dark' ? 'dark' : 'light';
    const layout = ['auto', 'desktop', 'mobile'].includes(s.layout) ? s.layout : 'auto';

    els.body.setAttribute('data-theme', theme);
    els.body.setAttribute('data-layout', layout);

    const metaTheme = document.querySelector('meta[name="theme-color"]');
    if (metaTheme) metaTheme.setAttribute('content', theme === 'dark' ? '#161512' : '#F6F2E9');

    const layoutLabels = { auto: '介面：自動', desktop: '介面：網站版', mobile: '介面：手機版' };
    if (els.desktopLayoutLabel) els.desktopLayoutLabel.textContent = layoutLabels[layout];

    $$('#layoutModeControl .seg-btn').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.layoutOpt === layout);
    });
    $$('#themeModeControl .seg-btn').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.themeOpt === theme);
    });
  }

  // ==================== 同步狀態指示 ====================
  function renderSyncStatus({ status, text, gasVersion }) {
    [els.desktopSyncPill, els.mobileSyncPill].forEach((pill) => {
      if (!pill) return;
      const dot = pill.querySelector('.sync-dot');
      const label = pill.querySelector('.sync-text');
      if (dot) dot.className = `sync-dot ${status}`;
      if (label) label.textContent = pill === els.mobileSyncPill && text === '離線本機' ? '本機' : text;
    });
    if (els.cloudStatusBox) {
      const dot = els.cloudStatusBox.querySelector('.sync-dot');
      if (dot) dot.className = `sync-dot ${status}`;
      els.cloudStatusText.textContent = Store.getGasUrl()
        ? `狀態：${text}`
        : '尚未連結 Google Sheet（目前儲存於此瀏覽器本機）';
    }
    const gVer = gasVersion || Store.getCloudGasVersion();
    if (els.settingsGasVersion) {
      if (!Store.getGasUrl()) {
        els.settingsGasVersion.textContent = '未連線（離線模式）';
        els.gasVersionWarn.classList.add('hidden');
      } else if (gVer) {
        els.settingsGasVersion.textContent = `v${gVer}`;
        const numVer = parseFloat(gVer);
        els.gasVersionWarn.classList.toggle('hidden', !Number.isFinite(numVer) || numVer >= 1.5);
      } else {
        els.settingsGasVersion.textContent = '尚未偵測（請測試連線）';
        els.gasVersionWarn.classList.add('hidden');
      }
    }
  }

  // ==================== 頁籤切換 ====================
  function switchTab(tabName) {
    ui.activeTab = tabName;
    $$('.view-section').forEach((sec) => {
      sec.classList.toggle('active', sec.id === `view-${tabName}`);
    });
    $$('[data-tab]').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.tab === tabName);
    });

    const subMap = { checkin: '每日打卡', stats: '月／年統計報表', settings: '善行與雲端設定' };
    if (els.mobileHeaderSub) els.mobileHeaderSub.textContent = subMap[tabName] || '';

    if (tabName === 'checkin') {
      renderCheckinView();
    } else if (tabName === 'stats') {
      renderStatsView();
    } else if (tabName === 'settings') {
      renderSettingsView();
    }
    window.scrollTo({ top: 0, behavior: 'instant' });
  }

  // ==================== 側邊欄摘要更新 ====================
  function updateSidebarSummary() {
    const todayStr = Store.getLocalDateStr();
    const todayDeeds = Store.getDeedsForDate(todayStr);
    const todayDone = Store.getDayDoneCount(todayStr, todayDeeds);
    const total = todayDeeds.length;
    const pct = total > 0 ? Math.round((todayDone / total) * 100) : 0;
    const streak = Store.getCurrentStreak(todayStr);

    const now = new Date();
    const ms = Store.computeMonthlyStats(now.getFullYear(), now.getMonth() + 1);

    els.sidebarTodayRatio.textContent = `${todayDone} / ${total}`;
    els.sidebarTodayBar.style.width = `${pct}%`;
    els.sidebarStreak.textContent = String(streak);
    els.sidebarMonthDays.textContent = `本月 ${ms.checkedInDays} 天`;
  }

  // ==================== VIEW 1: 每日打卡 ====================
  function updateCheckinProgressOnly() {
    const dateDeeds = Store.getDeedsForDate(ui.selectedDate);
    const done = Store.getDayDoneCount(ui.selectedDate, dateDeeds);
    const total = dateDeeds.length;
    const pct = total > 0 ? Math.round((done / total) * 100) : 0;
    const streak = Store.getCurrentStreak();

    els.checkinDoneCount.textContent = String(done);
    els.checkinTotalCount.textContent = String(total);
    els.checkinProgressBar.style.width = `${pct}%`;
    els.checkinStreakChip.textContent = `🔥 連續 ${streak} 天`;
    updateSidebarSummary();
  }

  function renderCheckinView() {
    const dt = Store.parseDateStr(ui.selectedDate);
    const todayStr = Store.getLocalDateStr();
    const dow = dt.getDay();
    const isWeekend = dow === 0 || dow === 6;

    els.checkinDateDisplay.textContent = `${dt.getFullYear()}年${dt.getMonth() + 1}月${dt.getDate()}日`;
    els.checkinWeekday.textContent = Store.WEEKDAYS_ZH[dow];
    els.checkinWeekday.classList.toggle('weekend', isWeekend);
    els.checkinDatePicker.value = ui.selectedDate;
    els.jumpTodayBtn.classList.toggle('hidden', ui.selectedDate === todayStr);

    const activeDeeds = Store.getDeedsForDate(ui.selectedDate);
    const rec = Store.getDayRecord(ui.selectedDate);

    // 收集分類
    const categories = ['全部'];
    activeDeeds.forEach((d) => {
      const cat = d.category || '其他善行';
      if (!categories.includes(cat)) categories.push(cat);
    });
    if (!categories.includes(ui.selectedCategory)) {
      ui.selectedCategory = '全部';
    }

    els.checkinCategoryBar.innerHTML = categories
      .map((cat) => `<button type="button" class="cat-pill ${cat === ui.selectedCategory ? 'active' : ''}" data-cat="${escapeHtml(cat)}">${escapeHtml(cat)}</button>`)
      .join('');

    // 分組顯示善行
    const filteredDeeds = ui.selectedCategory === '全部'
      ? activeDeeds
      : activeDeeds.filter((d) => (d.category || '其他善行') === ui.selectedCategory);

    if (filteredDeeds.length === 0) {
      els.deedsCheckinContainer.innerHTML = `
        <div class="panel-card empty-state">
          <p style="margin:0 0 12px;">目前尚未設定任何固定善行。<br>您可以手動新增善行，或輸入 GAS ID 從 Google Sheet 同步載入您的個人善行清單。</p>
          <div class="btn-row" style="justify-content:center;">
            <button type="button" class="btn btn-primary btn-sm" data-empty-act="add-deed">＋ 新增固定善行</button>
            <button type="button" class="btn btn-outline btn-sm" data-empty-act="go-gas">前往設定 GAS ID</button>
          </div>
        </div>
      `;
    } else {
      const groups = new Map();
      filteredDeeds.forEach((d) => {
        const cat = d.category || '其他善行';
        if (!groups.has(cat)) groups.set(cat, []);
        groups.get(cat).push(d);
      });

      let html = '';
      groups.forEach((deedsInGroup, groupName) => {
        const groupDone = deedsInGroup.filter((d) => Store.isEntryDone(d, rec.entries[d.id])).length;
        html += `
          <div class="deeds-group">
            <div class="deeds-group-header">
              <span class="deeds-group-title">${escapeHtml(groupName)}</span>
              <span class="deeds-group-count">${groupDone} / ${deedsInGroup.length}</span>
            </div>
            <div class="deeds-grid">
              ${deedsInGroup.map((d) => renderDeedCardHtml(d, rec.entries[d.id])).join('')}
            </div>
          </div>
        `;
      });
      els.deedsCheckinContainer.innerHTML = html;
    }

    // 底部多行隨喜筆記
    els.dailyJournalInput.value = rec.journal || '';
    els.journalCharCount.textContent = `${(rec.journal || '').length} 字`;
    els.journalSaveStatus.textContent = rec.updatedAt ? '已儲存' : '自動儲存';

    updateCheckinProgressOnly();
  }

  function renderDeedCardHtml(deed, rawVal) {
    const done = Store.isEntryDone(deed, rawVal);

    if (deed.mode === 'boolean') {
      return `
        <div class="deed-card mode-boolean ${done ? 'done' : ''}" data-deed-id="${escapeHtml(deed.id)}" data-mode="boolean" role="button" tabindex="0" aria-pressed="${done}">
          <div class="deed-card-left">
            <span class="check-circle" aria-hidden="true">${done ? '✓' : ''}</span>
            <span class="deed-name">${escapeHtml(deed.name)}</span>
          </div>
          <span class="deed-status-badge">${done ? '已完成 ✓' : '待完成'}</span>
        </div>
      `;
    }

    if (deed.mode === 'count') {
      const count = done ? Number(rawVal) : 0;
      const steps = Array.isArray(deed.quickSteps) && deed.quickSteps.length > 0 ? deed.quickSteps : [1, 10, 50];
      return `
        <div class="deed-card mode-count ${done ? 'done' : ''}" data-deed-id="${escapeHtml(deed.id)}" data-mode="count">
          <div class="deed-card-top">
            <span class="deed-name">${escapeHtml(deed.name)}</span>
            <span class="deed-status-badge">${done ? `${count}${escapeHtml(deed.unit || '次')}` : '0'}</span>
          </div>
          <div class="count-controls">
            <button type="button" class="stepper-btn minus" data-step-delta="-1" aria-label="減少 1">−</button>
            <input type="number" min="0" inputmode="numeric" class="count-input" value="${count || ''}" placeholder="0" aria-label="${escapeHtml(deed.name)}次數">
            <button type="button" class="stepper-btn plus" data-step-delta="1" aria-label="增加 1">＋</button>
            ${deed.unit ? `<span class="count-unit">${escapeHtml(deed.unit)}</span>` : ''}
          </div>
          <div class="quick-steps-row">
            ${steps.map((s) => `<button type="button" class="quick-step-chip" data-step-delta="${s}">+${s}</button>`).join('')}
            ${count > 0 ? '<button type="button" class="quick-step-chip" data-step-clear="1">歸零</button>' : ''}
          </div>
        </div>
      `;
    }

    // mode === 'text'
    const textVal = rawVal !== undefined && rawVal !== null ? String(rawVal) : '';
    const recent = !done ? Store.getRecentTextValue(deed.id, ui.selectedDate) : null;
    return `
      <div class="deed-card mode-text ${done ? 'done' : ''}" data-deed-id="${escapeHtml(deed.id)}" data-mode="text">
        <div class="deed-card-top">
          <span class="deed-name">${escapeHtml(deed.name)}</span>
          <span class="deed-status-badge">${done ? '已記錄 ✓' : '待填寫'}</span>
        </div>
        <input
          type="text"
          class="text-deed-input"
          value="${escapeHtml(textVal)}"
          placeholder="${escapeHtml(deed.placeholder || '填寫進度即計為完成')}"
          aria-label="${escapeHtml(deed.name)}進度筆記"
        >
        ${recent ? `
          <div class="text-yesterday-hint">
            <span>前次紀錄：${escapeHtml(recent.value)}</span>
            <button type="button" class="hint-fill-btn" data-fill-text="${escapeHtml(recent.value)}">帶入參考</button>
          </div>
        ` : ''}
      </div>
    `;
  }

  // ==================== VIEW 2: 統計頁面 (月 / 年) ====================
  function populatePeriodSelects() {
    const currentYear = new Date().getFullYear();
    const startYear = Math.min(2021, currentYear - 2);
    const endYear = currentYear + 2;

    els.statsYearSelect.innerHTML = '';
    for (let y = endYear; y >= startYear; y -= 1) {
      const opt = document.createElement('option');
      opt.value = String(y);
      opt.textContent = `${y} 年`;
      if (y === ui.statsYear) opt.selected = true;
      els.statsYearSelect.appendChild(opt);
    }

    els.statsMonthSelect.innerHTML = '';
    for (let m = 1; m <= 12; m += 1) {
      const opt = document.createElement('option');
      opt.value = String(m);
      opt.textContent = `${m} 月`;
      if (m === ui.statsMonth) opt.selected = true;
      els.statsMonthSelect.appendChild(opt);
    }
  }

  function renderStatsView() {
    populatePeriodSelects();
    els.statsMonthSelect.classList.toggle('hidden', ui.statsMode === 'year');

    $$('[data-stats-mode]').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.statsMode === ui.statsMode);
    });

    if (ui.statsMode === 'month') {
      els.generateSheetBtnLabel.textContent = '產生月表格';
      renderMonthlyStats();
    } else {
      els.generateSheetBtnLabel.textContent = '產生年表格';
      renderAnnualStats();
    }
  }

  function renderMonthlyStats() {
    const stats = Store.computeMonthlyStats(ui.statsYear, ui.statsMonth);

    // KPI Cards
    els.statsKpiGrid.innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">本月打卡天數</div>
        <div class="kpi-value">${stats.checkedInDays} <small style="font-size:14px;font-weight:500">/ ${stats.daysInMonth} 天</small></div>
        <div class="kpi-sub">出席率 ${Math.round((stats.checkedInDays / stats.daysInMonth) * 100)}%</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">累計善行完成項次</div>
        <div class="kpi-value">${stats.totalChecks}</div>
        <div class="kpi-sub">有效期間達成率 ${stats.overallCompletionRate}%</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">打卡日均完成</div>
        <div class="kpi-value">${stats.avgPerActiveDay}</div>
        <div class="kpi-sub">平均每日完成善行數</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">最常完成善行</div>
        <div class="kpi-value" style="font-size:19px">${stats.topDeed ? escapeHtml(stats.topDeed.deed.name) : '—'}</div>
        <div class="kpi-sub">${stats.topDeed ? `本月完成 ${stats.topDeed.doneDays} 天` : '尚未有打卡紀錄'}</div>
      </div>
    `;

    // Horizontal Bars（依每項善行有效期間 eligibleDays 精準計算完成率）
    els.statsChartTitle.textContent = `${stats.year}年${stats.month}月 各項善行統計`;
    els.statsChartHint.textContent = '新建立或月中封存的善行僅計算其有效期間，不拉低完成率';

    if (stats.deedStats.length === 0) {
      els.statsBarsContainer.innerHTML = '<div class="empty-state">此月份尚無對應的固定善行項目</div>';
    } else {
      els.statsBarsContainer.innerHTML = stats.deedStats
        .map((ds) => {
          const pct = ds.completionRate;
          const isPartialWindow = ds.eligibleDays < stats.daysInMonth;
          const shortStart = ds.effStart ? `${Number(ds.effStart.slice(5, 7))}/${Number(ds.effStart.slice(8, 10))}` : '';
          const windowTag = isPartialWindow && ds.deed.startDate && ds.deed.startDate > `${stats.year}-${String(stats.month).padStart(2, '0')}-01`
            ? `<span class="mode-tag archived">${shortStart} 起</span>`
            : '';

          let valLabel = isPartialWindow
            ? `${ds.doneDays} / ${ds.eligibleDays} 天 (${pct}%)`
            : `${ds.doneDays} 天 (${pct}%)`;
          if (ds.deed.mode === 'count') {
            valLabel = isPartialWindow
              ? `${ds.totalValue.toLocaleString()}${escapeHtml(ds.deed.unit || '次')}（${ds.doneDays}/${ds.eligibleDays} 天・${pct}%）`
              : `${ds.totalValue.toLocaleString()}${escapeHtml(ds.deed.unit || '次')}（${ds.doneDays} 天）`;
          } else if (ds.deed.mode === 'text') {
            valLabel = isPartialWindow
              ? `${ds.doneDays} / ${ds.eligibleDays} 天 (${pct}%)`
              : `${ds.doneDays} 天已記錄 (${pct}%)`;
          }
          return `
            <div class="stat-bar-item">
              <div class="stat-bar-head">
                <span class="stat-bar-name">
                  ${escapeHtml(ds.deed.name)}
                  <span class="mode-tag ${ds.deed.mode}">${ds.deed.mode === 'boolean' ? '打卡' : ds.deed.mode === 'count' ? '累計' : '進度'}</span>
                  ${windowTag}
                  ${ds.deed.archived || ds.deed.isHistorical ? '<span class="mode-tag archived">已封存</span>' : ''}
                </span>
                <span class="stat-bar-val">${valLabel}</span>
              </div>
              <div class="stat-bar-track">
                <div class="stat-bar-fill mode-${ds.deed.mode}" style="width: ${pct}%"></div>
              </div>
            </div>
          `;
        })
        .join('');
    }

    // Monthly Sheet Preview Table (純善行報表，不含筆記欄)
    els.statsTableTitle.textContent = `${stats.year}年${stats.month}月 報表預覽（對應 Google Sheet 格式）`;
    els.statsTableDesc.textContent = '第1列為分類群組、第2列為善行項目、第3列為各項總和；週末以柔橘底標示。';

    const catSpans = [];
    stats.deeds.forEach((d) => {
      const cat = d.category || '';
      const last = catSpans[catSpans.length - 1];
      if (last && last.cat === cat && cat !== '') {
        last.span += 1;
      } else {
        catSpans.push({ cat, span: 1 });
      }
    });

    const row1 = `
      <tr>
        <th class="hdr-blue col-sticky-1">月份</th>
        <th class="hdr-blue"></th>
        <th class="hdr-blue"></th>
        ${catSpans.map((c) => `<th class="hdr-blue" colspan="${c.span}">${escapeHtml(c.cat)}</th>`).join('')}
      </tr>
    `;

    const row2 = `
      <tr>
        <th class="hdr-month-badge col-sticky-1">${stats.month}</th>
        <th class="hdr-blue">星期</th>
        <th class="hdr-blue">當日</th>
        ${stats.deeds.map((d) => `<th class="hdr-blue">${escapeHtml(d.name)}</th>`).join('')}
      </tr>
    `;

    const row3 = `
      <tr class="row-total">
        <td class="col-sticky-1" style="background:var(--blue-soft)"></td>
        <td></td>
        <td>總和</td>
        ${stats.deedStats.map((ds) => `<td>${ds.totalValue}</td>`).join('')}
      </tr>
    `;

    const dayRows = stats.days
      .map((d) => `
        <tr class="${d.isWeekend ? 'row-weekend' : ''}">
          <td class="col-sticky-1">${escapeHtml(d.shortDate)}</td>
          <td>${escapeHtml(d.weekday)}</td>
          <td class="${d.isWeekend ? '' : 'col-daily-total'}">${d.doneCount}</td>
          ${stats.deeds.map((deed) => `<td>${escapeHtml(d.values[deed.id] ?? '')}</td>`).join('')}
        </tr>
      `)
      .join('');

    els.statsPreviewTable.innerHTML = `<thead>${row1}${row2}</thead><tbody>${row3}${dayRows}</tbody>`;
  }

  function renderAnnualStats() {
    const stats = Store.computeAnnualStats(ui.statsYear);

    els.statsKpiGrid.innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">${stats.year}年總打卡天數</div>
        <div class="kpi-value">${stats.totalCheckedDays} <small style="font-size:14px;font-weight:500">天</small></div>
        <div class="kpi-sub">全年持續累積善行</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">全年善行總項次</div>
        <div class="kpi-value">${stats.totalChecks.toLocaleString()}</div>
        <div class="kpi-sub">1～12 月累計完成項目數</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">最精進月份</div>
        <div class="kpi-value" style="font-size:20px">${stats.bestMonth ? escapeHtml(stats.bestMonth.label) : '—'}</div>
        <div class="kpi-sub">${stats.bestMonth ? `完成 ${stats.bestMonth.totalChecks} 項次` : '尚未有年度紀錄'}</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">年度最常完成</div>
        <div class="kpi-value" style="font-size:19px">${stats.topDeed ? escapeHtml(stats.topDeed.deed.name) : '—'}</div>
        <div class="kpi-sub">${stats.topDeed ? `全年完成 ${stats.topDeed.doneDays} 天` : '尚未有年度紀錄'}</div>
      </div>
    `;

    // Annual Monthly Trend Bars (1月~12月)
    els.statsChartTitle.textContent = `${stats.year}年 各月善行總項次趨勢`;
    els.statsChartHint.textContent = '顯示各月累積打卡項次與出席天數';
    const maxMonthChecks = Math.max(1, ...stats.months.map((m) => m.totalChecks));

    els.statsBarsContainer.innerHTML = stats.months
      .map((m) => {
        const pct = Math.round((m.totalChecks / maxMonthChecks) * 100);
        return `
          <div class="stat-bar-item">
            <div class="stat-bar-head">
              <span class="stat-bar-name">${escapeHtml(m.label)}</span>
              <span class="stat-bar-val">${m.totalChecks} 項次（${m.checkedInDays} 天）</span>
            </div>
            <div class="stat-bar-track">
              <div class="stat-bar-fill" style="width: ${pct}%"></div>
            </div>
          </div>
        `;
      })
      .join('');

    // Annual Summary Table (mirrors reference Google Sheet '年度總和')
    els.statsTableTitle.textContent = `${stats.year}年度總和 報表預覽（對應 Google Sheet 格式）`;
    els.statsTableDesc.textContent = '第1列為各項善行名稱、第2列黃底為年度加總（公式 SUM）、下方為一月至十二月各月統計。';

    const hdr = `
      <tr>
        <th class="hdr-blue col-sticky-1">${stats.year}年度</th>
        ${stats.deeds.map((d) => `<th class="hdr-blue">${escapeHtml(d.name)}</th>`).join('')}
        <th class="hdr-blue">當月打卡天數</th>
      </tr>
    `;

    const sumRow = `
      <tr class="row-annual-total">
        <td class="col-sticky-1" style="background:var(--blue-soft)">年度總和</td>
        ${stats.annualTotals.map((t) => `<td>${t.totalValue}</td>`).join('')}
        <td>${stats.totalCheckedDays}</td>
      </tr>
    `;

    const monthRows = stats.months
      .map((m) => `
        <tr>
          <td class="col-sticky-1" style="background:var(--blue-soft);font-weight:600">${escapeHtml(m.label)}</td>
          ${stats.deeds.map((deed) => `<td>${m.values[deed.id] ? m.values[deed.id] : ''}</td>`).join('')}
          <td>${m.checkedInDays || ''}</td>
        </tr>
      `)
      .join('');

    els.statsPreviewTable.innerHTML = `<thead>${hdr}</thead><tbody>${sumRow}${monthRows}</tbody>`;
  }

  // ==================== VIEW 3: 設定頁面 ====================
  function renderSettingsView() {
    const deeds = Store.getDeeds({ onlyActive: false, includeArchived: false });
    const archivedDeeds = Store.getArchivedDeeds();
    const modeName = { boolean: '完成打卡', count: '次數累計', text: '進度筆記' };

    if (deeds.length === 0) {
      els.settingsDeedsList.innerHTML = '<div class="empty-state">尚未設定任何固定善行。<br>請點右上角「＋ 新增善行」自行建立，或於右側貼入 GAS ID 從 Google Sheet 載入既有的善行設定。</div>';
    } else {
      els.settingsDeedsList.innerHTML = deeds
        .map((d) => `
          <div class="setting-deed-row ${d.active === false ? 'inactive' : ''}" data-setting-deed-id="${escapeHtml(d.id)}">
            <span class="drag-handle" aria-label="按住拖曳排序" title="按住拖曳調整順序">⠿</span>
            <div class="setting-deed-info">
              <div class="setting-deed-title">
                <span>${escapeHtml(d.name)}</span>
                ${d.category ? `<span class="setting-deed-cat">${escapeHtml(d.category)}</span>` : ''}
                <span class="mode-tag ${d.mode}">${modeName[d.mode] || '完成打卡'}</span>
                ${d.startDate ? `<span class="setting-deed-cat">${escapeHtml(d.startDate)} 起</span>` : ''}
                ${d.active === false ? '<span class="setting-deed-cat">暫停中</span>' : ''}
              </div>
            </div>
            <div class="setting-deed-actions">
              <button type="button" class="mini-action-btn" data-act="toggle">${d.active === false ? '啟用' : '暫停'}</button>
              <button type="button" class="mini-action-btn" data-act="edit">編輯</button>
              <button type="button" class="mini-action-btn danger" data-act="archive" title="移出打卡清單，並完整保留歷史紀錄對應">封存</button>
            </div>
          </div>
        `)
        .join('');
    }

    // 已封存的善行清單
    els.archivedDeedsCount.textContent = String(archivedDeeds.length);
    els.archivedDeedsBox.classList.toggle('hidden', archivedDeeds.length === 0);
    if (archivedDeeds.length > 0) {
      els.archivedDeedsList.innerHTML = archivedDeeds
        .map((d) => {
          const usedDays = Store.countDeedUsageDays(d.id);
          const archDate = d.archivedAt ? String(d.archivedAt).slice(0, 10) : '';
          return `
            <div class="setting-deed-row inactive" data-setting-deed-id="${escapeHtml(d.id)}">
              <div class="setting-deed-info">
                <div class="setting-deed-title">
                  <span>${escapeHtml(d.name)}</span>
                  ${d.category ? `<span class="setting-deed-cat">${escapeHtml(d.category)}</span>` : ''}
                  <span class="mode-tag ${d.mode}">${modeName[d.mode] || '完成打卡'}</span>
                  <span class="setting-deed-cat">歷史 ${usedDays} 天${archDate ? `・${archDate} 封存` : ''}</span>
                </div>
              </div>
              <div class="setting-deed-actions">
                <button type="button" class="mini-action-btn" data-act="restore">恢復啟用</button>
                <button type="button" class="mini-action-btn danger" data-act="perm-delete">徹底刪除</button>
              </div>
            </div>
          `;
        })
        .join('');
    }

    const s = Store.getSettings();
    els.gasIdInput.value = s.gasId || '';
    if (els.gasTokenInput) els.gasTokenInput.value = s.apiToken || '';
    if (els.settingsAppVersion) els.settingsAppVersion.textContent = Store.APP_VERSION;
    updateGasPreviewText();
    applyThemeAndLayout();
  }

  function updateGasPreviewText() {
    const raw = els.gasIdInput.value.trim();
    if (!raw) {
      els.gasUrlPreview.textContent = '未設定（目前僅儲存於此瀏覽器本機）';
      els.gasUrlPreview.style.color = '';
      return;
    }
    if (!Store.isValidGasId(raw)) {
      els.gasUrlPreview.textContent = '⚠️ 格式不符：請僅輸入 GAS 部署作業 ID（英數、-、_ 組成，請勿貼入 http 網址）';
      els.gasUrlPreview.style.color = 'var(--danger)';
      return;
    }
    els.gasUrlPreview.textContent = `GAS ID 格式正確（將安全連線至 script.google.com）`;
    els.gasUrlPreview.style.color = 'var(--primary)';
  }

  // ==================== 新增 / 編輯善行 Modal ====================
  function updateModalModeVisibility() {
    const checked = document.querySelector('input[name="deedMode"]:checked');
    const mode = checked ? checked.value : 'boolean';
    els.deedCountOptions.classList.toggle('hidden', mode !== 'count');
    els.deedTextOptions.classList.toggle('hidden', mode !== 'text');
  }

  function populateCategorySelect(selectedCategory = '') {
    const cats = Store.getCategories({ includeArchived: false });
    const current = String(selectedCategory || '').trim();
    if (current && !cats.includes(current)) {
      cats.push(current);
    }

    els.deedCategorySelect.innerHTML = [
      '<option value="">（不分類）</option>',
      ...cats.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`),
      '<option value="__new__">＋ 新增分類…</option>'
    ].join('');

    els.deedCategorySelect.value = current || '';
    els.deedNewCategoryInput.value = '';
    els.deedNewCategoryInput.classList.add('hidden');
  }

  function openDeedModal(deedId = null) {
    els.deedForm.reset();
    if (deedId) {
      const deed = Store.getDeedById(deedId);
      if (!deed) return;
      els.deedModalTitle.textContent = '編輯固定善行';
      els.deedEditId.value = deed.id;
      els.deedNameInput.value = deed.name;
      populateCategorySelect(deed.category || '');
      els.deedStartDateInput.value = deed.startDate || '';
      const radio = document.querySelector(`input[name="deedMode"][value="${deed.mode}"]`);
      if (radio) radio.checked = true;
      els.deedUnitInput.value = deed.unit || '';
      els.deedQuickStepsInput.value = (deed.quickSteps || []).join(',');
      els.deedPlaceholderInput.value = deed.placeholder || '';
    } else {
      els.deedModalTitle.textContent = '新增固定善行';
      els.deedEditId.value = '';
      populateCategorySelect('');
      // 新建立善行預設「開始統計日期」為今天，避免拉低過去完成率
      els.deedStartDateInput.value = Store.getLocalDateStr();
      // 新增善行預設為「完成打卡」(boolean)
      const defaultRadio = document.querySelector('input[name="deedMode"][value="boolean"]');
      if (defaultRadio) defaultRadio.checked = true;
      els.deedQuickStepsInput.value = '1,10,50';
    }
    updateModalModeVisibility();
    els.deedModalBackdrop.classList.remove('hidden');
    setTimeout(() => els.deedNameInput.focus(), 40);
  }

  function closeDeedModal() {
    els.deedModalBackdrop.classList.add('hidden');
  }

  // ==================== 事件繫結 ====================
  function bindEvents() {
    // 頁籤切換（桌面側邊欄 & 手機底部列）
    $$('[data-tab]').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });

    // 介面切換（配色主題改由設定頁面統一管理）
    els.desktopLayoutBtn.addEventListener('click', () => {
      const cur = Store.getSettings().layout || 'auto';
      const order = ['auto', 'desktop', 'mobile'];
      const next = order[(order.indexOf(cur) + 1) % order.length];
      Store.updateSettings({ layout: next });
      applyThemeAndLayout();
      showToast(next === 'mobile' ? '已切換為手機介面預覽' : next === 'desktop' ? '已切換為網站介面' : '已切換為自動偵測介面');
    });

    $$('#layoutModeControl .seg-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        Store.updateSettings({ layout: btn.dataset.layoutOpt });
        applyThemeAndLayout();
      });
    });

    $$('#themeModeControl .seg-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        Store.updateSettings({ theme: btn.dataset.themeOpt });
        applyThemeAndLayout();
      });
    });

    // 同步狀態按鈕點擊
    const handleManualSync = async () => {
      if (!Store.getGasUrl()) {
        showToast('請先至「善行與設定」輸入 GAS ID', 'default');
        switchTab('settings');
        return;
      }
      const res = await Store.flushPendingSync();
      if (res.ok) showToast('雲端同步完成', 'success');
      else showToast(`同步失敗：${res.error}`, 'error');
    };
    els.desktopSyncPill.addEventListener('click', handleManualSync);
    els.mobileSyncPill.addEventListener('click', handleManualSync);

    // 打卡頁日期導覽
    els.prevDayBtn.addEventListener('click', () => {
      ui.selectedDate = Store.shiftDateStr(ui.selectedDate, -1);
      renderCheckinView();
    });
    els.nextDayBtn.addEventListener('click', () => {
      ui.selectedDate = Store.shiftDateStr(ui.selectedDate, 1);
      renderCheckinView();
    });
    els.checkinDatePicker.addEventListener('change', (e) => {
      if (e.target.value) {
        ui.selectedDate = e.target.value;
        renderCheckinView();
      }
    });
    els.jumpTodayBtn.addEventListener('click', () => {
      ui.selectedDate = Store.getLocalDateStr();
      renderCheckinView();
    });

    // 分類篩選
    els.checkinCategoryBar.addEventListener('click', (e) => {
      const btn = e.target.closest('.cat-pill');
      if (!btn) return;
      ui.selectedCategory = btn.dataset.cat;
      renderCheckinView();
    });

    // 善行打卡操作（事件委派）
    els.deedsCheckinContainer.addEventListener('click', (e) => {
      const emptyBtn = e.target.closest('[data-empty-act]');
      if (emptyBtn) {
        if (emptyBtn.dataset.emptyAct === 'add-deed') {
          openDeedModal(null);
        } else if (emptyBtn.dataset.emptyAct === 'go-gas') {
          switchTab('settings');
          setTimeout(() => els.gasIdInput.focus(), 80);
        }
        return;
      }

      const card = e.target.closest('.deed-card');
      if (!card) return;
      const deedId = card.dataset.deedId;
      const mode = card.dataset.mode;
      const deed = Store.getDeedById(deedId);
      if (!deed) return;

      if (mode === 'boolean') {
        const rec = Store.getDayRecord(ui.selectedDate);
        const nextVal = !Store.isEntryDone(deed, rec.entries[deedId]);
        Store.setEntryValue(ui.selectedDate, deedId, nextVal);
        if (navigator.vibrate) navigator.vibrate(12);
        renderCheckinView();
        return;
      }

      if (mode === 'count') {
        const stepBtn = e.target.closest('[data-step-delta]');
        const clearBtn = e.target.closest('[data-step-clear]');
        if (stepBtn) {
          const delta = Number(stepBtn.dataset.stepDelta) || 0;
          const rec = Store.getDayRecord(ui.selectedDate);
          const cur = Number(rec.entries[deedId]) || 0;
          Store.setEntryValue(ui.selectedDate, deedId, Math.max(0, cur + delta));
          if (navigator.vibrate) navigator.vibrate(10);
          renderCheckinView();
        } else if (clearBtn) {
          Store.setEntryValue(ui.selectedDate, deedId, 0);
          renderCheckinView();
        }
        return;
      }

      if (mode === 'text') {
        const fillBtn = e.target.closest('[data-fill-text]');
        if (fillBtn) {
          const txt = fillBtn.dataset.fillText || '';
          Store.setEntryValue(ui.selectedDate, deedId, txt);
          renderCheckinView();
        }
      }
    });

    // 鍵盤操作 boolean 卡片
    els.deedsCheckinContainer.addEventListener('keydown', (e) => {
      if (e.key !== 'Enter' && e.key !== ' ') return;
      const card = e.target.closest('.deed-card.mode-boolean');
      if (!card) return;
      e.preventDefault();
      card.click();
    });

    // 即時輸入（次數 & 文字）不重繪整頁，保留游標焦點
    els.deedsCheckinContainer.addEventListener('input', (e) => {
      const card = e.target.closest('.deed-card');
      if (!card) return;
      const deedId = card.dataset.deedId;
      const deed = Store.getDeedById(deedId);
      if (!deed) return;

      if (e.target.classList.contains('count-input')) {
        const val = Math.max(0, Number(e.target.value) || 0);
        Store.setEntryValue(ui.selectedDate, deedId, val);
        const done = val > 0;
        card.classList.toggle('done', done);
        const badge = card.querySelector('.deed-status-badge');
        if (badge) badge.textContent = done ? `${val}${deed.unit || '次'}` : '0';
        const grp = card.closest('.deeds-group');
        if (grp) {
          const cards = grp.querySelectorAll('.deed-card');
          const doneCards = grp.querySelectorAll('.deed-card.done');
          const cntEl = grp.querySelector('.deeds-group-count');
          if (cntEl) cntEl.textContent = `${doneCards.length} / ${cards.length}`;
        }
        updateCheckinProgressOnly();
      } else if (e.target.classList.contains('text-deed-input')) {
        let val = e.target.value;
        if (Store.hasDangerousFormulaPrefix(val)) {
          val = Store.stripDangerousFormulaPrefix(val);
          e.target.value = val;
          showToast('開頭不可為 =、+、-、@ 等公式符號', 'error', 2200);
        }
        Store.setEntryValue(ui.selectedDate, deedId, val);
        const done = val.trim().length > 0;
        card.classList.toggle('done', done);
        const badge = card.querySelector('.deed-status-badge');
        if (badge) badge.textContent = done ? '已記錄 ✓' : '待填寫';
        const grp = card.closest('.deeds-group');
        if (grp) {
          const cards = grp.querySelectorAll('.deed-card');
          const doneCards = grp.querySelectorAll('.deed-card.done');
          const cntEl = grp.querySelector('.deeds-group-count');
          if (cntEl) cntEl.textContent = `${doneCards.length} / ${cards.length}`;
        }
        updateCheckinProgressOnly();
      }
    });

    // 底部多行隨喜筆記（攔截開頭為 = + - @ 公式字元）
    els.dailyJournalInput.addEventListener('input', (e) => {
      let val = e.target.value;
      if (Store.hasDangerousFormulaPrefix(val)) {
        val = Store.stripDangerousFormulaPrefix(val);
        e.target.value = val;
        showToast('筆記開頭不可為 =、+、-、@ 等公式符號', 'error', 2200);
      }
      Store.setJournal(ui.selectedDate, val);
      els.journalCharCount.textContent = `${val.length} 字`;
      els.journalSaveStatus.textContent = '已自動儲存';
    });

    els.copyJournalBtn.addEventListener('click', async () => {
      const text = els.dailyJournalInput.value;
      if (!text.trim()) {
        showToast('目前尚未輸入筆記內容');
        return;
      }
      try {
        if (navigator.clipboard && navigator.clipboard.writeText) {
          await navigator.clipboard.writeText(text);
        } else {
          els.dailyJournalInput.select();
          document.execCommand('copy');
          window.getSelection?.()?.removeAllRanges?.();
        }
        showToast('已複製隨喜筆記 ✓', 'success', 2000);
      } catch (_) {
        try {
          els.dailyJournalInput.select();
          document.execCommand('copy');
          window.getSelection?.()?.removeAllRanges?.();
          showToast('已複製隨喜筆記 ✓', 'success', 2000);
        } catch (err) {
          showToast('複製失敗，請長按文字手動複製', 'error');
        }
      }
    });

    els.manualSaveDayBtn.addEventListener('click', async () => {
      Store.setJournal(ui.selectedDate, els.dailyJournalInput.value);
      if (Store.getGasUrl()) {
        const res = await Store.flushPendingSync();
        if (res.ok) showToast('今日打卡與隨喜筆記已儲存並同步至 Google Sheet', 'success');
        else showToast(`已存本機，雲端同步失敗：${res.error}`, 'error');
      } else {
        showToast('今日打卡與隨喜筆記已儲存於本機', 'success');
      }
    });

    // ==================== 統計頁面事件 ====================
    $$('[data-stats-mode]').forEach((btn) => {
      btn.addEventListener('click', () => {
        ui.statsMode = btn.dataset.statsMode;
        els.sheetResultBanner.classList.add('hidden');
        renderStatsView();
      });
    });

    els.statsYearSelect.addEventListener('change', (e) => {
      ui.statsYear = Number(e.target.value);
      els.sheetResultBanner.classList.add('hidden');
      renderStatsView();
    });

    els.statsMonthSelect.addEventListener('change', (e) => {
      ui.statsMonth = Number(e.target.value);
      els.sheetResultBanner.classList.add('hidden');
      renderStatsView();
    });

    els.statsPrevPeriodBtn.addEventListener('click', () => {
      if (ui.statsMode === 'month') {
        ui.statsMonth -= 1;
        if (ui.statsMonth < 1) {
          ui.statsMonth = 12;
          ui.statsYear -= 1;
        }
      } else {
        ui.statsYear -= 1;
      }
      els.sheetResultBanner.classList.add('hidden');
      renderStatsView();
    });

    els.statsNextPeriodBtn.addEventListener('click', () => {
      if (ui.statsMode === 'month') {
        ui.statsMonth += 1;
        if (ui.statsMonth > 12) {
          ui.statsMonth = 1;
          ui.statsYear += 1;
        }
      } else {
        ui.statsYear += 1;
      }
      els.sheetResultBanner.classList.add('hidden');
      renderStatsView();
    });

    // 下載 CSV
    els.exportCsvBtn.addEventListener('click', () => {
      const csv = Store.exportStatsCsv(ui.statsMode, ui.statsYear, ui.statsMonth);
      const filename = ui.statsMode === 'month'
        ? `善行統計_${ui.statsYear}年${ui.statsMonth}月.csv`
        : `善行統計_${ui.statsYear}年度總和.csv`;
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      a.click();
      URL.revokeObjectURL(url);
      showToast(`已下載 ${filename}`, 'success');
    });

    // 按「產生表格」在 Google Sheet 產生月／年報表
    els.generateSheetBtn.addEventListener('click', async () => {
      if (!Store.getGasUrl()) {
        showToast('請先至「善行與設定」輸入 GAS ID 才能在 Google Sheet 產生表格！', 'error', 3600);
        switchTab('settings');
        return;
      }

      els.generateSheetBtn.disabled = true;
      const oldLabel = els.generateSheetBtnLabel.textContent;
      els.generateSheetBtnLabel.textContent = '正在 Google Sheet 產生表格…';
      els.sheetResultBanner.classList.add('hidden');

      try {
        const res = ui.statsMode === 'month'
          ? await Store.generateMonthlySheet(ui.statsYear, ui.statsMonth)
          : await Store.generateAnnualSheet(ui.statsYear);

        if (res.ok && res.data) {
          const sheetName = res.data.sheetName || '';
          const sheetUrl = res.data.sheetUrl || '';
          els.sheetResultText.textContent = `已成功在 Google Sheet 產生「${sheetName}」報表工作表！`;
          if (sheetUrl && Store.isSafeSpreadsheetUrl(sheetUrl)) {
            els.sheetResultLink.href = sheetUrl;
            els.sheetResultLink.classList.remove('hidden');
          } else {
            els.sheetResultLink.href = '#';
            els.sheetResultLink.classList.add('hidden');
          }
          els.sheetResultBanner.classList.remove('hidden');
          showToast(`已產生工作表「${sheetName}」`, 'success', 3200);
        } else {
          showToast(`產生失敗：${res.error || '未知錯誤'}`, 'error', 4000);
        }
      } finally {
        els.generateSheetBtn.disabled = false;
        els.generateSheetBtnLabel.textContent = oldLabel;
      }
    });

    // ==================== 設定頁面事件 ====================
    els.openAddDeedBtn.addEventListener('click', () => openDeedModal(null));
    els.closeDeedModalBtn.addEventListener('click', closeDeedModal);
    els.cancelDeedModalBtn.addEventListener('click', closeDeedModal);
    els.deedModalBackdrop.addEventListener('click', (e) => {
      if (e.target === els.deedModalBackdrop) closeDeedModal();
    });

    $$('input[name="deedMode"]').forEach((r) => {
      r.addEventListener('change', updateModalModeVisibility);
    });

    els.deedCategorySelect.addEventListener('change', () => {
      const isNew = els.deedCategorySelect.value === '__new__';
      els.deedNewCategoryInput.classList.toggle('hidden', !isNew);
      if (isNew) {
        els.deedNewCategoryInput.value = '';
        setTimeout(() => els.deedNewCategoryInput.focus(), 30);
      }
    });

    els.deedForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const name = els.deedNameInput.value.trim();
      if (!name) return;

      const selectedCat = els.deedCategorySelect.value;
      const category = selectedCat === '__new__'
        ? els.deedNewCategoryInput.value.trim()
        : selectedCat.trim();
      const unit = els.deedUnitInput.value.trim();
      const placeholder = els.deedPlaceholderInput.value.trim();

      if (
        Store.hasDangerousFormulaPrefix(name) ||
        Store.hasDangerousFormulaPrefix(category) ||
        Store.hasDangerousFormulaPrefix(unit) ||
        Store.hasDangerousFormulaPrefix(placeholder)
      ) {
        showToast('欄位開頭不可為 =、+、-、@ 等公式符號，請調整後再儲存', 'error', 3000);
        return;
      }

      const mode = document.querySelector('input[name="deedMode"]:checked')?.value || 'boolean';
      const quickSteps = els.deedQuickStepsInput.value
        .split(/[,，\s]+/)
        .map(Number)
        .filter((n) => Number.isFinite(n) && n > 0);

      const payload = {
        name,
        category,
        startDate: els.deedStartDateInput.value.trim(),
        mode,
        unit,
        quickSteps,
        placeholder
      };

      const editId = els.deedEditId.value;
      if (editId) {
        Store.updateDeed(editId, payload);
        showToast(`已更新善行「${name}」`, 'success');
      } else {
        Store.addDeed(payload);
        showToast(`已新增善行「${name}」`, 'success');
      }

      closeDeedModal();
      if (ui.activeTab === 'checkin') renderCheckinView();
      else renderSettingsView();
      updateSidebarSummary();
    });

    // 善行清單動作（排序、暫停啟用、編輯、封存）
    const handleSettingsDeedAction = (e) => {
      const btn = e.target.closest('[data-act]');
      const row = e.target.closest('[data-setting-deed-id]');
      if (!btn || !row) return;
      const id = row.dataset.settingDeedId;
      const act = btn.dataset.act;
      const deed = Store.getDeedById(id);
      if (!deed) return;

      if (act === 'up') {
        Store.moveDeed(id, -1);
        renderSettingsView();
      } else if (act === 'down') {
        Store.moveDeed(id, 1);
        renderSettingsView();
      } else if (act === 'toggle') {
        Store.updateDeed(id, { active: deed.active === false });
        renderSettingsView();
        updateSidebarSummary();
      } else if (act === 'edit') {
        openDeedModal(id);
      } else if (act === 'archive') {
        if (confirm(`確定要封存「${deed.name}」嗎？\n封存後不會再出現在每日打卡頁，但歷史月／年統計仍會完整保留此善行名稱與紀錄，未來隨時可恢復。`)) {
          Store.archiveDeed(id);
          renderSettingsView();
          updateSidebarSummary();
          showToast(`已封存「${deed.name}」（歷史紀錄已完整保留）`, 'success');
        }
      } else if (act === 'restore') {
        Store.restoreDeed(id);
        renderSettingsView();
        updateSidebarSummary();
        showToast(`已恢復啟用「${deed.name}」`, 'success');
      } else if (act === 'perm-delete') {
        const usedDays = Store.countDeedUsageDays(id);
        const msg = usedDays > 0
          ? `「${deed.name}」有 ${usedDays} 天的歷史打卡紀錄。\n徹底刪除後會從設定清單移除（但每日紀錄的名稱快照仍會保留對應）。建議一般情況保留在「已封存」即可，確定要徹底刪除嗎？`
          : `確定要徹底刪除「${deed.name}」嗎？`;
        if (confirm(msg)) {
          Store.deleteDeedPermanently(id);
          renderSettingsView();
          updateSidebarSummary();
          showToast(`已徹底刪除「${deed.name}」`);
        }
      }
    };
    els.settingsDeedsList.addEventListener('click', handleSettingsDeedAction);
    els.archivedDeedsList.addEventListener('click', handleSettingsDeedAction);

    // 浮動式拖曳排序（Pointer Events：卡片跟隨手指／游標移動＋虛線落點框）
    let dragState = null;
    els.settingsDeedsList.addEventListener('pointerdown', (e) => {
      const handle = e.target.closest('.drag-handle');
      if (!handle) return;
      const row = handle.closest('.setting-deed-row');
      if (!row) return;
      e.preventDefault();

      const rect = row.getBoundingClientRect();
      const initialOrder = Array.from(els.settingsDeedsList.querySelectorAll('.setting-deed-row'))
        .map((r) => r.dataset.settingDeedId);

      // 建立虛線落點佔位框
      const placeholder = document.createElement('div');
      placeholder.className = 'drag-placeholder';
      placeholder.style.height = `${rect.height}px`;
      els.settingsDeedsList.insertBefore(placeholder, row);

      // 將被拖曳列浮起跟隨手指／滑鼠
      row.classList.add('dragging-floating');
      row.style.left = `${rect.left}px`;
      row.style.top = `${rect.top}px`;
      row.style.width = `${rect.width}px`;
      document.body.classList.add('is-dragging-deed');

      handle.setPointerCapture(e.pointerId);
      if (navigator.vibrate) navigator.vibrate(15);

      dragState = {
        pointerId: e.pointerId,
        row,
        handle,
        placeholder,
        offsetY: e.clientY - rect.top,
        initialOrder
      };
    });

    els.settingsDeedsList.addEventListener('pointermove', (e) => {
      if (!dragState || e.pointerId !== dragState.pointerId) return;
      e.preventDefault();

      const { row, placeholder, offsetY } = dragState;
      const pointerY = e.clientY;
      row.style.top = `${pointerY - offsetY}px`;

      // 計算落點並即時移動虛線框
      const siblings = Array.from(els.settingsDeedsList.querySelectorAll('.setting-deed-row'))
        .filter((r) => r !== row);

      let moved = false;
      let inserted = false;
      for (const sib of siblings) {
        const rect = sib.getBoundingClientRect();
        const midY = rect.top + rect.height / 2;
        if (pointerY < midY) {
          if (placeholder.nextElementSibling !== sib) {
            els.settingsDeedsList.insertBefore(placeholder, sib);
            moved = true;
          }
          inserted = true;
          break;
        }
      }
      if (!inserted && els.settingsDeedsList.lastElementChild !== placeholder) {
        els.settingsDeedsList.appendChild(placeholder);
        moved = true;
      }

      if (moved && navigator.vibrate) navigator.vibrate(6);

      // 靠近螢幕上下邊緣時自動捲動
      const edgeThreshold = 80;
      if (pointerY < edgeThreshold) window.scrollBy(0, -12);
      else if (pointerY > window.innerHeight - edgeThreshold) window.scrollBy(0, 12);
    });

    const finishDrag = (e) => {
      if (!dragState || e.pointerId !== dragState.pointerId) return;
      const { row, handle, placeholder, initialOrder } = dragState;
      dragState = null;

      try {
        if (handle.hasPointerCapture(e.pointerId)) handle.releasePointerCapture(e.pointerId);
      } catch (_) {}

      // 將卡片放回虛線落點位置並清除浮動樣式
      if (placeholder.parentNode) {
        placeholder.parentNode.insertBefore(row, placeholder);
        placeholder.remove();
      }
      row.classList.remove('dragging-floating');
      row.style.left = '';
      row.style.top = '';
      row.style.width = '';
      document.body.classList.remove('is-dragging-deed');

      const newOrder = Array.from(els.settingsDeedsList.querySelectorAll('.setting-deed-row'))
        .map((r) => r.dataset.settingDeedId);

      if (JSON.stringify(newOrder) !== JSON.stringify(initialOrder)) {
        Store.reorderDeeds(newOrder);
        if (navigator.vibrate) navigator.vibrate(12);
        showToast('已更新善行排序', 'success', 1600);
      }
    };

    els.settingsDeedsList.addEventListener('pointerup', finishDrag);
    els.settingsDeedsList.addEventListener('pointercancel', finishDrag);

    // 版本更新與強制重整（預防讀取舊快取）
    const hardReloadFresh = () => {
      const url = new URL(window.location.href);
      url.searchParams.set('v', String(Date.now()));
      window.location.replace(url.toString());
    };
    els.reloadAppBtn.addEventListener('click', hardReloadFresh);
    els.checkUpdateBtn.addEventListener('click', async () => {
      els.checkUpdateBtn.disabled = true;
      els.checkUpdateBtn.textContent = '檢查中…';
      try {
        const res = await Store.checkAppUpdate();
        if (res.ok && res.hasUpdate) {
          showToast(`發現新版本 ${res.latest}，即將重新載入…`, 'success', 1500);
          setTimeout(hardReloadFresh, 900);
        } else {
          if (confirm(`目前版本為 ${Store.APP_VERSION}（已是最新）。要強制清除快取並重新整理嗎？`)) {
            hardReloadFresh();
          }
        }
      } finally {
        els.checkUpdateBtn.disabled = false;
        els.checkUpdateBtn.textContent = '檢查更新／強制重整';
      }
    });

    // 切回分頁／解鎖手機時自動同步雲端最新資料（防呆：避免看舊畫面）
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') {
        Store.pullIfStale(15000);
        runVersionCheck();
      }
    });
    window.addEventListener('focus', () => {
      Store.pullIfStale(15000);
    });

    // GAS 設定（僅允許輸入純 GAS 部署作業 ID＋存取密碼）
    els.gasIdInput.addEventListener('input', updateGasPreviewText);

    els.saveGasBtn.addEventListener('click', async () => {
      const rawId = els.gasIdInput.value.trim();
      const token = (els.gasTokenInput ? els.gasTokenInput.value : '').trim();

      if (rawId && !Store.isValidGasId(rawId)) {
        updateGasPreviewText();
        showToast('請只輸入 GAS 部署作業 ID（例如 AKfycb...），請勿貼入網址', 'error', 3600);
        return;
      }

      Store.updateSettings({ gasId: rawId, apiToken: token });
      updateGasPreviewText();
      if (!rawId) {
        showToast('已清除 GAS 設定，切換為本機離線模式');
        return;
      }
      if (!token) {
        showToast('請輸入存取密碼（對應 GAS 指令碼屬性 API_SECRET）', 'error', 3600);
        if (els.gasTokenInput) els.gasTokenInput.focus();
        return;
      }

      els.saveGasBtn.disabled = true;
      els.saveGasBtn.textContent = '連線測試中…';
      try {
        const res = await Store.pullFromCloud();
        if (res.ok) {
          showToast('GAS 連線驗證成功！已與 Google Sheet 完成同步', 'success', 3200);
          renderSettingsView();
          updateSidebarSummary();
        } else {
          showToast(`連線失敗：${res.error}`, 'error', 4600);
        }
      } finally {
        els.saveGasBtn.disabled = false;
        els.saveGasBtn.textContent = '儲存並測試連線';
      }
    });

    // 清除本機快取資料（登出，適合公用電腦使用完畢後執行）
    if (els.clearLocalDataBtn) {
      els.clearLocalDataBtn.addEventListener('click', () => {
        if (confirm('確定要清除此瀏覽器的所有本機資料、GAS ID 與存取密碼嗎？\n（Google Sheet 雲端資料不受影響，適合在公用電腦使用完畢後登出清除）')) {
          Store.clearAllLocalData();
          showToast('已清除此裝置的本機資料並登出', 'success', 2000);
          setTimeout(() => window.location.reload(), 600);
        }
      });
    }

    els.pullCloudBtn.addEventListener('click', async () => {
      const res = await Store.pullFromCloud();
      if (res.ok) {
        showToast('已從 Google Sheet 載入最新資料', 'success');
        renderSettingsView();
        updateSidebarSummary();
      } else {
        showToast(`讀取失敗：${res.error}`, 'error');
      }
    });

    els.pushAllCloudBtn.addEventListener('click', async () => {
      const res = await Store.pushAllToCloud();
      if (res.ok) showToast('已將全部善行設定與紀錄上傳至 Google Sheet', 'success');
      else showToast(`上傳失敗：${res.error}`, 'error');
    });

    // 備份與還原
    els.exportJsonBtn.addEventListener('click', () => {
      const data = Store.exportBackupJson();
      const blob = new Blob([data], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `善行日誌備份_${Store.getLocalDateStr()}.json`;
      a.click();
      URL.revokeObjectURL(url);
      showToast('已匯出 JSON 備份檔', 'success');
    });

    els.importJsonInput.addEventListener('change', (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        try {
          Store.importBackupJson(String(reader.result || ''));
          showToast('備份還原成功！', 'success');
          renderSettingsView();
          updateSidebarSummary();
        } catch (err) {
          showToast(`還原失敗：${err.message}`, 'error');
        }
        e.target.value = '';
      };
      reader.readAsText(file);
    });
  }

  async function runVersionCheck() {
    const res = await Store.checkAppUpdate();
    if (res.ok && res.hasUpdate) {
      els.appUpdateBannerText.textContent = `偵測到新版本 ${res.latest}（目前為 ${res.current}），請點右側按鈕更新以載入最新程式。`;
      els.appUpdateBanner.classList.remove('hidden');
    }
  }

  // ==================== 啟動初始化 ====================
  function init() {
    if (els.desktopVersionBadge) els.desktopVersionBadge.textContent = Store.APP_VERSION;
    if (els.mobileVersionBadge) els.mobileVersionBadge.textContent = Store.APP_VERSION;
    if (els.settingsAppVersion) els.settingsAppVersion.textContent = Store.APP_VERSION;

    Store.setSyncListener(renderSyncStatus);
    Store.setRemoteMergeListener(({ reason }) => {
      // 當背景合併或同步帶入其他裝置（例如手機）的打卡資料時，自動刷新目前畫面（不干擾正在輸入的焦點）
      const activeEl = document.activeElement;
      const isTyping = activeEl && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA');
      if (!isTyping) {
        if (ui.activeTab === 'checkin') renderCheckinView();
        else if (ui.activeTab === 'stats') renderStatsView();
        else if (ui.activeTab === 'settings') renderSettingsView();
      } else {
        updateCheckinProgressOnly();
      }
      if (reason === 'sync-merge') {
        showToast('已自動合併其他裝置的打卡紀錄', 'success', 2400);
      }
    });

    applyThemeAndLayout();
    bindEvents();

    // 每次開網站初始頁面固定為「每日打卡」
    switchTab('checkin');

    // 檢查是否有新版網站已部署
    runVersionCheck();

    // 若已設定 GAS ID，啟動時在背景靜默拉取雲端最新資料（並推送先前未送完的欄位異動）
    if (Store.getGasUrl()) {
      Store.pullFromCloud().then((res) => {
        if (res.ok) {
          if (ui.activeTab === 'checkin') renderCheckinView();
          else if (ui.activeTab === 'stats') renderStatsView();
          else if (ui.activeTab === 'settings') renderSettingsView();
        }
        Store.flushPendingSync();
      });
    }
  }

  init();
})();
