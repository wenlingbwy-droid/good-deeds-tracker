# 善行日誌・每日打卡與統計網站

每日善行打卡網站，同時提供 **網站儀表板介面** 與 **手機行動版介面**，支援離線本機儲存、Google Apps Script（GAS）即時雲端同步、一鍵產生月／年 Google Sheet 報表，以及 **跨模組自動打卡 API**。

## 主要功能

1. **每日打卡（預設初始頁面）**
   - 支援前一天／後一天與日曆選單快速切換補登。
   - 依分類篩選善行，即時顯示當日完成進度與連續打卡天數。
   - 三種紀錄方式：
     - **完成打卡**：單擊整張卡片即可標記完成（新增善行預設方式）。
     - **次數累計**：`−` / `+` 微調、直接輸入數字與自訂快捷增量按鈕。
     - **進度筆記**：內嵌文字欄位並顯示前次紀錄提示（只要有填寫即計為完成）。
   - 最下方內建 **多行隨喜筆記方塊**，可自由輸入今日的心情、感受、觀功念恩與額外善行。
2. **雙介面設計（網站介面／手機介面）**
   - 寬螢幕自動啟用 **網站介面**（左側固定導覽欄＋多欄善行網格＋寬版統計報表）。
   - 手機螢幕自動啟用 **手機介面**（精簡頂部欄＋單欄拇指友善卡片＋底部導覽列），亦支援手動切換預覽。
3. **空白起步、個人化設定存雲端**
   - 網站初始不含任何寫死的個人善行清單；開啟後可自由新增，或直接填寫您的 **GAS ID** 從 Google Sheet 的 `Config_Deeds` 載入個人清單。
4. **月／年統計與一鍵產生 Google Sheet 表格**
   - 內建月統計與年統計切換、KPI 摘要卡片、視覺化長條圖、月筆記回顧與報表預覽表。
   - 按下 **「產生本月／年度 Google Sheet 表格」**，即在您的試算表自動建立／更新格式化工作表（如 `2026年12月`、`2026年度總和`）。

---

## Google Sheet（GAS）串接教學

1. 建立或開啟您的 Google 試算表，點選上方選單「**擴充功能 → Apps Script**」。
2. 將 [`gas/Code.gs`](./gas/Code.gs) 的完整程式碼貼入編輯器並儲存。
3. 點右上角「**部署 → 新增部署作業**」（或更新既有部署：「管理部署作業 → 編輯 → 建立新版本」），類型選擇「**網路應用程式**」：
   - 執行身分：**我**
   - 誰可以存取：**所有人**
4. 複製 **部署作業 ID**（或完整 `/exec` 網址），開啟網站 → 進入「**善行與設定**」貼上並按「**儲存並測試連線**」。

---

## 跨模組自動打卡 API（供背書等其他系統呼叫）

`gas/Code.gs` 內建 `action: "external_checkin"`（別名 `checkin`），可讓其他系統（例如背書打卡工具）在完成任務時，自動幫善行系統對應的項目打卡。

### 參數說明
| 欄位 | 必填 | 說明 |
|---|---|---|
| `action` | 是 | `"external_checkin"`（或 `"checkin"`） |
| `deed_name` / `deed_id` | 擇一 | 善行名稱（如 `"背書"`）或 ID（如 `"deed_recite"`）；亦可改用 `items` 陣列一次打多項 |
| `value` | 選填 | `boolean` 預設 `true`；`count` 填次數；`text` 填進度文字（如 `"廣論 3-1"`） |
| `date` | 選填 | 日期 `YYYY-MM-DD`，省略時預設為試算表時區的今天 |
| `merge_mode` | 選填 | `text` 預設 `"append"`（頓號去重附加，另支援 `"replace"` / `"keep"`）；`count` 預設 `"add"`（累加，另支援 `"set"` / `"max"`） |
| `source` | 選填 | 呼叫來源名稱（如 `"recite-tracker"`） |
| `journal_append` | 選填 | 選填附加至當日隨喜筆記的文字（自動去重） |
| `token` | 選填 | 若有在 GAS 指令碼屬性設定 `EXTERNAL_API_TOKEN` 時才需攜帶 |

### 呼叫範例 1：從其他 Google Apps Script（如背書工具後端 `Code.gs`）呼叫

```javascript
function notifyGoodDeedsRecite(sectionLabel, dateStr) {
  const GOOD_DEEDS_GAS_URL = 'https://script.google.com/macros/s/<您的善行GAS_ID>/exec';
  const payload = {
    action: 'external_checkin',
    source: 'recite-tracker',
    date: dateStr,           // 例：'2026-12-29'（省略則為今天）
    deed_name: '背書',       // 對應 Config_Deeds 內的善行名稱
    value: sectionLabel,     // 例：'廣論 3-1'
    merge_mode: 'append'     // 同一天重複呼叫相同進度會自動去重
  };

  const res = UrlFetchApp.fetch(GOOD_DEEDS_GAS_URL, {
    method: 'post',
    contentType: 'text/plain;charset=utf-8',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  return JSON.parse(res.getContentText());
}
```

### 呼叫範例 2：從其他網頁前端（JavaScript `fetch`）呼叫

```javascript
async function autoCheckinGoodDeed(deedName, value) {
  const url = 'https://script.google.com/macros/s/<您的善行GAS_ID>/exec';
  const res = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({
      action: 'external_checkin',
      source: 'recite-tracker',
      deed_name: deedName,   // 例如 '背書'
      value: value,          // 例如 '廣論 3-1'
      merge_mode: 'append'
    })
  });
  return res.json();
}
```

### 呼叫範例 3：iOS 捷徑一鍵累加打卡（例如「六座瑜伽」點一次 +1）

```text
https://script.google.com/macros/s/<您的善行GAS_ID>/exec?action=external_checkin&deed_id=<善行ID>&delta=1&merge_mode=add&source=ios-shortcut
```

### 查詢目前所有可用善行清單

```text
GET https://script.google.com/macros/s/<您的善行GAS_ID>/exec?action=list_deeds
```
