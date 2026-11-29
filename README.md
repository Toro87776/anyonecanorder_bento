# 修改紀錄（2026-11-29）

## 一、前端修改摘要（`index.html`）

### 1. 重整菜單品項編號與數量標示
- 將 `MENU_DATA` 原本跳號（缺少 `12`、`14`）的 `id` 重新連續編排為 `1` 至 `25`，確認共 **25 項**便當品項（第 1173 行起）。
- 同步更新頁面數量標示：
  - 分類膠囊：`全部 (25)`（第 979 行）
  - 菜單區塊標題：`共 25 款`（第 1002 行）

### 2. 簡化點餐流程：彈窗直接填寫姓名並送出訂單
- 在 `#itemModal` 餐點訂購彈窗加入訂購人姓名表單（第 1031–1034 行），並將 `.primary-action-btn`（`#confirmAddBtn`）文字改為 `送出訂單`（第 1036 行）。
- 移除原本的購物車結帳彈窗 `#cartModal`、底部懸浮購物車膠囊 `.floating-cart-wrap` 與相關購物車狀態及事件監聽。

### 3. 訂購人姓名欄位防快取與防自動填入
- **禁止寫死預設值**：`<input id="buyerName">` 不設 `value` 屬性，僅保留 `placeholder="請輸入訂購人姓名"`，且每次開啟彈窗時強制重置為 `""`。
- **移除本地快取記憶**：移除所有讀寫 `bento_buyer_name` 至 `localStorage` 的程式碼。
- **關閉瀏覽器自動填入**：加上 `autocomplete="off"` 與不具語意的 `name="bento_entry_x9k"`（第 1033 行）。

### 4. 簡化對帳看板明細顯示
- 在 `renderAdminStats` 中移除 `[正常・加菜脯]` 與 `(正常/加菜脯)×1` 等客製化字樣；訂購人明細僅顯示品項名稱（數量大於 `1` 時顯示 `×數量`），叫餐明細直接以品項名稱統計。

### 5. 新增「清空今日紀錄」按鈕與前後端同步清除
- 在「發起人對帳看板」標題列新增「清空今日紀錄」按鈕 `#clearOrdersBtn`（第 1050 行）。
- **防呆與防重複點擊**（第 1482–1532 行）：
  - 點擊時跳出二次確認：`confirm("確定要清空今天所有的訂購紀錄嗎？此動作將同步刪除雲端試算表資料且無法復原。")`
  - 執行期間按鈕文字改為「清空中...」並設為 `disabled`，完成後恢復。
- **清除邏輯**：
  - 單機預覽模式（無 `?api=`）：直接執行 `localStorage.removeItem(LOCAL_ORDERS_KEY)` 並將看板歸零。
  - GAS 連線模式（有 `?api=`）：送出 `POST`（`{ action: "clearToday" }`）至 GAS `/exec` 網址後，清除本機 `localStorage` 快取並更新看板。
  - 其他使用者自動同步：頁面載入或開啟對帳看板時，若 `doGet` 回傳空陣列（`orders.length === 0`），自動清除瀏覽器內舊的 `localStorage` 訂單快取。

---
### 6.已優化 index.html 中 #generatedUrlBox 的開團網址縮短機制，採用雙層縮短：

- 自動產生 is.gd 短網址（第 1521–1576 行）：
- 在 GitHub Pages 等公開 https:// 網址下，點擊「生成並複製專屬開團連結」會自動透過 is.gd 縮短成約 20 字元的短網址（例如 https://is.gd/xxxxxx）並複製到剪貼簿，貼進 LINE 群組最簡潔。
- 若網路逾時（超過 3.5 秒）或無法連線，會自動退回下方的精簡參數網址，不會卡住。
- 精簡網址參數 ?g=<ID>（第 1119–1137 行）：
- 原本把整段 https://script.google.com/macros/s/.../exec 編碼進 ?api=，現在改為只帶入部署 ID（?g=<ID>），並保留對舊版 ?api= 連結的相容性。


## 二、後端 Google Apps Script（GAS）完整程式碼

> 部署提醒：貼上並儲存後，請至 **部署 → 管理部署作業 → 編輯 → 版本選擇「建立新版本」→ 部署**，即可沿用原本的 `/exec` 網址。

```javascript
/**
 * @OnlyCurrentDoc
 * 最小權限宣告：限制此腳本僅能存取目前綁定的這份試算表，授權視窗不會要求存取整個雲端硬碟。
 */

const SHEET_NAME = "訂單明細";

// 處理前端送來的訂單資料與清空今日紀錄請求 (POST)
function doPost(e) {
  const lock = LockService.getScriptLock();
  // 防止多人同時送出訂單或清空時發生寫入衝突，最多等待 10 秒
  lock.tryLock(10000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);

    // 若找不到工作表，自動建立並補上對應標題列
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow([
        "訂購時間",
        "訂購人",
        "便當品項",
        "飯量(正常/養底)",
        "菜脯",
        "單價",
        "數量",
        "小計金額",
        "備註"
      ]);
    }

    // 解析前端傳來的純文字 JSON 負載 (避開 CORS 預檢請求)
    const rawData = e.postData ? e.postData.contents : "{}";
    const data = JSON.parse(rawData);

    // 清空今日（台灣時區 GMT+8）資料列，保留第 1 列標題
    if (data.action === "clearToday") {
      const todayStr = Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd");
      const lastRow = sheet.getLastRow();

      if (lastRow > 1) {
        const timestamps = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
        // 由最後一列往上刪除，避免列號索引錯位
        for (let i = timestamps.length - 1; i >= 0; i--) {
          const cell = timestamps[i][0];
          let rowDateStr = "";
          if (cell instanceof Date) {
            rowDateStr = Utilities.formatDate(cell, "GMT+8", "yyyy-MM-dd");
          } else if (cell) {
            const parsed = new Date(String(cell).replace(/\//g, "-"));
            if (!isNaN(parsed.getTime())) {
              rowDateStr = Utilities.formatDate(parsed, "GMT+8", "yyyy-MM-dd");
            }
          }
          if (rowDateStr === todayStr) {
            sheet.deleteRow(i + 2);
          }
        }
      }

      return ContentService
        .createTextOutput(JSON.stringify({ status: "success", message: "已清空今日紀錄" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 原有新增訂單檢查與寫入邏輯
    if (!data.items || !Array.isArray(data.items)) {
      throw new Error("訂單品項格式錯誤");
    }

    const timestamp = data.timestamp || new Date().toLocaleString("zh-TW", { hour12: false });
    const buyer = data.buyer || "未填寫";
    const note = data.note || "";

    // 嚴格對應 A ~ I 欄順序逐筆寫入
    data.items.forEach(item => {
      const price = Number(item.price) || 0;
      const qty = Number(item.qty) || 1;
      const subtotal = price * qty;

      sheet.appendRow([
        timestamp,           // A欄：訂購時間
        buyer,               // B欄：訂購人
        item.name || "",     // C欄：便當品項
        item.rice || "正常", // D欄：飯量(正常/養底)
        item.radish || "",   // E欄：菜脯
        price,               // F欄：單價
        qty,                 // G欄：數量
        subtotal,            // H欄：小計金額
        note                 // I欄：備註
      ]);
    });

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// 供前端「統計對帳」看板抓取雲端訂單 (GET)
function doGet(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) {
      return ContentService
        .createTextOutput(JSON.stringify([]))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const rows = sheet.getDataRange().getValues();
    const grouped = {};

    // 從第 2 列開始讀取（索引 1，跳過第 1 列標題）
    for (let i = 1; i < rows.length; i++) {
      const [time, buyer, name, rice, radish, price, qty, subtotal, note] = rows[i];
      if (!buyer) continue;

      const key = `${buyer}_${time}`;
      if (!grouped[key]) {
        grouped[key] = {
          timestamp: time,
          buyer: buyer,
          note: note,
          items: [],
          totalAmount: 0,
          totalQty: 0
        };
      }
      grouped[key].items.push({ name, rice, radish, price, qty });
      grouped[key].totalAmount += Number(subtotal) || 0;
      grouped[key].totalQty += Number(qty) || 0;
    }

    return ContentService
      .createTextOutput(JSON.stringify(Object.values(grouped)))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
```
