/**
 * 簡單記帳 Lite — Google 試算表雲端同步腳本 (Code.gs)
 *
 * 部署方式：
 * 1. 開啟一張空白的 Google 試算表
 * 2. 點選上方選單「擴充功能 → Apps Script」
 * 3. 清空原本程式碼，完整貼上此檔案內容並按儲存
 * 4. (選填) 可把下方 SYNC_KEY 改成你自己設定的密碼，避免外人存取
 * 5. 點選右上角「部署 → 新增部署作業」
 *    - 類型：網頁應用程式 (Web app)
 *    - 執行身分：我 (Me)
 *    - 誰可以存取：所有人 (Anyone)
 * 6. 授權完成後複製「網頁應用程式網址」，貼到「簡單記帳」設定頁的「雲端同步」欄位即可。
 */

const SYNC_KEY = ""; // 選填：可設為例如 "my-secret-123"；留空表示不啟用密碼檢查
const DATA_SHEET = "明細";
const BACKUP_SHEET = "_backup";
const CHUNK_SIZE = 40000;

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checkKey(key) {
  if (!SYNC_KEY) return true;
  return String(key || "") === SYNC_KEY;
}

function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  return sheet;
}

function doGet(e) {
  try {
    const key = (e && e.parameter && e.parameter.key) || "";
    if (!checkKey(key)) return jsonResponse({ ok: false, error: "同步密碼不正確" });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const backup = ss.getSheetByName(BACKUP_SHEET);
    if (!backup || backup.getLastRow() === 0) {
      return jsonResponse({ ok: true, empty: true, updatedAt: null, state: null });
    }

    const updatedAt = backup.getRange(1, 1).getValue() || null;
    const count = Number(backup.getRange(1, 2).getValue() || 0);
    let raw = "";
    if (count > 0) {
      const vals = backup.getRange(2, 1, count, 1).getValues();
      raw = vals.map(r => String(r[0] || "")).join("");
    }
    const state = raw ? JSON.parse(raw) : null;
    return jsonResponse({ ok: true, empty: !state, updatedAt, state });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (!checkKey(payload.key)) return jsonResponse({ ok: false, error: "同步密碼不正確" });

    const state = payload.state;
    if (!state || !Array.isArray(state.transactions)) {
      return jsonResponse({ ok: false, error: "資料格式不正確" });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const nowIso = new Date().toISOString();

    // 1. 更新給人看的「明細」分頁
    const sheet = getOrCreateSheet(ss, DATA_SHEET);
    sheet.clearContents();
    const catMap = {};
    (state.categories || []).forEach(c => { catMap[c.id] = c.name; });

    const rows = [["日期", "類型", "分類", "金額", "帳戶", "備註", "固定收支", "ID"]];
    const sorted = [...state.transactions].sort((a, b) => String(b.date).localeCompare(String(a.date)));
    sorted.forEach(t => {
      const isTransfer = t.type === "transfer";
      rows.push([
        t.date || "",
        isTransfer ? "轉帳" : (t.type === "income" ? "收入" : "支出"),
        isTransfer ? "帳戶轉帳" : (catMap[t.catId] || "其他"),
        Number(t.amount) || 0,
        isTransfer ? ((t.account || "") + " → " + (t.toAccount || "")) : (t.account || ""),
        t.note || "",
        t.recurringKey ? "是" : "",
        t.id || ""
      ]);
    });
    sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    sheet.getRange(1, 1, 1, rows[0].length).setFontWeight("bold");

    // 2. 更新完整 JSON 備份分頁（分段儲存以避開單格 50,000 字限制）
    const backup = getOrCreateSheet(ss, BACKUP_SHEET);
    backup.clearContents();
    const raw = JSON.stringify(state);
    const chunks = [];
    for (let i = 0; i < raw.length; i += CHUNK_SIZE) {
      chunks.push([raw.slice(i, i + CHUNK_SIZE)]);
    }
    backup.getRange(1, 1, 1, 2).setValues([[nowIso, chunks.length]]);
    if (chunks.length > 0) {
      backup.getRange(2, 1, chunks.length, 1).setValues(chunks);
    }

    return jsonResponse({ ok: true, updatedAt: nowIso, count: state.transactions.length });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}
