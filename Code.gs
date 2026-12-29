/**
 * 簡單記帳 Lite — Google 試算表雲端同步 + Gmail 刷卡通知自動記帳 (Code.gs)
 *
 * 支援銀行：聯邦銀行、台新銀行（黑狗/Richart）、國泰世華銀行（CUBE/國泰）
 *
 * 部署與啟用方式：
 * 1. 開啟你的 Google 試算表 → 上方選單「擴充功能 → Apps Script」
 * 2. 清空原本程式碼，完整貼上此檔案內容並按儲存（Ctrl+S）
 * 3. (選填) 可把下方 SYNC_KEY 改成你自己設定的密碼
 * 4. 【雲端同步】點右上角「部署 → 新增部署作業」→ 類型：網頁應用程式 → 執行身分：我 → 誰可以存取：所有人
 * 5. 【Gmail 自動記帳】在上方函數下拉選單選 `testScanBankEmails` 先按「執行」預覽辨識結果（需授權 Gmail 權限）
 * 6. 確認辨識正確後，選 `scanBankEmails` 執行一次正式寫入；再選 `setupAutoScanTrigger` 即可設定每小時自動掃描！
 */

const SYNC_KEY = ""; // 選填：可設為例如 "my-secret-123"；留空表示不啟用密碼檢查
const DATA_SHEET = "明細";
const BACKUP_SHEET = "_backup";
const CHUNK_SIZE = 40000;

// Gmail 自動掃描設定
const PROCESSED_LABEL = "簡單記帳/已匯入";
const SCAN_DAYS = 7; // 每次往前掃描幾天內的通知信
const BANK_QUERY = [
  '(',
  'from:ubot.com.tw OR "聯邦銀行" OR "聯邦信用卡"',
  'OR from:taishinbank.com.tw OR "台新銀行" OR "台新信用卡" OR "Richart"',
  'OR from:cathaybk.com.tw OR "國泰世華" OR "CUBE"',
  ')',
  '(消費 OR 刷卡 OR 授權 OR 交易 OR 通知)'
].join(" ");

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

function getDefaultState() {
  return {
    theme: "warm",
    hideBalance: false,
    totalBudget: 0,
    catBudgets: {},
    accountOpening: {},
    categories: [
      { id: "food", name: "餐飲", icon: "🍱", type: "expense" },
      { id: "drink", name: "飲料", icon: "🧋", type: "expense" },
      { id: "transport", name: "交通", icon: "🚇", type: "expense" },
      { id: "shop", name: "購物", icon: "🛍️", type: "expense" },
      { id: "home", name: "居家", icon: "🏠", type: "expense" },
      { id: "fun", name: "娛樂", icon: "🎮", type: "expense" },
      { id: "health", name: "醫療", icon: "💊", type: "expense" },
      { id: "other_exp", name: "其他", icon: "📦", type: "expense" },
      { id: "salary", name: "薪水", icon: "💰", type: "income" },
      { id: "bonus", name: "獎金", icon: "🎁", type: "income" },
      { id: "invest", name: "投資", icon: "📈", type: "income" },
      { id: "other_inc", name: "其他", icon: "✨", type: "income" }
    ],
    transactions: [],
    recurring: []
  };
}

function readStateFromBackup(ss) {
  const backup = ss.getSheetByName(BACKUP_SHEET);
  if (!backup || backup.getLastRow() === 0) {
    return { updatedAt: null, state: null };
  }
  const updatedAt = backup.getRange(1, 1).getValue() || null;
  const count = Number(backup.getRange(1, 2).getValue() || 0);
  let raw = "";
  if (count > 0) {
    const vals = backup.getRange(2, 1, count, 1).getValues();
    raw = vals.map(r => String(r[0] || "")).join("");
  }
  return { updatedAt, state: raw ? JSON.parse(raw) : null };
}

function writeStateToSheets(ss, state) {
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
  return nowIso;
}

function doGet(e) {
  try {
    const key = (e && e.parameter && e.parameter.key) || "";
    if (!checkKey(key)) return jsonResponse({ ok: false, error: "同步密碼不正確" });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const { updatedAt, state } = readStateFromBackup(ss);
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
    const nowIso = writeStateToSheets(ss, state);
    return jsonResponse({ ok: true, updatedAt: nowIso, count: state.transactions.length });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

/* =========================================================
 * Gmail 信用卡消費通知自動記帳（聯邦 / 台新 / 國泰）
 * ========================================================= */

function getOrCreateLabel(name) {
  return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name);
}

function formatDateYMD(d) {
  const tz = Session.getScriptTimeZone() || "Asia/Taipei";
  return Utilities.formatDate(d, tz, "yyyy-MM-dd");
}

function detectBankTag(from, subject, body) {
  const text = (from + " " + subject + " " + body).toLowerCase();
  if (text.includes("cathaybk") || text.includes("國泰")) return "國泰卡";
  if (text.includes("taishin") || text.includes("台新") || text.includes("richart")) return "黑狗";
  if (text.includes("ubot") || text.includes("聯邦")) return "聯邦";
  return "";
}

function parseTransactionFromEmail(msg) {
  const from = msg.getFrom() || "";
  const subject = msg.getSubject() || "";
  // 移除 HTML 標籤保留純文字方便正規表達式比對
  const plainBody = (msg.getPlainBody() || "").replace(/\u00a0/g, " ");
  const bankTag = detectBankTag(from, subject, plainBody);
  if (!bankTag) return null;

  // 排除廣告 / 電子帳單繳款 / 驗證碼 / OTP 通知
  const combinedHead = subject + " " + plainBody.slice(0, 200);
  if (/(驗證碼|動態密碼|OTP|登入通知|行銷|優惠|活動|電子帳單已寄出|繳款截止|自動扣繳成功)/i.test(subject)) {
    return null;
  }
  if (!/(消費|刷卡|授權|交易)/.test(combinedHead)) {
    return null;
  }

  // 解析金額（支援：NT$123、TWD 1,234、新臺幣 500 元、金額：1,234 元、金額 123）
  const amtPatterns = [
    /(?:NT\$|NTD|TWD|新[臺台]幣)\s*([\d,]+(?:\.\d+)?)/i,
    /(?:消費金額|交易金額|授權金額|刷卡金額|金額)\s*[:：]?\s*(?:NT\$|TWD|新[臺台]幣)?\s*([\d,]+(?:\.\d+)?)/i
  ];
  let amount = 0;
  for (const re of amtPatterns) {
    const m = plainBody.match(re) || subject.match(re);
    if (m) {
      amount = Math.round(Number(String(m[1]).replace(/,/g, "")) || 0);
      if (amount > 0) break;
    }
  }
  if (amount <= 0) return null;

  // 解析交易日期（若內文找不到則用信件日期）
  let dateStr = formatDateYMD(msg.getDate());
  const ymdMatch = plainBody.match(/(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/);
  if (ymdMatch) {
    dateStr = ymdMatch[1] + "-" + ymdMatch[2].padStart(2, "0") + "-" + ymdMatch[3].padStart(2, "0");
  } else {
    const mdMatch = plainBody.match(/(?:消費日期|交易日期|授權日期|日期)\s*[:：]?\s*(\d{1,2})[\/\-月](\d{1,2})/);
    if (mdMatch) {
      const year = msg.getDate().getFullYear();
      dateStr = year + "-" + mdMatch[1].padStart(2, "0") + "-" + mdMatch[2].padStart(2, "0");
    }
  }

  // 解析商店名稱（若內文有提供特店 / 商店 / 店家）
  let merchant = "";
  const merPatterns = [
    /(?:特約商店|交易商店|消費商店|商店名稱|特店名稱|店家|商店)\s*[:：]\s*([^\r\n]+)/,
    /於\s*([^\s，,。；;]{2,24})\s*(?:消費|刷卡|授權|交易)/
  ];
  for (const re of merPatterns) {
    const m = plainBody.match(re);
    if (m && m[1]) {
      merchant = m[1].trim().replace(/\s+/g, " ").slice(0, 30);
      break;
    }
  }

  return {
    emailMsgId: msg.getId(),
    bankTag,
    date: dateStr,
    amount,
    merchant,
    note: merchant ? (bankTag + " · " + merchant) : bankTag
  };
}

function guessCategoryIdByMerchant(categories, merchant) {
  const text = String(merchant || "");
  const rules = [
    { re: /全家|FamilyMart/i, names: ["全家", "餐飲", "其他"] },
    { re: /統一超商|7-?ELEVEN|7-11/i, names: ["7-11便利商店", "7-11", "餐飲", "其他"] },
    { re: /全聯|家樂福|大潤發|好市多|Costco/i, names: ["全聯", "購物", "其他"] },
    { re: /蝦皮|Shopee|momo|PChome/i, names: ["蝦皮", "購物", "其他"] },
    { re: /麻古|50嵐|清心|星巴克|迷客夏|飲料|茶/i, names: ["飲品", "飲料", "餐飲"] },
    { re: /麥當勞|肯德基|丹丹|漢堡|便當|餐|麵|飯|鍋|水餃/i, names: ["晚餐", "午餐", "餐飲"] },
    { re: /中油|加油|停車|高鐵|台鐵|Uber|計程車/i, names: ["交通"] },
    { re: /藥|診所|醫院|牙醫/i, names: ["醫療", "健康"] }
  ];
  for (const rule of rules) {
    if (rule.re.test(text)) {
      for (const name of rule.names) {
        const found = categories.find(c => c.type === "expense" && c.name === name);
        if (found) return found.id;
      }
    }
  }
  const fallback = categories.find(c => c.type === "expense" && (c.name === "其他" || c.id === "other_exp"))
    || categories.find(c => c.type === "expense");
  return fallback ? fallback.id : "other_exp";
}

function runBankScan(dryRun) {
  const query = BANK_QUERY + " newer_than:" + SCAN_DAYS + "d -label:" + PROCESSED_LABEL;
  const threads = GmailApp.search(query, 0, 50);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const loaded = readStateFromBackup(ss);
  const state = loaded.state || getDefaultState();
  if (!Array.isArray(state.transactions)) state.transactions = [];
  if (!Array.isArray(state.categories)) state.categories = getDefaultState().categories;

  const existingMsgIds = new Set(state.transactions.map(t => t.emailMsgId).filter(Boolean));
  const label = dryRun ? null : getOrCreateLabel(PROCESSED_LABEL);

  const found = [];
  threads.forEach(thread => {
    let threadMatched = false;
    thread.getMessages().forEach(msg => {
      if (existingMsgIds.has(msg.getId())) return;
      const parsed = parseTransactionFromEmail(msg);
      if (!parsed) return;
      threadMatched = true;
      found.push(parsed);
      if (!dryRun) {
        const catId = guessCategoryIdByMerchant(state.categories, parsed.merchant);
        state.transactions.push({
          id: "gm_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 6),
          type: "expense",
          amount: parsed.amount,
          catId,
          date: parsed.date,
          account: "信用卡",
          note: parsed.note,
          emailMsgId: parsed.emailMsgId,
          createdAt: msg.getDate().getTime()
        });
        existingMsgIds.add(parsed.emailMsgId);
      }
    });
    if (!dryRun && threadMatched && label) {
      thread.addLabel(label);
    }
  });

  if (dryRun) {
    Logger.log("【預覽模式】找到 " + found.length + " 筆消費通知信（未寫入試算表）：");
    found.forEach(x => Logger.log(x.date + " | " + x.bankTag + " | NT$" + x.amount + " | " + (x.merchant || "(未抓到店名)")));
    return;
  }

  if (found.length > 0) {
    writeStateToSheets(ss, state);
    Logger.log("已新增 " + found.length + " 筆消費紀錄至試算表與雲端備份！");
  } else {
    Logger.log("沒有新的聯邦 / 台新 / 國泰消費通知信。");
  }
}

/** 先執行此函數可預覽抓到的消費信，不會寫入任何資料 */
function testScanBankEmails() {
  runBankScan(true);
}

/** 正式掃描並寫入 Google 試算表與 App 雲端備份 */
function scanBankEmails() {
  runBankScan(false);
}

/** 一鍵設定每小時自動執行一次 scanBankEmails */
function setupAutoScanTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "scanBankEmails")
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger("scanBankEmails")
    .timeBased()
    .everyHours(1)
    .create();
  Logger.log("已設定每小時自動掃描 Gmail 刷卡通知並記帳！");
}
