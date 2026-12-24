// ❗❗❗ 設定區塊 ❗❗❗
// 試算表 ID（網址 /d/ 與 /edit 之間那一段）
const SPREADSHEET_ID = "1bxILfBgaC7Flebo-TGLQKx8iZ5CtuKJ5V_w1BRzh-lM";

// 工作表名稱（大小寫、前後空白不同也找得到）
const RECORD_SHEET_NAME = "record";
const CONFIG_SHEET_NAME = "Config";

// 欄位名稱：左邊是程式用的名稱，右邊是可接受的標題寫法（空白會自動忽略）
const COLUMN_ALIASES = {
  "客戶姓名": ["客戶姓名", "姓名", "客人姓名", "名字"],
  "電話": ["電話", "手機", "電話號碼", "手機號碼", "聯絡電話"],
  "服務項目": ["服務項目", "項目"],
  "上次預約日": ["上次預約日", "預約日", "上次日期", "上次施作日", "施作日期", "日期"],
  "客戶類型": ["客戶類型", "類型"],
  "特別提醒": ["特別提醒", "備註"],
  "免費補色到期日": ["免費補色到期日"]
};

let PRICE_CONFIG_RULES = {};

// ==========================================
// 1. 核心 API 入口 (給 GitHub 呼叫用的)
// ==========================================
function doGet(e) {
  const params = (e && e.parameter) || {};

  let result;
  if (params.debug) result = diagnose();
  else if (params.action === "slots") result = getSlots(params);
  else if (params.action === "calendarCheck") result = calendarCheck();
  else result = searchCustomer(params.q);

  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// 店主管理入口（POST JSON，Content-Type 用 text/plain 避免 CORS preflight）
function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || "{}"); } catch (err) { body = {}; }
  let result;
  try {
    switch (body.action) {
      case "adminLogin": result = adminLogin(body); break;
      case "adminGet": result = adminGet(body); break;
      case "adminSetDays": result = adminSetDays(body); break;
      case "adminSetException": result = adminSetException(body); break;
      default: result = { ok: false, error: "未知操作" };
    }
  } catch (err) {
    result = { ok: false, error: "系統錯誤: " + err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// 在 Apps Script 編輯器直接執行此函式，結果會顯示在「執行記錄」
function debugRecordSheet() {
  Logger.log(JSON.stringify(diagnose(), null, 2));
}

// ==========================================
// 2. 輔助工具函數
// ==========================================
function addMonths(date, months) {
  const newDate = new Date(date.getTime());
  const currentDay = date.getDate();
  newDate.setMonth(date.getMonth() + months);
  if (newDate.getDate() !== currentDay) newDate.setDate(0);
  return newDate;
}

function getMonthDifference(d1, d2) {
  let months = (d2.getFullYear() - d1.getFullYear()) * 12;
  months += (d2.getMonth() - d1.getMonth());
  if (d2.getDate() < d1.getDate()) months -= 1;
  return months <= 0 ? 0 : months;
}

function getDaysRemainingText(endDate) {
  if (!endDate) return "";
  const now = new Date();
  now.setHours(0, 0, 0, 0);
  const target = new Date(endDate);
  target.setHours(0, 0, 0, 0);
  const diffTime = target - now;
  const diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24));
  if (diffDays < 0) return "(已過期)";
  if (diffDays === 0) return "(最後一天)";
  return `(剩餘 ${diffDays} 天)`;
}

function normalizeHeader(h) {
  return String(h).replace(/\s+/g, "");
}

// 分頁名稱容錯：先找完全相同，再忽略大小寫與空白
function getSheetLoose(ss, name) {
  const exact = ss.getSheetByName(name);
  if (exact) return exact;
  const target = normalizeHeader(name).toLowerCase();
  return ss.getSheets().find(s => normalizeHeader(s.getName()).toLowerCase() === target) || null;
}

// 在前幾列中找出標題列（第一列若是大標題也能找到）
function findHeaderRow(values) {
  const nameAliases = COLUMN_ALIASES["客戶姓名"];
  const limit = Math.min(values.length, 5);
  for (let r = 0; r < limit; r++) {
    const headers = values[r].map(normalizeHeader);
    if (nameAliases.some(a => headers.indexOf(a) !== -1)) return r;
  }
  return -1;
}

function mapColumns(headerRow) {
  const headers = headerRow.map(normalizeHeader);
  const indices = {};
  Object.keys(COLUMN_ALIASES).forEach(key => {
    indices[key] = -1;
    for (const alias of COLUMN_ALIASES[key]) {
      const idx = headers.indexOf(alias);
      if (idx !== -1) { indices[key] = idx; break; }
    }
  });
  return indices;
}

function cell(row, idx) {
  return idx === -1 ? "" : row[idx];
}

// 日期容錯：支援日期格式、2025/3/5、2025-03-05、2025.3.5、2025年3月5日、民國 114/3/5
function parseDateLoose(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (typeof v === "number" && v > 20000 && v < 80000) {
    // 試算表日期序號
    return new Date(Math.round((v - 25569) * 86400000) + new Date().getTimezoneOffset() * 60000);
  }
  const s = String(v || "").trim();
  if (!s) return null;
  const m = s.match(/^(\d{2,4})\s*[\/\-\.年]\s*(\d{1,2})\s*[\/\-\.月]\s*(\d{1,2})/);
  if (m) {
    let y = parseInt(m[1], 10);
    if (y < 1000) y += 1911; // 民國年
    const d = new Date(y, parseInt(m[2], 10) - 1, parseInt(m[3], 10));
    return isNaN(d.getTime()) ? null : d;
  }
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

// 電話只留數字，並去掉 +886 與開頭的 0，讓 0912… / 912… / +886912… 都能互相比對
function normalizePhone(v) {
  let s = String(v || "").replace(/[^0-9]/g, "");
  if (s.indexOf("886") === 0 && s.length > 9) s = s.substring(3);
  return s.replace(/^0+/, "");
}

// ==========================================
// 3. 讀取設定檔 (Config)
// ==========================================
function loadConfig(ss) {
  try {
    const sheet = getSheetLoose(ss, CONFIG_SHEET_NAME);
    if (!sheet) return; // 沒設定表就算了

    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) return;

    const headers = values[0].map(h => String(h).trim());
    const dataRows = values.slice(1);
    const config = {};

    const typeIndex = headers.indexOf("客戶類型");
    const serviceIndex = headers.indexOf("服務項目");

    if (typeIndex === -1 || serviceIndex === -1) return;

    const ruleIndices = [];
    for (let r = 1; r <= 4; r++) {
      const s = headers.indexOf(`Rule${r}_StartM`);
      const e = headers.indexOf(`Rule${r}_EndM`);
      const p = headers.indexOf(`Rule${r}_Price`);
      if (s !== -1 && e !== -1 && p !== -1) ruleIndices.push({ start: s, end: e, price: p });
    }

    dataRows.forEach(row => {
      const cType = String(row[typeIndex] || "").trim();
      const sItem = String(row[serviceIndex] || "").trim();
      if (!cType || !sItem) return;
      const key = `${cType}-${sItem}`;
      const rules = [];
      ruleIndices.forEach(idx => {
        const start = parseInt(row[idx.start]);
        const end = parseInt(row[idx.end]);
        const price = parseInt(row[idx.price]);
        if (!isNaN(start) && !isNaN(end) && !isNaN(price)) rules.push({ startM: start, endM: end, price: price });
      });
      config[key] = rules;
    });
    PRICE_CONFIG_RULES = config;
  } catch (e) {
    console.log("Config Error: " + e.message);
  }
}

// ==========================================
// 4. 診斷
// ==========================================
function diagnose() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const info = {
      spreadsheet: ss.getName(),
      sheets: ss.getSheets().map(s => s.getName())
    };
    const sheet = getSheetLoose(ss, RECORD_SHEET_NAME);
    if (!sheet) return Object.assign(info, { error: `找不到「${RECORD_SHEET_NAME}」分頁` });
    info.recordSheet = sheet.getName();

    const values = sheet.getDataRange().getValues();
    info.totalRows = values.length;
    const headerRow = findHeaderRow(values);
    if (headerRow === -1) return Object.assign(info, { error: "前 5 列找不到姓名欄位標題", firstRow: (values[0] || []).map(String) });

    const indices = mapColumns(values[headerRow]);
    info.headerRowNumber = headerRow + 1;
    info.headers = values[headerRow].map(String);
    info.missingColumns = Object.keys(indices).filter(k => indices[k] === -1);

    const rows = values.slice(headerRow + 1).filter(r => String(cell(r, indices["客戶姓名"])).trim());
    info.customerRows = rows.length;
    info.rowsWithUnreadableDate = rows.filter(r => !parseDateLoose(cell(r, indices["上次預約日"]))).length;

    loadConfig(ss);
    info.priceRuleKeys = Object.keys(PRICE_CONFIG_RULES);
    return info;
  } catch (e) {
    return { error: "診斷錯誤: " + e.message };
  }
}

// ==========================================
// 5. 主要搜尋邏輯
// ==========================================
function searchCustomer(query) {
  if (!query) return { error: "請輸入查詢內容" };
  query = String(query).trim().toLowerCase();

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    loadConfig(ss);
    const sheet = getSheetLoose(ss, RECORD_SHEET_NAME);
    if (!sheet) return { error: "系統維護中 (找不到 record 表)" };

    const values = sheet.getDataRange().getValues();
    const headerRow = findHeaderRow(values);
    if (headerRow === -1) return { error: "資料表格式錯誤 (缺少姓名欄位)" };
    if (values.length <= headerRow + 1) return { message: "目前無客戶資料" };

    const indices = mapColumns(values[headerRow]);
    if (indices["上次預約日"] === -1) return { error: "資料表格式錯誤 (缺少上次預約日欄位)" };

    const dataRows = values.slice(headerRow + 1);
    const results = [];
    const phoneQuery = normalizePhone(query);
    const tz = Session.getScriptTimeZone();
    let matchedWithBadDate = 0;

    dataRows.forEach(row => {
      const rawName = String(cell(row, indices["客戶姓名"]) || "").trim();
      if (!rawName) return; // 空白列
      const name = rawName.toLowerCase();
      const phone = normalizePhone(cell(row, indices["電話"]));

      // 搜尋比對 (姓名包含 或 電話包含)
      if (!(name.includes(query) || (phoneQuery && phone.includes(phoneQuery)))) return;

      // 日期驗證
      const lastDate = parseDateLoose(cell(row, indices["上次預約日"]));
      if (!lastDate) { matchedWithBadDate++; return; }

      const lastDateStr = Utilities.formatDate(lastDate, tz, "yyyy/MM/dd");
      const customerType = String(cell(row, indices["客戶類型"]) || "首次").trim();
      const serviceItem = String(cell(row, indices["服務項目"]) || "").trim();
      const specialReminder = String(cell(row, indices["特別提醒"]) || "").trim();

      // 免費補色到期日
      let customFreeDate = null;
      const parsedCustomFreeDate = parseDateLoose(cell(row, indices["免費補色到期日"]));
      // 試算表只輸入「2/10」會自動套用今年，到期日若早於操作日就順延到隔年
      if (parsedCustomFreeDate) {
        while (parsedCustomFreeDate < lastDate) parsedCustomFreeDate.setFullYear(parsedCustomFreeDate.getFullYear() + 1);
      }
      const hasCustomFreeDate = !!parsedCustomFreeDate;
      if (hasCustomFreeDate) customFreeDate = Utilities.formatDate(parsedCustomFreeDate, tz, "yyyy/MM/dd");

      // 霧眉優惠
      let eyebrowDiscountDate = null;
      if (serviceItem.includes("霧眉") && customerType === "首次") {
        eyebrowDiscountDate = Utilities.formatDate(addMonths(lastDate, 6), tz, "yyyy/MM/dd");
      }

      // 價格計算
      const compositeKey = `${customerType}-${serviceItem}`;
      const defaultKey = `首次-${serviceItem}`;
      const rules = PRICE_CONFIG_RULES[compositeKey] || PRICE_CONFIG_RULES[defaultKey] || [];

      const baseDate = lastDate;
      const now = new Date();
      const monthsElapsed = getMonthDifference(baseDate, now);

      const touchUpRanges = [];
      let currentPriceInfo = null;

      // 首次免費補色：操作日後一個月 ~ 指定的免費補色到期日
      let paidStartDate = null;
      if (hasCustomFreeDate) {
        const daysMsg = getDaysRemainingText(parsedCustomFreeDate);
        const freeStartStr = Utilities.formatDate(addMonths(lastDate, 1), tz, "yyyy/MM/dd");
        const freeRange = `${freeStartStr} ~ ${customFreeDate} (免費補色)`;
        touchUpRanges.push({ dateRange: freeRange, price: 0 });
        if (now <= parsedCustomFreeDate) {
          currentPriceInfo = { dateRange: `【目前】${freeRange}`, price: 0, daysRemainingText: daysMsg };
        }
        // 超過免費期限後，收費區間從到期日隔天開始
        paidStartDate = new Date(parsedCustomFreeDate.getTime());
        paidStartDate.setDate(paidStartDate.getDate() + 1);
      }

      rules.forEach(rule => {
        if (hasCustomFreeDate && rule.price === 0) return;
        if (rule.startM === rule.endM) return;

        let startDate = addMonths(baseDate, rule.startM);
        if (paidStartDate) {
          // 整段都在免費期內的區間不顯示
          if (rule.endM < 999 && addMonths(baseDate, rule.endM) <= paidStartDate) return;
          if (startDate < paidStartDate) startDate = paidStartDate;
        }
        const startDateStr = Utilities.formatDate(startDate, tz, "yyyy/MM/dd");
        let endDate = null;
        let dateStr = "";

        if (rule.endM >= 999) dateStr = `${startDateStr} ~ 以上`;
        else {
          endDate = addMonths(baseDate, rule.endM);
          const endDateStr = Utilities.formatDate(endDate, tz, "yyyy/MM/dd");
          dateStr = `${startDateStr} ~ ${endDateStr}`;
        }
        if (rule.price === 0) dateStr += " (免費補色)";

        const isMatch = (monthsElapsed >= rule.startM) && (monthsElapsed < rule.endM || rule.endM >= 999);
        if (isMatch && !currentPriceInfo) {
          let daysMsg = "";
          if (rule.endM < 999 && endDate) daysMsg = getDaysRemainingText(endDate);
          currentPriceInfo = { dateRange: `【目前價位】${dateStr}`, price: rule.price, daysRemainingText: daysMsg };
        }
        touchUpRanges.push({ dateRange: dateStr, price: rule.price });
      });

      if (!currentPriceInfo) {
        const firstStart = rules.length > 0 ? rules[0].startM : 0;
        if (monthsElapsed < firstStart) currentPriceInfo = { dateRange: "【目前】尚未進入優惠區間", price: null };
        else currentPriceInfo = { dateRange: "【目前】無符合區間", price: null };
      }

      results.push({
        name: rawName,
        phone: cell(row, indices["電話"]),
        service: serviceItem,
        lastDate: lastDateStr,
        rawLastDate: lastDate,
        customerType: customerType,
        specialReminder: specialReminder,
        customFreeDate: customFreeDate,
        eyebrowDiscountDate: eyebrowDiscountDate,
        currentPriceInfo: currentPriceInfo,
        touchUpRanges: touchUpRanges
      });
    });

    if (results.length === 0) {
      if (matchedWithBadDate > 0) {
        return { error: `找到 ${matchedWithBadDate} 筆資料，但「上次預約日」格式無法辨識，請改成日期格式 (例如 2025/03/05)` };
      }
      return { message: "找不到資料，請確認輸入正確" };
    }

    // 排序：最新的日期在上面
    results.sort((a, b) => b.rawLastDate.getTime() - a.rawLastDate.getTime());

    // 同一人多列合併：表格每列是一次來店（第一次首次、之後補色非首次）。
    // 電話可能存成數字遺失開頭 0，key 要先正規化，否則同一人拆成多筆。
    // 施作本人取括弧前姓名；代約相關紀錄不同人姓名不同，不會誤合併。
    // 同人同項目：有非首次就留最後一次非首次（不再首次免費），
    // 只有首次才留首次（首次免費期限）。
    const byKey = new Map();
    results.forEach(r => {
      const personName = String(r.name || "").split("（")[0].split("(")[0].trim();
      const uniqueKey = `${personName}-${normalizePhone(r.phone)}-${r.service}`;
      const existing = byKey.get(uniqueKey);
      if (!existing) { byKey.set(uniqueKey, r); return; }
      const exNonFirst = existing.customerType !== "首次";
      const rNonFirst = r.customerType !== "首次";
      if (exNonFirst !== rNonFirst) {
        if (rNonFirst) byKey.set(uniqueKey, r);
      } else if (r.rawLastDate.getTime() > existing.rawLastDate.getTime()) {
        byKey.set(uniqueKey, r);
      }
    });
    const uniqueResults = Array.from(byKey.values())
      .sort((a, b) => b.rawLastDate.getTime() - a.rawLastDate.getTime());

    // 整理回傳資料
    const finalData = uniqueResults.map(r => {
      const { rawLastDate, ...rest } = r;
      return rest;
    });

    return { data: finalData };

  } catch (e) {
    return { error: "系統錯誤: " + e.message };
  }
}

// ==========================================
// 6. 預約時段（空檔）與店主管理
// ==========================================
// 資料分頁（不存在會自動建立）：
//   每月地點：日期 | 地點(tainan/kaohsiung/closed) | 時段(逗號分隔，如 11:00,13:00)
//   時段例外：日期 | 時間 | 模式(close/open) | 地點
// 店主密碼：存在 Script Properties 的 ADMIN_PASSWORD（店主自行設定，不寫在程式裡）
// 日曆：讀店主主要日曆忙碌區間，只用來扣空檔，絕不回傳事件標題或客人資料。
// 部署注意：新增 CalendarApp 後，店主需重新授權並部署新版本（存取權「所有人」）。

const LOCATION_SHEET_NAME = "每月地點";
const EXCEPTION_SHEET_NAME = "時段例外";
const DEFAULT_TIMES = ["11:00", "13:00", "15:00", "17:00", "18:30"];
const CLOSE_TIME = "21:30";

function ensureSheet(ss, name, headers) {
  let sheet = getSheetLoose(ss, name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
  }
  return sheet;
}

function fmtDate(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
}

function parseYmd(s) {
  const m = String(s || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  return new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
}

// Sheet 會把 "11:00" 自動轉成時間值，讀回來是 Date 或小數，必須正規化成 "HH:MM"
// （舊版直接 String() 比對，刪除例外永遠對不上，時段刪不掉）
function normalizeTimeCell(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), "HH:mm");
  }
  if (typeof v === "number" && v >= 0 && v < 1) {
    const mins = Math.round(v * 1440);
    return String(Math.floor(mins / 60)).padStart(2, "0") + ":" +
      String(mins % 60).padStart(2, "0");
  }
  const m = String(v || "").match(/(\d{1,2}):(\d{2})/);
  return m ? String(parseInt(m[1], 10)).padStart(2, "0") + ":" + m[2] : "";
}

function timeToMinutes(t) {
  const m = String(t || "").match(/^(\d{1,2}):(\d{2})$/);
  return m ? parseInt(m[1], 10) * 60 + parseInt(m[2], 10) : null;
}

// 讀每月地點：回傳 { "yyyy-MM-dd": {location, times:[...]} }
function readLocationDays(ss) {
  const sheet = ensureSheet(ss, LOCATION_SHEET_NAME, ["日期", "地點", "時段"]);
  const values = sheet.getDataRange().getValues();
  const days = {};
  for (let i = 1; i < values.length; i++) {
    const d = parseDateLoose(values[i][0]);
    const loc = String(values[i][1] || "").trim();
    if (!d || !loc) continue;
    const times = String(values[i][2] || "").split(",").map(normalizeTimeCell).filter(Boolean);
    days[fmtDate(d)] = { location: loc, times: times.length ? times : DEFAULT_TIMES.slice() };
  }
  return days;
}

// 讀時段例外：回傳 { "yyyy-MM-dd": { "HH:MM": {mode, location} } }
function readExceptions(ss) {
  const sheet = ensureSheet(ss, EXCEPTION_SHEET_NAME, ["日期", "時間", "模式", "地點"]);
  const values = sheet.getDataRange().getValues();
  const ex = {};
  for (let i = 1; i < values.length; i++) {
    const d = parseDateLoose(values[i][0]);
    const time = normalizeTimeCell(values[i][1]);
    const mode = String(values[i][2] || "").trim();
    if (!d || !time || !mode) continue;
    const key = fmtDate(d);
    ex[key] = ex[key] || {};
    ex[key][time] = { mode: mode, location: String(values[i][3] || "").trim() };
  }
  return ex;
}

// 日曆忙碌區間（只回 start/end，不回標題）
function readBusyIntervals(fromDate, toDate) {
  const cal = CalendarApp.getDefaultCalendar();
  const events = cal.getEvents(fromDate, toDate);
  return events
    .filter(ev => !ev.isAllDayEvent())
    .map(ev => ({ start: ev.getStartTime().getTime(), end: ev.getEndTime().getTime() }));
}

// 某日某開始時間 + 實際總時長是否與忙碌重疊
function overlapsBusy(dayStart, timeStr, busy, durationMins) {
  const mins = timeToMinutes(timeStr);
  if (mins === null) return true;
  const start = dayStart.getTime() + mins * 60000;
  const end = start + Math.max(durationMins || 30, 1) * 60000;
  return busy.some(b => start < b.end && end > b.start);
}

// 店主在 Apps Script 編輯器執行此函式一次，觸發日曆授權視窗
function authorizeCalendar() {
  const cal = CalendarApp.getDefaultCalendar();
  const now = new Date();
  const events = cal.getEvents(now, new Date(now.getTime() + 7 * 86400000));
  Logger.log("日曆授權成功，未來 7 天事件數：" + events.length);
}

// 驗證日曆是否真的連上（只回數量，不回標題）
function calendarCheck() {
  try {
    const now = new Date(); now.setHours(0, 0, 0, 0);
    const busy = readBusyIntervals(now, new Date(now.getTime() + 30 * 86400000));
    return { ok: true, calendarConnected: true, busyCount30d: busy.length };
  } catch (e) {
    return { ok: false, calendarConnected: false, error: e.message };
  }
}

function getSlots(params) {
  try {
    const daysAhead = Math.min(Math.max(parseInt(params.days, 10) || 90, 1), 120);
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const locationDays = readLocationDays(ss);
    const exceptions = readExceptions(ss);

    const today = new Date(); today.setHours(0, 0, 0, 0);
    const from = new Date(today.getTime() + 86400000); // 明天起，今天不顯示
    const to = new Date(today.getTime() + (daysAhead + 1) * 86400000);
    const duration = Math.min(Math.max(parseInt(params.duration, 10) || 0, 0), 720);
    let busy = [], calendarConnected = true;
    try { busy = readBusyIntervals(from, to); }
    catch (e) { busy = []; calendarConnected = false; }

    const slots = [];
    for (let i = 1; i <= daysAhead; i++) {
      const day = new Date(today.getTime() + i * 86400000);
      const key = fmtDate(day);
      const setting = locationDays[key];
      const dayEx = exceptions[key] || {};
      // 沒有每月地點設定、且沒有 open 例外 → 該日不開放
      const hasOpen = Object.keys(dayEx).some(t => dayEx[t].mode === "open");
      if (!setting && !hasOpen) continue;
      if (setting && setting.location === "closed" && !hasOpen) continue;

      const location = setting && setting.location !== "closed" ? setting.location : null;
      const candidateTimes = new Set(setting && setting.location !== "closed" ? setting.times : []);
      Object.keys(dayEx).forEach(t => { if (dayEx[t].mode === "open") candidateTimes.add(t); });

      const times = Array.from(candidateTimes)
        .filter(t => !(dayEx[t] && dayEx[t].mode === "close"))
        .filter(t => timeToMinutes(t) !== null && timeToMinutes(t) < timeToMinutes(CLOSE_TIME))
        .filter(t => !overlapsBusy(day, t, busy, duration || 30))
        .sort((a, b) => timeToMinutes(a) - timeToMinutes(b));

      if (times.length) {
        // open 例外可自帶地點；否則用當日地點
        const openLoc = Object.keys(dayEx).map(t => dayEx[t]).find(x => x.mode === "open" && x.location);
        slots.push({ date: key, location: location || (openLoc && openLoc.location) || "tainan", times: times });
      }
    }
    return { slots: slots, calendarConnected: calendarConnected };
  } catch (e) {
    return { error: "時段查詢錯誤: " + e.message, slots: [] };
  }
}

// ---------- 店主管理：密碼與 token ----------
function adminPassword() {
  return PropertiesService.getScriptProperties().getProperty("ADMIN_PASSWORD") || "";
}

function adminLogin(body) {
  const pw = adminPassword();
  if (!pw) return { ok: false, error: "尚未設定店主密碼（Script Properties: ADMIN_PASSWORD）" };
  const cache = CacheService.getScriptCache();
  const fails = parseInt(cache.get("admin_fails") || "0", 10);
  if (fails >= 5) return { ok: false, error: "嘗試次數過多，請 10 分鐘後再試" };
  if (String(body.password || "") !== pw) {
    cache.put("admin_fails", String(fails + 1), 600);
    return { ok: false, error: "密碼錯誤" };
  }
  cache.remove("admin_fails");
  const token = Utilities.getUuid();
  cache.put("admin_token_" + token, "1", 21600); // 6 小時
  return { ok: true, token: token };
}

function checkAdmin(body) {
  const token = String(body.token || "");
  if (!token) return false;
  return CacheService.getScriptCache().get("admin_token_" + token) === "1";
}

function adminGet(body) {
  if (!checkAdmin(body)) return { ok: false, error: "請先登入" };
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const locationDays = readLocationDays(ss);
  const exceptions = readExceptions(ss);
  const month = String(body.month || "");
  const days = {};
  Object.keys(locationDays).forEach(k => {
    if (!month || k.indexOf(month) === 0) {
      days[k] = { location: locationDays[k].location, times: locationDays[k].times, exceptions: exceptions[k] || {} };
    }
  });
  Object.keys(exceptions).forEach(k => {
    if ((!month || k.indexOf(month) === 0) && !days[k]) {
      days[k] = { location: null, times: [], exceptions: exceptions[k] };
    }
  });
  return { ok: true, days: days };
}

// 批量/單日設定地點：days=[{date,location,times}]
function adminSetDays(body) {
  if (!checkAdmin(body)) return { ok: false, error: "請先登入" };
  const list = Array.isArray(body.days) ? body.days : [];
  if (!list.length) return { ok: false, error: "沒有要設定的日期" };
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ensureSheet(ss, LOCATION_SHEET_NAME, ["日期", "地點", "時段"]);
  const values = sheet.getDataRange().getValues();
  const rowByDate = {};
  for (let i = 1; i < values.length; i++) {
    const d = parseDateLoose(values[i][0]);
    if (d) rowByDate[fmtDate(d)] = i + 1;
  }
  const datesSet = new Set(list.map(i => String(i.date || "")));
  if (body.clearExceptions) {
    const exSheet = ensureSheet(ss, EXCEPTION_SHEET_NAME, ["日期", "時間", "模式", "地點"]);
    const exValues = exSheet.getDataRange().getValues();
    for (let i = exValues.length - 1; i >= 1; i--) {
      const d = parseDateLoose(exValues[i][0]);
      if (d && datesSet.has(fmtDate(d))) exSheet.deleteRow(i + 1);
    }
  }
  list.forEach(item => {
    const date = String(item.date || "");
    if (!parseYmd(date)) return;
    const loc = ["tainan", "kaohsiung", "closed"].indexOf(item.location) !== -1 ? item.location : "closed";
    const times = (Array.isArray(item.times) && item.times.length ? item.times : DEFAULT_TIMES).join(",");
    if (rowByDate[date]) {
      sheet.getRange(rowByDate[date], 1, 1, 3).setValues([[date, loc, times]]);
    } else {
      sheet.appendRow([date, loc, times]);
      rowByDate[date] = sheet.getLastRow();
    }
  });
  return { ok: true, updated: list.length };
}

// 單條時段例外：mode=close/open/restore
function adminSetException(body) {
  if (!checkAdmin(body)) return { ok: false, error: "請先登入" };
  const date = String(body.date || "");
  const time = String(body.time || "");
  const mode = String(body.mode || "");
  if (!parseYmd(date) || timeToMinutes(time) === null) return { ok: false, error: "日期或時間格式錯誤" };
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ensureSheet(ss, EXCEPTION_SHEET_NAME, ["日期", "時間", "模式", "地點"]);
  const values = sheet.getDataRange().getValues();
  let foundRow = -1;
  for (let i = 1; i < values.length; i++) {
    const d = parseDateLoose(values[i][0]);
    if (d && fmtDate(d) === date && normalizeTimeCell(values[i][1]) === time) { foundRow = i + 1; break; }
  }
  if (mode === "restore") {
    if (foundRow !== -1) sheet.deleteRow(foundRow);
    return { ok: true };
  }
  if (mode !== "close" && mode !== "open") return { ok: false, error: "未知模式" };
  const loc = String(body.location || "");
  const row = foundRow !== -1 ? foundRow : sheet.getLastRow() + 1;
  sheet.getRange(row, 2).setNumberFormat("@"); // 時間存純文字，避免被轉成時間值
  sheet.getRange(row, 1, 1, 4).setValues([[date, time, mode, loc]]);
  return { ok: true };
}
