/******************************************************
 * 合班晚餐訂購系統（後端）
 * 分頁：設定 / 餐點一覽表 / 白名單
 *       訂餐紀錄（一位同學一列）/ 訂餐明細（流水帳，統計用）
 *       N月統計（重建產生）
 ******************************************************/

const SHEET = {
  CONFIG: '設定',
  MENU: '餐點一覽表',
  WHITELIST: '白名單',
  ORDERS: '訂餐紀錄',
  DETAILS: '訂餐明細',
};

// 學生晚自習訂餐表（一位同學一列）：班級 | 座號 | 姓名 | 各日期欄… | 後五碼 | 匯款金額 | 備註 | Email
const REC_HEAD_LEFT = ['班級', '座號', '姓名'];
const REC_HEAD_RIGHT = ['匯款帳號後五碼', '匯款金額', '備註', 'Email'];

// 新欄位一律加在最後，既有欄位位置（統計公式用到 C/D/H/J/L/M）不可變動
const DETAIL_HEADERS = ['時間戳記', '編號', '狀態', '期別', '班級', '座號', '姓名',
  '日期', '店家', '餐點', '單價', '數量', '金額', '匯款帳號後五碼', '訂單總金額', '備註', 'Email'];
const D = { TIME: 1, ID: 2, STATUS: 3, PERIOD: 4, CLASS: 5, SEAT: 6, NAME: 7,
  DATE: 8, VENDOR: 9, ITEM: 10, PRICE: 11, QTY: 12, AMOUNT: 13,
  LAST5: 14, TOTAL: 15, NOTE: 16, EMAIL: 17 };
const NO_ORDER = '不訂餐';   // 訂餐明細中「不訂餐」那天的餐點欄文字（數量、金額為 0）
// 確認信附上的訂餐首頁網址：以「設定」的「訂餐首頁」為準，沒填時才用這個預設值
const ORDER_PAGE_URL = 'https://script.google.com/macros/s/AKfycbxP5E8ihvpzOusteAkHPm99lb-p7KLXRDR0jfT1BHl_mQ955IgK3hfi90jDEmWPFAtL6A/exec';

const VALID = '有效';
const REPLACED = '已被取代';
const WEEKDAYS = ['日', '一', '二', '三', '四', '五', '六'];
const MAX_QTY = 10;          // 每天最多可訂份數
const CLASS_MIN = 901;       // 班級範圍（家長自填，限 901～915）
const CLASS_MAX = 915;

// ⚠️ 暫停 Email 白名單檢查（改回 true 即可恢復）
const CHECK_WHITELIST = false;

/* ================= 網頁 ================= */

// ?page=query 開訂餐查詢頁（Query.html，帶入訂餐首頁網址），其他一律開訂餐頁（Index.html）
function doGet(e) {
  const query = e && e.parameter && e.parameter.page === 'query';
  let page;
  if (query) {
    const t = HtmlService.createTemplateFromFile('Query');
    t.homeUrl = homeUrl_(readConfig_(SpreadsheetApp.getActiveSpreadsheet()));
    page = t.evaluate();
  } else {
    page = HtmlService.createHtmlOutputFromFile('Index');
  }
  return page
    .setTitle(query ? '訂餐查詢' : '合班晚餐訂購系統')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('匯出')
    // .addItem('重建月統計表', 'buildSummary')   // 暫時隱藏；要恢復時取消此行註解
    .addItem('學生晚自習訂餐表', 'buildStudentOrders')
    .addItem('單日學生訂餐表', 'buildDayOrders')
    .addItem('便當訂購統計表', 'buildBentoStat')
    .addToUi();
}

/* ================= 共用工具 ================= */

function getSheetOrThrow_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error(`找不到工作表「${name}」，請確認分頁名稱`);
  return sh;
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// 取得訂餐明細；舊表只有 13 欄標題時，補上新增欄位的標題
function ensureDetailSheet_(ss) {
  const sh = ensureSheet_(ss, SHEET.DETAILS, DETAIL_HEADERS);
  if (sh.getMaxColumns() < DETAIL_HEADERS.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), DETAIL_HEADERS.length - sh.getMaxColumns());
  }
  const cur = sh.getRange(1, 1, 1, DETAIL_HEADERS.length).getDisplayValues()[0];
  const RENAMED = { '訂單編號': '編號' };          // 舊標題 → 新標題（只改標題文字，欄位位置不變）
  const renamed = cur.some(v => v in RENAMED);
  if (renamed) cur.forEach((v, i) => { if (v in RENAMED) cur[i] = RENAMED[v]; });
  const missing = cur.some(v => v === '');
  if (missing || renamed) {
    sh.getRange(1, 1, 1, DETAIL_HEADERS.length)
      .setValues([DETAIL_HEADERS.map((h, i) => cur[i] || h)]).setFontWeight('bold');
  }
  return sh;
}

function tz_(ss) { return ss.getSpreadsheetTimeZone() || 'Asia/Taipei'; }

// yyyy-MM-dd 字串的日期運算一律用 UTC，避免時區造成日期位移
function ymdParts_(ymd) { return ymd.split('-').map(Number); }
function dow_(ymd) { const p = ymdParts_(ymd); return new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay(); }
function addDays_(ymd, n) {
  const p = ymdParts_(ymd);
  const d = new Date(Date.UTC(p[0], p[1] - 1, p[2] + n));
  return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
}
// yyyy-MM-dd → MM/dd，月、日一律補 0（例 01/05、12/02）；網頁、確認信、查詢、匯出表的日期都用這個格式
function toMD_(ymd) { return ymd.slice(5).replace('-', '/'); }
function ymdOf_(date, tz) { return Utilities.formatDate(date, tz, 'yyyy-MM-dd'); }
function dateOf_(ymd, tz) { return Utilities.parseDate(ymd, tz, 'yyyy-MM-dd'); }

// 防止公式注入：= + - @ 開頭的文字前面加單引號
function safeText_(v) {
  v = String(v == null ? '' : v).trim();
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
function normClass_(v) { return String(v == null ? '' : v).replace(/班/g, '').trim(); }
function normSeat_(v) {
  const n = parseInt(String(v == null ? '' : v).replace(/[^0-9]/g, ''), 10);
  return isNaN(n) ? '' : String(n);
}
function studentKey_(cls, seat) { return normClass_(cls) + '|' + normSeat_(seat); }
function colLetter_(c) {
  let s = '';
  while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = (c - m - 1) / 26; }
  return s;
}
function a1_(sheetName, r, c) { return `'${sheetName}'!${colLetter_(c)}${r}`; }

function readConfig_(ss) {
  const rng = getSheetOrThrow_(ss, SHEET.CONFIG).getDataRange();
  const values = rng.getValues(), display = rng.getDisplayValues();
  const raw = {}, text = {};
  values.forEach((row, i) => {
    const k = String(row[0] || '').trim();
    if (!k) return;
    raw[k] = row[1];
    text[k] = display[i][1];      // 回傳前端一律用文字（google.script.run 不能傳 Date）
  });
  return { raw: raw, text: text };
}

// 「設定」的副本通知：可填多個 email，用逗號（全形、半形）、分號、頓號或空白分隔
// 回傳格式正確、去重後的 email 陣列；格式錯誤的會略過並記錄
const CC_KEY = '副本通知';
function ccList_(ss, exclude) {
  const raw = String(readConfig_(ss).raw[CC_KEY] || '');
  const seen = {};
  if (exclude) seen[String(exclude).trim().toLowerCase()] = true;   // 不重複寄給收件人本人
  const list = [];
  raw.split(/[,，;；、\s]+/).forEach(s => {
    const e = s.trim().toLowerCase();
    if (!e || seen[e]) return;
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) { console.warn('副本通知 email 格式錯誤，已略過：' + s); return; }
    seen[e] = true;
    list.push(e);
  });
  return list;
}

// 「設定」的 ADMIN：每日學生訂餐表（dailyExportAndEmail）的收件人；和副本通知一樣不回傳前端、不提供變數替換
const ADMIN_KEY = 'ADMIN';

// 「設定」裡的本期起訖日與截止時間（變數名稱，可在其他設定文字中用 {$名稱} 引用）
// 截止時間只用於顯示（{$ORDER_DEADLINE}），網頁和送出都不會因為過了截止時間而停止收件
const SDATE_KEY = 'MEAL_SDATE';
const EDATE_KEY = 'MEAL_EDATE';
const DEADLINE_KEY = 'ORDER_DEADLINE';
const OLD_DEADLINE_KEY = '截止時間';     // 舊名，也照截止時間的格式顯示
const HOME_KEY = '訂餐首頁';             // 確認信附的網址；沒填時用 ORDER_PAGE_URL

function homeUrl_(cfg) { return String(cfg.raw[HOME_KEY] || '').trim() || ORDER_PAGE_URL; }
// 訂餐查詢頁網址：訂餐首頁去掉原本的 ?、# 參數後加上 ?page=query
function queryUrl_(cfg) { return homeUrl_(cfg).split(/[?#]/)[0] + '?page=query'; }

// 設定值 → { ymd, hm }：日期儲存格或 yyyy-MM-dd、yyyy/M/d（可帶 H:mm）文字；不是日期回傳 null
function dateParts_(v, tz) {
  if (v instanceof Date) return { ymd: ymdOf_(v, tz), hm: Utilities.formatDate(v, tz, 'HH:mm') };
  const m = String(v == null ? '' : v).trim().match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?$/);
  if (!m) return null;
  const ymd = m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  return { ymd: ymd, hm: m[4] ? ('0' + m[4]).slice(-2) + ':' + m[5] : '00:00' };
}

// 本期起訖日（yyyy-MM-dd）：MEAL_SDATE～MEAL_EDATE，沒填或格式錯誤的一端不限制
function mealRange_(cfg, tz) {
  const end = k => {
    const v = cfg.raw[k];
    if (v === '' || v == null) return '';
    const p = dateParts_(v, tz);
    if (!p) console.warn(`設定 ${k} 不是日期，已忽略：${v}`);
    return p ? p.ymd : '';
  };
  return { from: end(SDATE_KEY), to: end(EDATE_KEY) };
}

// 設定文字中的 {$名稱} 換成「設定」裡該名稱的值（例：{$MEAL_SDATE} → 12/21）
// 日期顯示成 mm/dd（個位數補 0，例 01/15）；截止時間或帶時間的日期顯示成 2026-12-19(六) 19:00；其他照儲存格顯示的文字
// 找不到的名稱維持原樣；副本通知的 email 不提供替換，避免外流
function configVars_(cfg, tz) {
  const vars = {};
  Object.keys(cfg.raw).forEach(k => {
    if (k === CC_KEY || k === ADMIN_KEY) return;
    const p = dateParts_(cfg.raw[k], tz);
    if (!p) { vars[k] = cfg.text[k]; return; }
    vars[k] = (k === DEADLINE_KEY || k === OLD_DEADLINE_KEY || p.hm !== '00:00')
      ? `${p.ymd}(${WEEKDAYS[dow_(p.ymd)]}) ${p.hm}`
      : toMD_(p.ymd);                                 // MM/dd（例 01/15）
  });
  return vars;
}
function fillVars_(text, vars) {
  return String(text == null ? '' : text).replace(/\{\$\s*([^{}]+?)\s*\}/g,
    (all, k) => Object.prototype.hasOwnProperty.call(vars, k) ? vars[k] : all);
}

// 讀餐點一覽表：A 日期、B 廠商、C 餐點名稱、D 價格（第 1 列為標題）
// 只取「設定」MEAL_SDATE～MEAL_EDATE 之間的日期（沒填就不限制）；cfg 可省略
function readMenu_(ss, cfg) {
  const tz = tz_(ss);
  const range = mealRange_(cfg || readConfig_(ss), tz);
  const rng = getSheetOrThrow_(ss, SHEET.MENU).getDataRange();
  const values = rng.getValues(), display = rng.getDisplayValues();
  const rows = [];
  for (let r = 1; r < values.length; r++) {
    let ymd = '';
    if (values[r][0] instanceof Date) {
      ymd = ymdOf_(values[r][0], tz);
    } else {
      const m = String(display[r][0] || '').trim().match(/^(?:(\d{4})[\/-])?(\d{1,2})\s*[\/月-]\s*(\d{1,2})/);
      if (!m) continue;
      const mon = Number(m[2]), day = Number(m[3]);
      const y = m[1] ? Number(m[1]) : guessYear_(mon, tz);
      ymd = y + '-' + ('0' + mon).slice(-2) + '-' + ('0' + day).slice(-2);
    }
    if ((range.from && ymd < range.from) || (range.to && ymd > range.to)) continue;   // 不在本期起訖日內
    // C/D 欄為第一種餐，E/F、G/H… 每兩欄為下一種餐（品項, 價格），同一天可有多種餐點
    // 第一種餐價格為 0 代表放假／無供餐；第二種起需有品項且價格 > 0 才算
    const vendor = String(values[r][1] || '').trim();
    const toPrice = v => Number(String(v || '').replace(/[^0-9.]/g, '')) || 0;
    for (let ci = 2; ci === 2 || ci < values[r].length; ci += 2) {
      const item = String(values[r][ci] || '').trim();
      const price = toPrice(values[r][ci + 1]);
      if (ci > 2 && (!item || price <= 0)) continue;
      rows.push({ ymd: ymd, vendor: vendor, item: item, price: price });
    }
  }
  rows.sort((a, b) => a.ymd < b.ymd ? -1 : a.ymd > b.ymd ? 1 : 0);
  return rows;
}

// 沒寫年份的月份：與今天相差超過半年就算到前一年／下一年（處理跨年菜單）
function guessYear_(mon, tz) {
  const now = new Date();
  let y = Number(Utilities.formatDate(now, tz, 'yyyy'));
  const diff = mon - Number(Utilities.formatDate(now, tz, 'M'));
  if (diff < -6) y += 1;
  if (diff > 6) y -= 1;
  return y;
}

// 期別：菜單有餐費的第一天～最後一天，格式 1130-1218（月日各兩位，與匯出分頁名稱相同）
// 傳入 yyyy-MM-dd 陣列；沒有日期回傳空字串
function periodOf_(ymds) {
  const days = ymds.slice().sort();
  if (!days.length) return '';
  const mmdd = ymd => ymd.slice(5).replace('-', '');
  return mmdd(days[0]) + '-' + mmdd(days[days.length - 1]);
}

// 標題中的日期區間（如 11/30-12/10）改成餐點一覽表「有餐費」的第一天～最後一天（標題維持 11/30-12/18 格式）
// 標題裡沒有日期區間時維持原樣
function titleWithMenuRange_(title, rows) {
  title = String(title || '').trim();
  const days = rows.filter(m => m.price > 0).map(m => m.ymd).sort();
  if (!days.length) return title;
  const range = toMD_(days[0]) + '-' + toMD_(days[days.length - 1]);
  const re = /\d{1,2}\s*\/\s*\d{1,2}\s*[-~～－–—至到]\s*\d{1,2}\s*\/\s*\d{1,2}/;
  return re.test(title) ? title.replace(re, range) : title;
}

// 依日期分組（訂餐紀錄一天一欄）：[{ date, vendor, idx: [menu 索引] }]
function recordDays_(menu) {
  const days = [], at = {};
  menu.forEach((m, i) => {
    if (!(m.date in at)) { at[m.date] = days.length; days.push({ date: m.date, vendors: [], idx: [] }); }
    const d = days[at[m.date]];
    if (m.vendor && d.vendors.indexOf(m.vendor) < 0) d.vendors.push(m.vendor);
    d.idx.push(i);
  });
  return days.map(d => ({ date: d.date, vendor: d.vendors.join(' / '), idx: d.idx }));
}
// 欄名：第一行日期、第二行店家，例如「12/02(三)\n欽豪燒臘」（同一天兩種餐也只有一欄）
function recordHeader_(menu) {
  return REC_HEAD_LEFT.concat(recordDays_(menu).map(d => d.vendor ? d.date + '\n' + d.vendor : d.date), REC_HEAD_RIGHT);
}

// 餐點一覽表 → 可訂購清單（只含有餐費的品項）：[{ key: 'ymd|item', date: '11/30(一)', vendor, item, price }]
function orderMenu_(rows) {
  return rows.filter(m => m.price > 0).map(m => ({
    key: m.ymd + '|' + m.item,
    date: `${toMD_(m.ymd)}(${WEEKDAYS[dow_(m.ymd)]})`,
    vendor: m.vendor, item: m.item, price: m.price
  }));
}

// 菜單起訖日標記：有餐費的第一天～最後一天，例如 1130-1211；沒有餐點時回傳空字串
function menuRangeTag_(rows) {
  const list = rows.filter(m => m.price > 0).map(m => m.ymd).sort();
  if (!list.length) return '';
  const mmdd = ymd => ymd.slice(5).replace('-', '');
  return mmdd(list[0]) + '-' + mmdd(list[list.length - 1]);
}

/* ================= 頁面初始資料 ================= */

// 「設定」的暫停使用：填 Y（大小寫、全形都可以）就暫停整個網頁
const PAUSE_KEY = '暫停使用';
function isPaused_(cfg) {
  const v = String(cfg.raw[PAUSE_KEY] == null ? '' : cfg.raw[PAUSE_KEY])
    .replace(/[Ａ-Ｚａ-ｚ]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0)).trim().toUpperCase();
  return v === 'Y';
}

function getInitData() {
  const userEmail = (Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = tz_(ss);

  // 0. 暫停使用：不回傳任何訂餐資料，首頁只顯示「目前暫停使用」
  const cfg = readConfig_(ss);
  if (isPaused_(cfg)) return { paused: true, queryUrl: queryUrl_(cfg) };   // 暫停時仍提供查詢頁連結

  // 1. 白名單：Email | 班級 | 座號 | 姓名
  const wData = getSheetOrThrow_(ss, SHEET.WHITELIST).getDataRange().getValues();
  let userProfile = null;
  for (let i = 1; i < wData.length; i++) {
    if (userEmail !== '' && String(wData[i][0]).trim().toLowerCase() === userEmail) {
      userProfile = {
        email: userEmail,
        className: normClass_(wData[i][1]),
        seatNo: normSeat_(wData[i][2]),
        studentName: String(wData[i][3] || '')
      };
      break;
    }
  }
  if (!userProfile) {
    if (CHECK_WHITELIST) return { authorized: false, email: userEmail };
    userProfile = { email: userEmail, className: '', seatNo: '', studentName: '' };
  }

  // 2. 設定（已在步驟 0 讀取）
  delete cfg.text[CC_KEY];                          // 副本通知、ADMIN 的 email 不回傳前端，避免外流
  delete cfg.text[ADMIN_KEY];
  // 設定文字中的 {$名稱} 換成對應的設定值（標題、說明文字、匯款資訊…）
  const titleHasVars = /\{\$/.test(cfg.text['標題'] || '');
  const vars = configVars_(cfg, tz);
  Object.keys(cfg.text).forEach(k => { cfg.text[k] = fillVars_(cfg.text[k], vars); });

  // 3. 餐點一覽表（只含本期起訖日內）→ 週曆 + 可訂購清單
  const rows = readMenu_(ss, cfg);
  // 舊寫法：標題直接寫日期區間（如 11/30-12/10）時，自動換成菜單起訖日；有用 {$...} 變數就不動
  if (!titleHasVars) cfg.text['標題'] = titleWithMenuRange_(cfg.text['標題'], rows);
  const byYmd = {}, mondays = {}, menu = orderMenu_(rows);
  rows.forEach(m => {
    const wd = dow_(m.ymd);
    (byYmd[m.ymd] = byYmd[m.ymd] || []).push(m);
    if (wd >= 1 && wd <= 5) mondays[addDays_(m.ymd, 1 - wd)] = true;
  });

  const calendarWeeks = Object.keys(mondays).sort().map(mon => ({
    days: [0, 1, 2, 3, 4].map(i => {
      const ymd = addDays_(mon, i);
      const list = byYmd[ymd] || [];
      const paid = list.filter(x => x.price > 0);
      // 同一天可能有多種餐點：meals 逐一列出（品項＋餐費），店家去重
      const meals = paid.map(x => ({ item: x.item, price: x.price }));
      const vendors = [];
      paid.forEach(x => { if (x.vendor && vendors.indexOf(x.vendor) < 0) vendors.push(x.vendor); });
      const vendor = paid.length ? vendors.join(' / ') : (list.length ? (list[0].vendor || list[0].item) : '');
      return { weekDay: '星期' + WEEKDAYS[dow_(ymd)], date: toMD_(ymd), vendor: vendor, meals: meals,
        item: meals.map(m => m.item).join(' / '), price: paid.length ? paid[0].price : 0 };
    })
  }));

  return {
    authorized: true,
    user: userProfile,
    config: cfg.text,
    classMin: CLASS_MIN,
    classMax: CLASS_MAX,
    maxQty: MAX_QTY,
    calendarWeeks: calendarWeeks,
    menu: menu,
    queryUrl: queryUrl_(cfg)
  };
}

/* ================= 送出訂單 ================= */

function submitOrder(form) {
  form = form || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = tz_(ss);
  const init = getInitData();                       // 後端重新取得白名單、設定、菜單
  if (init.paused) throw new Error('目前暫停使用');
  if (!init.authorized) throw new Error('此帳號未登記在白名單中');
  // 不檢查截止時間：ORDER_DEADLINE 只用於顯示，過了截止時間仍可填寫送出

  // ---- 欄位驗證（不信任前端） ----
  const email = (init.user.email || String(form.email || '')).trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Email 格式不正確');
  const cls = String(form.className == null ? '' : form.className).trim();
  if (!/^\d{3}$/.test(cls) || Number(cls) < CLASS_MIN || Number(cls) > CLASS_MAX) {
    throw new Error(`班級需為 ${CLASS_MIN}～${CLASS_MAX}`);
  }
  const seatRaw = String(form.seatNo == null ? '' : form.seatNo).trim();
  if (!/^[1-9]\d{0,2}$/.test(seatRaw)) throw new Error('座號需為正整數');
  const seat = normSeat_(seatRaw);
  const name = String(form.studentName || '').trim();
  if (name.length > 20) throw new Error('學生姓名最多 20 字');   // 姓名可不填
  const last5 = String(form.lastFive || '').trim();
  if (!/^\d{5}$/.test(last5)) throw new Error('匯款帳號後五碼需為 5 位數字');
  const note = String(form.note || '').trim().slice(0, 200);

  // ---- 依後端菜單重算數量與金額 ----
  const qtyByKey = {};
  (form.items || []).forEach(it => { qtyByKey[String(it.key)] = Number(it.qty); });
  if (Object.keys(qtyByKey).length !== init.menu.length) throw new Error('菜單已更新，請重新整理頁面後再填寫');

  const lines = [], picked = [];
  let boxes = 0, total = 0;
  const qOf = {};
  init.menu.forEach(m => {
    if (!(m.key in qtyByKey)) throw new Error('菜單已更新，請重新整理頁面後再填寫');
    const q = qtyByKey[m.key];
    if (!Number.isInteger(q) || q < 0 || q > MAX_QTY) throw new Error(`訂購份數需為 0～${MAX_QTY} 的整數`);
    qOf[m.key] = q;
    if (q > 0) { boxes += q; total += m.price * q; picked.push({ m: m, q: q }); }
  });
  // 確認信：一個餐點一行，格式「11/30,(一),雞霸王,雙蛋嫩雞飯(蛋全熟),1份,$130」（金額 = 單價 × 份數）
  // 不訂餐的日子：「12/09,(三),欽豪燒臘,不訂餐」
  recordDays_(init.menu).forEach(d => {
    const ms = d.idx.map(i => init.menu[i]);
    const ymd = ms[0].key.split('|')[0];
    const day = toMD_(ymd) + ',(' + WEEKDAYS[dow_(ymd)] + ')';
    const parts = ms.filter(m => qOf[m.key] > 0);
    if (parts.length) {
      parts.forEach(m => lines.push([day, m.vendor, m.item, qOf[m.key] + '份', '$' + (m.price * qOf[m.key])].join(',')));
    } else {
      lines.push([day, d.vendor, NO_ORDER].join(','));
    }
  });

  // 期別只記起訖日期（例：11/30-12/18）；確認信主旨仍用網頁標題
  const period = periodOf_(init.menu.map(m => m.key.split('|')[0])) || '未命名期別';
  const title = String(init.config['標題'] || '合班晚餐訂購表').trim();
  const now = new Date();
  const orderId = Utilities.formatDate(now, tz, 'yyMMddHHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
  const formattedTime = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');

  // ---- 寫入（加鎖避免同時送出互相覆蓋） ----
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('系統忙碌中，請稍後再送出一次');
  try {
    // 表單送出只寫「訂餐明細」；一人一列的訂餐表改由選單「學生晚自習訂餐表」（buildStudentOrders_）從明細產生
    const key = studentKey_(cls, seat);

    // 訂餐明細：重複訂餐時保留舊資料，只把同一位同學（Email＋班級＋座號）在本期菜單日期內的
    // 「有效」舊明細改成「已被取代」，再寫入本次資料（以最後一次送出為準）
    // 同一個班級＋座號本期已有「其他 Email」的有效明細時拒絕送出（避免打錯座號蓋掉或重複訂到別人的餐）；
    // 沒有 Email 的舊明細視為同一人，照舊覆蓋
    const dSh = ensureDetailSheet_(ss);
    const menuDays = {};
    init.menu.forEach(m => { menuDays[m.key.split('|')[0]] = true; });
    if (dSh.getLastRow() > 1) {
      const n = dSh.getLastRow() - 1;
      const v = dSh.getRange(2, 1, n, D.EMAIL).getValues();
      let changed = false;
      const status = v.map(r => {
        const inMenu = r[D.DATE - 1] instanceof Date && menuDays[ymdOf_(r[D.DATE - 1], tz)];
        if (r[D.STATUS - 1] === VALID && inMenu && studentKey_(r[D.CLASS - 1], r[D.SEAT - 1]) === key) {
          const rowEmail = String(r[D.EMAIL - 1] || '').trim().toLowerCase();
          if (rowEmail && rowEmail !== email) {
            throw new Error(`${cls}班 ${seat}號本期已由其他 Email 登記訂餐。\n` +
              '請確認班級、座號是否正確；若要修改訂單，請改用當初送出的 Email，或聯絡訂餐組。');
          }
          changed = true; return [REPLACED];
        }
        return [r[D.STATUS - 1]];
      });
      if (changed) dSh.getRange(2, D.STATUS, n, 1).setValues(status);
    }
    // 每天至少一列：有訂的餐點各一列；不訂餐的日子寫一列「不訂餐」（數量、金額為 0）
    // 後五碼／訂單總金額／備註／Email 每列都帶，供之後產生訂餐紀錄使用
    const newRows = [];
    const tail = ["'" + last5, total, safeText_(note), safeText_(email)];
    recordDays_(init.menu).forEach(d => {
      const ms = d.idx.map(i => init.menu[i]);
      const day = dateOf_(ms[0].key.split('|')[0], tz);
      // 期別前加單引號，避免 11/30-12/18 被試算表當成日期或算式
      const head = [now, orderId, VALID, "'" + period, cls, Number(seat), safeText_(name), day];
      const parts = ms.filter(m => qOf[m.key] > 0);
      if (parts.length) {
        parts.forEach(m => newRows.push(head.concat(
          [safeText_(m.vendor), safeText_(m.item), m.price, qOf[m.key], m.price * qOf[m.key]], tail)));
      } else {
        newRows.push(head.concat([safeText_(d.vendor), NO_ORDER, 0, 0, 0], tail));
      }
    });
    if (newRows.length) {
      const dRow = dSh.getLastRow() + 1;
      dSh.getRange(dRow, 1, newRows.length, DETAIL_HEADERS.length).setValues(newRows);
      dSh.getRange(dRow, D.TIME, newRows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
      dSh.getRange(dRow, D.DATE, newRows.length, 1).setNumberFormat('yyyy-mm-dd');
    }
    // try { fillCombinedClass_(ss, tz); } catch (e) { console.error('更新便當訂購統計表失敗：' + e); }  // 已改用 buildBentoStat_ 整張重建
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  // ---- 寄確認信（失敗不影響已存入的訂單） ----
  let mailed = false;
  try {
    const quota = MailApp.getRemainingDailyQuota();   // 每位收件人（含副本）各算一次
    if (quota > 0) {
      const subject = `【訂餐確認】${title} - ${cls}班 ${name}`;
      const body = `家長您好，已收到您的晚餐訂購登記（送出時間：${formattedTime}，編號：${orderId}），明細如下：\n\n` +
        `學生資料：${cls}班 ${seat}號 ${name}\n\n` +
        `訂購明細：\n${lines.join('\n')}\n\n` +
        `本期應匯款總金額：$${total}\n` +
        `匯款帳號後五碼：${last5}\n` +
        `備註說明：${note || '無'}\n\n` +
        `※ 若需修改內容，請於截止前重新提交表單，訂餐組將以最後一次送出紀錄為準。\n\n` +
        `訂餐首頁：${String(init.config[HOME_KEY] || '').trim() || ORDER_PAGE_URL}`;
      // 副本（CC）寄給「設定」的副本通知；配額不夠寄副本時，至少先寄給家長
      let cc = [];
      try { cc = ccList_(ss, email); } catch (e) { console.error('讀取副本通知失敗：' + e); }
      if (cc.length && quota < 1 + cc.length) {
        console.warn('寄信配額不足，本次不寄副本：' + cc.join(','));
        cc = [];
      }
      if (cc.length) MailApp.sendEmail(email, subject, body, { cc: cc.join(',') });
      else MailApp.sendEmail(email, subject, body);
      mailed = true;
    }
  } catch (err) {
    console.error('寄信失敗：' + err);
  }
  return { success: true, mailed: mailed, orderId: orderId, total: total };
}

/* ================= 訂餐查詢（Query.html，網址加 ?page=query） =================
 * 依班級＋座號查「訂餐明細」中狀態「有效」的列；日期選填，沒填就查本期 MEAL_SDATE～MEAL_EDATE。
 * 不需驗證身分、任何人都能查，所以只回傳日期、店家、餐點、單價、份數、金額，
 * 不回傳姓名、Email、匯款帳號後五碼、備註、編號。只讀不寫，不加鎖，暫停使用時也能查。
 */
function queryOrders(q) {
  q = q || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = tz_(ss);

  // ---- 欄位驗證（不信任前端） ----
  const cls = String(q.className == null ? '' : q.className).trim();
  if (!/^\d{3}$/.test(cls) || Number(cls) < CLASS_MIN || Number(cls) > CLASS_MAX) {
    throw new Error(`班級需為 ${CLASS_MIN}～${CLASS_MAX}`);
  }
  const seatRaw = String(q.seatNo == null ? '' : q.seatNo).trim();
  if (!/^[1-9]\d{0,2}$/.test(seatRaw)) throw new Error('座號需為正整數');
  const seat = normSeat_(seatRaw);
  const date = String(q.date == null ? '' : q.date).trim();
  let from, to;
  if (date) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || addDays_(date, 0) !== date) throw new Error('日期格式不正確');
    from = to = date;
  } else {
    const r = mealRange_(readConfig_(ss), tz);     // 沒填的一端不限制
    from = r.from; to = r.to;
  }

  // ---- 讀訂餐明細 ----
  const key = studentKey_(cls, seat);
  const found = [];
  const dSh = ss.getSheetByName(SHEET.DETAILS);
  if (dSh && dSh.getLastRow() > 1) {
    const width = Math.min(dSh.getMaxColumns(), DETAIL_HEADERS.length);
    dSh.getRange(2, 1, dSh.getLastRow() - 1, width).getValues().forEach((r, i) => {
      if (r[D.STATUS - 1] !== VALID) return;
      if (studentKey_(r[D.CLASS - 1], r[D.SEAT - 1]) !== key) return;
      const dt = r[D.DATE - 1];
      if (!(dt instanceof Date)) return;
      const ymd = ymdOf_(dt, tz);
      if ((from && ymd < from) || (to && ymd > to)) return;
      const item = String(r[D.ITEM - 1] || '').trim();
      const qty = Number(r[D.QTY - 1]) || 0;
      const price = Number(r[D.PRICE - 1]) || 0;
      const ordered = item && item !== NO_ORDER && qty > 0;
      found.push({ ymd: ymd, i: i,
        vendor: String(r[D.VENDOR - 1] || '').trim(),
        item: ordered ? item : NO_ORDER,
        price: ordered ? price : 0,
        qty: ordered ? qty : 0,
        amount: ordered ? (Number(r[D.AMOUNT - 1]) || price * qty) : 0 });
    });
  }
  // 依日期排序，同一天照明細原本的順序；回傳前端只用文字和數字（不能有 Date）
  found.sort((a, b) => a.ymd < b.ymd ? -1 : a.ymd > b.ymd ? 1 : a.i - b.i);
  const rows = found.map(f => ({ date: `${toMD_(f.ymd)}(${WEEKDAYS[dow_(f.ymd)]})`,
    vendor: f.vendor, item: f.item, price: f.price, qty: f.qty, amount: f.amount }));

  const range = date ? toMD_(date)
    : (from || to) ? `${from ? toMD_(from) : ''}～${to ? toMD_(to) : ''}` : '全部日期';
  return {
    title: `${cls}班 ${seat}號，${range}`,
    rows: rows,
    boxes: rows.reduce((n, r) => n + r.qty, 0),
    total: rows.reduce((n, r) => n + r.amount, 0)
  };
}

/* ================= 學生晚自習訂餐表（由訂餐明細產生） =================
 * 分頁名稱：MMDD-MMDD晚自習訂餐（菜單有餐費的第一天～最後一天）。已存在就清空重建。
 * 一位同學一列：班級 | 座號 | 姓名 | 各日期欄（餐點($售價) x 份數 / 不訂餐）| 後五碼 | 匯款金額 | 備註 | Email
 * 資料來源：訂餐明細中狀態「有效」且日期在目前菜單內的列。
 */
const STUDENT_SHEET_SUFFIX = '晚自習訂餐';

function buildStudentOrders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const res = buildStudentOrders_(ss, tz_(ss));
  ss.toast('已產生「' + res.name + '」，共 ' + res.count + ' 位同學', '學生晚自習訂餐表', 5);
}

function buildStudentOrders_(ss, tz) {
  const rows = readMenu_(ss);
  const menu = orderMenu_(rows);
  if (!menu.length) throw new Error('餐點一覽表沒有可訂購的餐點');
  const days = recordDays_(menu);
  const dayIndex = {};                               // ymd -> 第幾個日期欄
  days.forEach((d, i) => { dayIndex[menu[d.idx[0]].key.split('|')[0]] = i; });

  // 1) 讀訂餐明細，依同學（班級＋座號）彙整
  const students = {};
  const dSh = ss.getSheetByName(SHEET.DETAILS);
  if (dSh && dSh.getLastRow() > 1) {
    const width = Math.min(dSh.getMaxColumns(), DETAIL_HEADERS.length);
    dSh.getRange(2, 1, dSh.getLastRow() - 1, width).getValues().forEach(r => {
      if (r[D.STATUS - 1] !== VALID) return;
      const dt = r[D.DATE - 1];
      if (!(dt instanceof Date)) return;
      const di = dayIndex[ymdOf_(dt, tz)];
      if (di === undefined) return;                  // 不在本期菜單日期內
      const cls = normClass_(r[D.CLASS - 1]), seat = normSeat_(r[D.SEAT - 1]);
      if (!cls || !seat) return;
      const k = cls + '|' + seat;
      const s = students[k] || (students[k] = { cls: cls, seat: seat, name: '', cells: days.map(() => []),
        amount: 0, last5: '', note: '', email: '', time: null });
      // 姓名、後五碼、備註、Email 取最晚送出的那筆
      const t = r[D.TIME - 1];
      if (!s.time || (t instanceof Date && t >= s.time)) {
        if (t instanceof Date) s.time = t;
        s.name = String(r[D.NAME - 1] || '').trim();
        s.last5 = String(r[D.LAST5 - 1] == null ? '' : r[D.LAST5 - 1]).trim();
        s.note = String(r[D.NOTE - 1] == null ? '' : r[D.NOTE - 1]).trim();
        s.email = String(r[D.EMAIL - 1] == null ? '' : r[D.EMAIL - 1]).trim();
      }
      const item = String(r[D.ITEM - 1] || '').trim();
      const q = Number(r[D.QTY - 1]) || 0;
      if (item && item !== NO_ORDER && q > 0) {
        s.cells[di].push(`${item}($${Number(r[D.PRICE - 1]) || 0}) x ${q}`);   // 餐點($售價) x 份數
        s.amount += Number(r[D.AMOUNT - 1]) || 0;
      }
    });
  }

  // 2) 組成表格（依班級、座號排序）
  const list = Object.keys(students).map(k => students[k]).sort((a, b) =>
    a.cls < b.cls ? -1 : a.cls > b.cls ? 1 : Number(a.seat) - Number(b.seat));
  const header = recordHeader_(menu);
  const values = list.map(s => {
    let last5 = s.last5;
    if (/^\d{1,4}$/.test(last5)) last5 = ('00000' + last5).slice(-5);   // 數字被吃掉的開頭 0 補回
    return [s.cls, Number(s.seat), safeText_(s.name)].concat(
      s.cells.map(c => c.length ? safeText_(c.join('\n')) : NO_ORDER),   // 一列一項餐點
      [last5 ? "'" + last5 : '', s.amount, safeText_(s.note), safeText_(s.email)]);
  });

  // 3) 分頁：已存在就清空重建，沒有就新增
  const tag = menuRangeTag_(rows);
  const name = tag + STUDENT_SHEET_SUFFIX;
  const sh = writeStudentSheet_(ss, name, header, values);
  if (values.length) sh.getRange(2, 4, values.length, days.length).setWrap(true);   // 日期欄多項餐點時自動換行
  for (let i = 0; i < days.length; i++) sh.setColumnWidth(4 + i, 150);
  sh.setColumnWidth(4 + days.length + 2, 320);       // 備註欄
  sh.activate();
  return { name: name, count: values.length };
}

// 學生名單類分頁的共用寫法：已存在就清空重建，沒有就新增；
// 寫入標題（紫底白字）和資料，凍結第 1 列與班級、座號、姓名三欄
function writeStudentSheet_(ss, name, header, values) {
  let sh = ss.getSheetByName(name);
  if (sh) {
    sh.setFrozenRows(0);
    sh.setFrozenColumns(0);
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    sh.clear();
  } else {
    sh = ss.insertSheet(name);
  }
  if (sh.getMaxColumns() < header.length) sh.insertColumnsAfter(sh.getMaxColumns(), header.length - sh.getMaxColumns());
  if (sh.getMaxRows() < values.length + 1) sh.insertRowsAfter(sh.getMaxRows(), values.length + 1 - sh.getMaxRows());

  sh.getRange(1, 1, 1, header.length).setValues([header])
    .setBackground('#5b3f86').setFontColor('#ffffff').setFontWeight('bold')
    .setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('center');
  if (values.length) {
    sh.getRange(2, 1, values.length, header.length).setValues(values).setVerticalAlignment('middle');
  }
  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);
  sh.setColumnWidth(1, 70); sh.setColumnWidth(2, 90); sh.setColumnWidth(3, 90);
  return sh;
}

/* ================= 單日學生訂餐表（由訂餐明細產生） =================
 * 選單「匯出 → 單日學生訂餐表」：輸入日期，產生分頁 MMDD學生訂餐表（例：1201學生訂餐表）。已存在就清空重建。
 * 標題：班級 | 座號 | 姓名 | 米力 | 12/01(二) | 備註
 * 名單：餐點內容（餐點 x 份數，同一位同學多項時在同一格內換行；沒訂填「不訂餐」）放在 D 欄，E 欄是份數（不同餐點相加，不訂餐為 0）；備註留白
 * 列出當天有「有效」明細的同學（含選「不訂餐」的），依班級、座號排序。
 * 名單下方空一列放統計：D 欄「餐點 ($價格)」、E 欄份數、F 欄金額小計，最後一列「總計」。
 */
const DAY_SHEET_SUFFIX = '學生訂餐表';

function buildDayOrders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const tz = tz_(ss);
  const resp = ui.prompt('單日學生訂餐表', '請輸入日期，格式 mmdd（例如 1201）或 yyyymmdd（例如 20261201）；空白＝今天', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const input = resp.getResponseText().trim();
  const rows = readMenu_(ss);
  const ymd = input ? parseInputDate_(input, rows, tz) : ymdOf_(new Date(), tz);
  if (!ymd) {
    ui.alert('看不懂日期「' + input + '」，請輸入 mmdd（例如 1201）或 yyyymmdd（例如 20261201）');
    return;
  }
  const res = buildDayOrders_(ss, tz, ymd, rows);
  ss.toast('已產生「' + res.name + '」，共 ' + res.count + ' 位同學', '單日學生訂餐表', 5);
}

// 使用者輸入的日期 → yyyy-MM-dd；只接受 yyyymmdd（20261201）或 mmdd（1201），全形數字也可以
// 沒寫年份時：餐點一覽表有這一天就用它的年份，否則依今天判斷跨年。格式錯誤或日期不存在回傳空字串
function parseInputDate_(text, rows, tz) {
  const s = String(text).trim().replace(/[０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0));
  const m = s.match(/^(\d{4})?(\d{2})(\d{2})$/);
  if (!m) return '';
  const mon = Number(m[2]), day = Number(m[3]);
  if (mon < 1 || mon > 12 || day < 1 || day > 31) return '';
  const md = '-' + ('0' + mon).slice(-2) + '-' + ('0' + day).slice(-2);
  let y = m[1] ? Number(m[1]) : 0;
  if (!y) {
    const hit = rows.find(r => r.ymd.slice(4) === md);
    y = hit ? Number(hit.ymd.slice(0, 4)) : guessYear_(mon, tz);
  }
  const ymd = y + md;
  return addDays_(ymd, 0) === ymd ? ymd : '';       // 擋掉 2/30 這種不存在的日期
}

function buildDayOrders_(ss, tz, ymd, rows) {
  // 店家：以餐點一覽表為準；菜單沒有這天（例如舊期別）就改用訂餐明細裡的店家
  const vendors = [];
  const addVendor = v => { v = String(v || '').trim(); if (v && vendors.indexOf(v) < 0) vendors.push(v); };
  rows.filter(m => m.ymd === ymd && m.price > 0).forEach(m => addVendor(m.vendor));
  const vendorFromMenu = vendors.length > 0;

  // 1) 讀訂餐明細，依同學（班級＋座號）彙整當天的餐點；同時依「餐點＋單價」統計份數與金額
  const students = {};
  const totals = {};                                 // 'item|price' -> { item, price, qty, amount, seq }
  let seq = 0;
  const dSh = ss.getSheetByName(SHEET.DETAILS);
  if (dSh && dSh.getLastRow() > 1) {
    const width = Math.min(dSh.getMaxColumns(), DETAIL_HEADERS.length);
    dSh.getRange(2, 1, dSh.getLastRow() - 1, width).getValues().forEach(r => {
      if (r[D.STATUS - 1] !== VALID) return;
      const dt = r[D.DATE - 1];
      if (!(dt instanceof Date) || ymdOf_(dt, tz) !== ymd) return;
      const cls = normClass_(r[D.CLASS - 1]), seat = normSeat_(r[D.SEAT - 1]);
      if (!cls || !seat) return;
      const item = String(r[D.ITEM - 1] || '').trim();
      const q = Number(r[D.QTY - 1]) || 0;
      const ordered = item && item !== NO_ORDER && q > 0;
      if (ordered && !vendorFromMenu) addVendor(r[D.VENDOR - 1]);
      const k = cls + '|' + seat;
      const s = students[k] || (students[k] = { cls: cls, seat: seat, name: '', time: null, items: [], qty: 0 });
      const t = r[D.TIME - 1];                       // 姓名取最晚送出的那筆
      if (!s.time || (t instanceof Date && t >= s.time)) {
        if (t instanceof Date) s.time = t;
        s.name = String(r[D.NAME - 1] || '').trim();
      }
      if (!ordered) return;
      s.items.push(`${item} x ${q}`);
      s.qty += q;
      const price = Number(r[D.PRICE - 1]) || 0;
      const tk = item + '|' + price;
      const tt = totals[tk] || (totals[tk] = { item: item, price: price, qty: 0, amount: 0, seq: seq++ });
      tt.qty += q;
      tt.amount += Number(r[D.AMOUNT - 1]) || price * q;
    });
  }

  // 2) 組成表格（依班級、座號排序）
  const list = Object.keys(students).map(k => students[k]).sort((a, b) =>
    a.cls < b.cls ? -1 : a.cls > b.cls ? 1 : Number(a.seat) - Number(b.seat));
  // 標題：班級 | 座號 | 姓名 | 店家（D）| 日期(星期)（E）| 備註（F）
  // 名單：D 欄餐點內容、E 欄份數（不同餐點相加，不訂餐為 0）；備註欄留白給人手寫
  const dateText = `${toMD_(ymd)}(${WEEKDAYS[dow_(ymd)]})`;
  const header = REC_HEAD_LEFT.concat([vendors.join(' / '), dateText, '備註']);
  const values = list.map(s => [s.cls, Number(s.seat), safeText_(s.name),
    s.items.length ? safeText_(s.items.join('\n')) : NO_ORDER, s.qty, '']);

  // 3) 分頁：MMDD學生訂餐表
  const name = ymd.slice(5).replace('-', '') + DAY_SHEET_SUFFIX;
  const sh = writeStudentSheet_(ss, name, header, values);
  if (values.length) {
    sh.getRange(2, 4, values.length, 1).setWrap(true);   // 餐點放 D 欄，多項時自動換行
    sh.getRangeList([`A2:A${values.length + 1}`, `C2:C${values.length + 1}`]).setHorizontalAlignment('center');   // 班級、姓名置中
  }

  // 4) 名單下方空一列放統計（D 餐點 ($價格)、E 份數、F 金額小計），最後一列「總計」
  //    餐點順序依餐點一覽表當天的順序，菜單沒有的排在後面
  const menuOrder = {};
  rows.filter(m => m.ymd === ymd).forEach((m, i) => { menuOrder[m.item + '|' + m.price] = i; });
  const rank = t => { const k = t.item + '|' + t.price; return k in menuOrder ? menuOrder[k] : 1e6 + t.seq; };
  const sumList = Object.keys(totals).map(k => totals[k]).sort((a, b) => rank(a) - rank(b));
  const sumRows = sumList.map(t => [safeText_(`${t.item} ($${t.price})`), t.qty, t.amount]);
  sumRows.push(['總計', sumList.reduce((n, t) => n + t.qty, 0), sumList.reduce((n, t) => n + t.amount, 0)]);
  const top = values.length + 3;                     // 第 1 列標題、名單、空一列
  const need = top + sumRows.length - 1;
  if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
  if (sh.getMaxColumns() < 6) sh.insertColumnsAfter(sh.getMaxColumns(), 6 - sh.getMaxColumns());
  sh.getRange(top, 4, sumRows.length, 3).setValues(sumRows).setVerticalAlignment('middle');
  sh.getRange(top, 5, sumRows.length, 2).setHorizontalAlignment('right');
  sh.getRange(top + sumRows.length - 1, 4, 1, 3).setFontWeight('bold').setBorder(true, null, null, null, null, null);
  sh.setColumnWidth(4, 200); sh.setColumnWidth(5, 100); sh.setColumnWidth(6, 160);   // D 放餐點；F 同時是備註欄

  sh.activate();
  return { name: name, count: values.length };
}

/* ================= 月統計表（重建） ================= */

function buildSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = tz_(ss);
  const dSh = ensureSheet_(ss, SHEET.DETAILS, DETAIL_HEADERS);
  const DN = SHEET.DETAILS;

  // 1. 收集每天的品項：訂餐明細（歷史）＋ 餐點一覽表（目前，含放假）
  const dayItems = {};        // ymd -> { item -> {vendor,item,price} }
  const dayNote = {};         // ymd -> 放假/無供餐文字
  const periodKeys = {};      // 期別 -> { 'ymd|item': true }
  if (dSh.getLastRow() > 1) {
    dSh.getRange(2, 1, dSh.getLastRow() - 1, DETAIL_HEADERS.length).getValues().forEach(r => {
      if (!(r[D.DATE - 1] instanceof Date)) return;
      if (String(r[D.ITEM - 1]).trim() === NO_ORDER) return;     // 不訂餐列不算品項
      const ymd = ymdOf_(r[D.DATE - 1], tz), item = String(r[D.ITEM - 1]);
      dayItems[ymd] = dayItems[ymd] || {};
      if (!dayItems[ymd][item]) dayItems[ymd][item] = { vendor: String(r[D.VENDOR - 1]), item: item, price: Number(r[D.PRICE - 1]) || 0 };
      const p = String(r[D.PERIOD - 1]);
      (periodKeys[p] = periodKeys[p] || {})[ymd + '|' + item] = true;
    });
  }
  const menuRows = readMenu_(ss);
  const curPeriod = periodOf_(menuRows.filter(m => m.price > 0).map(m => m.ymd)) || '未命名期別';
  menuRows.forEach(m => {
    if (m.price > 0) {
      dayItems[m.ymd] = dayItems[m.ymd] || {};
      dayItems[m.ymd][m.item] = { vendor: m.vendor, item: m.item, price: m.price };
      (periodKeys[curPeriod] = periodKeys[curPeriod] || {})[m.ymd + '|' + m.item] = true;
    } else {
      dayNote[m.ymd] = m.vendor || m.item || '無供餐';
    }
  });

  // 2. 依週分組（週一～週五），週的月份以「週三」所在月份為準
  const weeks = {};
  Object.keys(dayItems).concat(Object.keys(dayNote)).forEach(ymd => {
    const wd = dow_(ymd);
    if (wd >= 1 && wd <= 5) weeks[addDays_(ymd, 1 - wd)] = true;
  });
  const months = {};          // 'yyyy-MM' -> [monday...]
  Object.keys(weeks).sort().forEach(mon => {
    const ym = addDays_(mon, 2).slice(0, 7);
    (months[ym] = months[ym] || []).push(mon);
  });

  // 3. 先讀出既有統計表的「實際支出」，重建後填回
  const actuals = {};
  ss.getSheets().forEach(sh => { if (/^\d{1,2}月統計$/.test(sh.getName())) readActuals_(sh, tz, actuals); });

  const cellsOf = {};         // 'ymd|item' -> { total: A1, actual: A1 }
  const monthLayouts = [];

  Object.keys(months).sort().forEach(ym => {
    const sheetName = Number(ym.slice(5)) + '月統計';
    let sh = ss.getSheetByName(sheetName);
    if (sh) {
      sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
      sh.clear();
    } else {
      sh = ss.insertSheet(sheetName);
    }

    let row = 1, maxGroups = 0;
    const values = [];        // [r, c, value, numberFormat]
    const merges = [], bolds = [], fills = [];

    months[ym].forEach(mon => {
      // 組出本週各欄群組（同一天多個品項 → 多個群組）
      const groups = [];
      for (let i = 0; i < 5; i++) {
        const ymd = addDays_(mon, i);
        const items = Object.keys(dayItems[ymd] || {}).map(k => dayItems[ymd][k]);
        if (items.length) items.forEach(it => groups.push({ ymd: ymd, it: it }));
        else groups.push({ ymd: ymd, holiday: dayNote[ymd] || '無供餐' });
      }
      maxGroups = Math.max(maxGroups, groups.length + 1);

      const boxRefs = [], totalRefs = [], actualRefs = [];
      groups.forEach((g, gi) => {
        const c = 1 + gi * 4;                       // 標籤欄；資料在 c+1、c+2
        const L = colLetter_(c + 1), T = colLetter_(c + 2);
        ['日期', '店家', '餐點', '餐費', '班級', '合班', '實際支出', '差額'].forEach((t, k) => values.push([row + k, c, t]));
        values.push([row, c + 1, dateOf_(g.ymd, tz), 'm/d ddd']);
        [0, 1, 2, 3].forEach(k => merges.push([row + k, c + 1, 1, 2]));
        bolds.push([row, c, 8, 1]); bolds.push([row + 4, c + 1, 1, 2]);
        fills.push([row, c, 4, 3, '#fff2cc']); fills.push([row + 4, c, 1, 3, '#d9ead3']);

        if (g.holiday) {
          values.push([row + 1, c + 1, safeText_(g.holiday)]);
          fills.push([row + 1, c + 1, 1, 2, '#fce4ec']);
        } else {
          values.push([row + 1, c + 1, safeText_(g.it.vendor)]);
          values.push([row + 2, c + 1, safeText_(g.it.item)]);
          values.push([row + 3, c + 1, g.it.price]);
          values.push([row + 4, c + 1, '總盒數']);
          values.push([row + 4, c + 2, '總餐費']);
          values.push([row + 5, c + 1,
            `=SUMIFS('${DN}'!$L:$L,'${DN}'!$H:$H,${L}${row},'${DN}'!$J:$J,"="&${L}${row + 2},'${DN}'!$C:$C,"${VALID}")`]);
          values.push([row + 5, c + 2, `=${L}${row + 5}*${L}${row + 3}`]);
          const k = g.ymd + '|' + g.it.item;
          if (actuals[k] !== undefined && actuals[k] !== '') values.push([row + 6, c + 2, actuals[k]]);
          values.push([row + 7, c + 2, `=IF(${T}${row + 6}="","",${T}${row + 5}-${T}${row + 6})`]);
          fills.push([row + 6, c + 2, 1, 1, '#e8f0fe']);   // 手動填寫格
          boxRefs.push(`${L}${row + 5}`); totalRefs.push(`${T}${row + 5}`); actualRefs.push(`${T}${row + 6}`);
          cellsOf[k] = { total: a1_(sheetName, row + 5, c + 2), actual: a1_(sheetName, row + 6, c + 2) };
        }
      });

      // 週小計
      const c = 1 + groups.length * 4, L = colLetter_(c + 1), T = colLetter_(c + 2);
      values.push([row, c, '週小計']);
      values.push([row, c + 1, `${toMD_(mon)}~${toMD_(addDays_(mon, 4))}`]);
      merges.push([row, c + 1, 1, 2]);
      values.push([row + 4, c, '班級']); values.push([row + 4, c + 1, '總盒數']); values.push([row + 4, c + 2, '總餐費']);
      values.push([row + 5, c, '合班']);
      values.push([row + 5, c + 1, boxRefs.length ? `=SUM(${boxRefs.join(',')})` : 0]);
      values.push([row + 5, c + 2, totalRefs.length ? `=SUM(${totalRefs.join(',')})` : 0]);
      values.push([row + 6, c, '實際支出']);
      values.push([row + 6, c + 2, actualRefs.length ? `=SUM(${actualRefs.join(',')})` : 0]);
      values.push([row + 7, c, '差額']);
      values.push([row + 7, c + 2, `=IF(${T}${row + 6}=0,"",${T}${row + 5}-${T}${row + 6})`]);
      bolds.push([row, c, 8, 1]); bolds.push([row + 4, c + 1, 1, 2]);
      fills.push([row, c, 1, 3, '#cfe2f3']); fills.push([row + 4, c, 1, 3, '#d9ead3']);

      row += 9;
    });

    values.forEach(v => {
      const rg = sh.getRange(v[0], v[1]);
      if (typeof v[2] === 'string' && v[2].charAt(0) === '=') rg.setFormula(v[2]); else rg.setValue(v[2]);
      if (v[3]) rg.setNumberFormat(v[3]);
    });
    merges.forEach(m => sh.getRange(m[0], m[1], m[2], m[3]).merge());
    bolds.forEach(b => sh.getRange(b[0], b[1], b[2], b[3]).setFontWeight('bold'));
    fills.forEach(f => sh.getRange(f[0], f[1], f[2], f[3]).setBackground(f[4]));
    sh.getRange(1, 1, Math.max(row - 1, 1), maxGroups * 4).setHorizontalAlignment('center');

    monthLayouts.push({ sh: sh, sheetName: sheetName, col: maxGroups * 4 + 1, ym: ym });
  });

  // 4. 期別對帳：放在該期最後一天所在的月統計表右側
  const periodByMonth = {};
  Object.keys(periodKeys).forEach(p => {
    const keys = Object.keys(periodKeys[p]).sort();
    const lastYmd = keys[keys.length - 1].split('|')[0];
    const wd = dow_(lastYmd);
    const ym = addDays_(lastYmd, 3 - (wd === 0 ? 7 : wd)).slice(0, 7);   // 同週的週三所在月份
    (periodByMonth[ym] = periodByMonth[ym] || []).push({ p: p, keys: keys });
  });

  monthLayouts.forEach(ml => {
    const list = periodByMonth[ml.ym];
    if (!list) return;
    const c = ml.col, sh = ml.sh;
    sh.getRange(1, c).setValue('期別對帳').setFontWeight('bold');
    const head = ['期別', '日期範圍', '有效盒數', '應收(訂單)', '餐費(盒數×單價)', '實際支出', '結餘(應收−實際支出)'];
    sh.getRange(2, c, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#d9ead3');
    list.forEach((x, i) => {
      const r = 3 + i;
      const tRefs = x.keys.filter(k => cellsOf[k]).map(k => cellsOf[k].total);
      const aRefs = x.keys.filter(k => cellsOf[k]).map(k => cellsOf[k].actual);
      const P = colLetter_(c);
      sh.getRange(r, c).setValue(safeText_(x.p));
      sh.getRange(r, c + 1).setValue(`${toMD_(x.keys[0].split('|')[0])}~${toMD_(x.keys[x.keys.length - 1].split('|')[0])}`);
      sh.getRange(r, c + 2).setFormula(`=SUMIFS('${DN}'!$L:$L,'${DN}'!$D:$D,"="&${P}${r},'${DN}'!$C:$C,"${VALID}")`);
      sh.getRange(r, c + 3).setFormula(`=SUMIFS('${DN}'!$M:$M,'${DN}'!$D:$D,"="&${P}${r},'${DN}'!$C:$C,"${VALID}")`);
      sh.getRange(r, c + 4).setFormula(tRefs.length ? `=SUM(${tRefs.join(',')})` : '=0');
      sh.getRange(r, c + 5).setFormula(aRefs.length ? `=SUM(${aRefs.join(',')})` : '=0');
      const A = colLetter_(c + 5), R = colLetter_(c + 3);
      sh.getRange(r, c + 6).setFormula(`=IF(${A}${r}=0,"",${R}${r}-${A}${r})`);
    });
  });

  SpreadsheetApp.flush();
  try { SpreadsheetApp.getActive().toast('月統計表已重建', '匯出', 5); } catch (e) {}
}

// 從既有統計表讀回「實際支出」→ actuals['ymd|item'] = 金額
function readActuals_(sh, tz, actuals) {
  const v = sh.getDataRange().getValues();
  for (let r = 0; r + 6 < v.length; r++) {
    if (v[r][0] !== '日期' || v[r + 6][0] !== '實際支出') continue;
    for (let c = 0; c + 2 < v[r].length && v[r][c] === '日期'; c += 4) {
      if (!(v[r][c + 1] instanceof Date)) continue;
      const k = ymdOf_(v[r][c + 1], tz) + '|' + String(v[r + 2][c + 1]);
      if (v[r + 6][c + 2] !== '' && v[r + 6][c + 2] !== null) actuals[k] = v[r + 6][c + 2];
    }
  }
}


/* ================= 便當訂購統計表：填入「合班」 =================
 * 版面：每天一個區塊，「合班」列往上 8 列是日期列（日期在右一欄），
 *       往上 5 列是餐費列；合班數量寫在「合班」右一欄，金額在右二欄。
 * 資料來源：訂餐明細中狀態為「有效」的數量與金額，依日期加總。
 * 訂餐明細裡沒有出現的日期不會動到（保留原本手填的內容）。
 */
const STAT_SHEET = '便當訂購統計表';
const STAT_LABEL = '合班';
const STAT_DATE_OFFSET = 8;   // 合班列 → 日期列
const STAT_PRICE_OFFSET = 5;  // 合班列 → 餐費列

// 選單「訂餐工具 → 更新便當訂購統計表（合班）」
function fillCombinedClass() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const n = fillCombinedClass_(ss, tz_(ss));
  ss.toast('已更新 ' + n + ' 天的合班數量與金額', STAT_SHEET, 5);
}

function fillCombinedClass_(ss, tz) {
  const sh = ss.getSheetByName(STAT_SHEET);
  if (!sh) return 0;

  // 1) 訂餐明細依日期加總（出現過的日期都建 key，全部被取代時會回填 0）
  const dSh = ss.getSheetByName(SHEET.DETAILS);
  const sum = {};
  if (dSh && dSh.getLastRow() > 1) {
    dSh.getRange(2, 1, dSh.getLastRow() - 1, DETAIL_HEADERS.length).getValues().forEach(r => {
      const d = r[D.DATE - 1];
      if (!(d instanceof Date)) return;
      const ymd = ymdOf_(d, tz);
      if (!sum[ymd]) sum[ymd] = { qty: 0, amount: 0 };
      if (r[D.STATUS - 1] !== VALID) return;
      sum[ymd].qty += Number(r[D.QTY - 1]) || 0;
      sum[ymd].amount += Number(r[D.AMOUNT - 1]) || 0;
    });
  }

  // 2) 掃描統計表的每個「合班」格，找出區塊日期後寫入
  const values = sh.getDataRange().getValues();
  let count = 0;
  for (let r = STAT_DATE_OFFSET; r < values.length; r++) {
    for (let c = 0; c + 2 < values[r].length; c++) {
      if (String(values[r][c]).trim() !== STAT_LABEL) continue;
      const d = values[r - STAT_DATE_OFFSET][c + 1];
      if (!(d instanceof Date)) continue;
      const s = sum[ymdOf_(d, tz)];
      if (!s) continue;
      const price = Number(values[r - STAT_PRICE_OFFSET][c + 1]) || 0;
      sh.getRange(r + 1, c + 2).setValue(s.qty);
      const amtCell = sh.getRange(r + 1, c + 3);
      if (price && s.amount === price * s.qty) {
        amtCell.setFormulaR1C1('=R[-' + STAT_PRICE_OFFSET + ']C[-1]*RC[-1]'); // 維持「餐費 × 數量」公式
      } else {
        amtCell.setValue(s.amount);  // 單價不一致時直接填實際金額
      }
      count++;
    }
  }
  return count;
}

/* ================= 便當訂購統計（由訂餐明細整張重建） =================
 * 版面比照「便當訂購統計表-格式」：一週一排，週一～週五各一個區塊（3 欄 + 1 欄間隔），
 * U:V 欄為週小計。每個區塊 7 列：日期 / 店家 / 餐點 / 餐費 / 班級標題 / 合班 / 合計。
 * 店家、餐點、餐費取自「餐點一覽表」；盒數、金額取自「訂餐明細」狀態為「有效」的紀錄。
 * 格式從「便當訂購統計表-格式」複製；每次執行整張清空重建，請勿在此分頁手動輸入。
 */
const BENTO_STAT_SUFFIX = '便當訂購統計表';   // 實際分頁名稱：MMDD-MMDD便當訂購統計表
const BENTO_TPL_SHEET = '便當訂購統計表-格式';
const BS = { H: 7, GAP: 1, W: 4, DAYS: 5, SUM_COL: 21, COLS: 22 };

function buildBentoStat() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const res = buildBentoStat_(ss, tz_(ss));
  ss.toast('已產生「' + res.name + '」，共 ' + res.weeks + ' 週', '匯入完成', 5);
}

// 分頁名稱：餐點一覽表中「有餐費」的第一天～最後一天（放假、N/A 不算），例如 1130-1210便當訂購統計表
function bentoSheetName_(menu, days) {
  let list = menu.filter(m => m.price > 0).map(m => m.ymd);
  if (!list.length) list = Object.keys(days);
  if (!list.length) return BENTO_STAT_SUFFIX;
  list.sort();
  const mmdd = ymd => ymd.slice(5).replace('-', '');
  return mmdd(list[0]) + '-' + mmdd(list[list.length - 1]) + BENTO_STAT_SUFFIX;
}

function buildBentoStat_(ss, tz) {
  // 1) 依日期彙整：餐點一覽表 → 店家/餐點/餐費；訂餐明細（有效）→ 盒數/金額
  const days = {};
  const newDay = () => ({ vendors: [], items: [], price: 0, dVendors: [], dItems: [], dPrice: 0, qty: 0, amount: 0, menuItems: [], byItem: {} });
  const day = ymd => days[ymd] || (days[ymd] = newDay());
  const addU = (arr, v) => { v = String(v || '').trim(); if (v && arr.indexOf(v) < 0) arr.push(v); };

  const menu = readMenu_(ss);
  menu.forEach(m => {
    const d = day(m.ymd);
    addU(d.vendors, m.vendor);
    addU(d.items, m.item);
    if (!d.price && m.price) d.price = m.price;
    if (m.item && m.price > 0) d.menuItems.push({ item: m.item, price: m.price });
  });

  const dSh = ss.getSheetByName(SHEET.DETAILS);
  if (dSh && dSh.getLastRow() > 1) {
    dSh.getRange(2, 1, dSh.getLastRow() - 1, DETAIL_HEADERS.length).getValues().forEach(r => {
      if (r[D.STATUS - 1] !== VALID) return;
      if (String(r[D.ITEM - 1]).trim() === NO_ORDER) return;     // 不訂餐列不算品項
      const dt = r[D.DATE - 1];
      if (!(dt instanceof Date)) return;
      const d = day(ymdOf_(dt, tz));
      addU(d.dVendors, r[D.VENDOR - 1]);
      addU(d.dItems, r[D.ITEM - 1]);
      if (!d.dPrice) d.dPrice = Number(r[D.PRICE - 1]) || 0;
      d.qty += Number(r[D.QTY - 1]) || 0;
      d.amount += Number(r[D.AMOUNT - 1]) || 0;
      const it = String(r[D.ITEM - 1] || '').trim();
      const b = d.byItem[it] || (d.byItem[it] = { qty: 0, amount: 0, price: Number(r[D.PRICE - 1]) || 0 });
      b.qty += Number(r[D.QTY - 1]) || 0;
      b.amount += Number(r[D.AMOUNT - 1]) || 0;
    });
  }

  // 2) 依週分組（key = 該週週一），只收週一～週五
  const weeks = {};
  Object.keys(days).forEach(ymd => {
    const w = dow_(ymd);
    if (w < 1 || w > 5) return;
    const mon = addDays_(ymd, 1 - w);
    (weeks[mon] = weeks[mon] || []).push(ymd);
  });
  const mondays = Object.keys(weeks).sort();

  // 3) 準備分頁：已存在就整張清空重建
  const tpl = ss.getSheetByName(BENTO_TPL_SHEET);
  const name = bentoSheetName_(menu, days);   // 換新一期菜單會產生新分頁，舊分頁保留
  let sh = ss.getSheetByName(name);
  if (sh) {
    sh.setFrozenRows(0);
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    sh.clear();
  } else {
    sh = ss.insertSheet(name, tpl ? tpl.getIndex() : ss.getNumSheets());
  }
  if (!mondays.length) { addBentoControl_(sh, false); sh.activate(); return { name: name, weeks: 0 }; }

  const band = BS.H + BS.GAP;
  const totalRows = mondays.length * band;
  if (sh.getMaxRows() > totalRows + 20) sh.deleteRows(totalRows + 21, sh.getMaxRows() - totalRows - 20);
  if (sh.getMaxRows() < totalRows) sh.insertRowsAfter(sh.getMaxRows(), totalRows - sh.getMaxRows());
  if (sh.getMaxColumns() < BS.COLS) sh.insertColumnsAfter(sh.getMaxColumns(), BS.COLS - sh.getMaxColumns());

  // 4) 格式：先做第一週，再整段複製到其他週
  formatBentoWeek_(sh, tpl);
  const P = SpreadsheetApp.CopyPasteType.PASTE_FORMAT;
  const firstBand = sh.getRange(1, 1, band, BS.COLS);
  for (let wi = 1; wi < mondays.length; wi++) {
    firstBand.copyTo(sh.getRange(wi * band + 1, 1, band, BS.COLS), P, false);
  }

  // 5) 值與公式：組成整張陣列一次寫入
  const grid = [];
  for (let i = 0; i < totalRows; i++) grid.push(new Array(BS.COLS).fill(''));
  const weekLines = [];                           // 每週「餐點」格最多幾行，用來調整列高
  mondays.forEach((mon, wi) => {
    const r0 = wi * band;
    const R = k => r0 + k + 1;                     // 區塊第 k 列的實際列號
    const amtCells = [];
    let maxLines = 1;
    for (let k = 0; k < BS.DAYS; k++) {
      const ymd = addDays_(mon, k);
      const d = days[ymd] || newDay();
      const c0 = k * BS.W;
      const cB = colLetter_(c0 + 2), cC = colLetter_(c0 + 3);
      const put = (row, vals) => vals.forEach((v, j) => { grid[r0 + row][c0 + j] = v; });
      // 餐點＋餐費合併為一格（B~C 欄、2 列），一列一個餐點：「餐點($售價) x 份數」
      // 品項以餐點一覽表為準，訂餐明細中有但菜單已沒有的品項也列出
      const items = d.menuItems.map(m => ({ item: m.item, price: m.price }));
      Object.keys(d.byItem).forEach(it => {
        if (!items.some(x => x.item === it)) items.push({ item: it, price: d.byItem[it].price });
      });
      const lines = items.length
        ? items.map(x => `${x.item}($${x.price}) x ${(d.byItem[x.item] || {}).qty || 0}`)
        : [(d.items.length ? d.items : d.dItems).join('、')];     // 放假／無供餐：顯示說明文字
      maxLines = Math.max(maxLines, lines.length);
      put(0, ['日期', dateOf_(ymd, tz), '']);
      put(1, ['店家', (d.vendors.length ? d.vendors : d.dVendors).join('、'), '']);
      put(2, ['餐點', safeText_(lines.join('\n')), '']);
      put(3, ['', '', '']);
      put(4, ['班級', '總盒數', '總餐費']);
      put(5, ['合班', d.qty, d.amount]);
      put(6, ['合計', '=SUM(' + cB + R(5) + ':' + cB + R(5) + ')', '=SUM(' + cC + R(5) + ':' + cC + R(5) + ')']);
      amtCells.push(cC + R(6));                     // 週小計一律取合計列的總餐費
    }
    weekLines.push(maxLines);
    const s0 = BS.SUM_COL - 1, sV = colLetter_(BS.SUM_COL + 1);
    const ws = weeks[mon].sort();
    grid[r0][s0] = toMD_(ws[0]) + '~' + toMD_(ws[ws.length - 1]);
    grid[r0 + 4][s0] = '班級'; grid[r0 + 4][s0 + 1] = '總餐費';
    grid[r0 + 5][s0] = '合班'; grid[r0 + 5][s0 + 1] = '=' + amtCells.join('+');
    grid[r0 + 6][s0] = '合計'; grid[r0 + 6][s0 + 1] = '=SUM(' + sV + R(5) + ':' + sV + R(5) + ')';
  });
  sh.getRange(1, 1, totalRows, BS.COLS).setValues(grid);
  addBentoControl_(sh, true);
  // 餐點格多行時加高：每週的餐點兩列（插入功能列後整體下移 2 列）
  weekLines.forEach((n, wi) => {
    const h = Math.max(21, Math.ceil(n * 20 / 2) + 4);
    sh.setRowHeights(wi * band + 3 + 2, 2, h);
  });
  sh.activate();
  return { name: name, weeks: mondays.length };
}

// 第一週的格式：優先從「便當訂購統計表-格式」複製，失敗時套用預設配色
function formatBentoWeek_(sh, tpl) {
  const P = SpreadsheetApp.CopyPasteType.PASTE_FORMAT;
  const HEAD = '#f8cbad', YEL = '#ffff00';
  for (let k = 0; k < BS.DAYS; k++) {
    const c = k * BS.W + 1;
    let ok = false;
    if (tpl) {
      try {
        tpl.getRange('A1:C5').copyTo(sh.getRange(1, c, 5, 3), P, false);
        tpl.getRange('A9:C10').copyTo(sh.getRange(6, c, 2, 3), P, false);
        ok = true;
      } catch (e) { console.warn('複製區塊格式失敗，改用預設：' + e); }
    }
    if (!ok) {
      sh.getRange(1, c, BS.H, 3).setBorder(true, true, true, true, true, true)
        .setHorizontalAlignment('center').setVerticalAlignment('middle');
      sh.getRange(1, c, 5, 1).setBackground(HEAD);
      sh.getRange(1, c + 1, 2, 2).setBackground(HEAD);
      sh.getRange(3, c + 1, 2, 2).setBackground(YEL);
      sh.getRange(5, c, 1, 3).setBackground(HEAD);
      sh.getRange(7, c, 1, 3).setBackground(HEAD);
    }
    // 日期、店家各一列合併 B:C；餐點＋餐費合併成一格（標籤 A3:A4、內容 B3:C4）
    sh.getRange(1, c + 1, 1, 2).merge();
    sh.getRange(2, c + 1, 1, 2).merge();
    sh.getRange(3, c, 2, 1).merge().setVerticalAlignment('middle');
    sh.getRange(3, c + 1, 2, 2).merge().setWrap(true).setVerticalAlignment('middle')
      .setHorizontalAlignment('center').setNumberFormat('@');
    sh.getRange(1, c + 1).setNumberFormat('M"月"d"日"');
  }
  const s = BS.SUM_COL;
  let ok = false;
  if (tpl) {
    try {
      tpl.getRange('U1:V1').copyTo(sh.getRange(1, s, 1, 2), P, false);
      tpl.getRange('U5:V5').copyTo(sh.getRange(5, s, 1, 2), P, false);
      tpl.getRange('U9:V10').copyTo(sh.getRange(6, s, 2, 2), P, false);
      for (let c = 1; c <= BS.COLS; c++) sh.setColumnWidth(c, tpl.getColumnWidth(c));
      ok = true;
    } catch (e) { console.warn('複製週小計格式失敗，改用預設：' + e); }
  }
  if (!ok) {
    sh.getRange(1, s, 1, 2).setBackground(HEAD);
    sh.getRange(5, s, 3, 2).setBorder(true, true, true, true, true, true).setHorizontalAlignment('center');
    sh.getRange(5, s, 1, 2).setBackground(HEAD);
    sh.getRange(7, s, 1, 2).setBackground(HEAD);
  }
}

/* ---------- 便當訂購統計表：第 1 列「功能」下拉選單 ----------
 * B1 選「匯入」→ onEdit 觸發 buildBentoStat_，從訂餐明細重新統計
 * （店家、餐點、餐費取自餐點一覽表）。重建後 B1 會自動清空，可重複使用。
 */
const BENTO_ACTION_CELL = 'B1';
const BENTO_ACTION_IMPORT = '匯入';

function addBentoControl_(sh, shift) {
  if (shift) sh.insertRowsBefore(1, 2);            // 版面整體下移 2 列，公式會自動跟著調整
  sh.getRange(1, 1, 2, sh.getMaxColumns()).clearFormat();
  sh.getRange('A1').setValue('功能').setFontWeight('bold')
    .setHorizontalAlignment('center').setBackground('#f8cbad');
  sh.getRange(BENTO_ACTION_CELL).setValue('')
    .setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList([BENTO_ACTION_IMPORT], true)
      .setAllowInvalid(false)
      .setHelpText('選「匯入」：從訂餐明細重新統計，店家／餐點／餐費取自餐點一覽表')
      .build())
    .setBackground('#ffff00').setHorizontalAlignment('center');
  sh.getRange('C1').setValue('最後匯入：' +
    Utilities.formatDate(new Date(), tz_(sh.getParent()), 'yyyy-MM-dd HH:mm'));
  sh.setFrozenRows(1);
}

// 簡單觸發器：在便當訂購統計表 B1 選「匯入」時執行
function onEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  // 任何「…便當訂購統計表」分頁（不含 -格式）的 B1 都可以按匯入
  if (!sh.getName().endsWith(BENTO_STAT_SUFFIX) || e.range.getA1Notation() !== BENTO_ACTION_CELL) return;
  if (e.value !== BENTO_ACTION_IMPORT) return;
  const ss = e.source;
  ss.toast('匯入中，請稍候…', '便當訂購統計', 30);
  const res = buildBentoStat_(ss, tz_(ss));
  if (res.name !== sh.getName()) e.range.setValue('');   // 在舊一期分頁按的：把舊分頁的選單清回空白
  ss.toast('已產生「' + res.name + '」，共 ' + res.weeks + ' 週', '匯入完成', 5);
}

function dailyExportAndEmail() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = tz_(ss);
  const today = new Date(); 
  // const today = new Date('2026-12-21T06:00:00+08:00'); // 測試時改用: new Date('2026-12-21T06:00:00+08:00')
  const day = today.getDay(); // 0=週日, 6=週六

  // 1. 排除週末（如有國定假日陣列可一併在此判斷 return）
  if (day === 0 || day === 6) return;

  const todayStr = Utilities.formatDate(today, tz, 'yyyy-MM-dd');

  // 2. 檢查是否在 MEAL_SDATE ~ MEAL_EDATE 期間
  const settings = ss.getSheetByName('設定').getDataRange().getValues();
  let sDate = '', eDate = '';
  settings.forEach(r => {
    if (r[0] === 'MEAL_SDATE') sDate = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]).trim();
    if (r[0] === 'MEAL_EDATE') eDate = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]).trim();
  });
  if (!sDate || !eDate || todayStr < sDate || todayStr > eDate) return;

  // 3. 直接呼叫底層函式產生單日學生訂餐表（避開 ui.prompt）
  const rows = readMenu_(ss);
  const ymd = ymdOf_(today, tz);
  const res = buildDayOrders_(ss, tz, ymd, rows);
  // 收件人：「設定」ADMIN 為主要收件人，副本通知為副本（CC）；ADMIN 沒填時改寄給副本通知
  // 都沒填時寄給試算表擁有者（共用雲端硬碟的檔案沒有擁有者，改寄給執行觸發器的帳號）
  // 無資料、找不到分頁的通知信只寄給 ADMIN（沒填時寄給擁有者），不寄副本通知
  const admin = String(readConfig_(ss).raw[ADMIN_KEY] || '').trim();
  const recipient = ccList_(ss, admin).join(',');
  const ownerEmail = () => {
    const owner = ss.getOwner();
    return (owner && owner.getEmail()) || Session.getEffectiveUser().getEmail() || '';
  };
  const notify = (subject, body) => {
    const to = admin || ownerEmail();
    if (!to) throw new Error('「設定」的 ADMIN 沒有填 email，也取不到試算表擁有者的 email，無法寄送通知信');
    MailApp.sendEmail(to, subject, body);
  };

  // 4. 若無資料則寄通知信（只寄 ADMIN）
  if (!res || !res.count) {
    notify(`[訂餐通知] ${todayStr} 無訂餐資料`,
      `今日（${todayStr}）在訂餐期間內，但查無有效訂餐資料。`);
    return;
  }

  // 5. 匯出該工作表為 XLSX 並寄出（找不到分頁時只通知 ADMIN）
  const targetSheet = ss.getSheetByName(res.name);
  if (!targetSheet) {
    notify(`[訂餐通知] ${todayStr} 找不到匯出工作表`,
      `已執行匯出，但找不到工作表「${res.name}」，請檢查試算表。`);
    return;
  }

  const url = `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?format=xlsx&gid=${targetSheet.getSheetId()}`;
  const token = ScriptApp.getOAuthToken();
  const blob = UrlFetchApp.fetch(url, {
    headers: { Authorization: `Bearer ${token}` }
  }).getBlob().setName(`${res.name}.xlsx`);

  const to = admin || recipient || ownerEmail();
  if (!to) throw new Error('「設定」的 ADMIN 和副本通知都沒有填 email，也取不到試算表擁有者的 email，無法寄送單日學生訂餐表');
  const mail = {
    to: to,
    subject: `[ ${todayStr} 合班晚自習學生訂餐一覽表] `,
    body: `附件為 ${todayStr} 單日合班晚自習的學生訂餐一覽表（共 ${res.count} 位同學）, 注意這不一定是參加合班晚自習的所有學生名單。`,
    attachments: [blob],
  };
  if (admin && recipient) mail.cc = recipient;
  MailApp.sendEmail(mail);
}

// 執行一次建立trigger , 會在每天早上6點自動執行 dailyExportAndEmail
function setupTrigger() {
  ScriptApp.newTrigger('dailyExportAndEmail')
    .timeBased()
    .everyDays(1)
    .atHour(6)
    .nearMinute(0)
    .inTimezone('Asia/Taipei')
    .create();
}