/**
 * 標準化病人(SP)培訓工作坊｜課後滿意度問卷（匿名簡化版）— GAS 後端
 * 奇美醫院教學部臨床技能中心
 *
 * 部署步驟
 * 1. 開啟試算表「1151213標準化病人培訓工作坊」→ 擴充功能 → Apps Script，刪除舊程式碼後貼上本檔全部內容
 * 2. 在編輯器上方選擇函式 setup → 執行，會自動建立「課後滿意度問卷」工作表與欄位標題
 *    （若「課後滿意度問卷」工作表已用舊欄位建立過，請先刪除該工作表再執行 setup）
 * 3. 部署 → 管理部署作業 → 鉛筆 → 版本選「新版本」→ 部署
 *    （沿用原本的部署，網址不變，1151213.html 的 CONFIG.GAS_URL 不用改）
 *    若是全新部署：部署 → 新增部署作業 → 網頁應用程式，執行身分：我／誰可以存取：所有人，
 *    再把 …/exec 網址貼到 1151213.html 的 CONFIG.GAS_URL
 */

const SHEET_ID = '1WiztIqJB6PnvFenIoIjkieU0ydt4fZNDjO21xavSPkY';
const SHEET_NAME = '課後滿意度問卷';
const NA = '不適用';
const DEDUPE_HOURS = 6; // 同一份回應在此時間內重送不會重複寫入

const LIKERT_COLS = [
  'Q1_上午課程_心理安全與困難情境',
  'Q2_下午課程_實戰演練',
  'Q3_講師說明與引導',
  'Q4_課程時間安排',
  'Q5_場地與設備',
  'Q6_整體滿意度'
];

const HEADERS = [
  '填答時間', 'SP年資', '活動名稱', '活動日期'
].concat(LIKERT_COLS, [
  '平均分數', '最有收穫單元', '印象最深片段', '希望調整', '裝置'
]);

/* ---------- 寫入 ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const data = parseBody_(e);
    if (!data || !data['SP年資'] || LIKERT_COLS.some(c => !isAnswer_(data[c]))) return json_({ ok: false, error: '資料不完整' });

    // 以回應ID防止重複寫入（前端備援送出時可能重送）；回應ID只暫存在快取，不寫入試算表
    const cache = CacheService.getScriptCache();
    const idKey = data['回應ID'] ? 'rid_' + String(data['回應ID']).slice(0, 60) : '';
    if (idKey && cache.get(idKey)) return json_({ ok: true, duplicate: true });

    const sh = getSheet_();
    const headers = ensureHeaders_(sh);
    const lastRow = sh.getLastRow();

    // 分數：1–5 存數字，「不適用」存文字；平均分數不計入「不適用」
    LIKERT_COLS.forEach(c => { data[c] = data[c] === NA ? NA : Number(data[c]); });
    const scores = LIKERT_COLS.map(c => data[c]).filter(n => typeof n === 'number');
    data['平均分數'] = scores.length ? Math.round(scores.reduce((a, b) => a + b, 0) / scores.length * 100) / 100 : '';
    data['填答時間'] = new Date();
    // 「115/12/13」以文字寫入，避免試算表自動轉成西元 0115 年的日期
    if (data['活動日期']) data['活動日期'] = "'" + String(data['活動日期']).replace(/^'+/, '');

    const row = headers.map(h => clean_(data[h]));
    sh.getRange(lastRow + 1, 1, 1, row.length).setValues([row]);
    sh.getRange(lastRow + 1, 1).setNumberFormat('yyyy/MM/dd HH:mm:ss');
    if (idKey) cache.put(idKey, '1', DEDUPE_HOURS * 3600);

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* ---------- 讀取（給儀表板用，支援 JSONP） ----------
 * ?action=data             → 全部回覆
 * ?action=data&callback=fn → JSONP
 * 無參數                    → 健康檢查
 */
function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  if (p.action === 'data') {
    const sh = getSheet_();
    const values = sh.getDataRange().getValues();
    const head = values.shift() || [];
    const tz = Session.getScriptTimeZone();
    const rows = values.filter(r => r.join('') !== '').map(r => {
      const o = {};
      head.forEach((h, i) => {
        if (h === '回應ID') return; // 舊版欄位，不回傳
        o[h] = r[i] instanceof Date ? Utilities.formatDate(r[i], tz, 'yyyy/MM/dd HH:mm:ss') : r[i];
      });
      return o;
    });
    out = { ok: true, count: rows.length, likert: LIKERT_COLS, rows: rows };
  } else {
    out = { ok: true, service: 'SP培訓工作坊課後滿意度問卷', count: Math.max(0, getSheet_().getLastRow() - 1) };
  }
  const text = JSON.stringify(out);
  if (p.callback && /^[\w$.]+$/.test(p.callback)) {
    return ContentService.createTextOutput(p.callback + '(' + text + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 第一次手動執行：建立工作表與欄位 ---------- */
function setup() {
  const sh = getSheet_();
  ensureHeaders_(sh);
  Logger.log('已建立「' + SHEET_NAME + '」工作表，共 ' + sh.getLastColumn() + ' 欄');
}

/* ---------- 工具 ---------- */
function getSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    const sheets = ss.getSheets();
    // 試算表只有一張空白的「工作表1」時，直接改名使用
    if (sheets.length === 1 && sheets[0].getLastRow() === 0) {
      sh = sheets[0].setName(SHEET_NAME);
    } else {
      sh = ss.insertSheet(SHEET_NAME);
    }
  }
  return sh;
}

// 只使用固定欄位，避免前端多送的欄位被自動加進試算表
function ensureHeaders_(sh) {
  const lastCol = sh.getLastColumn();
  const headers = lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0].filter(String) : [];
  let changed = false;
  HEADERS.forEach(k => {
    if (headers.indexOf(k) === -1) { headers.push(k); changed = true; }
  });
  if (changed || !lastCol) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#017878')
      .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    sh.setFrozenRows(1);
    sh.setRowHeight(1, 42);
  }
  return headers;
}

function isAnswer_(v) {
  if (v === NA) return true;
  const n = Number(v);
  return n >= 1 && n <= 5 && Math.floor(n) === n;
}

function parseBody_(e) {
  if (!e) return null;
  if (e.postData && e.postData.contents) {
    try { return JSON.parse(e.postData.contents); } catch (err) {}
  }
  if (e.parameter && e.parameter.payload) {
    try { return JSON.parse(e.parameter.payload); } catch (err) {}
  }
  return null;
}

// 避免文字被試算表當成公式執行
function clean_(v) {
  if (v === undefined || v === null) return '';
  if (v instanceof Date || typeof v === 'number') return v;
  const s = String(v).slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
