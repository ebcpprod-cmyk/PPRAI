/**
 * EBC AI 影像製作點數消耗紀錄與查詢系統 - Google Apps Script 後端
 * 支援：
 * 1. 直接作為 Apps Script 網頁應用程式 (HtmlService)
 * 2. 作為 GitHub Pages 前端呼叫的 JSON API (doGet / doPost)
 */

const CONFIG_SHEET_NAME = '選項設定';

const DEFAULT_OPTIONS = {
  '需求單位': ['新聞台', '財經台', '幼幼台', '戲劇台', '超視', '綜合台', '創新內容處', '其他'],
  '使用帳號': ['ebcppr_01', 'ebcppr_02', 'ebcppr_03'],
  '使用平台': ['Higgsfield AI', 'Runway', 'Kling', 'Midjourney', 'Sora', 'Veo', 'Luma', '其他（請於備註說明）'],
  '使用模型': [
    'Seedance 2.5',
    'Seedance 2.5 Flash',
    'Higgsfield Genjutsu',
    'Higgsfield Isekai',
    'MAGI-2',
    'Higgsfield Soul 2.0',
    'Higgsfield Soul Cinema',
    'Nano Banana 2.1',
    'GPT Image 2.6 Sunburst',
    'Seedream 5.5',
    'Kling 2.0',
    'Runway Gen-3 / Gen-4',
    'Midjourney',
    'Sora',
    'Veo 2 / 3',
    'Luma',
    '其他（請於備註說明）'
  ],
  '用途分類': ['正式製作（節目/新聞/Promo）', '客戶商案', '內部測試/試錯', '教育訓練'],
  '生成類型': ['文生影', '圖生影', '文生圖', '圖生圖', '配音/音效', '畫質修復/放大', '其他']
};

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'getData') {
    return jsonResponse_(getDashboardData());
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('EBC AI Studio | 影像製作點數消耗紀錄與查詢')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (body.action === 'submitRecord') {
      return jsonResponse_({ ok: true, data: submitRecord(body.payload) });
    }
    if (body.action === 'saveDropdownCategory') {
      return jsonResponse_({ ok: true, options: saveDropdownCategory(body.category, body.items) });
    }
    return jsonResponse_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 取得回應資料表（排除「選項設定」分頁）
 */
function getResponsesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getName() !== CONFIG_SHEET_NAME) {
      return sheets[i];
    }
  }
  return sheets[0];
}

/**
 * 取得或初始化「選項設定」分頁
 */
function getOrInitOptionsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG_SHEET_NAME);
    const categories = Object.keys(DEFAULT_OPTIONS);
    sheet.getRange(1, 1, 1, categories.length).setValues([categories]);
    const maxLen = Math.max(...categories.map(c => DEFAULT_OPTIONS[c].length));
    const grid = [];
    for (let r = 0; r < maxLen; r++) {
      const row = categories.map(c => DEFAULT_OPTIONS[c][r] || '');
      grid.push(row);
    }
    if (grid.length > 0) {
      sheet.getRange(2, 1, grid.length, categories.length).setValues(grid);
    }
    sheet.getRange(1, 1, 1, categories.length).setFontWeight('bold').setBackground('#18181b').setFontColor('#d2ff00');
  }
  return sheet;
}

/**
 * 讀取所有下拉選單選項
 */
function getDropdownOptions_() {
  const sheet = getOrInitOptionsSheet_();
  const data = sheet.getDataRange().getValues();
  if (data.length === 0) return DEFAULT_OPTIONS;

  const headers = data[0];
  const result = {};
  for (let c = 0; c < headers.length; c++) {
    const key = String(headers[c]).trim();
    if (!key) continue;
    const list = [];
    for (let r = 1; r < data.length; r++) {
      const val = String(data[r][c] || '').trim();
      if (val) list.push(val);
    }
    result[key] = list.length > 0 ? list : (DEFAULT_OPTIONS[key] || []);
  }
  return result;
}

/**
 * 前端載入：取得紀錄列表與下拉選單
 */
function getDashboardData() {
  const sheet = getResponsesSheet_();
  const lastRow = sheet.getLastRow();
  const options = getDropdownOptions_();

  const records = [];
  if (lastRow >= 2) {
    const values = sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), 13)).getValues();
    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const rawDate = row[1] || row[0];
      if (!rawDate && !row[4]) continue;

      let dateStr = '';
      let monthStr = '';
      if (rawDate instanceof Date && !isNaN(rawDate)) {
        dateStr = Utilities.formatDate(rawDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        monthStr = dateStr.slice(0, 7);
      } else {
        const s = String(rawDate || '').trim();
        dateStr = s.slice(0, 10);
        monthStr = dateStr.length >= 7 ? dateStr.slice(0, 7).replace(/\//g, '-') : '';
      }

      records.push({
        rowIndex: i + 2,
        timestamp: row[0] instanceof Date ? Utilities.formatDate(row[0], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : String(row[0] || ''),
        date: dateStr,
        month: monthStr,
        user: String(row[2] || '').trim(),
        unit: String(row[3] || '').trim(),
        project: String(row[4] || '').trim(),
        account: String(row[5] || '').trim(),
        platform: String(row[6] || '').trim(),
        model: String(row[7] || '').trim(),
        purpose: String(row[8] || '').trim(),
        genType: String(row[9] || '').trim(),
        credits: Number(row[10]) || 0,
        outputCount: String(row[11] || '').trim(),
        note: String(row[12] || '').trim()
      });
    }
  }

  records.sort((a, b) => (b.date + b.timestamp).localeCompare(a.date + a.timestamp));

  return {
    records: records,
    options: options
  };
}

/**
 * 新增一筆點數消耗紀錄
 */
function submitRecord(payload) {
  const sheet = getResponsesSheet_();
  const now = new Date();
  const dateObj = payload.date ? new Date(payload.date + 'T00:00:00') : now;

  sheet.appendRow([
    now,
    dateObj,
    String(payload.user || '').trim(),
    String(payload.unit || '').trim(),
    String(payload.project || '').trim(),
    String(payload.account || '').trim(),
    String(payload.platform || '').trim(),
    String(payload.model || '').trim(),
    String(payload.purpose || '').trim(),
    String(payload.genType || '').trim(),
    Number(payload.credits) || 0,
    String(payload.outputCount || '').trim(),
    String(payload.note || '').trim()
  ]);

  return getDashboardData();
}

/**
 * 更新某個欄位的下拉選單選項
 */
function saveDropdownCategory(category, items) {
  const sheet = getOrInitOptionsSheet_();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  let colIdx = -1;
  for (let c = 0; c < headers.length; c++) {
    if (String(headers[c]).trim() === category) {
      colIdx = c + 1;
      break;
    }
  }
  if (colIdx === -1) {
    colIdx = headers.length + 1;
    sheet.getRange(1, colIdx).setValue(category);
  }

  const maxRows = Math.max(sheet.getLastRow(), items.length + 1);
  if (maxRows > 1) {
    sheet.getRange(2, colIdx, maxRows - 1, 1).clearContent();
  }
  const cleanItems = items.map(x => String(x).trim()).filter(Boolean);
  if (cleanItems.length > 0) {
    sheet.getRange(2, colIdx, cleanItems.length, 1).setValues(cleanItems.map(x => [x]));
  }
  return getDropdownOptions_();
}
